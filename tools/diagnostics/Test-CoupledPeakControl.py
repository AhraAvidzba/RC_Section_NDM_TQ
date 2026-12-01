"""ДЛЯ ТЕСТОВ. Сравнение координат продолжения по уже сохранённым линеаризациям сечения."""

import argparse
import csv
import hashlib
import json
from pathlib import Path

import numpy as np
from scipy.linalg import null_space


def TestReadMetric(operator_file, degree_count, gauge_start):
    """Строит тензорную норму трёх станций в тех же координатах, что и ArcPhysicalSquare."""
    points = {}
    with operator_file.open(encoding="cp1251", newline="") as stream:
        for kind, *row in csv.reader(stream, delimiter=";"):
            if kind == "P":
                index = int(row[0]) - 1
                assert index not in points
                points[index] = float(row[3])
    area = np.array([points[i] for i in range(len(points))])
    assert np.all(area >= 0) and area.sum() > 0
    operators = np.empty((3, len(area), 6, gauge_start))
    filled = np.zeros((len(area), gauge_start), dtype=bool)
    with operator_file.open(encoding="cp1251", newline="") as stream:
        for kind, *row in csv.reader(stream, delimiter=";"):
            if kind != "B":
                continue
            point, degree = int(row[0]) - 1, int(row[1]) - 1
            values = np.asarray(row[2:], dtype=float)
            assert 0 <= degree < degree_count and len(values) == 12
            if degree >= gauge_start:
                assert not values.any()
                continue
            assert not filled[point, degree]
            filled[point, degree] = True
            center, gradient = values[:6], values[6:]
            for side, offset in enumerate((-0.001, 0.0, 0.001)):
                operators[side, point, :, degree] = center + offset * gradient
    assert filled.all()
    component_weight = np.array([1., 1., 1., .5, .5, .5])
    factors = np.sqrt((area / (3. * area.sum()))[:, None] * component_weight)
    measure = (operators * factors[None, :, :, None]).reshape((-1, gauge_start))
    return measure, area


def TestRowDualNorm(row, unconstrained_map, singular, right):
    """Норма ковектора на полях, удовлетворяющих четырём геометрическим связям."""
    return np.linalg.norm((right @ (row @ unconstrained_map)) / singular)


def TestBalancedKernel(matrix):
    """Находит направление ядра 60 уравнений по 61 неизвестной с восстановлением исходного масштаба."""
    row_scale = np.max(abs(matrix), axis=1)
    assert min(row_scale) > 0
    rows = matrix / row_scale[:, None]
    col_scale = np.max(abs(rows), axis=0)
    assert min(col_scale) > 0
    _, singular, right = np.linalg.svd(rows / col_scale, full_matrices=True)
    assert singular[-1] > np.finfo(float).eps * matrix.shape[1] * singular[0]
    direction = right[-1] / col_scale
    backward = np.max(abs(matrix @ direction) / (abs(matrix) @ abs(direction)))
    assert backward < 1.e-9
    return direction, float(singular[0] / singular[-1]), float(backward)


def TestCompareControls(matrix, residual, info, field, prefix, measure):
    """Меняет только последнюю строку линейной системы. Нового нелинейного равновесия эта операция не создаёт."""
    degrees, physical, modulus = int(info[0]), int(info[1]) - 1, info[2]
    assert info[7] == 0. and matrix.shape == (degrees + 1, degrees + 1)
    matrix[physical:degrees] *= modulus
    residual[physical:degrees] *= modulus
    tolerance = float(max(info[4], max(abs(residual))))
    tangent, condition, backward = TestBalancedKernel(matrix[:-1])
    original = matrix[-1, :physical].copy() / modulus
    assert not matrix[-1, physical:].any()
    tangent *= np.sign(original @ tangent[:physical])
    tensor_tangent = measure @ tangent[:physical]
    length = np.linalg.norm(tensor_tangent)
    assert length > 0.
    tangent /= length
    tensor_tangent /= length

    column_scale = 1. / np.linalg.norm(measure, axis=0)
    constraints = matrix[physical:degrees, :physical] * column_scale
    basis = null_space(constraints)
    assert basis.shape == (physical, 2 * physical - degrees)
    physical_map = column_scale[:, None] * basis
    _, singular, right = np.linalg.svd(measure @ physical_map, full_matrices=False)
    assert singular[-1] > 1.e-12 * singular[0]

    previous_move = measure @ (prefix[-1, :physical] - prefix[-2, :physical])
    this_move = measure @ (field[:physical] - prefix[-1, :physical])
    controls = {
        "original": original,
        "committed_secant": measure.T @ (previous_move / np.linalg.norm(previous_move)),
        "current_increment": measure.T @ (this_move / np.linalg.norm(this_move)),
        "frozen_tangent": measure.T @ tensor_tangent,
    }
    unit_load = np.zeros(degrees + 1)
    unit_load[-1] = 1.
    result = {}
    for name, row in controls.items():
        augmented = matrix.copy()
        augmented[-1, :physical] = row * modulus
        weight = np.linalg.solve(augmented.T, unit_load)
        dual_norm = TestRowDualNorm(row, physical_map, singular, right)
        alignment = float((row @ tangent[:physical]) / dual_norm)
        assert abs(alignment) <= 1. + 1.e-9
        result[name] = dict(signed_metric_cosine=alignment, row_dual_norm=float(dual_norm),
                            lambda_linear_uncertainty=float(np.linalg.norm(weight, 1) * tolerance
                                                           + 2.e-12 * (1. + abs(info[3]))))
        if name == "original":
            result[name]["signed_linear_lambda_correction"] = float(-weight @ residual)
    assert abs(result["frozen_tangent"]["signed_metric_cosine"] - 1.) < 1.e-9
    return dict(controls=result, equilibrium_full_row_rank=degrees, equilibrated_condition=condition,
                tangent_backward_error=backward, old_control_oriented_dlambda_per_RMS_1e_5=float(tangent[-1] * 1.e-5),
                previous_step_RMS=float(np.linalg.norm(previous_move)), candidate_step_RMS=float(np.linalg.norm(this_move)),
                frozen_history_length=len(prefix))


def TestAnalyze(case):
    """Проверяет все замороженные пробы с общей системой единиц и отдельными точными префиксами."""
    snapshot = case / "Native/PeakSnapshots.npz"
    operator_file = case / "Native/SourceOperators.csv"
    with np.load(snapshot, allow_pickle=False) as data:
        keys = sorted(k.removesuffix("_packet") for k in data if k.endswith("_packet"))
        assert keys
        initial = data[keys[0] + "_info"]
        degrees, physical = int(initial[0]), int(initial[1]) - 1
        measure, area = TestReadMetric(operator_file, degrees, physical)
        records = []
        for key in keys:
            packet, info = data[key + "_packet"], data[key + "_info"]
            matrix = data[key + "_flat_matrix"].reshape((degrees + 1, degrees + 1), order="F")
            assert np.array_equal(matrix[-1, :physical], data[key + "_projection"][:physical] * info[2])
            record = TestCompareControls(matrix, data[key + "_residual"], info, data[key + "_field"],
                                         data[key + "_prefix"].reshape((-1, degrees)), measure)
            assert np.isclose(record["controls"]["original"]["lambda_linear_uncertainty"], packet[8], rtol=1.e-9)
            record.update(id=key, factor=float(info[3]), replay=int(packet[2]), shoulder=int(packet[4]),
                          position=int(packet[5]))
            records.append(record)
    return dict(operator_sha256=hashlib.sha256(operator_file.read_bytes()).hexdigest(),
                snapshot_sha256=hashlib.sha256(snapshot.read_bytes()).hexdigest(),
                positive_weight_points=int(np.count_nonzero(area)), zero_weight_points=int(np.sum(area == 0)),
                records=records, test_scope="Frozen incremental tangent and alternative control rows at identical fields",
                capacity_confirmed=False)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    result = TestAnalyze(args.case)
    args.output.write_text(json.dumps(result, indent=2, allow_nan=False) + "\n", encoding="utf-8")
    for record in result["records"]:
        print(record["id"], [(name, round(values["signed_metric_cosine"], 4),
                              round(values["lambda_linear_uncertainty"], 4)) for name, values in record["controls"].items()])
