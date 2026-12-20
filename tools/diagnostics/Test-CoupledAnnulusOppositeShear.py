"""ДЛЯ ТЕСТОВ. Проверяет симметрию равновесий кольца при смене знака поперечной силы."""

import argparse
import json
import os
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile

import numpy as np
from scipy.optimize import linear_sum_assignment
from scipy.spatial.distance import cdist


HERE = Path(__file__).resolve().parent
CONTINUATION = run_path(str(HERE / 'Run-CoupledAnnulusExternalContinuation.py'))
TENSOR_SIGNS = np.array([1., 1., 1., 1., -1., -1.])


def half_turn_permutation(grid):
    """Проверяет поворот силовых, граничных и арматурных точек вместе с весами и сталью."""
    nc, center, _, points, steel, _ = grid
    relative = points[:, :2] - center
    groups = (np.flatnonzero(points[:nc, 2] > 0.), np.flatnonzero(points[:nc, 2] == 0.),
              nc + np.flatnonzero(steel['hoop'] == 0), nc + np.flatnonzero(steel['hoop'] > 0))
    permutation = np.empty(len(points), dtype=int)
    for group in groups:
        coordinates = relative[group]
        distance = cdist(coordinates, -coordinates)
        original, rotated = linear_sum_assignment(distance)
        assert np.max(distance[original, rotated]) < 1.e-8
        permutation[group[original]] = group[rotated]
    np.testing.assert_array_equal(permutation[permutation], np.arange(len(points)))
    np.testing.assert_allclose(points[permutation, 2], points[:, 2], atol=1.e-9, rtol=0.)
    steel_order = permutation[nc:] - nc
    np.testing.assert_array_equal(steel[steel_order]['hoop'], steel['hoop'])
    np.testing.assert_array_equal(steel[steel_order]['curve'], steel['curve'])
    np.testing.assert_allclose(steel[steel_order]['axis'] * TENSOR_SIGNS, steel['axis'], atol=1.e-9, rtol=0.)
    return permutation


def read_path(archive, case, center):
    passport = json.loads(archive.read(f'{case}/NativeRun.json'))
    _, direction = CONTINUATION['isolated_load_path'](passport, center)
    fields = CONTINUATION['REPLAY']['read_states'](archive.read(f'{case}/TestAcceptedBranch.bin'))
    return direction, np.asarray(fields)


def verify_rotation(witness, section, material, limit, rows, direction, permutation):
    """Воспроизводит материал для повёрнутых полей и противоположной нагрузки."""
    law = witness['Equilibrium'](section, material, limit, -direction)
    law.witness = witness['CompressionWitness'](witness['OPS'], section, material, limit)
    try:
        base = law.strain.reshape(-1, law.basis.shape[1])
        target = (law.strain[:, permutation] * TENSOR_SIGNS[None, None, :, None]).reshape(base.shape)
        transfer, *_ = np.linalg.lstsq(base, target, rcond=None)
        basis_error = float(np.max(np.abs(base @ transfer - target)))
        metric_error = float(np.max(np.abs(transfer.T @ law.metric @ transfer - law.metric)))
        assert basis_error < 1.e-12 and metric_error < 1.e-10
        np.testing.assert_allclose(transfer @ transfer, np.eye(transfer.shape[0]), atol=1.e-10, rtol=0.)
        fields = []
        for _, factor, *field in rows:
            coordinates = transfer @ law.coordinates(np.asarray(field))
            equilibrium = law.evaluate(coordinates, -direction * factor, verify=True)
            weak = equilibrium['weak'] / equilibrium['tolerance']
            forces = equilibrium['force_error'] / equilibrium['tolerance']
            criteria = law.criteria(coordinates)
            assert 0. <= max(weak, forces) <= 1., (len(fields) + 1, factor, weak, forces)
            assert 0. <= max(criteria.values()) <= 1.
            law.commit(coordinates)
            fields.append(dict(lam=float(factor), weak_ratio=weak, force_ratio=forces, material=criteria))
        return dict(basis_error=basis_error, metric_error=metric_error, fields=fields)
    finally:
        witness['OPS'].wipe()


def compare_native(section, rows, opposite_rows, permutation):
    """Сравнивает принятые состояния, совмещая первые шаги каждой ветви по номеру."""
    common = min(len(rows), len(opposite_rows))
    left = rows[:common]
    right = opposite_rows[:common]
    source_strain = np.moveaxis(section.b @ left[:, 2:].T, -1, 0)
    opposite_strain = np.moveaxis(section.b @ right[:, 2:].T, -1, 0)
    difference = source_strain[:, :, permutation] * TENSOR_SIGNS - opposite_strain
    return [dict(field=index, lam=float(a), opposite_lam=float(b), strain_difference=float(error))
            for index, (a, b, error) in enumerate(zip(left[:, 1], right[:, 1],
                                                     np.max(np.abs(difference), axis=(1, 2, 3)), strict=True), 1)]


def run(reference, opposite):
    witness = CONTINUATION['OPERATORS']['test_operators']()
    witness['OPS'].logFile(os.devnull, '-noEcho')
    grid, material, limit, section = CONTINUATION['read_isolated_operators'](witness)
    permutation = half_turn_permutation(grid)
    results = {}
    with ZipFile(reference) as before, ZipFile(opposite) as after:
        for axis, source, partner in (('Qx', 'Qxplus', 'Qxminus'), ('Qy', 'Qyminus', 'Qyplus')):
            direction, rows = read_path(before, source, grid[1])
            opposite_direction, opposite_rows = read_path(after, partner, grid[1])
            np.testing.assert_array_equal(direction, -opposite_direction)
            results[axis] = dict(reference=verify_rotation(witness, section, material, limit, rows, direction, permutation),
                                 opposite=verify_rotation(witness, section, material, limit, opposite_rows,
                                                          opposite_direction, permutation),
                                 native_difference=compare_native(section, rows, opposite_rows, permutation))
    return results


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('opposite', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--reference', type=Path,
                        default=CONTINUATION['REFERENCE'].parent / 'CoupledAnnulusIsolatedShear20261220.zip')
    args = parser.parse_args()
    result = run(args.reference, args.opposite)
    args.output.write_text(json.dumps(result, indent=2, allow_nan=False) + '\n', encoding='utf-8')
    for axis, entry in result.items():
        counts = [len(entry[label]['fields']) for label in ('reference', 'opposite')]
        print(f'{axis}: повёрнутых равновесий в двух историях {counts[0]} и {counts[1]}.')


if __name__ == '__main__':
    main()
