"""ДЛЯ ТЕСТОВ: исследует касательную равновесной ветви и ориентацию материальной меры на фактической истории."""
import argparse
import json
from pathlib import Path
from runpy import run_path

import numpy as np


ROOT = Path(__file__).resolve().parents[2]


def TestMain():
    """Сохраняет невязку, обусловленность и производные без изменения материала или объявления предела."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run', type=Path, required=True)
    args = parser.parse_args()
    folder = args.run
    api = run_path(str(folder/'ControlSource.py'))
    reader = run_path(str(ROOT/'tools/diagnostics/Test-CoupledVBARawCompression.py'))
    model = api['TestFrozenASDReference'](folder/'Fixture')
    reader['TestApplyInputPath'](model, reader['TestCaseFolder'](folder))
    model.fields = np.load(folder/'FrozenFields.npy')
    model.trace = np.load(folder/'FrozenTrace.npy')
    model.TestReset(len(model.fields))
    anchor, factor = model.fields[-1], float(model.trace[-1, 1])
    previous = anchor-model.fields[-2]
    residual, errors, tolerance, cuse, suse, _ = model.TestEvaluate(anchor, factor)
    raw = model.TestRawCompression(anchor)[:, :model.nc]
    measure = model.state[2][1, :, :model.nc]
    station, point = map(int, np.unravel_index(np.argmax(measure), measure.shape))
    metric = model.scope['metric']
    calculations = []
    saved_matrices = {}
    for matrix_index, step in enumerate((1.e-6, 5.e-7)):
        columns, raw_columns = [], []
        for degree in range(60):
            delta = np.zeros(60)
            delta[degree] = step*model.scale[degree]
            plus = model.TestEvaluate(anchor+delta, factor)[0]
            minus = model.TestEvaluate(anchor-delta, factor)[0]
            columns.append((plus-minus)/(2.*step))
            raw_columns.append(30000.*(model.TestRawCompression(anchor+delta)-model.TestRawCompression(anchor-delta))[:, :model.nc]/(2.*step))
        load = -(model.L@model.direction)*np.r_[np.ones(56), np.full(4, 30000.)]
        matrix = np.column_stack((*columns, load))
        _, singular, right = np.linalg.svd(matrix, full_matrices=True)
        tangent = right[-1]
        physical = tangent[:60]*model.scale[:60]
        if physical@metric@previous < 0.:
            tangent = -tangent
            physical = -physical
        raw_derivative = np.stack(raw_columns, axis=-1)@tangent[:60]
        saved_matrices['jacobian'+str(matrix_index)] = matrix
        saved_matrices['control_gradient'+str(matrix_index)] = np.stack(raw_columns, axis=-1)[station, point]
        correction = np.linalg.lstsq(matrix, -residual, rcond=None)[0]
        alignment = float((physical@metric@previous)/np.sqrt((physical@metric@physical)*(previous@metric@previous)))
        calculations.append(dict(difference_step=step, smallest_nonzero_singular=float(singular[-1]), condition=float(singular[0]/singular[-1]),
                                 tangent_residual=float(max(abs(matrix@tangent))), tangent_lambda=float(tangent[60]),
                                 previous_direction_cosine=alignment, critical_raw_derivative_MPa=float(raw_derivative[station, point]),
                                 largest_raw_derivative_MPa=float(raw_derivative.max()), smallest_raw_derivative_MPa=float(raw_derivative.min()),
                                 minimum_correction_lambda=float(correction[60]),
                                 minimum_correction_field_distance=float(np.sqrt((correction[:60]*model.scale[:60])@metric@(correction[:60]*model.scale[:60])))))
    proof = dict(prefix=len(model.fields), lambda_value=factor, concrete_use=cuse, steel_use=suse,
                 errors_MPa=errors.tolist(), tolerance_MPa=float(tolerance), critical_point=point+1, critical_station=station-1,
                 accepted_critical_measure=float(measure[station, point]), current_critical_drive=float(raw[station, point]),
                 previous_field_distance=float(np.sqrt(previous@metric@previous)), calculations=calculations,
                 physical_limit_certified=False)
    (folder/'TangentAnalysis.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    np.savez(folder/'TangentMatrices.npz', **saved_matrices)
    (folder/'TestTangentSource.py').write_bytes(Path(__file__).read_bytes())
    print(json.dumps(proof, indent=2), flush=True)


if __name__ == '__main__':
    TestMain()
