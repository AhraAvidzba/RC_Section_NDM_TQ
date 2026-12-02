"""ДЛЯ ТЕСТОВ: оценивает точность конца материальной ветви сопряжённой системой от той же предшествующей истории."""
import argparse
import json
from pathlib import Path
from runpy import run_path

import numpy as np


ROOT = Path(__file__).resolve().parents[2]


def TestMain():
    """Проверяет деформационную близость, строгий остаток и оценку lambda; это не подтверждение полного холодного VBA-поиска."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run', type=Path, required=True)
    args = parser.parse_args()
    folder = args.run
    proof = json.loads((folder/'Proof.json').read_bytes())
    api = run_path(str(folder/'ControlSource.py'))
    model = api['TestFrozenASDReference'](folder/'Fixture')
    model.TestReset(proof['initial_prefix'])
    if proof.get('resumed_path'):
        series = run_path(str(ROOT/'tools/diagnostics/Test-CoupledASDRawCompressionSeries.py'))
        for state in series['TestResumeHistory'](Path(proof['resumed_path']), proof['initial_prefix']):
            model.TestResponse(state[:60], True)
    states = np.load(folder/'Accepted.npy')
    rows = [row for row in proof['records'] if row['accepted']]
    assert len(states) == len(rows) and len(rows) >= 2
    for state in states[:-1]:
        model.TestResponse(state[:60], True)
    field, factor = states[-1, :60], float(states[-1, 60])
    station, point = proof['station']+1, proof['point']-1
    target = rows[-1]['target']

    def TestResidual(u):
        """Сохраняет неизменную левую историю и размерность шести компонент тензора."""
        r, _, _, _, _, _ = model.TestEvaluate(u, factor)
        return np.r_[r, 30000.*(model.TestRawCompression(u)[station, point]-target)]

    residual = TestResidual(field)
    _, errors, stock_tolerance, use, steel_use, _ = model.TestEvaluate(field, factor)
    load_column = -(model.L@model.direction)*np.r_[np.ones(56), np.full(4, 30000.)]
    calculations = []
    strict_tolerance = .0001
    strict_passed = max(max(errors), abs(residual[-1])) <= strict_tolerance
    observed_norm = max(strict_tolerance, max(errors), abs(residual[-1]))
    for step in (1.e-6, 5.e-7):
        columns = []
        for degree in range(60):
            delta = np.zeros(60)
            delta[degree] = step*model.scale[degree]
            columns.append((TestResidual(field+delta)-TestResidual(field-delta))/(2*step))
        matrix = np.column_stack((*columns, np.r_[load_column, 0.]))
        unit = np.zeros(61)
        unit[-1] = 1.
        adjoint = np.linalg.solve(matrix.T, unit)
        singular = np.linalg.svd(matrix, compute_uv=False)
        row = dict(difference_step=step, condition=float(singular[0]/singular[-1]),
                   adjoint_residual=float(max(abs(matrix.T@adjoint-unit))),
                   stock_lambda_uncertainty=stock_tolerance*float(sum(abs(adjoint))),
                   strict_lambda_uncertainty=strict_tolerance*float(sum(abs(adjoint))),
                   actual_residual_lambda_uncertainty=observed_norm*float(sum(abs(adjoint))),
                   estimated_actual_correction=float(abs(adjoint@residual)))
        calculations.append(row)
    current, previous = rows[-1], rows[-2]
    remainder = (1-use)*abs(current['lambda_value']-previous['lambda_value'])/(current['concrete_use']-previous['concrete_use'])
    requested = .02*factor
    estimate = remainder+max(row['strict_lambda_uncertainty'] for row in calculations)
    actual_estimate = remainder+max(row['actual_residual_lambda_uncertainty'] for row in calculations)
    result = dict(lambda_value=factor, concrete_use=use, steel_use=steel_use, errors_MPa=errors.tolist(),
                  control_error_MPa=float(residual[-1]), strict_tolerance_MPa=strict_tolerance, strict_equilibrium_passed=bool(strict_passed),
                  remaining_lambda_secant=float(remainder), requested_lambda_tolerance=requested,
                  combined_estimate=float(estimate), calculations=calculations,
                  material_neighborhood_passed=bool(.99 <= use <= 1. and steel_use <= 1.),
                  load_precision_check_passed=bool(strict_passed and estimate <= requested),
                  actual_residual_norm_MPa=float(observed_norm), actual_residual_combined_estimate=float(actual_estimate),
                  actual_residual_load_precision_check_passed=bool(max(errors) <= stock_tolerance and abs(residual[-1]) <= .0001 and actual_estimate <= requested),
                  cold_vba_limit_certified=False, physical_limit_certified=False)
    (folder/'TerminalAccuracy.json').write_text(json.dumps(result, indent=2)+'\n', encoding='utf-8')
    print(json.dumps(result, indent=2), flush=True)


if __name__ == '__main__':
    TestMain()
