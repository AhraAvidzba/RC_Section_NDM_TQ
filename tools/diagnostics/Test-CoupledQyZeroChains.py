"""ДЛЯ ТЕСТОВ. Сверяет силовые цепочки к нулевой переменной нагрузке по сохранённой кинематике."""

import argparse
from itertools import combinations
import csv
import json
from pathlib import Path
from runpy import run_path
import struct

import numpy as np


TRACE = run_path(str(Path(__file__).with_name('Test-CoupledFieldContinuationTrace.py')))


def test_metric(folder):
    """Восстанавливает тензорную метрику по весам и строкам кинематики на трёх станциях."""
    raw = (folder / 'FieldMetric.bin').read_bytes()
    width, count = struct.unpack_from('<2i', raw)
    weights = np.frombuffer(raw, '<f8', count=count, offset=8)
    projected = np.frombuffer(raw, '<f8', offset=8 + 8 * count).reshape(count, 9, width + 1)
    assert np.isfinite(projected).all() and np.isfinite(weights).all() and np.all(weights >= 0.)
    assert weights.sum() > 0. and width > 4
    operators = projected[:, :, :width].copy()
    operators[:, :, -4:] = 0.
    # Три постоянные компоненты и три пары крайних станций.
    constant = np.einsum('p,pri,r,prj->ij', weights, operators[:, :3], [3., 3., 1.5], operators[:, :3])
    lower, upper = operators[:, 3::2], operators[:, 4::2]
    middle = .5 * (lower + upper)
    varying = sum(np.einsum('p,pri,r,prj->ij', weights, term, [1., .5, .5], term)
                  for term in (lower, middle, upper))
    return (constant + varying) / (3. * weights.sum())


def test_check(folder, original):
    """Сверяет нагрузки, принятые поля и качество повторения концевой точки при дроблении."""
    fields, loads = TRACE['test_history'](original)
    frozen, _ = TRACE['test_frozen_records'](original, loads, fields)
    records = {row['record']: row for row in frozen}
    metric = test_metric(folder)
    assert metric.shape == (fields.shape[1], fields.shape[1])

    def norm(field):
        return float(np.sqrt(max(0., field @ metric @ field)))

    with (folder / 'ZeroChain.tsv').open(encoding='utf-8-sig', newline='') as stream:
        rows = list(csv.DictReader(stream, delimiter='\t'))
    assert rows and all(None not in row and None not in row.values() for row in rows)
    grouped = {}
    for row in rows:
        record = int(row['record'])
        grouped.setdefault((record, row['mode']), []).append(row)
    reader = run_path(str(Path(__file__).with_name('Test-CoupledContourASD.py')))
    direct = reader['test_values'](original / 'Trace.txt')
    area, length = float(direct['DirectArea']), float(direct['DirectLength'])
    checks, end_fields = {}, {}
    for (record, mode), branch in grouped.items():
        prefix = records[record]['prefix']
        anchor_factor = float(loads[prefix - 1, 1])
        previous_factor = float(loads[prefix - 2, 1])
        previous, archived = fields[prefix - 2:prefix]
        parameter, count = mode.split(':')
        component_precision = parameter == 'qy'
        ratio, count = (1. if component_precision else float(parameter)), int(count)
        qy_resolution = .1 * 1900. * anchor_factor / count if component_precision else None
        name = f'{record}/{mode}'
        if count == 0:
            row, = branch
            assert row['stage'] == 'same-field' and float(row['lambda']) == 0.
            check = dict(archived_at_zero=row['solved'] == 'True', use=float(row['equilibriumUse']),
                         material=float(row['materialUse']), Qy=float(row['Qy_actual']),
                         lambda_signal_mpa=1900. * anchor_factor / area)
            if check['archived_at_zero']:
                assert 0. <= check['use'] <= 1.
            checks[name] = check
            continue
        anchor = branch[0]
        assert anchor['stage'] == 'anchor'
        np.testing.assert_allclose(float(anchor['lambda']), anchor_factor, atol=1.e-14)
        path = folder / f'Chain-{record}-{mode.replace(":", "-")}-History.bin'
        if not path.is_file():
            checks[name] = dict(anchor_solved=anchor['solved'] == 'True',
                                initial_shift=float(anchor['field_from_archive']), completed=False,
                                qy_resolution_n=qy_resolution)
            continue
        raw = path.read_bytes()
        width, = struct.unpack_from('<i', raw)
        steps = np.frombuffer(raw, '<f8', offset=4).reshape(-1, width)
        assert 1 <= len(steps) <= len(branch) <= count + 1
        assert np.isfinite(steps).all()
        np.testing.assert_allclose(norm(steps[0] - archived), float(anchor['field_from_archive']), atol=1.e-13)
        def verify_equilibrium(row, target_factor):
            use, material = [float(row[key]) for key in ('equilibriumUse', 'materialUse')]
            assert row['solved'] == 'True' and 0. <= use <= 1. and 0. <= material <= 1.
            # Порядок знаков пути и добавки кручения должен совпасть с холодным расчётом.
            shear_error = abs(float(row['Qy_actual']) + 1900. * target_factor) / area
            torque_error = abs(float(row['T_actual']) - (330000. - 28500. * target_factor)) / (area * length)
            assert max(shear_error, torque_error) <= ratio * .0012 + 1.e-12
            if qy_resolution is not None:
                assert shear_error * area <= qy_resolution + 1.e-8

        verify_equilibrium(anchor, anchor_factor)
        advances, moves, gaps = [], [], []
        prior_field, prior_factor = previous, previous_factor
        for i in range(1, len(steps)):
            row = branch[i]
            assert int(row['stage']) == i
            target_factor = anchor_factor * (count - i) / count
            current_factor = anchor_factor * (count - i + 1) / count
            np.testing.assert_allclose(float(row['lambda']), target_factor, atol=1.e-14)
            verify_equilibrium(row, target_factor)
            incoming, change = steps[i - 1] - prior_field, steps[i] - steps[i - 1]
            extrapolate = steps[i - 1] + (target_factor - current_factor) / (current_factor - prior_factor) * incoming
            reference = norm(incoming)
            advance = float(change @ metric @ incoming / reference) if reference > 0. else 0.
            move, gap = norm(change), norm(extrapolate - steps[i])
            np.testing.assert_allclose([advance, move, gap, norm(steps[i] - archived)],
                                       [float(row[key]) for key in ('advance', 'move', 'gap', 'field_from_archive')],
                                       atol=1.e-12, rtol=2.e-8)
            advances.append(advance)
            moves.append(move)
            gaps.append(gap)
            prior_field, prior_factor = steps[i - 1], current_factor
        completed = len(steps) == count + 1
        if completed:
            assert float(branch[-1]['lambda']) == 0.
            end_fields[(record, parameter, count)] = steps[-1]
        checks[name] = dict(anchor_solved=True, initial_shift=norm(steps[0] - archived), completed=completed,
                            accepted_steps=len(steps) - 1, last_lambda=float(branch[len(steps) - 1]['lambda']),
                            last_material=float(branch[len(steps) - 1]['materialUse']),
                            last_Qy=float(branch[len(steps) - 1]['Qy_actual']),
                            last_T=float(branch[len(steps) - 1]['T_actual']),
                            nonadvancing_steps=sum(value <= 0. for value in advances),
                            total_distance=sum(moves), max_predictor_gap=max(gaps, default=0.),
                            distance_from_archived=norm(steps[-1] - archived), qy_resolution_n=qy_resolution)
    differences = {}
    for first, second in combinations(sorted(end_fields), 2):
        if first[:2] == second[:2]:
            record, parameter, a = first
            differences[f'{record}/{parameter}/{a}-{second[2]}'] = norm(end_fields[first] - end_fields[second])
    return dict(chains=checks, terminal_distances=differences)


def test_signed_planes(folder, original):
    """Проверяет знаковые пробы на одной записанной истории без их принятия в ветвь."""
    fields, loads = TRACE['test_history'](original)
    phases, _ = TRACE['test_frozen_records'](original, loads, fields)
    records = {row['record']: row for row in phases}
    checks = []
    with (folder / 'SignedPlane.tsv').open(encoding='utf-8-sig', newline='') as stream:
        for row in csv.DictReader(stream, delimiter='\t'):
            record, prefix = int(row['record']), int(row['prefix'])
            assert prefix == records[record]['prefix']
            value = {key: float(row[key]) for key in ('portion', 'lambda', 'equilibriumUse', 'materialUse',
                                                      'distance', 'phaseResidual', 'Qy_actual', 'QyTolerance', 'seconds')}
            assert np.isfinite(list(value.values())).all()
            solved = row['solved'] == 'True'
            if solved:
                assert 0. <= value['equilibriumUse'] <= 1. and 0. <= value['materialUse'] <= 1.
                assert value['distance'] > 0. and abs(value['phaseResidual']) < 1.e-8
                residual = abs(value['Qy_actual'] + 1900. * value['lambda'])
                if value['QyTolerance'] > 0.:
                    assert residual <= value['QyTolerance'] + 1.e-8
                value['Qy_residual_n'] = residual
                value['sign_resolved_by_Qy'] = residual < abs(1900. * value['lambda'])
            checks.append(dict(record=record, mode=row['mode'], solved=solved, **value))
    assert checks
    return checks


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    parser.add_argument('original', type=Path)
    parser.add_argument('--report', type=Path)
    parser.add_argument('--signed-only', action='store_true')
    args = parser.parse_args()
    result = test_signed_planes(args.folder, args.original) if args.signed_only else test_check(args.folder, args.original)
    text = json.dumps(result, indent=2) + '\n'
    if args.report:
        args.report.write_text(text, 'utf-8')
    print(text)
