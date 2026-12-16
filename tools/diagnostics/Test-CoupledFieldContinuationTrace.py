"""ДЛЯ ТЕСТОВ. Сверяет журнал численных проб с принятой ветвью и сохранёнными фазовыми плоскостями."""

from argparse import ArgumentParser
from collections import Counter
import csv
import json
from pathlib import Path
import re
from runpy import run_path
import struct

import numpy as np


def test_events(folder):
    """Читает данные испытательного VBA с исходной русской локалью."""
    with (folder / 'FieldTrials.tsv').open(encoding='cp1251', newline='') as stream:
        rows = list(csv.DictReader(stream, delimiter='\t'))
    assert rows and all(None not in row and None not in row.values() for row in rows)
    for row in rows:
        for key in ('trial', 'prefix', 'predictor', 'cut'):
            row[key] = int(row[key])
        for key in ('seconds', 'lambda', 'step', 'value1', 'value2'):
            row[key] = float(row[key])
    assert np.all(np.diff([row['seconds'] for row in rows]) >= 0.)
    return rows


def test_history(folder):
    """Проверяет согласованность полного поля и нагрузки после прерывания."""
    raw = (folder / 'History.bin').read_bytes()
    width, = struct.unpack_from('<i', raw)
    fields = np.frombuffer(raw, '<f8', offset=4).reshape(-1, width)
    raw = (folder / 'LoadTrace.bin').read_bytes()
    count, = struct.unpack_from('<i', raw)
    accepted = np.frombuffer(raw, '<f8', offset=4).reshape(-1, 2)
    assert width > 0 and count == len(accepted) == len(fields)
    assert np.isfinite(fields).all() and np.isfinite(accepted).all()
    assert np.all((accepted[:, 0] >= 0.) & (accepted[:, 0] <= 1.) & (accepted[:, 1] >= 0.))
    return fields, accepted


def test_frozen_records(folder, history, fields):
    """Индексирует исходные плоскости пробы с тем же префиксом принятой истории."""
    raw = (folder / 'FrozenPhases.bin').read_bytes()
    width = fields.shape[1]
    size = 44 + 16 * width
    assert len(raw) % size == 0
    selected = []
    for offset in range(0, len(raw), size):
        trial, prefix, dimension, coordinate, increment, factor, guess = struct.unpack_from('<3i4d', raw, offset)
        assert dimension == width and prefix > 0 and increment > 0.
        phase, forecast = np.frombuffer(raw, '<f8', offset=offset + 44, count=2 * width).reshape(2, width)
        assert np.isfinite([phase, forecast]).all() and np.isfinite([coordinate, increment, factor, guess]).all()
        if prefix <= len(history) and history[prefix - 1, 0] == 1. and history[prefix - 1, 1] == factor:
            entry = dict(record=offset // size + 1, trial=trial, prefix=prefix, increment=increment,
                         lambda_anchor=factor, guess=guess,
                         forecast_plane_residual=float(phase @ forecast - coordinate))
            if prefix > 1:
                entry['previous_lambda'] = float(history[prefix - 2, 1])
                incoming = phase @ (fields[prefix - 1] - fields[prefix - 2])
                entry['incoming_projection'] = float(incoming)
                entry['requested_plane_advance'] = float(coordinate - phase @ fields[prefix - 1])
            selected.append(entry)
    return selected, len(raw) // size


def test_trace(folder, cutoff=120.):
    """Привязывает время к стадиям корректора и отделяет пик от затрат вблизи нулевой нагрузки."""
    rows = test_events(folder)
    fields, history = test_history(folder)
    records, count = test_frozen_records(folder, history, fields)
    tests = run_path(str(Path(__file__).with_name('Test-CoupledContourASD.py')))
    result = tests['test_case'](folder)
    raw = tests['test_values'](folder / 'Trace.txt')
    assert len(history) == int(raw['CapacitySteps'])
    accepts = [row for row in rows if row['stage'] == 'accept']
    for step in accepts:
        np.testing.assert_allclose(history[step['prefix']], [1., step['lambda']], rtol=2.e-14, atol=1.e-13)
        assert 0. <= step['value1'] <= 1. and step['value2'] > 0.
    peak = max(accepts, key=lambda row: row['lambda'])
    np.testing.assert_allclose(max(history[:, 1]), peak['lambda'], rtol=2.e-14)
    tail = next((row for row in accepts if row['seconds'] > peak['seconds'] and row['lambda'] < .05 * peak['lambda']), None)
    totals, late = Counter(), Counter()
    for left, right in zip(rows, rows[1:]):
        dt = right['seconds'] - left['seconds']
        stage = 'other'
        if left['trial'] == right['trial']:
            if left['stage'] == 'start' and right['stage'] == 'forecast':
                stage = 'predictor'
            elif left['stage'] == 'corrector' and right['stage'] == 'ordinary':
                stage = 'ordinary'
            elif left['stage'] in ('corrector', 'ordinary', 'rectangular-mode') and right['stage'] == 'guided':
                stage = 'guided'
        totals[stage] += dt
        if tail is not None and right['seconds'] >= tail['seconds']:
            late[stage] += right['seconds'] - max(tail['seconds'], left['seconds'])
    starts = {row['trial']: row for row in rows if row['stage'] == 'start'}
    rejects = {row['trial']: row for row in rows if row['stage'] == 'reject'}
    original = {}
    for entry in records:
        original.setdefault(entry['trial'], entry)
    slow_frozen = sorted((entry for trial, entry in original.items()
                          if trial in starts and trial in rejects and (tail is None or starts[trial]['seconds'] >= tail['seconds'])),
                         key=lambda item: starts[item['trial']]['seconds'] - rejects[item['trial']]['seconds'])
    early = [row for row in accepts if row['seconds'] <= cutoff]
    comparison = None
    if early:
        comparison = dict(seconds=cutoff, accepted=len(early),
                          rejected=sum(row['seconds'] <= cutoff for row in rejects.values()),
                          terminal_lambda=early[-1]['lambda'], terminal_material_use=early[-1]['value1'],
                          peak_lambda=max(row['lambda'] for row in early), travelled_field=sum(row['value2'] for row in early))
    return dict(result=result, accepted_states=len(history), tracked_solves=len(accepts),
                peak={key: peak[key] for key in ('lambda', 'prefix', 'seconds', 'value1')},
                first_after_peak_below_five_percent=({key: tail[key] for key in ('lambda', 'prefix', 'seconds', 'value1')}
                                                     if tail is not None else None),
                terminal_lambda=float(history[-1, 1]), terminal_material_use=accepts[-1]['value1'],
                terminal_accept_time=accepts[-1]['seconds'],
                rejected_trials=len(rejects), phases=count, matched_phase_prefixes=len(records),
                probe_seconds=dict(totals), probe_seconds_after_small_load=dict(late),
                comparison=comparison, late_frozen_slowest=slow_frozen[:6])


def test_replays(folder, replay_folders):
    """Сверяет локальные возвраты с исходной плоскостью и действующей областью приёмки."""
    fields, history = test_history(folder)
    records, _ = test_frozen_records(folder, history, fields)
    by_record = {entry['record']: entry for entry in records}
    checks = []
    for location in replay_folders:
        with (location / 'FrozenReplay.tsv').open(encoding='utf-8-sig', newline='') as stream:
            for entry in csv.DictReader(stream, delimiter='\t'):
                frozen = by_record[int(entry['record'])]
                assert int(entry['trial']) == frozen['trial'] and int(entry['prefix']) == frozen['prefix']
                assert entry['solved'] in ('True', 'False')
                solved = entry['solved'] == 'True'
                values = {key: float(entry[key]) for key in ('seconds', 'lambda', 'materialUse',
                                                              'equilibriumUse', 'movement', 'planeResidual')}
                assert np.isfinite(list(values.values())).all() and values['seconds'] >= 0.
                zero = entry['mode'] in ('boundary', 'directzero')
                if solved:
                    assert 0. <= values['materialUse'] <= 1. and 0. <= values['equilibriumUse'] <= 1.
                    if zero:
                        assert values['lambda'] == 0.
                        match = re.search(r'expectedMove=([.0-9E+-]+); targetGap=([.0-9E+-]+)', entry['diagnostic'])
                        assert match
                        expected_move, target_gap = (float(value) for value in match.groups())
                        assert expected_move > 0. and target_gap >= 0.
                        values.update(expected_move=expected_move, target_gap=target_gap, gap_use=target_gap / expected_move)
                        if entry['mode'] == 'boundary':
                            assert values['gap_use'] <= .25 + 1.e-12
                    else:
                        assert 0. < values['lambda'] <= 300.
                        assert abs(values['planeResidual']) < 1.e-8
                        assert values['movement'] >= .25 * frozen['increment']
                checks.append(dict(record=frozen['record'], mode=entry['mode'], solved=solved, **values))
    assert checks
    return checks


if __name__ == '__main__':
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    parser.add_argument('--report', type=Path)
    parser.add_argument('--cutoff', type=float, default=120.)
    parser.add_argument('--replay-folders', type=Path, nargs='+')
    args = parser.parse_args()
    result = test_trace(args.folder, args.cutoff)
    if args.replay_folders:
        result['frozen_replays'] = test_replays(args.folder, args.replay_folders)
    text = json.dumps(result, indent=2, ensure_ascii=False) + '\n'
    if args.report:
        args.report.write_text(text, 'utf-8')
    print(text)
