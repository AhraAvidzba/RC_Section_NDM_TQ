"""ДЛЯ ТЕСТОВ. Самостоятельная коррекция поворота поля ASD и время повторных вычислений в VBA."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


TURN = run_path(str(Path(__file__).with_name('Test-CoupledFieldTurn.py')))
ORDER, BAND, read = TURN['ORDER'], TURN['BAND'], TURN['read']


def check_run(root, variant, record, audit):
    """Проверяет входы, публикацию результата, смену направления и каждое равновесие по независимой истории."""
    path = f'PointedNativeCone{variant}20261218/Cases/full-59-1'
    folder = root / path
    BAND['verify_worksheet'](root, path, record)
    pilot = folder.parents[1]
    build = read(pilot / 'docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged'] and record['source'] == build['WorkbookSHA256'].lower()
    driver = (pilot / 'src/CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
    solver = (pilot / 'src/CCoupledNewtonSolver.cls').read_text(encoding='utf-8-sig')
    assert 'TestForecast.bin' not in driver + solver and 'TestVerifyConeStep' not in driver
    assert 'If TestAbruptTurn(field, moved, h)' in driver and 'mSolver.TestConeStep(' in driver
    ref = root / 'Singles/PointedSection/full/Tplus'
    rows = audit['audit'](folder, ref, 59, 'PointedSection')
    _, _, law, *_, fields = audit['PAIR']['VECTOR']['prepare'](folder, ref)
    turns = TURN['field_turns'](law, fields)
    guard = ORDER['fields'](root / ORDER['GUARD'])
    np.testing.assert_array_equal(fields[:42], guard[:42])
    assert abs(TURN['field_turns'](law, guard)[43][2] - 89.10705648) < 1.e-6
    assert len(fields) == len(rows) == len(record['curve'])
    assert max(r['gap_MPa'] for r in rows) < 1.e-6
    assert max(max(r['residual'].values()) for r in rows) <= 1.
    assert max(r['compression'] for r in rows) <= 1.
    for state, (_, factor) in zip(rows, record['curve'], strict=True):
        assert abs(state['factor']-factor) < 1.e-10
    trials = np.loadtxt(folder / 'TestNativeCone.tsv', encoding='cp1251', delimiter='\t',
                        usecols=(0, 1, 2, 3, 4, 5, 6, 8, 9, 10, 11, 12), ndmin=2)
    assert trials[0, 0] == 42 and np.all(trials[:, 9] >= 0.)
    for base, previous, width, factor, use, score, _, succeeded, _, _, length, projection in trials:
        n = int(base)
        assert abs(previous - fields[n-1, 1]) < 1.e-9
        if not succeeded:
            continue
        assert abs(factor - fields[n, 1]) < 1.e-9 and score <= 1.
        assert abs(use - rows[n]['compression']) < 1.e-7 and use > rows[n-1]['compression'] + 1.e-7
        # Метрика внешней проверки выражена в промилле, журнал VBA хранит относительные деформации.
        np.testing.assert_allclose([length, projection], np.array(turns[n+1][:2]) / 1000., rtol=1.e-7, atol=1.e-12)
        requested = width * turns[n][0] / 1000.
        assert length <= 2. * requested and projection >= .5 * max(length, requested)
    cost_file = folder / 'TestNativeConeCost.tsv'
    costs = np.loadtxt(cost_file, ndmin=2) if cost_file.is_file() else None
    if costs is not None:
        assert np.all(costs[:, 12:15] >= 0.)
        print(variant, 'касательная, минимакс, проверка и повторные грани, с', costs[:, 12:15].sum(axis=0))
    print(variant, 'последнее λ', rows[-1]['factor'], 'максимум сжатия', max(r['compression'] for r in rows),
          'угол на первом изменённом шаге', turns[43][2])
    return fields, trials, costs, rows


def compare(run, checks):
    """Проверяет контроль без защиты, переключение по прогнозу и совпадение пика с внешним решением."""
    assert run['A'][1][0, 2] == 1 and run['B'][1][0, 2] == 2
    assert abs(run['A'][0][42, 1] - 84.6520989939247) < 1.e-9
    independent = read(checks / 'Pointed59WallDemand_20261218.json')
    reference = [p for p in independent['probes'] if p['accepted']]
    for variant in ('B', 'C', 'D', 'F', 'H'):
        fields, trials, costs, rows = run[variant]
        assert np.argmax(fields[:, 1]) == 44
        np.testing.assert_array_equal(fields[:46], run['B'][0][:46])
        np.testing.assert_allclose(fields[42:46, 1], [t['factor'] for t in reference[:4]], rtol=0., atol=1.e-5)
        bound = rows[44]['phases']['previous']['component_bound'] / fields[44, 1]
        assert .29 < bound < .30
        assert not np.any(trials[5:8, 7]) and np.all(trials[5:8, 0] == 46)
    b = run['B'][2]
    assert b.shape == (180, 15)
    c, d = run['C'], run['D']
    assert c[1][8, 7] == d[1][8, 7] == -1.
    assert c[2].shape[1] == 17 and d[2].shape[1] == 18
    assert np.any(c[2][:, 15] > 4)
    assert np.any(d[2][:, 17] == -1.)
    assert np.all(d[2][d[2][:, 17] == -1., 12] == 0.)
    np.testing.assert_array_equal(c[2][:, :12], d[2][:, :12])
    np.testing.assert_array_equal(c[2][:, 15:17], d[2][:, 15:17])
    np.testing.assert_array_equal(c[1][:, :8], d[1][:, :8])
    last_common = int(c[1][-1, 0])
    assert last_common == 50 and c[2].shape[0] == 325
    np.testing.assert_array_equal(c[0], d[0])
    assert len(c[0]) == last_common and int(-sum(d[2][:, 17])) == 140
    # Видимый спад больше пяти процентов ещё нельзя отделить от неопределённости равновесий.
    peak, support, tail = d[3][44], d[3][43], d[3][49]
    assert .08 < 1. - tail['factor'] / peak['factor'] < .10
    assert tail['factor'] + tail['phases']['previous']['component_bound'] > peak['factor']
    assert support['factor'] - support['phases']['previous']['component_bound'] < tail['factor']
    print('Проверено полей с одинаковым префиксом', last_common, 'повторно использовано матриц', int(-sum(d[2][:, 17])))


def outgoing(root, checks):
    """Проверяет независимую пробу с укороченным шагом из той же накопленной истории VBA."""
    api = run_path(str(checks / 'Test-ASDFixedAfterDecline20261218.py'))
    case = root / 'PointedNativeConeC20261218/Cases/full-59-1'
    ref = root / 'Singles/PointedSection/full/Tplus'
    inputs = api['make'](case, ref, 50)
    probes = read(checks / 'Native/Pointed59NativeOutgoing_20261218.json')['probes']
    assert len(probes) == 12 and not any(p['accepted'] for p in probes[:-1])
    for row in probes:
        _, _, state = TURN['verify_field'](api, inputs, row)
        if not row['accepted']:
            assert max(state['equilibrium'].values()) > 1.
            continue
        assert row['initial'] == 'rest' and row['width'] == .125 and row['advance']
        assert state['cosine'] >= .5 and state['length'] <= 2. * row['width']
        assert state['cosine'] * state['length'] >= .5 * row['width']
        assert state['concrete'] > inputs[2].state[2][1, :, :inputs[0].nc].max() / inputs[2].limit + 1.e-7
        assert .99 < max(state['equilibrium'].values()) <= 1.
        assert max(state['longitudinal'], state['hoop'], state['concrete']) <= 1.
    assert probes[-1]['accepted']
    updated = api['commit'](inputs, probes[-1])
    assert len(updated[-1]) == 51 and abs(updated[-1][-1, 1] - 79.0345828476) < 1.e-8
    print('Проба с принятого поля, λ', updated[-1][-1, 1])


def compare_groups(root, checks, runs):
    """Сравнивает пары на одной истории с полным набором спектральных ограничений и без вытесненного бетона."""
    api = run_path(str(checks / 'Test-ASDFixedAfterDecline20261218.py'))
    case = root / 'PointedNativeConeC20261218/Cases/full-59-1'
    ref = root / 'Singles/PointedSection/full/Tplus'
    np.testing.assert_array_equal(runs['F'][0], runs['C'][0])
    restart = runs['F'][1][-1]
    assert restart[0] == 50 and restart[2] == .125 and restart[7] == 0. and restart[5] > 1.
    pairs = read(checks / 'Native/Pointed59NativeGroups_20261218.json')
    assert len(pairs) == 4 and {(p['index'], p['displaced']) for p in pairs} == {
        (n, flag) for n in (46, 50) for flag in (True, False)}
    for p in pairs:
        n, include, row = p['index'], p['displaced'], p['row']
        inputs = api['make'](case, ref, n)
        assert inputs[0].nc == p['concrete_points'] == 167 and inputs[2].count == p['all_points'] == 207
        assert any(displaced > 0 for _, displaced in p['counts']) == include
        _, _, state = TURN['verify_field'](api, inputs, row)
        assert row['width'] == (1. if n == 46 else .125)
        assert row['initial'] == ('axis' if n == 46 else 'rest')
        residual = max(state['equilibrium'].values())
        assert row['accepted'] == (n == 46 or include)
        if not row['accepted']:
            assert 1.32 < residual < 1.33
            continue
        assert residual <= 1. and max(state[k] for k in ('longitudinal', 'hoop', 'concrete')) <= 1.
        assert state['length'] <= 2. * row['width'] and state['cosine'] >= .5
        assert state['cosine'] * state['length'] >= .5 * row['width']
        updated = api['commit'](inputs, row)
        assert len(updated[-1]) == n + 1
        if n == 46:
            target = runs['H' if include else 'C'][0][n]
            assert abs(target[1] - state['factor']) < 1.e-8
        else:
            assert abs(state['factor'] - 79.0345828476) < 1.e-8 and .99 < residual <= 1.


def actual_tolerance(root, runs, audit):
    """Сверяет изменение масштаба невязки при разгрузке и повторную пробу до передачи поля на приёмку."""
    case = root / 'PointedNativeConeG20261218/Cases/full-59-1'
    ref = root / 'Singles/PointedSection/full/Tplus'
    _, section, _, _, offset, direction, _ = audit['PAIR']['VECTOR']['prepare'](case, ref)
    tolerance = audit['OPS']['tolerance']
    values = np.loadtxt(case / 'TestConeFactor.tsv', ndmin=2)
    for previous, factor, _, mechanical, old, new, normalized, _ in values:
        assert abs(tolerance(offset + previous * direction, section) - old) < 1.e-10
        assert abs(tolerance(offset + factor * direction, section) - new) < 1.e-10
        assert abs(mechanical * old / new - normalized) < 1.e-10
    e, g = runs['E'], runs['G']
    np.testing.assert_array_equal(e[0][:46], g[0][:46])
    assert e[1][8, 7] == 0. and g[1][8, 7] == -1.
    rejected, corrected = values[4:6]
    assert rejected[2] <= 1. < rejected[6] and corrected[6] <= 1.
    assert rejected[1] == e[1][8, 3] and corrected[1] == g[1][8, 3]
    assert corrected[7] == rejected[7] + 1. and corrected[0] == rejected[0]
    assert max(g[0][:, 1]) < max(runs['D'][0][:, 1])
    assert len(g[0]) == 117 and .989 < g[3][-1]['compression'] < .99
    assert np.all(g[1][-3:, 7] == 0.) and np.all(g[1][-3:, 4] >= .99)
    print('Невязка до и после поправки по фактической нагрузке', rejected[6], corrected[6])


def compare_timers(root, runs):
    """Разделяет формирование ограничений, дополнительные решения и проверку отклика без смены полей."""
    g, i, j = (runs[key] for key in 'GIJ')
    for candidate in (i, j):
        np.testing.assert_array_equal(g[0], candidate[0])
        np.testing.assert_array_equal(g[1][:, :8], candidate[1][:, :8])
        np.testing.assert_array_equal(g[2][:, :12], candidate[2][:, :12])
        np.testing.assert_array_equal(g[2][:, 15:18], candidate[2][:, 15:18])
    costs = j[2]
    assert costs.shape == (446, 25) and np.all(costs[:, 18:22] >= 0.)
    np.testing.assert_allclose(costs[:, 18:22].sum(axis=1), costs[:, 14], atol=1.e-9, rtol=0.)
    attempts, choices = costs[:, 23], costs[:, 24]
    assert np.all((0. <= choices) & (choices <= attempts) & (attempts <= 4.))
    assert np.all(costs[choices == 0., 8] == costs[choices == 0., 22])
    assert np.all(costs[choices > 0., 8] < costs[choices > 0., 22])
    avoided = (costs[:, 22] >= costs[:, 6]) & (costs[:, 8] < costs[:, 6])
    assert np.all(choices[avoided] > 0.) and np.any(choices[avoided] == 4.)
    print('Первая проба, ограничения, повторные решения и их проверка, с', costs[:, 18:22].sum(axis=0))
    print('Повторные решения, изменённые поправки, устранённые отказы внутри итерации',
          int(attempts.sum()), int(sum(choices > 0.)), int(avoided.sum()))
    print('Затраты на дополнительные попытки в итерациях без улучшения, с', costs[choices == 0., 19:22].sum())
    ends = [np.loadtxt(root / f'PointedNativeCone{key}20261218/Cases/full-59-1/TestConeEnd.tsv', ndmin=2)
            for key in 'IJ']
    np.testing.assert_array_equal(ends[0][:, :-1], ends[1][:, :-1])
    for log in ends:
        assert log.shape == (4, 10) and np.all(log[:, 8] == 0.) and np.all(log[:, 9] >= 0.)
        np.testing.assert_allclose(log[:, 7], .02 * log[:, 4], atol=1.e-10, rtol=0.)
        assert np.all(log[:, 2] + log[:, 3] > log[:, 7])
        assert .057 < min((log[:, 2] + log[:, 3]) / log[:, 1]) < .058
        print('Уточнение четырёх проб в VBA, с', log[:, 9].sum())
    return ends[1]


def verify_end(root, checks, log):
    """Воспроизводит невязку VBA и оценку неопределённости с исходными и скорректированными реакциями."""
    case = root / 'PointedNativeConeJ20261218/Cases/full-59-1'
    ref = root / 'Singles/PointedSection/full/Tplus'
    engine = run_path(str(checks / 'Test-ASDConeAdjoint20261218.py'))
    api = engine['A']
    raw = np.fromfile(case / 'TestConeRaw.bin', dtype='<f8').reshape(-1, 61)
    answers = read(checks / 'Native/Pointed59NativeEnd_20261218.json')
    successful = []
    for event, field, answer in zip(log, raw, answers, strict=True):
        assert answer['index'] == event[0] and abs(field[0] - event[1]) < 1.e-9
        inputs = api['make'](case, ref, answer['index'])
        model, seed, base = TURN['verify_field'](api, inputs, answer['base'])
        np.testing.assert_allclose(base['field'], field[1:], atol=1.e-9, rtol=1.e-10)
        assert abs(base['factor'] - field[0]) < 1.e-9
        assert .99 <= base['concrete'] <= 1. and max(base['equilibrium'].values()) <= 1.
        original = engine['assess'](model, seed, base['point']-1)
        np.testing.assert_allclose([original['error'], original['remainder']], event[2:4], rtol=1.e-6, atol=1.e-6)
        assert original['ratio'] > .02 and answer['probes']
        assert [p['method'] for p in answer['probes']] == ['reactions', 'guarded', 'free']
        for result in answer['probes']:
            model, x, state = TURN['verify_field'](api, inputs, result)
            assert state['point'] == base['point'] and .99 <= state['concrete'] <= 1.
            score = engine['assess'](model, x, base['point']-1, base['concrete'])
            for key in ('ratio', 'error', 'remainder'):
                np.testing.assert_allclose(score[key], result['bound'][key], rtol=1.e-6, atol=1.e-6)
            assert state['cosine'] >= .5 and state['length'] <= 2. * result['width']
            assert state['cosine'] * state['length'] >= .5 * result['width']
            assert abs(score['use']-base['concrete']) * model.dense.kernel.E * model.dense.limit <= .0001
            assert max(*state['equilibrium'].values(), state['longitudinal'], state['hoop']) <= 1.
            assert result['accepted'] == (score['ratio'] <= .02)
            if result['accepted']:
                assert result['method'] == 'free' and answer['index'] == 117 and result['width'] == 1.
                assert .017 < score['ratio'] < .018 and abs(state['factor']-79.85392351845) < 1.e-8
                updated = api['commit'](inputs, result)
                assert len(updated[-1]) == 118
                successful.append(state['factor'])
        print('Конечная проба', event[1], 'оценка до и после', original['ratio'], score['ratio'])
    assert len(successful) == 1


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as temp:
        root = Path(temp).resolve()
        for name in ('PostTargetRetry', 'MaterialEvent', 'IncomingLimit', 'BandCorrection', 'MaterialOrder',
                     'FieldTurn', 'ConeSearch', 'NativeCone'):
            BAND['EVENT']['load_evidence'](root, f'CoupledStandard{name}20261218.zip')
        checks = root / 'Checks'
        audit = run_path(str(checks / 'Replay-HollowMask21RecordedBranch20261218.py'))
        review = read(checks / 'ReviewedASDNative20261218.json')
        runs = {}
        for variant in 'ABCDEFGHIJ':
            key = f'PointedNativeCone{variant}20261218/Cases/full-59-1'
            runs[variant] = check_run(root, variant, review[key], audit)
        print('Всего проверено состояний', sum(len(run[0]) for run in runs.values()))
        compare(runs, checks)
        outgoing(root, checks)
        compare_groups(root, checks, runs)
        actual_tolerance(root, runs, audit)
        verify_end(root, checks, compare_timers(root, runs))


if __name__ == '__main__':
    main()
