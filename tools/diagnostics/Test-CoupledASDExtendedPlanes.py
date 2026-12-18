"""ДЛЯ ТЕСТОВ. Сверка остановки по времени, полей ASD и повторного решения линейных задач."""

from hashlib import sha256
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
import json

import numpy as np


HERE = Path(__file__).resolve().parent
SENS = run_path(str(HERE/'Test-CoupledASDPeakSensitivity.py'))
LATE = run_path(str(HERE/'Test-CoupledASDLateSensitivity.py'))
LP = run_path(str(HERE/'ASDNativeEnd/Check-ExtendedPlanes.py'))
OLD = SENS['DATA']
BAND = OLD['BAND']
read = OLD['read']
REFERENCE = 'Singles/PointedSection/full/Tplus'
CASES = dict(before='PointedWeightedColdB20261218/PeakCheck/peak-59-1',
             clock='PointedDualClock20261218/Cases/peak-59-1',
             B='PointedDualB20261218/Cases/full-59-1',
             C='PointedDualC20261218/Cases/full-59-1')


def verify_clock(root, key, case, states, row, nominal):
    """Проверяет воспроизведённую потерю истории и исправление в отдельной книге при реальном прерывании."""
    assert row['status'] == 'TimeOut'
    np.testing.assert_array_equal(states, nominal[:len(states)])
    if key == 'before':
        assert len(states) == 51 and max(states[:, 1]) > 85.
        assert 'λ = 2..' in row['reason']
        return 20
    clock = (case/'TestClock.tsv').read_text(encoding='cp1251').split()
    assert clock[-2:] == ['CCoupledWallBudget', '-2147219630']
    np.testing.assert_allclose([float(clock[0]), float(clock[1])], states[[-1, -2], 1], atol=1.e-10, rtol=0.)
    assert len(states) == 49 and states[-1, 1] < .95 * states[43, 1]
    assert 'на нисходящей ветви' in row['reason'] and '85.824852' in row['reason']
    assert '178.501' in (case/'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    return len(states)


def verify_result(root, key, nominal, audit):
    """Сверяет лист с сохранённой траекторией и независимо восстанавливает все новые поля материалов."""
    name = CASES[key]
    case = root / name
    row, = read(case.parent/'Latest.json')
    raw = read(case/'InputToResults.json')
    build = read(case.parents[1]/'docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert row['mask'] == 59 and row['geometry'] == 'PointedSection' and row['direct_status'] == 'OK'
    assert row['status'] == raw['strength'][2][51] and row['reason'] == raw['strength'][2][34]
    states = OLD['ORDER']['fields'](case)
    # Обе быстрые истории совпадают до последнего бита с началом отдельно проверенной полной истории.
    if key in ('before', 'clock'):
        size = verify_clock(root, key, case, states, row, nominal)
    else:
        size = len(states)
        assert row['status'] == 'TimeOut' and '240 с после пика' in row['reason']
        assert size == {'B': 85, 'C': 73}[key]
        np.testing.assert_array_equal(states[:46], nominal[:46])
        assert np.argmax(states[:, 1]) == 43
        assert 0. < abs(states[46, 1]-nominal[46, 1]) < 2.e-11
        assert np.flatnonzero(abs(states[:, 1]-nominal[:size, 1]) > 1.)[0] == 60
        rows = audit['audit'](case, root / REFERENCE, 59, 'PointedSection')
        assert len(rows) == size and max(r['gap_MPa'] for r in rows) < 1.e-6
        assert max(max(r['residual'].values()) for r in rows) <= 1.
        assert max(max(r['compression'], r['longitudinal'], r['hoop']) for r in rows) <= 1.
        print(key, 'наибольшее использование сжатия', max(r['compression'] for r in rows),
              'в конце', rows[-1]['compression'], 'множитель', states[-1, 1])
    saved = read(case/'SavedValues.json')['values']
    reported = states[:size, 1].max()
    lower = float(saved['Coupled.Capacity.LowerLambda'][1])
    assert abs(lower - reported) < 1.e-10 and not row['confirmed'] and row['factor'] is None
    loads = np.array([float(saved['Coupled.Capacity.Reached.'+k][1]) for k in ('N','Mx','My','T','Qx','Qy')])
    np.testing.assert_allclose(loads, [-100*lower,-8*lower,3.,lower,12*lower,-9*lower], atol=1.e-9, rtol=0.)
    # Для старого сбоя проверяем, что усечённый график действительно содержал только силовую часть.
    from io import BytesIO
    from zipfile import ZipFile
    blob = BytesIO()
    with ZipFile(blob, 'w') as archive:
        for xml in (case/'xl/charts').glob('chart*.xml'):
            archive.write(xml, xml.relative_to(case).as_posix())
    label, curve = BAND['EVENT']['CHART'](blob)
    assert label == 'Нагружение' and len(curve) == size
    np.testing.assert_allclose([v for _, v in curve], states[:size, 1], atol=1.e-10, rtol=0.)
    description = dict(shape='PointedSection', mask=59, mode=row['mode'], data=row, curve=curve,
                       source=raw['source'].lower(), efforts=row['efforts'], maximum=reported)
    BAND['verify_worksheet'](root, name, description)
    return states


def verify_linear(case):
    """Контролирует журнал всех задач и заново решает архивную выборку со всеми ограничениями."""
    log = np.loadtxt(case/'TestDual.tsv', ndmin=2)
    full = read(case/'Sample/AllChecked.json')
    records = full['results']
    assert len(records) == len(log) and np.all(log[:, 8] == -1.)
    np.testing.assert_array_equal(np.loadtxt(case/'Sample/TestDual.tsv', ndmin=2), log[full['selected']])
    for measured, item in zip(log, records, strict=True):
        assert measured[4] == item['count'] and abs(measured[9]-item['objective']) < 1.e-8
        assert max(item['gap'], item['violation']) <= 2.e-8
    assert (len(log), sum(log[:, 5] == -1.)) == ((251, 120) if 'DualC' in str(case) else (286, 207))
    added = log[:, 4] - np.where(log[:, 3] == 1, 4, np.roll(log[:, 4], 1))
    assert np.all(added > 0) and np.all((log[:, 5] == -1.) | (log[:, 5] == 0.))
    if 'DualC' in str(case):
        np.testing.assert_array_equal(log[:, 6] < 0, added > 61)
    assert np.all(log[log[:, 5] == -1., 6] < 128)
    print('Задачи, продолжения, время повторных решений', len(log), int(sum(log[:, 5] == -1.)), sum(log[:, 10]))
    LP['verify'](case/'Sample')
    return log


def verify_probes(root, engine, nominal):
    """Отдельно воспроизводит невязку, чувствительность, фиксированную фазу и локальные поправки."""
    api = engine['A']
    results = read(root/'Checks/AdjointSensitivity20261218.json')
    assert [r['index'] for r in results] == list(range(37, 53))
    inputs = api['make'](root / SENS['CASE'], root / REFERENCE, 36)
    for item in results:
        index = item['index']
        m = engine['T']['model'](inputs)
        stored = nominal[index-1]
        seed = m.coordinates(stored[2:], stored[1])
        matrix, _, r, weights, contributions, signed = SENS['sensitivity'](m, seed)
        np.testing.assert_allclose(item['row_terms'], contributions, rtol=1.e-6, atol=1.e-7)
        delta = np.linalg.solve(matrix, -np.r_[r[:m.s.physical], 0.])
        assert abs(delta[m.n] - sum(signed)) < 1.e-7
        np.testing.assert_allclose([max(abs(r)), max(abs(m.evaluate(seed+delta)[4])), sum(contributions),
                                    sum(signed), sum(abs(weights))*.0001/m.b.tol],
                                   [item[k] for k in ('before','after_linear','absolute','signed','floor')],
                                   rtol=1.e-6, atol=1.e-7)
        for probe in item['probes']:
            x = m.coordinates(np.array(probe['field']), probe['factor'])
            assert abs((x[:m.n]-seed[:m.n]) @ m.b.axis) < 1.e-8
            check = api['inspect'](m, x)
            assert abs(check['factor']-probe['factor']) < 1.e-10
            assert max(check['equilibrium'].values()) <= 1. and check['gap'] < 1.e-6
            assert max(check[k] for k in ('longitudinal', 'hoop', 'concrete')) < 1.
            assert check['length'] <= 2.*probe['width']
            assert check['length']*check['cosine'] >= .5*max(check['length'],probe['width'])
            terms = SENS['sensitivity'](m, x)[4]
            assert abs(sum(terms)/probe['factor']-probe['iterations'][-1][4]) < 1.e-6
        inputs = api['commit'](inputs, dict(accepted=True, field=stored[2:], factor=stored[1]))
    peak = results[44-37]
    assert len(peak['probes']) == 4 and peak['linear_step'] > 3*peak['length'] and peak['after_linear'] > 100.
    assert max(abs(p['factor']/peak['factor']-1.) for p in peak['probes']) < .0016
    print('Проб уточнения', sum(len(item['probes']) for item in results), 'исходная оценка', peak['absolute'])


def paired(root, label, reference):
    """Проверяет парный замер на идентичной последовательности задач с чередованием очередности."""
    pairs = np.loadtxt(root/f'PlaneComparison{label}20261218/Pairs.tsv', ndmin=2)
    assert pairs.shape == (len(reference), 15) and np.all(pairs[:, 6:8] > 0.)
    assert np.isfinite(pairs).all() and np.all(pairs[:, 12] > 0.)
    assert np.isin(pairs[:, 13:], (-1., 0.)).all()
    initial = np.where(reference[:, 3] == 1, 4, np.roll(reference[:, 4], 1))
    np.testing.assert_array_equal(pairs[:, 0], reference[:, 4] - initial)
    np.testing.assert_array_equal(pairs[:, 1], reference[:, 4])
    archive = read(root / CASES['B'] / 'Sample/AllChecked.json')
    independent = np.array([v['external'] for v in archive['results']])
    cold, warm = (pairs[:, 13:] == -1.).T
    # Это результаты конкретного сохранённого эксперимента. Нули отказов не являются решениями.
    np.testing.assert_array_equal(np.flatnonzero(~cold)+1, [179, 256, 277])
    np.testing.assert_array_equal(np.flatnonzero(~warm)+1, [256, 277] if label == 'C' else [])
    assert set(np.flatnonzero(~(cold & warm))).issubset(archive['selected'])
    assert np.max(pairs[:, 8]) <= 2.e-8 and np.all(pairs[~(cold & warm), 9] == 0.)
    for j in (10, 11):
        ok = pairs[:, j+3] == -1.
        assert np.all(pairs[~ok, j] == 0.)
        for expected in [reference[:, 9], independent]:
            assert np.max(abs(pairs[ok, j]-expected[ok])/pairs[ok, 12]) <= 2.e-8
    stale = np.r_[False, ~warm[:-1]] & (reference[:, 3] > 1)
    np.testing.assert_array_equal(pairs[:, 4] == -2, stale)
    if label == 'C':
        np.testing.assert_array_equal((pairs[:, 0] > 61) & ~stale, pairs[:, 4] == -1)
    if label == 'D':
        large = pairs[:, 0] > 61
        np.testing.assert_array_equal(large & cold, pairs[:, 4] == -1)
        assert np.all(pairs[large & ~cold, 5] == -1.)
    print(label, 'время пары', pairs[:, 6:8].sum(axis=0), 'оба успешны', (cold & warm).sum(),
          'время успешных пар', pairs[cold & warm, 6:8].sum(axis=0), 'продолжения', sum(pairs[:, 5] < 0),
          'наибольшее отличие решения', np.max(pairs[:, 9]))


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as temp:
        root = Path(temp)
        engine = SENS['load'](root)
        BAND['EVENT']['load_evidence'](root, 'CoupledStandardExtendedPlanes20261218.zip')
        audit = run_path(str(root/'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        nominal = OLD['ORDER']['fields'](root / SENS['CASE'])
        verify_probes(root, engine, nominal)
        m, seed, info = LATE['setup'](root, engine)
        late = read(root/'Checks/LateSensitivity20261218.json')
        LATE['verify'](engine, m, seed, info, late)
        steps = [next(v['step'] for v in late[-1]['history'] if v['ratio'] <= limit) for limit in (.02, .03, .05)]
        assert steps == [17, 12, 3]
        for key in CASES:
            states = verify_result(root, key, nominal, audit)
            if key in ('B', 'C'):
                log = verify_linear(root / CASES[key])
                if key == 'B':
                    reference = log
                paired(root, key, reference)
                if key == 'C':
                    paired(root, 'D', reference)
                n = min(len(states), len(nominal))
                print('Первое отличие λ > 1', np.flatnonzero(abs(states[:n, 1]-nominal[:n, 1]) > 1.)[:1]+1)


if __name__ == '__main__':
    main()
