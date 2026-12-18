"""ДЛЯ ТЕСТОВ. Самостоятельная коррекция материального равновесия и оценка порогов на общем участке."""

from pathlib import Path
import re
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


NATIVE = run_path(str(Path(__file__).with_name('Test-CoupledASDNativeCone.py')))
ORDER, BAND, read = NATIVE['ORDER'], NATIVE['BAND'], NATIVE['read']
J = 'PointedNativeConeJ20261218/Cases/full-59-1'


def verify_history(root, name, report, expected, audit):
    """Отличает тест восстановления от холодного решения и повторяет каждое принятое материальное состояние."""
    case = root / name
    BAND['verify_worksheet'](root, name, report)
    pilot = case.parents[1]
    build = read(pilot / 'docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged'] and report['source'] == build['WorkbookSHA256'].lower()
    driver = (pilot / 'src/CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
    solver = (pilot / 'src/CCoupledNewtonSolver.cls').read_text(encoding='utf-8-sig')
    assert 'TestForecast.bin' not in driver + solver and 'TestVerifyConeStep' not in driver
    assert 'TestRefineAdjoint(' in driver and 'TestPrepareAdjoint(' in solver
    prefix = pilot / 'docs/regression/Prefix.bin'
    if 'Replay' in name:
        assert 'TestLoadPrefix(' in driver
        assert prefix.read_bytes() == (root / J / 'TestAcceptedBranch.bin').read_bytes()
    else:
        assert not prefix.exists() and 'TestLoadPrefix' not in driver and 'Prefix.bin' not in driver + solver
    ref = root / 'Singles/PointedSection/full/Tplus'
    rows = audit['audit'](case, ref, 59, 'PointedSection')
    fields = ORDER['fields'](case)
    assert len(fields) == len(rows) == len(report['curve'])
    np.testing.assert_array_equal(fields[:len(expected)], expected)
    np.testing.assert_allclose(fields[:, 1], np.array(report['curve'])[:, 1], atol=1.e-10, rtol=0.)
    assert all(max(r['residual'].values()) <= 1. and r['gap_MPa'] < 1.e-6 for r in rows)
    assert max(r['compression'] for r in rows) <= 1.
    # Только реально принятые переходы корректора должны продолжать поле и увеличивать сжатие.
    _, _, law, *_, states = audit['PAIR']['VECTOR']['prepare'](case, ref)
    turns = NATIVE['TURN']['field_turns'](law, states)
    attempts = np.loadtxt(case / 'TestNativeCone.tsv', encoding='cp1251', delimiter='\t',
                          usecols=(0, 1, 2, 3, 4, 5, 8, 11, 12), ndmin=2)
    assert attempts[0, 0] == (117 if 'Replay' in name else 42)
    for base, previous, width, factor, use, score, success, length, projection in attempts:
        n = int(base)
        assert abs(previous - fields[n-1, 1]) < 1.e-9
        if not success:
            continue
        assert abs(factor - fields[n, 1]) < 1.e-9 and score <= 1.
        assert abs(use - rows[n]['compression']) < 1.e-7 and use > rows[n-1]['compression'] + 1.e-7
        np.testing.assert_allclose([length, projection], np.array(turns[n+1][:2]) / 1000., rtol=1.e-7, atol=1.e-12)
        requested = width * turns[n][0] / 1000.
        assert length <= 2. * requested and projection >= .5 * max(length, requested)
    print(name, report['data']['status'], len(fields), 'максимум', fields[:, 1].max(), 'последнее', fields[-1, 1])
    return fields, rows


def verify_terminal(root, name, report, fields, rows, engine):
    """Раздельно проверяет влияние остатков в максимуме и погрешность локализации материального события."""
    case = root / name
    ref = root / 'Singles/PointedSection/full/Tplus'
    api = engine['A']
    assert len(fields) == 118 and np.argmax(fields[:, 1]) == 43
    data = report['data']
    assert data['factor'] == fields[43, 1] and data['factor'] > fields[-1, 1] > 1.
    criterion = data['criterion']
    assert criterion['reason'] == 'material' and criterion['limit_kind'] == 2 and criterion['station'] == 1
    text = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Пик ветви; предел деформации бетона при сжатии.' in text
    peak = engine['C']['assess'](api['make'](case, ref, 43), dict(field=fields[43, 2:], factor=fields[43, 1]), 'previous')
    value, = re.findall(r'Оценка погрешности множителя: ([0-9.]+)', text)
    assert abs(float(value)-peak['error']) < 1.e-4 and .17 < peak['ratio'] < .18
    inputs = api['make'](case, ref, 117)
    model = engine['T']['model'](inputs)
    x = model.coordinates(fields[-1, 2:], fields[-1, 1])
    state = api['inspect'](model, x)
    score = engine['assess'](model, x, state['point']-1)
    assert state['point'] == criterion['point'] + 2 * inputs[0].nc
    assert max(*state['equilibrium'].values(), state['longitudinal'], state['hoop']) <= 1.
    assert state['cosine'] >= .5 and state['length'] <= 2. and state['length'] * state['cosine'] >= .5
    assert .99 <= state['concrete'] <= 1. and score['ratio'] <= .02
    assert abs(score['use']-rows[-1]['compression']) < 1.e-7
    assert abs(criterion['strain'] - score['use'] * .0035) < 1.e-10
    assert abs(criterion['end_lambda'] - fields[-1, 1]) < 1.e-9
    assert abs(criterion['lambda_error'] - score['total']) < 1.e-6
    end = np.loadtxt(case / 'TestConeEnd.tsv', ndmin=2)
    assert end[-1, 8] == -1. and end[-1, 0] == 117 and np.all(end[:-1, 8] == 0.)
    np.testing.assert_allclose(end[-1, 5:7], [score['error'], score['remainder']], atol=1.e-6, rtol=0.)
    assert end[-1, 2] + end[-1, 3] > .05 * end[-1, 1] and score['total'] <= end[-1, 7]
    print('Чувствительность в максимуме', peak['ratio'], 'оценка в конечной точке', score['ratio'])


def verify_thresholds(case):
    """На одном зафиксированном уточнении сравнивает первое выполнение трёх разных порогов."""
    log = np.loadtxt(case / 'TestAdjoint.tsv', ndmin=2)
    end = log[log[:, 0] == 117]
    np.testing.assert_array_equal(end[:, 2], np.arange(1, 13))
    assert np.all(end[:, 5] == -1.) and np.all(end[:, 4] > 0) and np.all(end[:, 7] >= 0.)
    assert np.all(np.diff(end[:, 9]) <= 0.) and np.all(np.diff(end[:, 12]) >= 0.)
    factors = []
    for threshold, iteration in ((.02, 12), (.03, 6), (.05, 2)):
        row = end[end[:, 9] <= threshold * end[:, 10]][0]
        assert int(row[2]) == iteration and row[8] == -1. and row[7] > 0
        factors.append(row[10])
        print('Допуск, итерация, λ, оценка и время уточнения', threshold, iteration, row[10], row[9]/row[10], row[12])
    assert np.ptp(factors)/factors[0] < .0004
    return end


def verify_cost_reuse(root, first, second):
    """Исключение повторной касательной не должно менять поиск, в том числе отклонённые шаги."""
    a, b = root / first, root / second
    original = np.loadtxt(a / 'TestNativeConeCost.tsv')
    changed = np.loadtxt(b / 'TestNativeConeCost.tsv')
    np.testing.assert_array_equal(original[:, :12], changed[:, :12])
    np.testing.assert_array_equal(original[:, 15:18], changed[:, 15:18])
    np.testing.assert_array_equal(original[:, 22:], changed[:, 22:])
    reused = np.loadtxt(b / 'TestReuse.tsv', ndmin=2)
    assert np.all(reused[:, 2] <= 1.) and np.all(reused[:, 2] * reused[:, 3] <= reused[:, 4] + 1.e-12)
    assert len(reused) and not (a / 'TestReuse.tsv').exists()
    previous = np.loadtxt(a / 'TestConeFactor.tsv', ndmin=2)
    for begin, trial, score, tol, current, iteration in reused:
        same = (previous[:, 0] == begin) & (previous[:, 1] == trial) & (previous[:, 7] == iteration + 1)
        assert np.any(same)
        entry = previous[same][0]
        np.testing.assert_allclose([score, tol, current], entry[[2, 4, 5]], rtol=1.e-10, atol=1.e-12)
        assert entry[6] <= 1.
    attempts = [np.loadtxt(folder / 'TestNativeCone.tsv', encoding='cp1251', delimiter='\t',
                           usecols=(0, 1, 2, 3, 4, 5, 6, 8, 9, 10, 11, 12), ndmin=2) for folder in (a, b)]
    np.testing.assert_array_equal(attempts[0][:, [0, 1, 2, 3, 4, 5, 7, 10, 11]],
                                  attempts[1][:, [0, 1, 2, 3, 4, 5, 7, 10, 11]])
    print('Завершения без повторной касательной', len(reused), 'секунды на корректор', [t[:, 9].sum() for t in attempts])


def verify_settings(root, review, histories, keys, engine, audit):
    """Сверяет именно изменённые ячейки Config и регистрацию последствий для всех принятых состояний."""
    from hashlib import sha256
    probe = run_path(str(Path(__file__).with_name('ASDNativeEnd') / 'Run-CompareAdjointTolerance.py'))
    nominal = histories['ColdB']
    for pct in (3, 5):
        key = keys[f'Pct{pct}'] = f'PointedWeightedColdB20261218/Tolerance{pct}/full-59-1'
        case, report = root / key, review[key]
        driver = case.parent / 'Test-CoupledWorksheetPeak.ps1'
        assert driver.read_text(encoding='utf-8-sig') == probe['driver'](pct)
        assert sha256(driver.read_bytes()).hexdigest() == read(case.parent/'Inputs.json')['driver_sha256']
        assert read(case/'InputToResults.json')['capacityPercent'] == pct
        assert report['source'] == review[keys['ColdB']]['source']
        fields, rows = verify_history(root, key, report, nominal[:1], audit)
        limit = min(len(fields), len(nominal))
        differences = np.where(np.any(fields[:limit] != nominal[:limit], axis=1))[0]
        common = differences[0] if len(differences) else limit
        print('Допуск, общий префикс с 2 %, число состояний', pct, common, len(fields))
        assert common >= 44 and fields[:, 1].max() == nominal[:, 1].max()
        assert report['data']['status'] == 'OK'
        assert common == 117 and len(fields) == 118
        log = np.loadtxt(case / 'TestAdjoint.tsv', ndmin=2)
        end = log[log[:, 0] == 117]
        original = np.loadtxt(root / keys['ColdB'] / 'TestAdjoint.tsv', ndmin=2)
        same = original[original[:, 0] == 117]
        # В этой серии всё до последней поправки совпадает, включая отклонённые итерации.
        assert len(end) == {3: 6, 5: 2}[pct]
        np.testing.assert_array_equal(end[:, :11], same[:len(end), :11])
        assert np.all(end[:-1, 9] > pct * .01 * end[:-1, 10])
        assert end[-1, 9] <= pct * .01 * end[-1, 10]
        assert abs(end[-1, 10] - fields[-1, 1]) < 1.e-9
        event = report['data']['criterion']
        assert event['reason'] == 'material' and event['limit_kind'] == 2
        assert .99 <= event['utilization'] <= 1.
        assert abs(event['utilization'] - rows[-1]['compression']) < 1.e-7
        assert abs(event['end_lambda'] - fields[-1, 1]) < 1.e-9
        assert event['lambda_error'] <= pct * .01 * event['end_lambda']
        ref = root / 'Singles/PointedSection/full/Tplus'
        inputs = engine['A']['make'](case, ref, len(fields)-1)
        model = engine['T']['model'](inputs)
        point = (event['station']+1) * inputs[0].nc + event['point'] - 1
        x = model.coordinates(fields[-1, 2:], fields[-1, 1])
        score = engine['assess'](model, x, point)
        assert abs(score['total'] - event['lambda_error']) < 1.e-5 and score['ratio'] <= pct * .01
        print('Оценка в конечной точке, %', score['ratio'] * 100.)



def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as temp:
        root = Path(temp).resolve()
        for name in ('PostTargetRetry', 'MaterialEvent', 'IncomingLimit', 'BandCorrection', 'MaterialOrder',
                     'FieldTurn', 'ConeSearch', 'NativeCone', 'AdjointEnd'):
            BAND['EVENT']['load_evidence'](root, f'CoupledStandard{name}20261218.zip')
        checks = root / 'Checks'
        audit = run_path(str(checks / 'Replay-HollowMask21RecordedBranch20261218.py'))
        engine = run_path(str(checks / 'Test-ASDConeAdjoint20261218.py'))
        review = read(checks / 'ReviewedWeighted20261218.json')
        expected = ORDER['fields'](root / J)
        assert len(expected) == 117
        histories, logs, keys = {}, {}, {}
        for variant in ('ReplayA', 'ColdA', 'ColdB'):
            key = keys[variant] = f'PointedWeighted{variant}20261218/Cases/full-59-1'
            report = review[key]
            history, rows = verify_history(root, key, report, expected, audit)
            histories[variant] = history
            if report['data']['status'] == 'OK':
                verify_terminal(root, key, report, history, rows, engine)
            else:
                assert variant == 'ColdA' and 'пик не подтверждён' in report['data']['reason']
            logs[variant] = verify_thresholds(root / key)
            np.testing.assert_array_equal(history, histories['ReplayA'])
            np.testing.assert_array_equal(logs[variant][:, :11], logs['ReplayA'][:, :11])
        verify_settings(root, review, histories, keys, engine, audit)
        assert len(review) == len(keys)
        verify_cost_reuse(root, keys['ColdA'], keys['ColdB'])


if __name__ == '__main__':
    main()
