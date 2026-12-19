"""ДЛЯ ТЕСТОВ. Сверяет расхождение ветвей и локальные прогнозы на общей истории ASD."""

from pathlib import Path
from runpy import run_path
from struct import unpack_from
from tempfile import TemporaryDirectory

import numpy as np


NATIVE = run_path(str(Path(__file__).with_name('Test-CoupledASDNativeCondensation.py')))
STOCK = run_path(str(Path(__file__).with_name('Test-CoupledASDStockSlidingContraction.py')))
GUIDE, DROP = NATIVE['GUIDE'], NATIVE['DROP']
DATA = Path('tests/fixtures/CoupledStandardStockOutgoing20261219.zip')
SLIDING = Path('tests/fixtures/CoupledStandardSlidingContraction20261219.zip')


def outgoing_metric(metric, states, before):
    """Возвращает длину шага и косинус с предыдущим шагом в исходной тензорной метрике."""
    incoming = before[-1] - before[-2]
    displacement = states - before[-1]
    length = np.sqrt(displacement @ metric @ displacement)
    last = np.sqrt(incoming @ metric @ incoming)
    cosine = incoming @ metric @ displacement / (last * length)
    return length, cosine, length / last


def verify_divergence(root, fields, recorded):
    """Находит первый различающийся шаг по полям, фазе и множителю нагрузки."""
    found = np.flatnonzero(np.any(fields[:len(recorded)] != recorded[:len(fields)], axis=1))
    shared = int(found[0])
    assert shared == 42
    case = root / 'PointedSlidingAuto20261219/Cases/peak-59-1'
    metadata = NATIVE['read_modes'](case / 'TestCondensedModes.bin')
    weak, metric = metadata[1], metadata[10]
    reference = fields[:shared, 2:2 + weak]
    for label, branch in (('геометрический шаг', recorded), ('ограниченный шаг', fields)):
        length, cosine, ratio = outgoing_metric(metric, branch[shared, 2:2 + weak], reference)
        assert length > 0. and -.999 <= cosine <= .999
        print(f'{label}, λ = {branch[shared, 1]:.6f}, угол {np.degrees(np.arccos(cosine)):.4f}°, '
              f'длина в долях предыдущей {ratio:.6f}')
    assert outgoing_metric(metric, recorded[shared, 2:2 + weak], reference)[1] < .05
    assert outgoing_metric(metric, fields[shared, 2:2 + weak], reference)[1] > .5
    return shared


def verify_probes(case, engine, reference, full_case, prefix):
    """Восстанавливает пробные равновесия независимо, сохраняя исходную историю."""
    rows = (case / 'TestOutgoingProbes.tsv').read_text(encoding='cp1251').splitlines()
    probes = {}
    for line in rows:
        mode, attempt, verb, width_factor, width, ok, advances, factor, length, forward, use, balance, iterations, elapsed, result = line.split('\t')
        key = int(mode), int(attempt)
        assert key not in probes and float(width_factor) in (2., 1., .5) and float(width) > 0.
        assert ok in ('0', '-1') and advances in ('0', '-1') and float(elapsed) >= 0.
        cosine = float(forward) / float(length) if float(length) > 0. else 0.
        probes[key] = (verb, bool(int(ok)), bool(int(advances)), float(factor), cosine)
        if int(ok):
            assert 0. < float(factor) and max(float(use), float(balance)) <= 1.
    assert set(probes) == {(mode, trial) for mode in range(1, 5) for trial in range(1, 4)}

    data = (case / 'TestOutgoingProbes.bin').read_bytes()
    api = engine['A']
    inputs = api['make'](full_case, reference, len(prefix))
    model = engine['T']['model'](inputs)
    checked = set()
    anchor = model.coordinates(prefix[-1, 2:], prefix[-1, 1])
    previous = model.coordinates(prefix[-2, 2:], prefix[-2, 1])
    incoming = anchor[:model.n] - previous[:model.n]
    cursor = 0
    while cursor < len(data):
        mode, attempt, degrees, factor = unpack_from('<iiid', data, cursor)
        cursor += 20
        field = np.frombuffer(data, '<f8', degrees, cursor)
        cursor += 8 * degrees
        key = mode, attempt
        assert key not in checked and degrees == model.s.n
        verb, ok, advances, expected, cosine = probes[key]
        assert ok and abs(expected - factor) < 1.e-10
        candidate = model.coordinates(field, factor)
        row = api['inspect'](model, candidate)
        assert max(*row['equilibrium'].values(), row['concrete'], row['longitudinal'], row['hoop']) <= 1.
        delta = candidate[:model.n] - anchor[:model.n]
        phase = incoming @ delta / (np.linalg.norm(incoming) * np.linalg.norm(delta))
        assert abs(phase - cosine) <= 1.e-8
        print(verb, 'шаг', attempt, 'λ', round(factor, 9), 'сжатие', round(row['concrete'], 8),
              'направление принято' if advances else 'ограничение направления')
        checked.add(key)
    assert checked == {key for key, row in probes.items() if row[1]}
    assert abs(probes[1, 2][3] - 85.4821745805614) < 1.e-10
    assert abs(probes[4, 1][3] - 85.5401319318455) < 1.e-10
    return probes[1, 2][3]


def verify_cold_turn(case, root, audit, reference, prefix, selected_factor):
    """Различает график сохранённой первой попытки и поля прерванного повтора."""
    row, = GUIDE['read'](case.parent / 'Latest.json')
    raw = GUIDE['read'](case / 'InputToResults.json')
    proof = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    assert proof['Compiled'] and not proof['ProductionChanged']
    assert raw['source'].lower() == proof['WorkbookSHA256'].lower()
    assert row['status'] == 'TimeOut' and row['budget'] == 240 and not row['confirmed']
    assert row['factor'] is None and all(value is None for value in row['efforts'])
    assert row['direct_status'] == 'OK' and row['actual_points'] == [100]
    curve = STOCK['chart'](case)
    assert len(curve) == len(prefix) + 1 and np.argmax(curve[:, 1]) == len(prefix)
    np.testing.assert_allclose(curve[:-1, 1], prefix[:, 1], rtol=0., atol=1.e-10)
    values = GUIDE['read'](case / 'SavedValues.json')['values']
    assert values['Capacity.CoupledRelativeTolerancePercent'] == ['2', '%']
    reached = float(values['Coupled.Capacity.LowerLambda'][1])
    assert abs(curve[-1, 1] - selected_factor) < 1.e-10 and abs(reached - selected_factor) < 1.e-10
    workbook_result = dict(shape='PointedSection', mask=59, mode='full', data=row, curve=curve.tolist(),
                           source=raw['source'].lower(), efforts=row['efforts'], maximum=reached)
    GUIDE['BAND']['verify_worksheet'](root, case.relative_to(root).as_posix(), workbook_result)
    trial, material = GUIDE['CTRL']['verify_material'](case, reference, audit)
    assert len(trial) == 52 and max(trial[:, 1]) < reached and max(measure[0] for measure in material) < .99
    print('Пробный полный поиск', len(curve), 'состояний первой попытки,', len(trial), 'состояний повтора, λ', reached)


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        GUIDE['BAND']['EVENT']['load_evidence'](root, 'CoupledStandardPointedFullGuided20261219.zip')
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        reference = root / GUIDE['REF']
        NATIVE['load_runs'](root, SLIDING)
        NATIVE['load_runs'](root, DATA)
        experimental = root / 'PointedSlidingFull20261219/Cases/full-59-1'
        fields = GUIDE['SENS']['DATA']['ORDER']['fields'](experimental)
        case = root / 'PointedStockFullTrace20261219/Cases/full-59-1'
        result, recorded, material = GUIDE['verify'](case, root, audit, reference, 'PointedSection', 59, 'full')
        assert result['status'] == 'TimeOut' and len(recorded) == 82 and not result['confirmed']
        assert result['factor'] is None and all(value is None for value in result['efforts'])
        assert abs(recorded[-1, 1] - 3.6346690190761235) < 1.e-10
        assert max(measure[0] for measure in material) < .99
        print('Полный рабочий поиск', len(recorded), 'равновесий, сжатие до', max(measure[0] for measure in material))
        shared = verify_divergence(root, fields, recorded)
        replay = root / 'PointedOutgoingReplayC20261219/Cases/full-59-1'
        frozen, _ = GUIDE['CTRL']['verify_material'](replay, reference, audit)
        np.testing.assert_array_equal(frozen, fields[:shared])
        factor = verify_probes(replay, engine, reference, root / DROP['FULL'], frozen)
        candidate = root / 'PointedStockTurnFull20261219/Cases/full-59-1'
        verify_cold_turn(candidate, root, audit, reference, frozen, factor)


if __name__ == '__main__':
    main()
