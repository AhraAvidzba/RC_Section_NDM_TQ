"""ДЛЯ ТЕСТОВ. Сверяет контроль убывания, материальные истории и холодный предел Excel."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


NATIVE = run_path(str(Path(__file__).with_name('Test-CoupledASDNativeCondensation.py')))
GUIDE, DROP = NATIVE['GUIDE'], NATIVE['DROP']
DATA = Path('tests/fixtures/CoupledStandardSlidingContraction20261219.zip')
HOLLOW = 'PointedGuidedGate20261219/Hollow18/full-18-1'


def compare_calls(case, reference):
    """Восстанавливает пять проб в скользящем окне и сверяет прежние успешные поправки."""
    calls = np.loadtxt(case / 'TestGuidedHybrid.tsv', ndmin=2)
    previous = np.loadtxt(reference / 'TestGuidedHybrid.tsv', ndmin=2)
    trace = np.loadtxt(case / 'TestGuidedRatios.tsv', ndmin=2)
    measured = trace[trace[:, 1] == 4.]
    assert measured.shape[0] > 0 and not np.any(trace[:, 1] == 3.)
    assert calls.shape == previous.shape
    np.testing.assert_array_equal(calls[:, :6], previous[:, :6])
    successful = calls[:, 5] == -1.
    np.testing.assert_array_equal(calls[successful, 6:10], previous[successful, 6:10])
    for event in measured:
        call_id, _, restart, step = event[:4]
        assert calls[int(call_id) - 1, 5] == 0. and step >= 10.
        route = trace[(trace[:, 0] == call_id) & (trace[:, 1] == 1.) & (trace[:, 2] == restart)]
        before, = route[route[:, 3] == step - 5.]
        current, = route[route[:, 3] == step]
        np.testing.assert_array_equal(event[3:8], current[3:8])
        assert event[5] > before[5] and before[6] > 0.
        reduction = 1. - (current[6] / before[6]) ** 2
        assert reduction < 1. - np.sqrt(.9) and abs(event[8] - reduction) < 1.e-11
    print(case.relative_to(case.parents[2]), len(measured), 'локальных отсечений,',
          int(sum(previous[:, 7])), '→', int(sum(calls[:, 7])), 'чтений,',
          int(sum(previous[:, 8])), '→', int(sum(calls[:, 8])), 'касательных')
    return calls, previous


def verify_hollow(pilot, root, audit):
    """Проверяет прежний материальный предел хомута на другой геометрии."""
    with ZipFile('tests/fixtures/CoupledStandardHollowMask21Output20261218.zip') as archive:
        reference = root / 'HollowReference'
        reference.mkdir()
        for name in ('TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'):
            (reference / name).write_bytes(archive.read('Reference/' + name))
    case = pilot / 'Cases/full-18-1'
    row, fields, records = GUIDE['verify'](case, root, audit, reference, 'HollowRectangle', 18, 'full')
    assert row['status'] == 'OK' and row['confirmed'] and row['seconds'] <= 240.
    assert abs(row['factor'] - 65.04547256115832) < 1.e-10
    assert len(fields) == 51 and abs(records[-1][1]['hoop'] - .995) < 1.e-9
    prior = root / HOLLOW
    old, = GUIDE['read'](prior.parent / 'Latest.json')
    assert row['efforts'] == old['efforts']
    assert (case / 'TestAcceptedBranch.bin').read_bytes() == (prior / 'TestAcceptedBranch.bin').read_bytes()
    compare_calls(case, prior)
    print('Хомут, материальный предел', row['factor'], 'за', row['seconds'], 'с')


def verify_schedule(case, fields):
    """Сверяет выбор попытки по интервалам без предварительно заданного номера точки."""
    rows = np.loadtxt(case / 'TestCondensedSchedule.tsv', ndmin=2)
    assert rows.shape[1] == 8 and np.all(rows[:, 2] > 0.)
    assert np.all(np.diff(rows[:, 0]) > 0.)
    assert np.all(rows[:, -1] >= rows[:, -2])
    for step, factor, floor, support, lower, selected, _, _ in rows:
        assert abs(factor - fields[int(step) - 1, 1]) < 1.e-10
        if selected:
            assert selected == -1. and support > 0. and factor + floor <= .95 * lower
    print('Проверено полей после пика', len(rows), 'запущено уточнений', np.count_nonzero(rows[:, 5]))


def verify_full_pair(case, adaptive, root, audit, reference, previous, fields):
    """Сверяет весь полный поиск и общую часть с холодным быстрым расчётом."""
    row, states, records = GUIDE['verify'](case, root, audit, reference, 'PointedSection', 59, 'full')
    fast, = GUIDE['read'](adaptive.parent / 'Latest.json')
    old, = GUIDE['read'](previous.parent / 'Latest.json')
    assert row['status'] == 'OK' and row['confirmed'] and row['seconds'] <= 240.
    assert row['factor'] == old['factor'] == fast['factor']
    assert row['efforts'] == old['efforts'] == fast['efforts']
    np.testing.assert_array_equal(states, fields)
    assert len(states) == 71 and abs(records[-1][0] - .996552) < 1.e-6
    partial = GUIDE['SENS']['DATA']['ORDER']['fields'](adaptive)
    np.testing.assert_array_equal(partial, states[:len(partial)])
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16').lower()
    assert 'предел деформации бетона при сжатии' in report
    print('Остроконечное сечение, полный и быстрый поиск', row['factor'], 'за', row['seconds'], 'и', fast['seconds'], 'с')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        for name in ('CoupledStandardPointedFullGuided20261219.zip', 'CoupledStandardGuidedContraction20261219.zip'):
            GUIDE['BAND']['EVENT']['load_evidence'](root, name)
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        reference = root / GUIDE['REF']
        full = root / DROP['FULL']
        states = GUIDE['SENS']['DATA']['ORDER']['fields'](full)
        expected, = GUIDE['read'](full.parent / 'Latest.json')
        NATIVE['load_runs'](root, DATA)
        cold = root / 'PointedSlidingCold20261219'
        case = cold / 'Cases/peak-59-1'
        assert GUIDE['read'](case.parent / 'Latest.json')[0]['status'] == 'OK'
        measured, previous = compare_calls(case, root / 'PointedGuidedGate20261219/Cases/peak-59-1')
        assert (sum(measured[:, 7]), sum(previous[:, 7])) == (787., 996.)
        assert (sum(measured[:, 8]), sum(previous[:, 8])) == (140., 177.)
        NATIVE['verify_result'](cold, root, engine, audit, reference, full, states, expected)
        adaptive = root / 'PointedSlidingAuto20261219'
        automatic_case = adaptive / 'Cases/peak-59-1'
        assert GUIDE['read'](automatic_case.parent / 'Latest.json')[0]['status'] == 'OK'
        compare_calls(automatic_case, case)
        verify_schedule(automatic_case, states)
        NATIVE['verify_result'](adaptive, root, engine, audit, reference, full, states, expected, expected_support=None)
        count, factor, error, index, lower, _, _ = np.loadtxt(automatic_case / 'TestCondensedAutoDrop.tsv')
        independent, bound, _ = DROP['left_support'](engine, full, reference, states[:int(count)], factor + error)
        assert independent == index == 39 and abs(bound - lower) < 2.e-4
        assert factor + error < .95 * bound
        verify_hollow(root / 'HollowSlidingFull20261219', root, audit)
        verify_full_pair(root / 'PointedSlidingFull20261219/Cases/full-59-1', automatic_case,
                         root, audit, reference, full, states)


if __name__ == '__main__':
    main()
