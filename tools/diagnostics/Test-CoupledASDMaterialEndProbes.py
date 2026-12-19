"""ДЛЯ ТЕСТОВ. Сверяет три способа уточнения до принятия материального предела."""

from pathlib import Path
from runpy import run_path
from struct import unpack_from
from tempfile import TemporaryDirectory

import numpy as np


TOOLS = Path(__file__).resolve().parent
NATIVE = run_path(str(TOOLS / 'Test-CoupledASDNativeCondensation.py'))
FULL = run_path(str(TOOLS / 'Test-CoupledASDPointedFullGuided.py'))
LINEAR = run_path(str(TOOLS / 'ASDNativeEnd/Check-ExtendedPlanes.py'))
GUIDE = NATIVE['GUIDE']
BASELINE = Path('tests/fixtures/CoupledStandardSlidingContraction20261219.zip')
ARCHIVE = Path('tests/fixtures/CoupledStandardMaterialEndProbes20261219.zip')
ORIGINAL_PROBE = 'PointedDualE20261219/Cases/full-59-1/TestConeRaw.bin'
CASES = {False: 'PointedStandardMaterialEnd20261219/Cases/full-59-1',
         True: 'PointedStandardMaterialEndGuard20261219/Cases/full-59-1'}


def verify_refinements(case, baseline_probe, reference, prefix, engine, guarded, final):
    """Воспроизводит исходную пробу и каждое уточнённое равновесие на 70 принятых полях."""
    raw = np.fromfile(case / 'TestConeRaw.bin', dtype='<f8')
    saved = np.fromfile(baseline_probe, dtype='<f8').reshape(-1, raw.size)
    assert np.array_equal(raw, saved[-1]) == guarded
    case_prefix = case.parents[1] / 'docs/regression/CondensedPrefix.bin'
    total, degrees = unpack_from('<ii', case_prefix.read_bytes())
    assert total == len(prefix) and degrees == prefix.shape[1] - 2
    initial = np.frombuffer(case_prefix.read_bytes(), dtype='<f8', offset=8).reshape(prefix.shape)
    np.testing.assert_array_equal(initial, prefix)

    api = engine['A']
    model = engine['T']['model'](api['make'](case, reference, len(initial)))
    origin = model.coordinates(raw[1:], raw[0])
    source = api['inspect'](model, origin)
    index = source['point'] - 1
    score = engine['assess'](model, origin, index)
    assert .99 <= source['concrete'] <= 1. and score['ratio'] > .02
    assert max(*source['equilibrium'].values(), source['longitudinal'], source['hoop']) <= 1.

    log = np.loadtxt(case / 'TestMaterialEndProbes.tsv', ndmin=2)
    assert log.shape == (3, 13) and np.all(log[:, -1] >= 0.)
    np.testing.assert_array_equal(log[:, 0], np.arange(1, 4))
    recorded_source = np.broadcast_to([raw[0], score['error'], score['remainder']], (3, 3))
    np.testing.assert_allclose(log[:, 1:4], recorded_source, rtol=0., atol=1.e-5)
    assert np.isin(log[:, 4:6], (0., -1.)).all()
    assert not np.any((log[:, 5] == -1.) & (log[:, 4] != -1.))

    blob = case / 'TestMaterialEndProbes.bin'
    data = blob.read_bytes() if blob.is_file() else b''
    cursor, checked = 0, set()
    while cursor < len(data):
        mode, degrees, factor = unpack_from('<iid', data, cursor)
        cursor += 16
        field = np.frombuffer(data, '<f8', degrees, cursor)
        cursor += 8 * degrees
        assert mode not in checked and degrees == model.s.n and log[mode - 1, 5] == -1.
        current = model.coordinates(field, factor)
        point = api['inspect'](model, current)
        verified = engine['assess'](model, current, index)
        assert point['point'] - 1 == index and verified['ratio'] <= .02
        assert .99 <= point['concrete'] <= 1. and max(*point['equilibrium'].values(), point['longitudinal'], point['hoop']) <= 1.
        np.testing.assert_allclose(log[mode - 1, 6:10], [factor, verified['error'], verified['remainder'], point['concrete']],
                                   atol=1.e-5, rtol=0.)
        if mode == 3:
            np.testing.assert_array_equal(np.r_[1., factor, field], final)
        checked.add(mode)
    assert checked == set(log[log[:, 5] == -1., 0])
    for mode, line in enumerate(log, start=1):
        print('Уточнение', mode, 'подтверждено', mode in checked, 'за', round(line[-1], 3), 'с')
    print('Ограниченная проба' if guarded else 'Свободная проба', 'λ =', raw[0],
          'сжатие', source['concrete'], 'оценка нагрузки', 100 * score['ratio'], '%')
    attempts = np.loadtxt(case / 'TestAdjoint.tsv', ndmin=2)
    assert attempts.shape[1] == 14 and len(attempts) >= 1
    assert np.all(np.diff(attempts[:, 9]) <= 1.e-9) and attempts[0, 9] <= score['total'] + 1.e-5
    ratio = attempts[-1, 9] / attempts[-1, 10]
    assert (ratio <= .02) == guarded
    print('Оценка после сопряжённого уточнения', 100 * ratio, '%')
    return checked


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        reference = root / GUIDE['REF']
        NATIVE['load_runs'](root, BASELINE)
        NATIVE['load_runs'](root, ARCHIVE)
        GUIDE['BAND']['EVENT']['load_evidence'](root, 'CoupledStandardAdjointSigns20261219.zip')
        baseline = root / 'PointedSlidingFull20261219/Cases/full-59-1'
        original, = GUIDE['read'](baseline.parent / 'Latest.json')
        expected = GUIDE['SENS']['DATA']['ORDER']['fields'](baseline)
        assert len(expected) == 71
        for guarded, name in CASES.items():
            case = root / name
            if guarded:
                row, states, _ = GUIDE['verify'](case, root, audit, reference, 'PointedSection', 59, 'full')
                assert row['status'] == 'OK' and row['confirmed'] and len(states) == 71
                assert row['factor'] == original['factor'] and row['efforts'] == original['efforts']
                np.testing.assert_array_equal(states, expected)
                FULL['verify_end_material'](case, reference, engine, states)
                LINEAR['verify'](case)
                final = states[-1]
            else:
                row, = GUIDE['read'](case.parent / 'Latest.json')
                assert row['status'] == 'NumFail' and not row['confirmed']
                assert row['factor'] is None and all(value is None for value in row['efforts'])
                states, _ = GUIDE['CTRL']['verify_material'](case, reference, audit)
                np.testing.assert_array_equal(states, expected[:-1])
                final = None
            checked = verify_refinements(case, root / ORIGINAL_PROBE, reference, expected[:-1], engine, guarded, final)
            assert checked == ({3} if guarded else set())


if __name__ == '__main__':
    main()
