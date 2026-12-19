"""ДЛЯ ТЕСТОВ. Проверяет сравнение прогнозов и геометрические ограничения VBA."""

from pathlib import Path
from runpy import run_path
from struct import unpack_from
from tempfile import TemporaryDirectory

import numpy as np


PROGRESS = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowPhaseProgress.py')))
BASE, PREPARE, NATIVE, GUIDE = (PROGRESS[name] for name in ('BASE', 'PREPARE', 'NATIVE', 'GUIDE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowQuarterBalance20261219.zip')


def verify_predictions(source, model, scale):
    """Проверяет фазу и два вида равновесия для независимых проб."""
    plan = (source / 'Window/HollowCompressionProbe.bin').read_bytes()
    _, degrees, count, _, width, _, aim, guess, _ = unpack_from('<4i5d', plan)
    window, _ = np.frombuffer(plan[56+16*count:], '<f8').reshape((2, degrees))
    resultant_plan = (source / 'Resultants/HollowCompressionProbe.bin').read_bytes()
    resultant, _ = np.frombuffer(resultant_plan[56+16*count:], '<f8').reshape((2, degrees))
    limit = model.dense.limit
    records = GUIDE['read'](source / 'BalanceComparison.json')
    assert [row['start'] for row in records] == ['interpolated', 'balanced', 'resultants', 'window']
    assert [row['accepted'] for row in records] == [False, False, False, True]
    np.testing.assert_allclose([row['initialError'] for row in records], 225.59128, atol=1.e-4, rtol=0.)
    np.testing.assert_allclose(window[:model.s.physical], resultant[:model.s.physical], atol=1.e-11, rtol=0.)
    for record, field in ((records[2], resultant), (records[3], window)):
        coordinates = model.coordinates(field, record['predictedLambda'])
        trial = model.check(coordinates, width*1000./scale, aim/limit, int(model.indices[0]))
        for kind in ('weak', 'force'):
            np.testing.assert_allclose(trial['equilibrium'][kind], record['initialEquilibrium'][kind],
                                       atol=1.e-6, rtol=0.)
    np.testing.assert_allclose(guess, 112.389179228, atol=1.e-8, rtol=0.)
    assert records[2]['initialEquilibrium']['force'] < records[0]['initialEquilibrium']['force']
    PROGRESS['verify_group'](model, scale, records[-1], width*1000., aim/limit)
    return aim / limit, records[-1]


def verify_arc_pair(pilot, prefix, quarter, phase):
    """Сверяет опыт с точным геометрическим контролем до и после добавления строк LP."""
    quarter = dict(quarter, target=phase)
    ratios, tables = [], []
    for label, geometry_rows in (('HollowQuarterWindowNative', False), ('HollowQuarterWindowArc', True)):
        source = pilot / label
        case = source / 'Cases/full-34-1'
        passport = GUIDE['read'](case / 'NativeRun.json')
        assert passport.get('ArcPlanes', False) == geometry_rows
        values = PROGRESS['verify_native'](source, prefix, [0, 7, 10], 0., False, quarter)
        ratios.append(values)
        tables.append(np.loadtxt(case / 'TestGroupBranchPasses.csv', delimiter=',', ndmin=2))
    for name in ('HollowCompressionProbe.bin', 'CondensedPrefix.bin'):
        left, right = (pilot / label / 'docs/regression' / name for label in (
            'HollowQuarterWindowNative', 'HollowQuarterWindowArc'))
        assert left.read_bytes() == right.read_bytes()
    plain, geometric = tables
    np.testing.assert_allclose(plain[0, 3], geometric[0, 3], atol=1.e-11, rtol=0.)
    np.testing.assert_allclose(ratios, [(8.289, 8.281), (8.289, 7.500)], atol=.005, rtol=0.)
    assert plain[0, 2] == 1./2048. and geometric[0, 2] == 1./32.
    assert geometric[0, 1] == plain[0, 1]+1 and np.all(geometric[:, 5] < geometric[:, 3])
    return ratios


def verify_interpolated(pilot, prefix):
    """Проверяет действие тех же геометрических строк со штатным прогнозом."""
    plain = pilot / 'HollowPhaseQuarter'
    geometric = pilot / 'HollowQuarterInterpolatedArc'
    for name in ('HollowCompressionProbe.bin', 'CondensedPrefix.bin'):
        left, right = (source / 'docs/regression' / name for source in (plain, geometric))
        assert left.read_bytes() == right.read_bytes()
    ratios = [PROGRESS['verify_native'](source, prefix, [0, 10], .25, False)[0]
              for source in (plain, geometric)]
    np.testing.assert_allclose(ratios, [2.620, 2.20], atol=.01, rtol=0.)
    assert GUIDE['read'](geometric / 'Cases/full-34-1/NativeRun.json')['ArcPlanes']
    first = [np.loadtxt(source / 'Cases/full-34-1/TestGroupBranchPasses.csv', delimiter=',', ndmin=2)[0]
             for source in (plain, geometric)]
    np.testing.assert_allclose(first[0][3], first[1][3], atol=1.e-11, rtol=0.)
    np.testing.assert_array_equal([row[2] for row in first], [.125, .5])
    return ratios


def verify_eighth(pilot, prefix, model, scale, record):
    """Проверяет, в какую сторону по нагрузке ведёт уменьшенная цель сжатия."""
    source = pilot / 'HollowEighthInterpolatedArc'
    plan = (source / 'docs/regression/HollowCompressionProbe.bin').read_bytes()
    _, _, _, _, width, before, aim, _, _ = unpack_from('<4i5d', plan)
    target = (before + .125*(aim-before)) / model.dense.limit
    PROGRESS['verify_group'](model, scale, record, width*1000., target)
    assert 0. < record['factor'] < prefix[-1, 1]
    ratio, = PROGRESS['verify_native'](source, prefix, [0, 10], .125, False)
    np.testing.assert_allclose(ratio, 5.98946, atol=.005, rtol=0.)
    return ratio


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREPARE['EXPERIMENT'])
        NATIVE['load_runs'](root, PROGRESS['ARCHIVE'])
        NATIVE['load_runs'](root, ARCHIVE)
        ref = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        group = PREPARE['load_group_code'](root / 'Checks')
        case = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        section, law, dense, offset, direction, prefix, _ = group['ARC']['original_history'](case, ref, 48)
        model, scale = PROGRESS['compression_model'](group, section, law, dense, offset, direction, prefix)
        phase, solved = verify_predictions(root / 'Independent/Balance', model, scale)
        quarter = GUIDE['read'](root / 'Independent/Quarter.json')
        ratios = verify_arc_pair(root / BASE['PILOT'], prefix, quarter, phase)
        interpolated = verify_interpolated(root / BASE['PILOT'], prefix)
        eighth = GUIDE['read'](root / 'Independent/Balance/Eighth.json')
        reduced = verify_eighth(root / BASE['PILOT'], prefix, model, scale, eighth)
        print(f'Независимое равновесие λ = {solved["factor"]:.9f}. '
              f'С геометрическими строками слабая невязка VBA снизилась '
              f'с {ratios[0][1]:.6f} до {ratios[1][1]:.6f} допуска для прогноза по окну '
              f'и с {interpolated[0]:.6f} до {interpolated[1]:.6f} для штатного прогноза.')
        print(f'При одной восьмой исходной фазы независимая нагрузка снизилась до λ = {eighth["factor"]:.9f}. '
              f'Невязка VBA составила {reduced:.6f} допуска.')


if __name__ == '__main__':
    main()
