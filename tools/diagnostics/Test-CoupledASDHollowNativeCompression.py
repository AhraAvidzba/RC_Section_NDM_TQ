"""ДЛЯ ТЕСТОВ. Повторяет поля фазовых поправок VBA на общей принятой истории."""

import argparse
from pathlib import Path
from runpy import run_path
from struct import iter_unpack, unpack_from
from tempfile import TemporaryDirectory

import numpy as np


PREPARE = run_path(str(Path(__file__).with_name('ASDNativeEnd') / 'Prepare-HollowCompressionProbe.py'))
GUIDE, NATIVE = (PREPARE[key] for key in ('GUIDE', 'NATIVE'))
HOLLOW = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowStartStep.py')))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowNativeCompression20261219.zip')
PILOT = 'Hollow34StepEconomy20261219/FrozenFirst'


def verify_case(pilot, label, build_path, group, section, law, dense, offset, direction, prefix, plan,
                expected_modes=None, proof_name='InputToResults.json'):
    """Сверяет исход книги и повторно считает поля, которые нашёл каждый корректор."""
    case = pilot / label / 'full-34-1'
    raw = GUIDE['read'](case / proof_name)
    build = GUIDE['read'](build_path)
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert raw['mask'] == 34 and raw['full'] and raw['geometryFixture'] == 'HollowRectangle'
    assert raw['actualForcePointCount'] == 100 and raw['directStatus'] == 'OK'
    assert raw['strength'][2][37:44] == [None] * 7
    expected = (pilot / 'docs/regression/CondensedPrefix.bin').read_bytes()
    assert (case / 'TestAcceptedBranch.bin').read_bytes() == expected

    magic, degrees, count, older, width, before, aim, guess, witness_factor = unpack_from('<4i5d', plan)
    assert magic == PREPARE['MAGIC'] and older == len(prefix) - 15
    data = list(iter_unpack('<iid', plan[56:56+16*count]))
    points = np.array([(station + 1) * section.nc + point - 1 for point, station, _ in data])
    weights = np.array([weight for _, _, weight in data])
    compression = group['TANGENT']['compression_drive']
    first = 56+16*count
    forecast, witness = np.frombuffer(plan[first:], dtype='<f8').reshape((2, degrees))
    control = lambda field: float(dense.limit * (compression(dense, section.b @ field, points) @ weights))
    np.testing.assert_allclose(control(prefix[-1, 2:]), before, atol=1.e-13)
    np.testing.assert_allclose(control(forecast), aim, atol=1.e-12)
    rows = np.loadtxt(case / 'TestHollowCompressionProbe.csv', delimiter=',', ndmin=2)
    modes = expected_modes
    if modes is None:
        modes = {'Stock': (0, 1, 2), 'Methods': tuple(range(7)), 'Exact': (0, 7, 8),
                 'Damped': (0, 7, 8), 'Damped2': (0, 7, 8)}[label]
    assert rows.shape[1] == 14
    np.testing.assert_array_equal(rows[:, 0], modes)
    by_mode = {int(row[0]): row for row in rows}
    np.testing.assert_allclose(rows[1:, 5], guess, rtol=2.e-14)
    np.testing.assert_allclose(rows[:, 7], width, rtol=2.e-14)
    fields = {index: (factor, np.array(field)) for index, factor, *field in
              iter_unpack('<id' + 'd'*degrees, (case / 'TestHollowCompressionFields.bin').read_bytes())}
    assert set(fields) == set(rows[rows[:, 3] == 1., 0])
    exact_factor, exact_field = fields[0]
    np.testing.assert_array_equal(exact_field, witness)
    assert exact_factor == witness_factor and rows[0, 4] == 1.
    arc = group['ARC']
    if label in ('Stock', 'Damped', 'Damped2'):
        check = arc['CHECK']['verify_trial'](section, law, dense, forecast, offset + guess*direction)
        if label == 'Stock':
            assert check['equilibrium']['weak'] > 100.
        displacement = law.norm(law.coordinates(forecast) - law.coordinates(witness))
        print(f'{label}, независимый прогноз. Слабая невязка {check["equilibrium"]["weak"]:.3f} допуска, '
              f'расстояние до опорного решения {displacement:.6f} ‰.')
    for mode, (factor, field) in sorted(fields.items()):
        checked = arc['CHECK']['verify_trial'](section, law, dense, field, offset + factor*direction)
        assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
        np.testing.assert_allclose(control(field) - aim, by_mode[mode][12], atol=1.e-12)
        np.testing.assert_allclose(checked['concrete'], by_mode[mode][10], atol=1.e-8)
        print(f'{label}, режим {mode}. λ = {factor:.9f}, '
              f'слабая невязка {checked["equilibrium"]["weak"]:.6f} допуска.')
    if expected_modes is None:
        assert set(fields) == {0}
    return by_mode, fields


def main(source=None):
    """Восстанавливает вход, сравнивает штатные и опытные попытки, проверяет независимый баланс."""
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREPARE['EXPERIMENT'])
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root / PILOT
        ref = root / 'HollowReference'
        HOLLOW['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        group = PREPARE['load_group_code'](root / 'Checks')
        normalized = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        stock_plan = 'docs/regression/HollowCompressionProbe.bin'
        exact_build = 'docs/regression/CodeUpdate.json'
        for label, build, input_plan in (('Stock', 'Stock/Build/CodeUpdate.json', stock_plan),
                                         ('Methods', 'Methods/Build/CodeUpdate.json', stock_plan),
                                         ('Exact', exact_build, stock_plan),
                                         ('Damped', exact_build, 'Damped/Plan/HollowCompressionProbe.bin'),
                                         ('Damped2', exact_build, 'Damped2/Plan/HollowCompressionProbe.bin')):
            plan = (source / input_plan).read_bytes()
            section, law, dense, offset, direction, prefix, _ = group['ARC']['original_history'](normalized, ref, 48)
            verify_case(source, label, source / build, group, section, law, dense, offset, direction, prefix, plan)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с результатами частного опыта.')
    main(parser.parse_args().source)
