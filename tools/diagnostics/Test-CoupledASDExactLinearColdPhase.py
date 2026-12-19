"""ДЛЯ ТЕСТОВ. Сверяет холодный ход после исключения линейных неизвестных и выдачу усилий в материальном пике."""

import argparse
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


PREVIOUS = run_path(str(Path(__file__).with_name('Test-CoupledASDColdMaterialAdvance.py')))
GUIDE, NATIVE, CASE = (PREVIOUS[name] for name in ('GUIDE', 'NATIVE', 'CASE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardExactLinearColdPhase20261219.zip')
CONTROL = 'Circle49ExactLinearPhase51_20261219'
REPAIR = 'Circle49ExactLinearTerminalVector51_20261219'
COLD = 'Circle49ExactLinearColdTurn20261219'
PREFIX = 51


def read_native(case, reference, audit, mode):
    """Проверяет паспорт сборки, путь, результат Excel и каждое принятое материальное поле."""
    raw = GUIDE['read'](case / 'InputToResults.json')
    build = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    latest = GUIDE['read'](case.parent / 'Latest.json')
    result, = [row for row in latest if row['mode'] == mode and row['folder'] == case.name]
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert raw['mask'] == result['mask'] == 49 and raw['actualForcePointCount'] == 100
    assert raw['geometryFixture'] == 'Circle' and raw['compressionLimit'] == .0035 and raw['steelLimits'] == [.025] * 4
    assert raw['full'] == (mode == 'full') and result['budget'] == raw['searchSeconds'] == (240 if raw['full'] else 120)
    assert result['direct_status'] == 'OK'
    fields, indicators = GUIDE['CTRL']['verify_material'](case, reference, audit)
    if result['confirmed']:
        factor = result['factor']
        assert result['status'] == 'OK' and factor == max(fields[:, 1]) == raw['strength'][2][37]
        assert 0. < result['seconds'] <= result['budget']
        target = np.asarray(raw['loadsAtPoint']) * [factor, 1., 1., 1., factor, factor]
        np.testing.assert_allclose(result['efforts'], target, rtol=0., atol=1.e-9)
        np.testing.assert_allclose(raw['strength'][2][38:44], target, rtol=0., atol=1.e-9)
    else:
        assert result['status'] in {'NumFail', 'TimeOut'} and raw['strength'][2][37:44] == [None] * 7
    return result, fields, indicators


def terminal(case, reference, engine, result, fields, indicators):
    """Проверяет материальное окончание, совпавшее с максимумом принятой истории."""
    value = indicators[-1][0]
    assert max(fields[:, 1]) == fields[-1, 1] and .99 <= value <= 1.
    score = PREVIOUS['MATERIAL']['PROBE']['terminal_score'](case, reference, engine, fields)
    assert score['ratio'] <= .02
    seconds = '' if not result['confirmed'] else f', {result["seconds"]:.3f} с'
    print(f'{case.parents[1].name} {result["mode"]}. {result["status"]}, {len(fields)} полей, '
          f'λ = {fields[-1, 1]:.9f}, сжатие {value:.5%}, оценка нагрузки {score["ratio"]:.5%}{seconds}.', flush=True)


def verify_turn(case, fields):
    """Вычисляет момент включения фазовой поправки только из принятых секущих."""
    recorded, factor, previous, earlier, recent, preceding, distance, started = np.loadtxt(
        case / 'TestExactPhaseTurn.csv', delimiter=',')
    index = int(recorded)
    assert started > 0. and 0. < distance <= recent
    np.testing.assert_allclose(fields[index-3:index, 1], [earlier, previous, factor], rtol=2.e-14)
    slope = (previous - factor) / recent
    prior_slope = (earlier - previous) / preceding
    np.testing.assert_allclose(distance, .5 * (recent + preceding) * slope / (prior_slope - slope), rtol=2.e-12)
    log = np.loadtxt(case / 'TestCompressionPhaseCosts.csv', delimiter=',', ndmin=2)
    first = log[0]
    assert first[0] == index and first[6] >= started
    np.testing.assert_allclose(first[9], .5 * recent, rtol=2.e-12)
    print(f'Автоматическое включение после поля {index} на {started:.3f} с. '
          f'Расстояние до поворота {distance / recent:.5f} предыдущего шага.', flush=True)
    return index


def verify_hollow(root, cold, audit):
    """Сохраняет эталонный полный предел по растяжению хомута на другой геометрии."""
    reference = root / 'HollowReference'
    reference.mkdir()
    with ZipFile('tests/fixtures/CoupledStandardHollowMask21Output20261218.zip') as archive:
        for name in ('TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'):
            (reference / name).write_bytes(archive.read('Reference/' + name))
    case = cold / 'HollowControl/full-18-1'
    raw = GUIDE['read'](case / 'InputToResults.json')
    result, = GUIDE['read'](case.parent / 'Latest.json')
    build = GUIDE['read'](cold / 'docs/regression/CodeUpdate.json')
    assert raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert result['status'] == result['direct_status'] == 'OK' and result['confirmed']
    assert raw['mask'] == result['mask'] == 18 and raw['geometryFixture'] == 'HollowRectangle'
    assert raw['actualForcePointCount'] == 100 and raw['full'] and raw['searchSeconds'] == result['budget'] == 240
    assert abs(result['factor'] - 65.04547256115832) < 1.e-10
    fields, indicators = GUIDE['CTRL']['verify_material'](case, reference, audit)
    assert len(fields) == 51 and abs(indicators[-1][1]['hoop'] - .995) < 1.e-9
    with ZipFile('tests/fixtures/CoupledStandardAdjointControls20261219.zip') as archive:
        previous = 'PointedDualE20261219/HollowFull18/full-18-1/TestAcceptedBranch.bin'
        assert archive.read(previous) == (case / 'TestAcceptedBranch.bin').read_bytes()
    np.testing.assert_allclose(result['efforts'], raw['strength'][2][38:44], rtol=0., atol=1.e-9)
    print(f'Полое сечение Mx+Qx. λ = {result["factor"]:.9f}, '
          f'состояний {len(fields)}, использование деформации хомута {indicators[-1][1]["hoop"]:.5%}.', flush=True)


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREVIOUS['ARCHIVE'])
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        before = root / PREVIOUS['COLD'] / CASE
        baseline = GUIDE['SENS']['DATA']['ORDER']['fields'](before)
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root
        warm_original = None
        for label in (CONTROL, REPAIR):
            case = source / label / 'Cases/peak-49-1'
            result, fields, indicators = read_native(case, reference, audit, 'peak')
            terminal(case, reference, engine, result, fields, indicators)
            np.testing.assert_array_equal(fields[:PREFIX], baseline[:PREFIX])
            if label == CONTROL:
                assert result['status'] == 'NumFail' and not result['confirmed']
                warm_original = fields
            else:
                assert result['confirmed']
                np.testing.assert_array_equal(fields, warm_original)
        cold = source / COLD
        assert not (cold / 'docs/regression/CondensedPrefix.bin').exists()
        assert 'TestLoadCondensedPrefix' not in (cold / 'src/CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
        cold_fields = None
        for mode in ('peak', 'full'):
            case = cold / f'Cases/{mode}-49-1'
            result, fields, indicators = read_native(case, reference, audit, mode)
            terminal(case, reference, engine, result, fields, indicators)
            assert result['confirmed'] and verify_turn(case, fields) == PREFIX
            np.testing.assert_array_equal(fields[:-1], warm_original[:-1])
            np.testing.assert_array_equal(fields[:, 1], warm_original[:, 1])
            np.testing.assert_allclose(fields[-1], warm_original[-1], rtol=0., atol=1.e-14)
            if cold_fields is not None:
                np.testing.assert_array_equal(fields, cold_fields)
            cold_fields = fields
        verify_hollow(root, cold, audit)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с результатами отдельных книг.')
    main(parser.parse_args().source)
