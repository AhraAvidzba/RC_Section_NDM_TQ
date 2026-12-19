"""ДЛЯ ТЕСТОВ. Сверяет прогнозную оценку, принятую историю и критерий материальной остановки ASD."""

import argparse
import csv
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


PREVIOUS = run_path(str(Path(__file__).with_name('Test-CoupledASDCirclePeakCompressionSwitch.py')))
GUIDE, NATIVE, CASE = (PREVIOUS[name] for name in ('GUIDE', 'NATIVE', 'CASE'))
MATERIAL = PREVIOUS['MATERIAL']
ARCHIVE = Path('tests/fixtures/CoupledStandardMaterialCertificate20261219.zip')
NARROW = 'Circle49MaterialFloorNarrow20261219'
SCREEN = 'Circle49MaterialFloorNarrowScreen20261219'
COLD = 'Circle49MaterialFloorColdScreen20261219'
WIDE = 'Circle49MaterialFloorWide20261219'
ADVANCE = 'Circle49MaterialAdvanceWide20261219'
FIXED = 'Circle49MaterialFixedWide9120261219'
WITNESS = 'Circle49MaterialFloorWitness20261219'
CORE_ARCHIVE = Path('tests/fixtures/CoupledStandardCircleCorePort20261219.zip')


def read_native(source, label, reference, audit):
    """Проверяет входы, статус, шесть усилий и все принятые материальные состояния Excel."""
    case = source / label / CASE
    outcome, = GUIDE['read'](case.parent / 'Latest.json')
    raw = GUIDE['read'](case / 'InputToResults.json')
    build = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert raw['mask'] == outcome['mask'] == 49 and raw['searchSeconds'] == outcome['budget'] == 240
    assert raw['geometryFixture'] == 'Circle' and raw['actualForcePointCount'] == 100
    assert raw['full'] and raw['compressionLimit'] == .0035 and raw['steelLimits'] == [.025] * 4
    assert outcome['direct_status'] == 'OK'
    fields, indicators = GUIDE['CTRL']['verify_material'](case, reference, audit)
    if outcome['confirmed']:
        assert outcome['status'] == 'OK' and outcome['factor'] == max(fields[:, 1]) and 0. < outcome['seconds'] <= 240.
        np.testing.assert_allclose(outcome['efforts'], np.asarray(raw['loadsAtPoint']) *
                                   [outcome['factor'], 1., 1., 1., outcome['factor'], outcome['factor']], atol=1.e-9, rtol=0.)
    else:
        assert outcome['status'] in {'TimeOut', 'NumFail'}
        assert raw['strength'][2][37:44] == [None] * 7 and raw['strength'][2][50] in (None, '')
    metrics = np.loadtxt(case / 'TestMaterialCertificate.csv', delimiter=',', ndmin=2)
    assert metrics.shape[1] == 16
    assert np.all(np.diff(metrics[:, 11:15], axis=1) >= 0.)
    assert np.all((metrics[:, 15] == 0) | (metrics[:, 5] > metrics[:, 6]))
    return case, outcome, fields, indicators, metrics


def verify_independent(case, reference, engine, fields):
    """Воспроизводит отдельные поправки с ограничениями знаков и со свободными знаками."""
    records = GUIDE['read'](case.parent / 'IndependentMaterialFloor.json')
    assert [r['index'] for r in records] == [91, 92, 93]
    for row in records:
        index = row['index']
        _, *inputs = engine['A']['PAIR']['load_states'](case, reference, index - 1)
        model = engine['T']['model'](inputs)
        seed = model.coordinates(fields[index - 1, 2:], fields[index - 1, 1])
        point = engine['A']['inspect'](model, seed)['point'] - 1
        initial = engine['assess'](model, seed, point, row['aim'])
        np.testing.assert_allclose(initial['floor'], row['initial']['floor'], atol=1.e-8, rtol=1.e-8)
        assert set(row['trials']) == {'guarded', 'free'}
        for variant, data in row['trials'].items():
            state = data['state']
            trial = model.coordinates(state['field'], state['factor'])
            _, estimate = MATERIAL['inspect'](engine, model, trial, point, row['width'], row['aim'])
            np.testing.assert_allclose(estimate['ratio'], data['estimate']['ratio'], atol=1.e-8, rtol=1.e-5)
            assert (estimate['ratio'] <= .02) == (index == 92)
            print(f'Поле {index}, {variant}. Оценка {estimate["ratio"]:.5%}.')


def verify_witness(source, reference, audit, prefix):
    """Проверяет, принимает ли VBA независимо рассчитанный кандидат после поля 91."""
    case = source / WITNESS / CASE
    outcome, = GUIDE['read'](case.parent / 'Latest.json')
    fields, _ = GUIDE['CTRL']['verify_material'](case, reference, audit)
    np.testing.assert_array_equal(fields[:91], prefix[:91])
    with (case / 'TestMaterialWitness.csv').open(encoding='cp1251', newline='') as stream:
        attempts = list(csv.reader(stream))
    accepted = [row for row in attempts if row[3] == 'OK']
    if accepted:
        row, = accepted
        assert len(fields) == 92 and outcome['confirmed'] and outcome['factor'] == max(fields[:, 1])
        assert float(row[5]) <= 1. and .99 <= float(row[6]) <= 1.
        assert (float(row[10]) + float(row[11])) / float(row[4]) <= .02
    else:
        assert len(fields) == 91 and not outcome['confirmed']
    print(f'Нативная проверка внешнего кандидата. {outcome["status"]}, принятых проб {len(accepted)}.')


def verify_pointed(source, reference, audit):
    """Сопоставляет полный холодный предел на клиновидном сечении с прежним расчётом."""
    case = source / COLD / 'Pointed/full-59-1'
    outcome, = GUIDE['read'](case.parent / 'Latest.json')
    inputs = GUIDE['read'](case / 'InputToResults.json')
    assert inputs['actualForcePointCount'] == 100 and inputs['mask'] == 59 and inputs['geometryFixture'] == 'PointedSection'
    fields, _ = GUIDE['CTRL']['verify_material'](case, reference, audit)
    if outcome['confirmed']:
        with ZipFile(CORE_ARCHIVE) as archive:
            previous, _ = json.loads(archive.read('Pointed/Latest.json'))
        assert fields[:, 1].max() == outcome['factor'] == previous['factor'] and outcome['efforts'] == previous['efforts']
    else:
        assert outcome['status'] in {'TimeOut', 'NumFail'} and inputs['strength'][2][37:44] == [None] * 7
    print(f'Клиновидное сечение. {outcome["status"]}, независимо проверено полей {len(fields)}.')


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREVIOUS['ARCHIVE'])
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        baseline = GUIDE['SENS']['DATA']['ORDER']['fields'](root / PREVIOUS['COLD'] / CASE)
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root

        _, narrow, narrow_fields, _, control = read_native(source, NARROW, reference, audit)
        _, screened, screened_fields, _, tested = read_native(source, SCREEN, reference, audit)
        assert len(narrow_fields) == 116 and len(control) == 28 and len(tested) == 9
        np.testing.assert_array_equal(narrow_fields, screened_fields)
        assert narrow['confirmed'] and screened['confirmed'] and narrow['efforts'] == screened['efforts']
        omitted, = tested[tested[:, 15] == 1]
        assert omitted[0] == 114 and omitted[1] == 1
        np.testing.assert_array_equal(control[control[:, 0] == 115, :11], tested[tested[:, 0] == 115, :11])
        print(f'Повтор узкого шага. Полей {len(screened_fields)}, сокращено попыток {len(control)-len(tested)}.')

        case, wide, wide_fields, _, extensive = read_native(source, WIDE, reference, audit)
        np.testing.assert_array_equal(wide_fields[:80], baseline[:80])
        assert wide['confirmed'] and len(extensive) == 140 and np.all(extensive[:, 5] < extensive[:, 6])
        verify_independent(case, reference, engine, wide_fields)
        verify_witness(source, reference, audit, wide_fields)
        verify_pointed(source, root / 'Singles/PointedSection/full/Tplus', audit)

        _, fixed, fixed_fields, _, fixed_metrics = read_native(source, FIXED, reference, audit)
        _, advanced, advanced_fields, _, advanced_metrics = read_native(source, ADVANCE, reference, audit)
        np.testing.assert_array_equal(fixed_fields[:91], wide_fields[:91])
        np.testing.assert_array_equal(advanced_fields[:91], wide_fields[:91])
        if fixed['confirmed'] and advanced['confirmed']:
            assert fixed['efforts'] == advanced['efforts']
            np.testing.assert_array_equal(fixed_fields, advanced_fields)
        print(f'Парный повтор от поля 91. Линейные задачи {sum(fixed_metrics[:, 13]-fixed_metrics[:, 12]):.3f} с '
              f'и {sum(advanced_metrics[:, 13]-advanced_metrics[:, 12]):.3f} с соответственно.')

        for label, fixed, minimum in ((COLD, baseline, 114), (ADVANCE, wide_fields, 91)):
            case, outcome, fields, material, metrics = read_native(source, label, reference, audit)
            np.testing.assert_array_equal(fields[:minimum], fixed[:minimum])
            if outcome['confirmed']:
                score = MATERIAL['PROBE']['terminal_score'](case, reference, engine, fields)
                assert .99 <= material[-1][0] <= 1. and score['ratio'] <= .02
                print(f'{label}. Полей {len(fields)}, λ = {outcome["factor"]:.9f}, '
                      f'сжатие {material[-1][0]:.5%}, оценка нагрузки {score["ratio"]:.5%}, время {outcome["seconds"]:.3f} с.')
            else:
                print(f'{label}. {outcome["status"]}, независимо проверено полей {len(fields)}.')
            if label == COLD:
                body = (case.parents[1] / 'src/CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
                assert 'TestLoadCondensedPrefix' not in body and np.count_nonzero(metrics[:, 15]) == 1


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с исходными прогонами.')
    main(parser.parse_args().source)
