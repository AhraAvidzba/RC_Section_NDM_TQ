"""ДЛЯ ТЕСТОВ. Сверяет холодный ход ASD и повторное решение минимакса при сужении радиуса."""

import argparse
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


TOOLS = Path(__file__).parent
MATERIAL = run_path(str(TOOLS / 'Test-CoupledASDMaterialCertificate.py'))
COMPRESSION = run_path(str(TOOLS / 'Test-CoupledASDCircleCompressionCost.py'))
GUIDE, NATIVE, CASE = (MATERIAL[name] for name in ('GUIDE', 'NATIVE', 'CASE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardColdCompressionBoundReuse20261219.zip')
PILOT = 'Circle49CompressionBoundReuseColdB20261219'
LATE = 'Circle49MaterialBoundReuseCold20261219'


def read_compression_reuse(case, costs):
    """Сохраняет отдельно цену сохранения таблиц и цену повторных решений."""
    matrix = np.loadtxt(case / 'TestCompressionBoundReuse.csv', delimiter=',', ndmin=2)
    assert matrix.shape == (len(costs), 7)
    np.testing.assert_array_equal(matrix[:, :2], costs[:, :2])
    assert np.all(matrix[:, 3] <= matrix[:, 2]) and np.all(matrix[:, 4] <= costs[:, 15])
    assert np.all(matrix[:, 2] <= np.maximum(0., costs[:, 14] - 1.))
    assert np.all(matrix[:, 5] <= costs[:, 10] + 1.e-9)
    assert sum(matrix[:, 2]) > 0. and sum(matrix[:, 3]) > 0.
    print(f'Повторно решено {int(sum(matrix[:, 3]))} из {int(sum(matrix[:, 2]))} задач сжатия, '
          f'на повторы {sum(matrix[:, 5]):.3f} с, на сохранение таблиц {sum(matrix[:, 6]):.3f} с.')
    return matrix


def verify_run(source, name, reference, audit, engine, fixed_fields):
    """Повторяет холодную историю и сверяет опубликованный результат расчёта."""
    case, outcome, costs, phase = COMPRESSION['measure'](source, name)
    fields, material = GUIDE['CTRL']['verify_material'](case, reference, audit)
    assert not (case.parents[1] / 'docs/regression/CondensedPrefix.bin').exists()
    assert 'TestLoadCondensedPrefix' not in (case.parents[1] / 'src/CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
    accepted = phase[phase[:, 5] == 1]
    np.testing.assert_allclose(accepted[:, 10], fields[accepted[:, 0].astype(int), 1], atol=1.e-10, rtol=0.)
    matched = next((i for i, (actual, old) in enumerate(zip(fields, fixed_fields))
                    if not np.array_equal(actual, old)), min(len(fields), len(fixed_fields)))
    print(f'{name}. {outcome["status"]}, {outcome["seconds"]:.3f} с, {len(fields)} полей, '
          f'совпавших в начале {matched}, наибольшая принятая λ = {max(fields[:, 1]):.9f}.')
    if outcome['confirmed']:
        assert outcome['factor'] == max(fields[:, 1])
        score = MATERIAL['MATERIAL']['PROBE']['terminal_score'](case, reference, engine, fields)
        assert .99 <= material[-1][0] <= 1. and score['ratio'] <= .02
        print(f'  Сжатие {material[-1][0]:.5%}, оценка нагрузки {score["ratio"]:.5%}.')
    return case, outcome, fields, costs


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, MATERIAL['ARCHIVE'])
        NATIVE['load_runs'](root, COMPRESSION['ARCHIVE'])
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root
        _, fixed, fixed_fields, _, _ = MATERIAL['read_native'](root, MATERIAL['COLD'], reference, audit)
        _, _, before, _ = COMPRESSION['measure'](root, COMPRESSION['BASE'])
        case, pilot, pilot_fields, costs = verify_run(source, PILOT, reference, audit, engine, fixed_fields)
        assert pilot['confirmed'] and len(pilot_fields) == 66 and pilot['factor'] == pilot_fields[-1, 1]
        np.testing.assert_array_equal(pilot_fields[:42], fixed_fields[:42])
        assert not np.array_equal(pilot_fields[42], fixed_fields[42])
        read_compression_reuse(case, costs)
        print(f'Трудозатраты минимакса сжатия {sum(before[:, 10]):.3f} и {sum(costs[:, 10]):.3f} с.')
        late_case, late, late_fields, _ = verify_run(source, LATE, reference, audit, engine, fixed_fields)
        assert fixed['confirmed'] and late['confirmed'] and late['efforts'] == fixed['efforts']
        assert len(late_fields) == len(fixed_fields) == 116
        np.testing.assert_array_equal(late_fields[:-1], fixed_fields[:-1])
        np.testing.assert_array_equal(late_fields[:, :2], fixed_fields[:, :2])
        corrections = np.loadtxt(late_case / 'TestMaterialCertificate.csv', delimiter=',', ndmin=2)
        active = corrections[corrections[:, 15] == 0]
        reuse = np.loadtxt(late_case / 'TestMaterialBoundReuse.csv', delimiter=',', ndmin=2)
        assert reuse.shape == (len(active), 10)
        np.testing.assert_array_equal(reuse[:, 1], active[:, 3])
        np.testing.assert_array_equal(reuse[:, 4], active[:, 9])
        assert np.all(reuse[:, 3] <= reuse[:, 2])
        print(f'Повторно решено {int(sum(reuse[:, 3]))} из {int(sum(reuse[:, 2]))} финальных проб. '
              f'Холодная контрольная ветвь {fixed["seconds"]:.3f} с.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с опытным прогоном.')
    main(parser.parse_args().source)
