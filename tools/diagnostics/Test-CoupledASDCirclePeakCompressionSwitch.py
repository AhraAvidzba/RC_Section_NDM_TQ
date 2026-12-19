"""ДЛЯ ТЕСТОВ. Сверяет самостоятельно найденную нижнюю опору пика и смену ветви бетона."""

import argparse
import csv
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


ADJOINT = run_path(str(Path(__file__).with_name('Test-CoupledASDCircleAdjointVariation.py')))
MATERIAL = run_path(str(Path(__file__).with_name('Test-CoupledASDCircleMaterialPolish.py')))
GUIDE, NATIVE, CASE = (MATERIAL[key] for key in ('GUIDE', 'NATIVE', 'CASE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardCirclePeakCompressionSwitch20261219.zip')
LOCAL = 'Circle49PeakCompressionSwitchNative20261219'
RANKED = 'Circle49PeakCompressionSwitchRankedB20261219'
COLD = 'Circle49PeakCompressionSwitchCold20261219'


def verify_support(engine, source, name, reference, audit, prefix):
    """Проверяет оба поля на общей принятой истории и сверяет расчётную опору Excel."""
    case, outcome, fields, material = MATERIAL['read_excel'](source, name, reference, audit)
    assert outcome['confirmed'] and len(fields) == 116
    np.testing.assert_array_equal(fields[:-1], prefix)
    assert .994 < material[-1][0] < .995
    assert not (case.parents[1] / 'docs/regression/PeakSupportWitness.bin').exists()
    scripts = (case.parents[1] / 'src/CCoupledFieldPeakSearch.cls').read_text(encoding='utf-8-sig')
    assert 'TestRefinePeakCompressionSwitch(' in scripts and 'TestCheckRecordedPeakSupport branch' not in scripts
    with (case / 'TestMaterialPeakSupport.csv').open(encoding='ascii', newline='') as stream:
        rows = list(csv.reader(stream))
    assert rows[-1][4] == '1' and all(row[4] == '0' for row in rows[:-1])
    index, revised, corrected = ADJOINT['read_proof'](case / 'TestVerifiedPeakSupport.bin')
    assert int(rows[-1][0]) == index and revised == fields[index - 1, 1]
    np.testing.assert_allclose(float(rows[-1][2]), revised, rtol=0., atol=1.e-11)
    proof = float(rows[-1][3])
    target = revised - .98 * outcome['factor']
    assert .0 < proof <= target
    np.testing.assert_allclose(float(rows[-1][5]), outcome['seconds'], rtol=0., atol=.02)
    data = np.loadtxt(case / 'TestPeakCompressionSwitch.csv', delimiter=',', ndmin=2)
    assert data.shape[1] == 8
    selected = data[-1]
    assert selected[1] >= 1. and selected[2] > 0. and selected[4] > 0.
    np.testing.assert_allclose(selected[[0, 7]], [revised, proof], rtol=0., atol=1.e-9)

    _, *inputs = engine['A']['PAIR']['load_states'](case, reference, index - 1)
    model = engine['T']['model'](inputs)
    initial = model.coordinates(fields[index - 1, 2:], revised)
    point = model.coordinates(corrected, revised)
    move = point[:model.n] - initial[:model.n]
    width = np.linalg.norm(initial[:model.n])
    assert abs(model.b.axis @ move) <= .0001 * width and np.linalg.norm(move) <= .151 * width
    before = model.evaluate(initial)[3]
    after = model.evaluate(point)[3]
    state = engine['A']['inspect'](model, point)
    assert ADJOINT['maximum_use'](state) <= 1.
    value = sum(ADJOINT['SENSITIVITY'](model, point)[4])
    assert value <= target
    # Две реализации используют независимо восстановленные метрики фазовой плоскости.
    np.testing.assert_allclose(value, proof, rtol=1.e-3, atol=1.e-5)
    station = int(selected[6]) + 1
    probe_index = station * model.s.nc + int(selected[5]) - 1
    retained = model.dense.state[2][1, station, int(selected[5]) - 1] / model.dense.limit
    drive = engine['K']['compression_drive']
    forward = drive(model.dense, before, np.array([probe_index]))[0] - retained
    backward = drive(model.dense, after, np.array([probe_index]))[0] - retained
    assert forward * backward < 0.

    if name != LOCAL:
        ranked = np.loadtxt(case / 'TestPeakSupportRank.csv', delimiter=',', ndmin=2)
        assert np.all(np.diff(ranked[:, 2]) >= 0.)
        assert int(ranked[0, 1]) in [int(row[0]) for row in rows] or ranked[0, 2] <= 1.
    if name == COLD:
        branch = (case.parents[1] / 'src/CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
        assert 'TestLoadCondensedPrefix' not in branch and 'TestVerifyMaterialWitness' not in branch
        score = MATERIAL['PROBE']['terminal_score'](case, reference, engine, fields)
        assert .018 <= score['ratio'] <= .02
    print(f'{name}. λmax = {outcome["factor"]:.9f}, опора {index}, неопределённость {value:.9f}, '
          f'нижняя граница {revised - proof:.9f}, расчёт {outcome["seconds"]:.3f} с.')


def main(source=None, skip_cold=False):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, MATERIAL['PROBE']['ARCHIVE'])
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        _, _, _, _, prefix = MATERIAL['setup'](root, engine, MATERIAL['PROBE']['SHORT'], 116)
        for name in (LOCAL, RANKED) if skip_cold else (LOCAL, RANKED, COLD):
            verify_support(engine, source, name, reference, audit, prefix)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с исходными прогонами.')
    parser.add_argument('--skip-cold', action='store_true', help='Проверить два опыта с принятой исходной историей.')
    args = parser.parse_args()
    main(args.source, args.skip_cold)
