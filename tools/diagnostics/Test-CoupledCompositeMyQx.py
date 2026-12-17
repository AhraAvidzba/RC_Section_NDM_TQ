"""ДЛЯ ТЕСТОВ. Проверяет, допускает ли история составного сечения продолжение после остановки VBA."""

import argparse
from hashlib import sha256
import json
import os
from pathlib import Path
from runpy import run_path
import struct
from tempfile import TemporaryDirectory
from zipfile import Path as ArchivePath, ZipFile, ZIP_DEFLATED

import numpy as np
from scipy.optimize import root


FIXTURES = Path(__file__).resolve().parents[2] / 'tests' / 'fixtures'
SOURCE = FIXTURES / 'CoupledASDHollowQyCold_20261217.zip'
CASE = FIXTURES / 'CoupledASDCompositeMyQx_20261217.zip'
QA = run_path(str(Path(__file__).with_name('Test-CoupledMaterialEquilibrium.py')))
MATRIX = QA['QA']


def test_pack(before, trace, solver, output):
    """Записывает протоколы и числа двух сборок, исключая тестовые книги."""
    build = MATRIX['read'](output / 'Private/docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged']
    with ZipFile(CASE, 'w', ZIP_DEFLATED, compresslevel=9) as z:
        MATRIX['write_record'](z, 'Build.json', build)
        z.write(before / 'MyQx/InputToResults.json', 'Full.json')
        z.write(before / 'MyQx/TestBranchFields.bin', 'TestBranchFields.bin')
        z.write(output / 'peak-20/TestHollowGrid100.bin', 'TestHollowGrid100.bin')
        z.write(output / 'full-20/TestHollowEquations.bin', 'TestHollowEquations.bin')
        z.write(output / 'full-20/TestHollowMaterial.bin', 'TestHollowMaterial.bin')
        for label, src in (('Before', before), ('full-20', trace)):
            z.write(src / 'MyQx/TestStepTrace.txt', label+'/TestStepTrace.txt')
            z.write(src / 'Private/src/CCoupledFieldContinuation.cls', label+'/Diagnostic.cls')
            z.write(src / 'Private/docs/regression/CodeUpdate.json', label+'/DiagnosticBuild.json')
        z.write(trace / 'MyQx/TestBranchFields.bin', 'full-20/TestBranchFields.bin')
        z.write(trace / 'MyQx/InputToResults.json', 'Before/Diagnostic.json')
        for mode in ('full', 'peak'):
            name = mode+'-20'
            previous, current = solver / name, output / name
            saved = QA['test_capture'](current, mode, 20, build)
            MATRIX['write_record'](z, name+'/Readback.json', saved)
            z.write(previous / 'InputToResults.json', 'Before/'+name+'.json')
            for f in (*MATRIX['FILES'], 'InputToResults.json'):
                z.write(current / f, name+'/'+f)
            for f in ('TestHollowGrid100.bin', 'TestHollowMaterial.bin', 'TestHollowEquations.bin'):
                assert (previous / f).read_bytes() == (current / f).read_bytes()
                if mode == 'full':
                    assert (trace / 'MyQx' / f).read_bytes() == (current / f).read_bytes()


def test_output(folder):
    """Проверяет деформации в центрах ячеек и разделяет критерии остановки одной истории."""
    build = MATRIX['read'](folder / 'Build.json')
    inputs = dict(geometry='CompositeRectangles', source_sha256=build['WorkbookSHA256'].lower())
    runs = []
    for mode in ('full', 'peak'):
        name = mode+'-20'
        saved, grid, result = MATRIX['verify_one'](folder/name, inputs, mode, 20, False, CASE)
        row = MATRIX['read'](folder/name/'InputToResults.json')['strength'][2]
        old = MATRIX['read'](folder/'Before'/(name+'.json'))['strength'][2]
        assert row[29] == row[51] == 'OK' and row[37] == row[50] == result['peak']
        assert row[37:44] == old[37:44] and row[44:48] == saved['axial']
        if mode == 'full':
            assert old[45] is None and row[45] > 0. and row[46] is None
            assert saved['criterion']['reason'] == 'material'
        else:
            assert saved['criterion']['reason'] == 'drop'
        runs.append((saved, grid[-1]))
    (full, a), (peak, b) = runs
    assert full['curve'][:len(peak['curve'])] == peak['curve']
    np.testing.assert_array_equal(a[:len(b)], b)
    print('Excel', peak['peak'][1], full['peak'][1], full['axial'])


def test_operators():
    """Повторно использует зафиксированный адаптер OpenSees и сборку слабых уравнений."""
    assert sha256(SOURCE.read_bytes()).hexdigest() == '69274373e6b82b05488e9af36c1c5f81975399ccf42dac196e6a28c8e2e16c50'
    with TemporaryDirectory() as folder, ZipFile(SOURCE) as src:
        witness = 'HollowQyCompressionWitness20261217.py'
        for name in (witness, 'Test-HollowQuadratureRebalance20261217.py', 'Test-HollowQyIndependent20261217.py'):
            (Path(folder) / name).write_bytes(src.read('Source/' + name))
        operators = run_path(str(Path(folder) / 'Test-HollowQyIndependent20261217.py'))
        operators['CompressionWitness'] = run_path(str(Path(folder) / witness))['CompressionWitness']
        return operators


def test_history(folder, operators, completed=False):
    """Сверяет принятую историю с полями быстрого поиска и со всеми уравнениями сечения."""
    raw = json.loads((folder / 'Full.json').read_text(encoding='utf-8-sig'))
    row = raw['strength'][2]
    assert raw['full'] and raw['mask'] == 20 and raw['geometryFixture'] == 'CompositeRectangles'
    assert raw['loadsAtPoint'] == [-100, -8, 3, 1, 12, -9] and raw['offset'] == [15, -20]
    assert raw['actualForcePointCount'] == 100 and raw['compressionLimit'] == .001
    assert row[29] == 'OK' and row[51] == 'TimeOut' and row[37:44] == [None]*7 and row[50] is None
    case = folder / 'full-20' if completed else folder
    grid = operators['DATA']['read_grid'](case / 'TestHollowGrid100.bin')
    sec = operators['REBALANCE']['Operator'](folder / 'TestHollowEquations.bin', grid)
    args, limit = operators['DATA']['read_material'](folder / 'TestHollowMaterial.bin')
    # Вклад эксцентриситета N остаётся в постоянной части, момент от Qx растёт вместе с силой.
    direction = np.array([0., 0., 3.e6, 240000., 12000., 0.])
    offset = np.array([-100000., -6.e6, 1.5e6, 1105000., 12000., -9000.]) - direction
    law = operators['Equilibrium'](sec, args, limit, direction, False)
    operators['OPS'].logFile(os.devnull, '-noEcho')
    fields, loads, usage = [], [], []
    for kind, number, size, factor, fraction, *field in struct.iter_unpack(
            '<3i2d60d', (case / 'TestBranchFields.bin').read_bytes()):
        if kind != 1:
            continue
        assert number == len(fields) + 1 and size == sec.n and np.all(np.isfinite(field))
        assert (number < 12 and fraction == factor and 0 < factor < 1) or (number >= 12 and fraction == 1.)
        target = fraction * offset + factor * direction
        strain = sec.b @ field
        if number <= len(grid[-1]):
            np.testing.assert_allclose(strain, grid[-1][number-1], atol=1.e-14, rtol=0.)
        stress = law.material.response(strain, accept=True)
        weak = (sec.g @ field - sec.l @ target + np.einsum('pcd,pc->d', sec.w, stress[1])
                + np.einsum('pcd,pc->d', sec.v, (stress[2]-stress[0]) / (2*operators['HALF_STATION'])))
        force = np.einsum('npc,pc->n', sec.integrate, stress[1])
        usage.append(max(max(abs(weak*sec.row_scale)), max(abs((force-target)/sec.scale)))
                     / operators['tolerance'](target, sec))
        assert np.isfinite(usage[-1]) and usage[-1] <= 1.
        fields.append(field)
        loads.append(factor)
    assert (len(fields), len(grid[-1])) == ((53, 53) if completed else (45, 32))
    assert loads[11] == 1. and abs(loads[44]-20.37575227088426) < 1.e-10
    if completed:
        saved = json.loads((case / 'Readback.json').read_text(encoding='utf-8-sig'))
        assert saved['criterion']['reason'] == 'material' and saved['criterion']['limit_kind'] == 2
        assert saved['seconds'] <= 240. and abs(max(loads) - saved['peak'][1]) < 1.e-10
        np.testing.assert_allclose(loads, [pair[1] for pair in saved['curve']], atol=1.e-10, rtol=0.)
        use = law.material.criteria()
        assert .99 <= use['concrete'] <= 1. and max(use.values()) <= 1.
        assert abs(use['concrete']-saved['criterion']['utilization']) < 1.e-8
        print('VBA terminal', max(loads), use)
    print('VBA', len(fields), 'shared', len(grid[-1]), 'max equilibrium use', max(usage))
    return law, offset, direction, np.array(fields), np.array(loads)


def test_next(law, offset, direction, fields, loads):
    """Ищет одно новое равновесие, сохраняя принятую историю и меняя только пробные поля."""
    base, previous = (law.coordinates(field) for field in fields[-1:-3:-1])
    delta = base - previous
    length = law.norm(delta)
    phase = law.metric @ delta / length
    # Это воспроизводимая локальная проба вне VBA. Доля шага не меняет настройки расчёта книги.
    step = length / 32.
    scale = 20.
    target = offset + direction*loads[-1]
    tol = law.evaluate(base, target, verify=True)['tolerance']

    def residual(z):
        weak = law.evaluate(z[:-1], offset + (scale*z[-1])*direction)
        return np.r_[weak/tol, (phase @ (z[:-1]-base)-step)/step]

    seed = np.r_[base + delta/32., (loads[-1] + (loads[-1]-loads[-2])/32.)/scale]
    solved = root(residual, seed, method='hybr', options=dict(maxfev=240, xtol=1.e-10, factor=.5))
    factor = scale*solved.x[-1]
    field = solved.x[:-1]
    assert solved.success and np.all(np.isfinite(solved.x)) and factor > loads[-1]
    check = law.evaluate(field, offset + direction*factor, verify=True)
    use = law.criteria(field)
    assert all(0. <= value < 1. for value in use.values())
    assert max(check['weak'], check['force_error']) <= check['tolerance']
    gauge = law.gauge @ (law.basis @ field)
    assert max(abs(gauge))*30000. <= check['tolerance']
    move = law.norm(field-base)
    assert abs(phase @ (field-base) - step) < step*1.e-6 and 0. < move < length
    assert abs(factor-20.47765626665) < 1.e-6
    print('local equilibrium', factor, 'step/previous', move/length, 'cosine', step/move)
    print('equilibrium', check, 'material', use)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--pack', type=Path, nargs=4, metavar=('BEFORE', 'TRACE', 'SOLVER', 'OUTPUT'))
    args = parser.parse_args()
    if args.pack:
        test_pack(*args.pack)
    with ZipFile(CASE) as archive:
        operators = test_operators()
        folder = ArchivePath(archive)
        test_output(folder)
        history = test_history(folder, operators)
        test_next(*history)
        complete = test_history(folder, operators, True)
        np.testing.assert_array_equal(history[-1], complete[-1][:45])
        np.testing.assert_array_equal(history[-2], complete[-2][:45])
