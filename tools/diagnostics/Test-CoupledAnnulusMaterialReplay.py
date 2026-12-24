"""ДЛЯ ТЕСТОВ. Пересобирает шесть усилий кольца материалом OpenSees ASDConcrete3D."""

import argparse
from csv import DictReader
from hashlib import sha256
import json
import os
from pathlib import Path
from runpy import run_path
from struct import unpack
from zipfile import Path as ArchivePath, ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
FIXTURES = HERE.parents[1] / 'tests' / 'fixtures'
ARCHIVE = FIXTURES / 'CoupledAnnulusQyCutWidth20261220.zip'
QUADRATURE = run_path(str(HERE / 'Test-CoupledHollowQuadrature.py'))
COMPONENTS = ('N', 'Mx', 'My', 'T', 'Qx', 'Qy')


def verify_material(archive, recorded):
    folder = ArchivePath(archive) / 'MaterialReplay'
    proof = json.loads((folder / 'NativeRun.json').read_bytes())
    assert proof['ReadOnly'] and proof['ExportWorksheetMaterialReplay']
    assert proof['ReplayInputSHA256'] == sha256(recorded).hexdigest().upper()
    rows = list(DictReader((folder / 'TestRecordedWorksheetFields.tsv').read_text(encoding='ascii').splitlines(), delimiter='\t'))
    material, limit = QUADRATURE['read_material'](folder / 'TestHollowMaterial.bin')
    grid = QUADRATURE['read_grid'](folder / 'TestHollowGrid100.bin')
    area, length = unpack('<2d', (folder / 'TestWorksheetForceScales.bin').read_bytes())
    concrete_count, center, target_actual, points, steel, strains = grid
    assert (points[:concrete_count, 2] > 0).sum() == 100
    assert limit == .0035 and np.count_nonzero(steel['hoop'] == 0) == 16
    assert len(strains) == len(rows) and area > 0 and length > 0
    np.testing.assert_allclose(center, [0., 0.], atol=1.e-10, rtol=0.)
    scales = area * np.array([1., length, length, length, 1., 1.])
    witness = QUADRATURE['replay'](grid, material, limit, scales)
    actual = np.array([[float(row[key]) for key in COMPONENTS] for row in rows])
    forces = np.array([step['force'] for step in witness['history']])
    np.testing.assert_allclose(target_actual[:, 1], actual[-1], rtol=1.e-12)
    largest_force_difference = float(np.max(np.abs((forces - actual) / scales)))
    compression = witness['terminal']['concrete']['use']
    vba_compression = float(rows[-1]['material'])
    assert largest_force_difference < 1.e-7
    assert int(rows[-1]['kind']) == 2 and abs(compression - vba_compression) < 1.e-7
    print(f'OpenSees. Полей {len(rows)}, максимум разности усилий {largest_force_difference:.3g} МПа, '
          f'сжатие бетона в последнем поле {compression:.8%}.')


def check_material(law, coordinates):
    """Читает пределы из OpenSees, используя плотную модель только для поиска ведущей точки."""
    trial = law.witness.evaluate(law.basis @ coordinates)
    return check_material_trial(law, trial)


def check_material_trial(law, trial):
    """Сверяет определяющую точку с материалом OpenSees в том же состоянии."""
    measures = trial[-1]
    leader = int(np.argmax(measures[:, 1]))
    native = float(law.witness.native_measures(leader)[1])
    if abs(native - measures[leader, 1]) > 1.e-10:
        # При расхождении вспомогательного прогноза проверяем все уже рассчитанные точки OpenSees.
        return law.material.criteria()
    return dict(concrete=native / law.witness.limit, **law.material.steel_criteria())


def replay_exact_fields(witness, section, material, limit, fields, offset, direction, *, label, resultants=None):
    """Проверяет принятую ветвь произвольного сечения с исходными тензорами и реакциями."""
    # Повтор заданных тензоров читает напряжения и историю, без численной касательной.
    law = witness['Equilibrium'](section, material, limit, direction, numerical_tangent=False)
    law.witness = witness['CompressionWitness'](witness['OPS'], section, material, limit)
    checks = []
    previous = previous_step = None
    try:
        for index, (fraction, factor, *values) in enumerate(fields, 1):
            field = np.array(values)
            coordinates = law.coordinates(field)
            target = fraction * offset + factor * direction
            strains = section.b @ field
            stress = law.material.response(strains)
            # Сверяем реакции из полного поля VBA. Подстановка новых реакций из МНК меняет максимум строк.
            weak = section.g @ field - section.l @ target + np.einsum('pcd,pc->d', section.w, stress[1])
            station_gradient = (stress[2] - stress[0]) / (2. * witness['HALF_STATION'])
            weak += np.einsum('pcd,pc->d', section.v, station_gradient)
            forces = np.einsum('npc,pc->n', section.integrate, stress[1])
            tolerance = witness['tolerance'](target, section)
            weak_ratio = float(np.max(np.abs(weak * section.row_scale))) / tolerance
            force_ratio = float(np.max(np.abs((forces - target) / section.scale))) / tolerance
            ratio = max(weak_ratio, force_ratio)
            assert 0. <= ratio <= 1., (label, index, ratio)
            concrete_strains = strains[:, :section.nc].reshape(-1, 6)
            trial = law.witness.model.evaluate_strain(concrete_strains)
            measures = check_material_trial(law, trial)
            assert 0. <= max(measures.values()) <= 1., (label, index, measures)
            item = dict(index=index, factor=factor, ratio=ratio, weak_ratio=weak_ratio,
                        force_ratio=force_ratio, material=measures)
            if resultants is not None:
                item['resultants'] = resultants(law, forces, target)
            if previous is not None:
                step = coordinates - previous
                item['movement'] = float(law.norm(step))
                if previous_step is not None:
                    norm = law.norm(step) * law.norm(previous_step)
                    if norm > 0.:
                        item['cosine'] = float(previous_step @ law.metric @ step) / norm
                previous_step = step
            previous = coordinates
            # В историю OpenSees передаём те же тензоры, по которым проверили равновесие.
            law.material.response(strains, accept=True)
            law.witness.commit(trial)
            checks.append(item)
    finally:
        witness['OPS'].wipe()
    return checks


def replay_branches(archive, *, cold_start=False, isolated=False, masked=False, zero_boundary=False,
                    recorded_replay=False, include_resultants=False):
    """Пересчитывает принятые поля VBA и проверяет исходные уравнения OpenSees."""
    continuation = run_path(str(HERE / 'Run-CoupledAnnulusExternalContinuation.py'))
    split_resultants = None
    if include_resultants:
        split_resultants = run_path(str(HERE / 'Audit-CoupledAnnulusPeakSupport.py'))['split_resultants']
    witness = continuation['OPERATORS']['test_operators']()
    with ZipFile(FIXTURES / 'CoupledAnnulusQyColdLateMaterial20261220.zip') as cold, \
            ZipFile(FIXTURES / 'CoupledAnnulusQyEarlySecant20261220.zip') as operators, \
            ZipFile(FIXTURES / 'CoupledAnnulusQyColdWindowCertificate20261220.zip') as higher, \
            ZipFile(continuation['REFERENCE']) as reference:
        material_data = ArchivePath(cold) / 'MaterialReplay'
        grid = witness['DATA']['read_grid'](material_data / 'TestHollowGrid100.bin')
        material, limit = witness['DATA']['read_material'](material_data / 'TestHollowMaterial.bin')
        equations = ArchivePath(operators) / 'MaterialReplay/TestHollowEquations.bin'
        section = witness['REBALANCE']['Operator'](equations, grid)
        read_states = continuation['REPLAY']['read_states']
        anchors = (read_states(cold.read('Cold/TestAcceptedBranch.bin')),
                   read_states(higher.read('Higher/TestReplayInput.bin')))
        inputs = json.loads(reference.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
    fixed_loads, variable_loads = continuation['load_path'](inputs, grid[1])
    resultants = None
    if split_resultants is not None:
        def resultants(law, forces, target):
            """Возвращает вклады бетона и двух видов арматуры в усилия кольца."""
            return split_resultants(law, witness, grid[4], forces, target)
    results = {}
    witness['OPS'].logFile(os.devnull, '-noEcho')
    branch_file = 'TestAcceptedBranch.bin' if cold_start else 'TestFollowedWorksheetBranch.bin'
    read_recorded = zero_boundary or recorded_replay
    if read_recorded:
        branch_file = 'TestReplayInput.bin'
    for member in archive.namelist():
        if not member.endswith('/' + branch_file):
            continue
        name = member.split('/', 1)[0]
        recorded_table = f'{name}/TestRecordedWorksheetFields.tsv'
        if read_recorded and recorded_table not in archive.namelist():
            continue
        passport = json.loads(archive.read(f'{name}/NativeRun.json'))
        path = passport['WorksheetPath']
        if cold_start and not (isolated or masked) and path['Mask'] != 32:
            continue  # Пакет может также содержать самостоятельные контрольные траектории.
        continued = not (cold_start or read_recorded)
        assert passport['ReadOnly'] and passport.get('FollowRecordedWorksheet', False) == continued
        offset, direction = fixed_loads, variable_loads
        if isolated:
            offset, direction = continuation['isolated_load_path'](passport, grid[1])
        elif masked:
            offset, direction = continuation['masked_load_path'](passport, inputs, grid[1], follow_recorded=continued)
        else:
            assert path['Mask'] == 32 and path['Flags'] == [0., 0., 0., 0., 0., 1.]
            assert path['Loads'] == [-100., -8., 3., 1., 12., -9.]
        payload = archive.read(member)
        fields = read_states(payload)
        if read_recorded:
            assert passport['ReplayInputSHA256'] == sha256(payload).hexdigest().upper()
            recorded = list(DictReader(archive.read(recorded_table).decode('ascii').splitlines(), delimiter='\t'))
            assert len(recorded) == len(fields)
            if zero_boundary:
                assert fields[-1][:2] == (1., 0.)
            np.testing.assert_allclose([float(row['factor']) for row in recorded],
                                       [field[1] for field in fields], atol=1.e-14, rtol=1.e-13)
            assert all(0. <= float(row['equilibrium']) <= 1. for row in recorded)
        elif cold_start:
            if isolated or masked:
                assert 0. <= fields[0][1] < 1. and fields[0][0] == fields[0][1]
                design = next(i for i, row in enumerate(fields) if row[:2] == (1., 1.))
                assert all(fraction == factor for fraction, factor, *_ in fields[:design])
                assert all(fraction == 1. for fraction, *_ in fields[design:])
            else:
                assert fields[0] == anchors[0][0]
        else:
            seed_payload = archive.read(f'{name}/TestReplayInput.bin')
            assert passport['ReplayInputSHA256'] == sha256(seed_payload).hexdigest().upper()
            seed = read_states(seed_payload)
            if masked:
                assert seed[-1][0] == 1. and len(fields) >= len(seed)
            else:
                assert any(seed[:len(anchor)] == anchor for anchor in anchors)
            assert fields[:len(seed)] == seed
        checks = replay_exact_fields(witness, section, material, limit, fields, offset, direction,
                                    label=name, resultants=resultants)
        if read_recorded:
            final = checks[-1]
            # Спектральная мера VBA и OpenSees сравнивается с учётом округления после повтора истории.
            np.testing.assert_allclose(max(final['material'].values()), float(recorded[-1]['material']), rtol=1.e-10)
            steel_use = max(final['material']['longitudinal'], final['material']['hoop'])
            np.testing.assert_allclose(steel_use, float(recorded[-1]['steel']), rtol=1.e-12)
            np.testing.assert_allclose(final['ratio'], float(recorded[-1]['equilibrium']), rtol=1.e-5)
        results[name] = checks
        print(f'{name}. Полей {len(fields)}, наибольшая невязка {max(item["ratio"] for item in checks):.6%} допуска.')
    assert results
    return results


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--archive', type=Path, default=ARCHIVE)
    branches = parser.add_mutually_exclusive_group()
    branches.add_argument('--continuation-archive', type=Path)
    branches.add_argument('--cold-archive', type=Path, help='Архив с холодными расчётами кольца по маске Qy.')
    branches.add_argument('--isolated-archive', type=Path, help='Архив кольца с одиночными усилиями без эксцентриситета.')
    branches.add_argument('--masked-cold-archive', type=Path,
                          help='Архив холодных расчётов на исходных усилиях кольца с произвольной маской.')
    branches.add_argument('--masked-continuation-archive', type=Path,
                          help='Архив продолжений произвольной маски от сохранённых полей кольца.')
    branches.add_argument('--masked-zero-boundary-archive', type=Path,
                          help='Архив повтора OpenSees и VBA до нулевой переменной нагрузки.')
    branches.add_argument('--masked-recorded-replay-archive', type=Path,
                          help='Архив повторного чтения заданной истории в VBA и OpenSees.')
    parser.add_argument('--continuation-report', type=Path)
    parser.add_argument('--material-resultants', action='store_true',
                        help='Добавляет в протокол вклады бетона, продольной арматуры и хомутов в усилия.')
    args = parser.parse_args()
    continuation_archive = args.continuation_archive or args.masked_continuation_archive
    recorded_archive = args.masked_zero_boundary_archive or args.masked_recorded_replay_archive
    branch_archive = (continuation_archive or args.cold_archive or args.isolated_archive
                      or args.masked_cold_archive or recorded_archive)
    if args.continuation_report and not branch_archive:
        parser.error('Для протокола укажите архив расчётных ветвей.')
    if args.material_resultants and not args.continuation_report:
        parser.error('Для сохранения вкладов материалов укажите путь протокола.')
    if branch_archive:
        with ZipFile(branch_archive) as evidence:
            zero_boundary = bool(args.masked_zero_boundary_archive)
            result = replay_branches(evidence, cold_start=not (continuation_archive or recorded_archive),
                                     isolated=bool(args.isolated_archive), zero_boundary=zero_boundary, recorded_replay=bool(recorded_archive),
                                     masked=bool(args.masked_cold_archive or args.masked_continuation_archive or recorded_archive),
                                     include_resultants=args.material_resultants)
        if args.continuation_report:
            args.continuation_report.write_text(json.dumps(result, indent=2, allow_nan=False) + '\n', encoding='utf-8')
        return
    with ZipFile(args.archive) as archive:
        verify_material(archive, archive.read('Cold/TestAcceptedBranch.bin'))


if __name__ == '__main__':
    main()
