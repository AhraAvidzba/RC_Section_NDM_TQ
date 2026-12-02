"""ДЛЯ ТЕСТОВ. Сверяет в Excel две стороны предельной деформации хомута на одной принятой истории."""

import argparse
import hashlib
import json
from pathlib import Path
import shutil
from runpy import run_path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

import numpy as np


HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
REPORTS = ROOT / 'docs/reports'
EXTERNAL = REPORTS / 'Coupled6DPositiveBranchMaterial83_2026-12-01.json'
ARCHIVE = REPORTS / 'evidence/Coupled6DQuadrature_2026-11-28/ValidatedPeakAndDispatch'
LAB = Path('D:/CodexScratch/RC_Section_NDM_TQ/Native1948ASDMaterialBracket_20261201_Trial03')
BOOK = Path('docs/regression/Diagnostic.xlsm')
SOURCE = LAB.parent / 'Gate1946ASDValidatedPeak_20261201'
MODULE = 'modTestSelectableMaterialCore'
HELPERS = run_path(str(HERE / 'Check-CoupledPublishedRebuild.py'))
sha = HELPERS['sha']
packet = HELPERS['archived_function']('TestFixedProjectionVBA.py', 'TestReadPacket', ARCHIVE)
pack = HELPERS['archived_function']('TestFixedProjectionVBA.py', 'TestPack', ARCHIVE)


def save(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + '\n', encoding='utf-8-sig')


def stage():
    """Готовит четыре входа на идентичной истории. Секущие прогнозы используют только два последних принятых поля."""
    proof = json.loads(EXTERNAL.read_bytes())
    plan = json.loads((SOURCE / 'Plan.json').read_bytes())
    assert sha(SOURCE / BOOK) == plan['source_book_sha256'] == proof['workbook']['sha256']
    original = SOURCE / 'NMTQFirstPeak'
    assert sha(original / 'Native/MainCapacity.Operators.csv') == proof['operators']['sha256']
    inputs = next(c['inputs'] for c in plan['cases'] if c['folder'] == original.name)
    assert inputs == {p.name: sha(p) for p in (original / 'Input').iterdir()}
    snapshot = EXTERNAL.with_suffix('.npz')
    assert sha(snapshot) == '7103C9304699AEA0B76DE39EAC04BDF5AC6913D379F8390627A4CBB0599C5E9E'
    native = packet(original / 'Native/MainCapacityHistory.bin', b'NDMMAINHIST00003')
    with np.load(snapshot, allow_pickle=False) as data:
        history, factors = data['history'], data['history_lambda']
        assert history.shape == (83, 60) and factors.shape == (83,)
        assert np.array_equal(data['history_states'], np.column_stack((history, factors)))
        assert not np.any(native[1]) and np.array_equal(native[2], [-500000, -50e6, 15e6, 5e6, 1e5, -8e4])
        assert len(native[0]) >= 8 and list(native[0][:3]) == [60, 309, 289]
        original_prefix = np.asarray(native[5::2])
        assert np.array_equal(original_prefix[:12], history[:12])
        records = [native[0], native[1], native[2], [len(history)]]
        for field, factor in zip(history, factors, strict=True):
            records.extend(([1, factor], field))
        shared = pack(b'NDMMAINHIST00003', records)
        tasks = {}
        for side in ('admissible', 'exceeded'):
            key = 'material_' + side
            row, witness = data[key + '_row'], data[key + '_state']
            target = float(data[key + '_target'].item())
            prev, current = [sum(map(float, row * f)) for f in history[-2:]]
            assert prev < current < target and not row[56:].any()
            secant = data['history_states'][-1] + (target - current) / (current - prev) * (
                data['history_states'][-1] - data['history_states'][-2])
            for name, seed in (('Witness', witness), ('Secant', secant)):
                controls = [target, seed[-1], .1, 30, current, prev, target-current, 1]
                tasks[side.capitalize() + name] = pack(b'NDMEXACTTASK0001',
                    [controls, row, seed[:-1], history[-1], history[-2]])

    LAB.mkdir(exist_ok=False)
    for sub in ('Temp', 'tests', 'src', 'docs/regression', 'workbook/output'):
        (LAB / sub).mkdir(parents=True)
    shutil.copyfile(SOURCE / BOOK, LAB / BOOK)
    shutil.copyfile(SOURCE / BOOK, LAB / 'workbook/output/RC_Section_NDM.xlsm')
    shutil.copytree(SOURCE / 'tools', LAB / 'tools', ignore=shutil.ignore_patterns('__pycache__'))
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), LAB / 'Guard-IsolatedOffice.ps1')
    shutil.copyfile(SOURCE / 'Run-TestASDCleanParityCases.ps1', LAB / 'Run-TestASDCleanParityCases.ps1')
    # Читающий наблюдатель выводит фактические показатели всех трёх станций до сброса решённой пробы.
    mod_path = Path('tests') / (MODULE + '.bas')
    module = (SOURCE / mod_path).read_text('utf-8-sig')
    line = '        valid = valid And actualAdvance > 0# And distance <= 3# * actualAdvance And materialUse <= 1#'
    assert module.count(line) == 1
    observation = """        Dim testMaterial As Double, testSteel As Double, testPoint As Long, testKind As Long
        Dim testInfo As Variant, testRow() As Double, testField() As Double, testMatrix() As Double, testResidual() As Double, testPrefix() As Double
        Dim testStation As Long, testIndex As Long, testValue As Double, testProjection() As Double, testStrain(1 To 3) As Double
        solver.TestSpatialMaterialUtilization testMaterial, testSteel, testPoint, testKind
        solver.TestCopyControlledLinearization 0.000001, 0#, testInfo, testRow, testField, testMatrix, testResidual, testPrefix
        For testStation = -1 To 1
            operators.CopySteelStrainProjection testPoint, testProjection, testStation * 0.001
            testValue = 0#
            For testIndex = 1 To UBound(testProjection)
                testValue = testValue + testProjection(testIndex) * trial(testIndex)
            Next testIndex
            testStrain(testStation + 2) = testValue
        Next testStation
        handle = FreeFile: Open folder & "\\Native\\MaterialBoundary.bin" For Binary Access Write As #handle
        magic = "NDMMATBRACKET001": Put #handle, , magic
        TestWriteVector handle, Array(testMaterial, testSteel, testPoint, testKind, testStrain(1), testStrain(2), testStrain(3))
        TestWriteVector handle, testInfo: TestWriteVector handle, testResidual
        TestWriteVector handle, testRow: TestWriteVector handle, testField: TestWriteVector handle, testPrefix
        Close #handle: handle = 0"""
    (LAB / mod_path).write_text(module.replace(line, line + '\n' + observation), encoding='utf-8-sig', newline='\r\n')
    entries = []
    for name, task in tasks.items():
        target = LAB / name / 'Input'
        shutil.copytree(original / 'Input', target)
        (LAB / name / 'Native').mkdir()
        (target / 'SelectedHistory.bin').write_bytes(shared)
        (target / 'ExactArcTask.bin').write_bytes(task)
        entries.append(dict(folder=name, kind='FixedPhysicalHistory', macro=MODULE + '.TestRunExactArcTask',
                            inputs={p.name: sha(p) for p in target.iterdir()}, maximum_seconds=120))
    compiler = (SOURCE / 'Compile-TestASDAutoRuntime.ps1').read_text('utf-8-sig')
    before = "-ModuleNames @('CCoupledDeformationContinuation','CStrengthResult')"
    assert compiler.count(before) == 1
    (LAB / 'Compile.ps1').write_text(compiler.replace(before, "-ModuleNames @('modTestSelectableMaterialCore')"),
                                     encoding='utf-8-sig', newline='\r\n')
    save(LAB / 'ParentCodeUpdate.json', dict(WorkbookSHA256=sha(SOURCE / BOOK)))
    save(LAB / 'PlanTemplate.json', dict(cases=entries, shared_history_length=len(history),
        shared_history_sha256=hashlib.sha256(shared).hexdigest().upper(), cold_start=False))
    save(LAB / 'Preparation.json', dict(inputs={p.relative_to(LAB).as_posix(): sha(p) for p in LAB.rglob('*') if p.is_file()}))
    print(LAB)


def arm():
    """Сверяет нативную компиляцию наблюдателя и исполняемые модули до запуска четырёх проб."""
    update = json.loads((LAB / 'docs/regression/CodeUpdate.json').read_bytes())
    assert update['Compiled'] and update['Modules'] == [MODULE] and update['WorkbookSHA256'] == sha(LAB / BOOK)
    decoder, body, read = HELPERS['archived_function']('Inspect-TestResolutionVBA.py', 'TestHelpers')(ROOT)
    canonical = HELPERS['archived_function']('Inspect-TestASDSourceMerge.py', 'TestCanonicalVBANumbers')
    def components(path):
        with ZipFile(path) as book:
            return read(decoder['TestContainer'](book.read('xl/vbaProject.bin')))[1]
    original, instrumented = components(SOURCE / BOOK), components(LAB / BOOK)
    assert original.keys() == instrumented.keys()
    changed = []
    for name in original:
        if original[name] == instrumented[name]:
            continue
        if 'option explicit' not in original[name].lower() or canonical(body(original[name], name)[0]) != canonical(body(instrumented[name], name)[0]):
            changed.append(name)
    assert changed == [MODULE], changed
    plan = json.loads((LAB / 'PlanTemplate.json').read_bytes())
    plan.update(source_book_sha256=sha(LAB / BOOK), other_compiled_components_unchanged=len(original) - 1)
    save(LAB / 'Plan.json', plan)


def report():
    """Сверяет все 83 поля до пробы, четыре группы невязок, критический стержень и знак пересечения границы."""
    completed = json.loads((LAB / 'ProcessClosure.json').read_bytes())
    assert completed['Stage'] == 'TERMINAL' and completed['AllOwnExcelAbsent']
    plan = json.loads((LAB / 'Plan.json').read_bytes())
    assert len(completed['Completed']) == len(plan['cases'])
    external = json.loads(EXTERNAL.read_bytes())
    ref = external['summary']
    case = SOURCE / 'NMTQFirstPeak'
    assert sha(case / 'Native/MainCapacity.Operators.csv') == external['operators']['sha256']
    sparse = json.loads((REPORTS / 'Coupled6DPeakDispatchSparse_2026-12-01.json').read_bytes())
    scales = np.asarray(sparse['Qx225FirstPeak']['resultant_scales_mm2_mm3'])
    assert sha(SOURCE / 'Qx225FirstPeak/Native/MainCapacity.Operators.csv') == external['operators']['sha256']
    results = {}
    with np.load(EXTERNAL.with_suffix('.npz'), allow_pickle=False) as fields:
        for case_closure in completed['Completed']:
            name = case_closure['Case']
            lower = name.startswith('Admissible')
            key = 'material_admissible' if lower else 'material_exceeded'
            directory = LAB / name / 'Native'
            entry = results[name] = dict(closed=case_closure['OwnExcelAbsent'], status=case_closure['Status'],
                external_witness_used=name.endswith('Witness'), harness_seconds=case_closure['HarnessSeconds'])
            if not (directory / 'ExactArcProbe.bin').is_file():
                continue
            assert sha(directory / 'MainCapacity.Operators.csv') == external['operators']['sha256']
            info, row, seed, trial, forces, offset, direction, header, task = packet(directory / 'ExactArcProbe.bin', b'NDMARCEXACT00001')
            ref_state = fields[key + '_state']
            assert np.array_equal(row, fields[key + '_row']) and not np.any(offset) and info[6] == info[7]
            assert task[0] == ref[key]['coordinate'] and info[8] == task[0] and info[21] == 30
            assert (np.array_equal(seed, ref_state[:-1]) and task[1] == ref_state[-1]) == name.endswith('Witness')
            entry.update(native_solved=bool(info[0]), native_lambda=float(info[2]) if info[0] else None, solver_seconds=float(info[5]),
                         iterations=int(info[14]), invariant_history_revision=int(info[6]), target=float(task[0]))
            if not info[0]:
                details = (directory / 'ExactArcResult.txt').read_text('utf-8-sig')
                entry['native_stop_details'] = details.splitlines()[-1]
                continue
            use, numbers, residual, native_row, field, prefix = packet(directory / 'MaterialBoundary.bin', b'NDMMATBRACKET001')
            assert np.array_equal(prefix.reshape(-1, 60), fields['history'])
            assert np.array_equal(native_row, row) and np.array_equal(trial, field) and int(numbers[-1]) == 83
            assert len(residual) == 61 and int(numbers[1]) == 57 and numbers[2] == 30000 and numbers[3] == info[2]
            target_forces = offset + info[2] * direction
            errors = dict(weak=float(max(abs(residual[:56]))), gauges=float(max(abs(residual[56:60])) * numbers[2]),
                          resultants=float(max(abs(forces-target_forces)/scales)), control=float(abs(residual[-1])))
            station = int(np.argmax(abs(use[4:7]))) - 1
            strain = float(use[5 + station])
            assert abs(float(use[1]) - abs(strain)/ref[key]['limit']) < 1.e-10
            entry.update(native_forces=forces.tolist(), prescribed_forces=target_forces.tolist(), errors_MPa=errors,
                         strict_equilibrium=max(errors.values()) <= 1.e-6, global_steel_point=int(use[2]), material_kind=int(use[3]),
                         governing_station=station, all_station_strains=use[4:7].tolist(), tensile_strain=strain,
                         equally_governing_stations=[i-1 for i,value in enumerate(use[4:7]) if value == strain],
                         material_use=float(use[0]), steel_use=float(use[1]), numerical_locality=bool(info[10]>0 and info[11]>0 and info[10]<=3*info[18]),
                         lambda_difference_vs_reference=float(info[2]-ref_state[-1]),
                         strain_difference_vs_reference=strain-ref[key]['steel_strain'],
                         same_material_side=bool(use[1]<=1)==lower, external_strain=ref[key]['steel_strain'])
            entry['comparison_lambda_tolerance'] = ref['permitted_load_difference']
            entry['verified'] = (entry['strict_equilibrium'] and entry['numerical_locality'] and entry['same_material_side']
                                 and entry['global_steel_point'] == ref[key]['full_operator_point_1based']
                                 and station == ref[key]['station_index'] and abs(entry['lambda_difference_vs_reference']) <= ref['permitted_load_difference'])
    modes = {mode:all(results[k].get('verified') is True for k in ('Admissible'+mode, 'Exceeded'+mode))
             for mode in ('Witness','Secant')}
    native_report = dict(case='NMTQ225, ASD, lambda*All6', public_source_evidence='Coupled6DPublicComments_2026-12-01.json',
                         tested_workbook_sha256=plan['source_book_sha256'], observer_only_edit=True,
                         history_length=83, cold_search=False, six_force_scales=scales.tolist(), cases=results,
                         certified_both_sides=modes, source_peak=external['retained_cold_peak'],
                         independent_event=EXTERNAL.name, independent_report_sha256=sha(EXTERNAL),
                         independent_archive_sha256=sha(EXTERNAL.with_suffix('.npz')), closures=completed)
    evidence = ARCHIVE.parent / 'NativeMaterialBracket83/Probes.zip'
    evidence.parent.mkdir(parents=True, exist_ok=True)
    files = [LAB / rel for rel in ('Plan.json','ParentCodeUpdate.json','ProcessClosure.json','CompileVariableOrder.log',
             'CompileVariableOrderClosure.json','docs/regression/CodeUpdate.json','tests/' + MODULE + '.bas')]
    # Принятая история одинакова в четырёх пробах. Полные исходные операторы уже закреплены во внешнем отчёте.
    history = LAB / 'AdmissibleWitness/Input/SelectedHistory.bin'
    assert sha(history) == plan['shared_history_sha256']
    files.append(history)
    for spec in plan['cases']:
        directory = LAB / spec['folder']
        assert sha(directory / 'Input/SelectedHistory.bin') == sha(history)
        files.append(directory / 'Input/ExactArcTask.bin')
        files.extend(p for p in (directory / 'Native').iterdir() if p.suffix in ('.bin', '.json', '.txt'))
    records = {p.relative_to(LAB).as_posix():p for p in files}
    if not evidence.exists():
        with ZipFile(evidence, 'x') as out:
            for name, path in sorted(records.items()):
                out.writestr(ZipInfo(name), path.read_bytes(), compress_type=ZIP_DEFLATED)
    with ZipFile(evidence) as saved:
        assert saved.testzip() is None and set(saved.namelist()) == records.keys()
        assert all(saved.read(k) == p.read_bytes() for k,p in records.items())
    native_report.update(raw_archive=evidence.relative_to(ROOT).as_posix(), raw_archive_sha256=sha(evidence))
    save(REPORTS / 'Coupled6DNativeMaterialBracket83_2026-12-01.json', native_report)
    print(json.dumps({'cases':{k:[r.get('native_lambda'),r.get('tensile_strain'),r.get('strict_equilibrium')]
                               for k,r in results.items()}, 'certified':modes}))


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action', choices=('stage', 'arm', 'report'))
    args = parser.parse_args()
    {'stage': stage, 'arm': arm, 'report': report}[args.action]()
