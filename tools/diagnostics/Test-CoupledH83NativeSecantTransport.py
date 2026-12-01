"""ДЛЯ ТЕСТОВ. Переносит численное приближение вдоль проекции, сохраняя физическую историю H83."""

import argparse
import json
import os
from pathlib import Path
from runpy import run_path
import shutil
import subprocess
import time
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

import numpy as np


api = run_path(str(Path(__file__).with_name('Test-CoupledNativeMaterialBracket.py')))
ROOT, OLD, BOOK = api['ROOT'], api['LAB'], api['BOOK']
packet, pack, sha, save = (api[k] for k in ('packet', 'pack', 'sha', 'save'))
LAB = OLD.parent / 'Native1949ASDH83SecantTransport_20261201'
LOW = OLD / 'AdmissibleSecant'
REPORT = ROOT / 'docs/reports/Coupled6DH83NativeSecantTransport_2026-12-01.json'
ARCHIVE = REPORT.with_suffix('.zip')
MACRO = 'modTestSelectableMaterialCore.TestRunExactArcTask'
NATIVE = 'Native/ExactArcProbe.bin'
MAT = 'Native/MaterialBoundary.bin'
HISTORY = 'Input/SelectedHistory.bin'
TASK = 'Input/ExactArcTask.bin'


def read(path):
    return json.loads(path.read_bytes())


def stage():
    """Копирует готовую книгу и стенд. Контрольная сумма нижней пробы привязывает прогноз к фактическому полю VBA."""
    plan = read(OLD / 'Plan.json')
    expected = next(case['inputs'] for case in plan['cases'] if case['folder'] == LOW.name)
    assert sha(OLD / BOOK) == plan['source_book_sha256']
    assert {p.name: sha(p) for p in (LOW / 'Input').iterdir()} == expected
    assert sha(LOW / HISTORY) == plan['shared_history_sha256'] and plan['shared_history_length'] == 83
    LAB.mkdir(exist_ok=False)
    for sub in ('Temp', 'docs/regression'):
        (LAB / sub).mkdir(parents=True)
    shutil.copyfile(OLD / BOOK, LAB / BOOK)
    shutil.copytree(OLD / 'tools', LAB / 'tools', ignore=shutil.ignore_patterns('__pycache__'))
    for name in ('Guard-IsolatedOffice.ps1', 'Run-TestASDCleanParityCases.ps1', 'Preparation.json', 'Plan.json'):
        shutil.copyfile(OLD / name, LAB / ('Source' + name if name.endswith('.json') else name))
    assert sha(LAB / BOOK) == plan['source_book_sha256']
    return plan


def check(folder, history, row, controls, scales, steel_limit):
    """Проверяет решение, все принятые поля, равновесие и три станции в фактически записанных массивах."""
    info, projection, seed, trial, forces, offset, direction, header, task = packet(folder / NATIVE, b'NDMARCEXACT00001')
    assert np.array_equal(projection, row) and np.array_equal(task, controls) and info[6] == info[7]
    outcome = dict(folder=folder.name, solved=bool(info[0]), valid_including_material=bool(info[1]),
                   solver_seconds=float(info[5]), iterations=int(info[14]), revision=int(info[7]), target=float(task[0]),
                   field_packet_sha256=sha(folder / NATIVE), seed_lambda=float(task[1]))
    if not info[0]:
        return outcome, None
    use, linear, residual, native_row, field, prefix = packet(folder / MAT, b'NDMMATBRACKET001')
    assert np.array_equal(prefix.reshape(-1, 60), history) and np.array_equal(trial, field) and np.array_equal(row, native_row)
    assert len(residual) == 61 and linear[1] == 57 and linear[-1] == len(history) and linear[3] == info[2]
    target_forces = offset + info[2] * direction
    err = dict(weak=float(np.max(abs(residual[:56]))), gauges=float(linear[2] * np.max(abs(residual[56:60]))),
               resultants=float(np.max(abs(forces - target_forces) / scales)), control=float(abs(residual[-1])))
    strain = float(max(use[4:7], key=abs))
    assert abs(abs(strain) / steel_limit - use[1]) < 1.e-10
    locality = bool(info[11] > 0 and info[18] > 0 and info[10] <= 3 * info[18] and info[19] <= 1.e-6)
    strict = max(err.values()) <= 1.e-6
    outcome.update(lambda_value=float(info[2]), projection_reached=sum(map(float, trial * row)), strict=strict,
                   six_forces_N_Nmm=forces.tolist(), prescribed_N_Nmm=target_forces.tolist(), errors_MPa=err,
                   distance=float(info[10]), signed_progress=float(info[11]), actual_advance=float(info[18]),
                   projection_error=float(info[12]), relative_projection_error=float(info[19]), locality=locality,
                   governing_steel_point=int(use[2]), kind=int(use[3]), station_strains=use[4:7].tolist(),
                   governing_tensile_strain=strain, global_material_use=float(use[0]), steel_use=float(use[1]),
                   material_packet_sha256=sha(folder / MAT))
    if not strict or not locality:
        return outcome, None
    return outcome, np.r_[trial, info[2]]


def probe(name, task, row, seed, current, previous, runtime, original_digest, history_packet=None):
    """Запускает один VBA-корректор изолированным watchdog с остатком общей 120-секундной квоты."""
    folder = LAB / name
    shutil.copytree(LOW / 'Input', folder / 'Input')
    (folder / 'Native').mkdir()
    if history_packet is not None:
        (folder / HISTORY).write_bytes(history_packet)
    (folder / TASK).write_bytes(pack(b'NDMEXACTTASK0001', [task, row, seed[:-1], current, previous]))
    pins = {p.name: sha(p) for p in (folder / 'Input').iterdir()}
    spec = dict(folder=name, kind='FixedPhysicalHistory', macro=MACRO, inputs=pins, maximum_seconds=runtime)
    plan = dict(source_book_sha256=original_digest, cases=[spec])
    save(LAB / 'Plan.json', plan)
    save(folder / 'Plan.json', plan)
    ps = Path(os.environ['SystemRoot']) / 'System32/WindowsPowerShell/v1.0/powershell.exe'
    env = dict(os.environ, PSModulePath=str(ps.parent / 'Modules'))
    guard = ("$m=Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory;"
             "if($m.AvailableMBytes -lt 7012 -or ($m.CommitLimit-$m.CommittedBytes)/1GB -lt 9.5){throw 'Memory reserve'};"
             "& './Run-TestASDCleanParityCases.ps1' -TestRoot (Get-Location).Path")
    with (folder / 'Console.log').open('xb') as log:
        subprocess.run([str(ps), '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', guard], cwd=LAB,
                       env=env, stdout=log, stderr=subprocess.STDOUT, creationflags=subprocess.CREATE_NO_WINDOW, check=True)
    closure = read(LAB / 'ProcessClosure.json')
    assert closure['AllOwnExcelAbsent'] and len(closure['Completed']) == 1
    record = closure['Completed'][0]
    assert record['Case'] == name and record['OwnExcelAbsent']
    save(folder / 'Closure.json', record)
    return folder, record


def main():
    """Удваивает шаг нижней проекции; при неудаче делит ещё не решённый интервал пополам."""
    started = time.monotonic()
    plan = stage()
    h = packet(LOW / HISTORY, b'NDMMAINHIST00003')
    history = np.array(h[5::2])
    assert history.shape == (83, 60)
    lower_controls, row, _, current, previous = packet(LOW / TASK, b'NDMEXACTTASK0001')
    assert np.array_equal(current, history[-1]) and np.array_equal(previous, history[-2])
    scales = np.array(read(api['REPORTS'] / 'Coupled6DPeakDispatchSparse_2026-12-01.json')['Qx225FirstPeak']['resultant_scales_mm2_mm3'])
    assert sha(LOW / 'Native/MainCapacity.Operators.csv') == sha(api['SOURCE'] / 'Qx225FirstPeak/Native/MainCapacity.Operators.csv')
    contract = read(LOW / 'Input/SteelContract.json')
    limit = contract['grades'][contract['transverse_grade']]['tension_limit']
    low, low_state = check(LOW, history, row, lower_controls, scales, limit)
    assert low_state is not None and low['valid_including_material'] and low['governing_tensile_strain'] < limit
    origin = np.r_[current, h[-2][1]]
    base, step = float(lower_controls[4]), float(lower_controls[0] - lower_controls[4])
    target_end = base + 2 * step
    guide = [(base, origin), (low['projection_reached'], low_state)]
    previous_lower = low
    upper = None
    target = target_end
    outcomes = []
    for index in range(5):
        remaining = int(120 - (time.monotonic() - started))
        if remaining < 30:
            break
        (c0, z0), (c1, z1) = guide[-2:]
        seed = z1 + ((target-c1)/(c1-c0)) * (z1-z0)
        task = lower_controls.copy()
        task[0], task[1], task[6] = target, seed[-1], target-base
        folder, closure = probe(f'Transport{index+1:02}', task, row, seed, current, previous,
                                min(34, remaining-14), plan['source_book_sha256'])
        if closure['Status'] != 'OK':
            outcomes.append(dict(folder=folder.name, status=closure['Status'], closure=closure))
            break
        assert sha(folder / HISTORY) == plan['shared_history_sha256']
        assert sha(folder / 'Native/MainCapacity.Operators.csv') == sha(LOW / 'Native/MainCapacity.Operators.csv')
        outcome, state = check(folder, history, row, task, scales, limit)
        assert outcome['revision'] == low['revision']
        outcome.update(closure=closure, predictor_source_coordinates=[c0,c1])
        save(folder / 'Measured.json', outcome)
        outcomes.append(outcome)
        if state is not None and outcome['governing_tensile_strain'] > limit:
            assert outcome['kind'] == low['kind'] and outcome['governing_steel_point'] == low['governing_steel_point']
            upper = outcome
            break
        if state is not None and outcome['valid_including_material']:
            previous_lower = outcome
            guide.append((outcome['projection_reached'], state))
            if target == target_end:
                break
            target = target_end
        else:
            target = .5 * (c1 + target)
    native_seconds = time.monotonic() - started
    assert native_seconds <= 120 and sha(LAB / BOOK) == plan['source_book_sha256']
    # Неудачный первоначальный опыт читается только после завершения всех прогнозов.
    failed_info = packet(OLD / 'ExceededSecant' / NATIVE, b'NDMARCEXACT00001')[0]
    assert not failed_info[0] and abs(failed_info[8] - target_end) < 1.e-14
    result = dict(status='BRACKET' if upper else 'NO_VERIFIED_BRACKET', history_length=len(history),
                  history_sha256=plan['shared_history_sha256'], workbook_sha256=plan['source_book_sha256'],
                  workbook=str(LAB / BOOK), compiled_again=False, history_commits_during_probes=0,
                  external_end_state_or_factor_used=False, native_experiment_seconds=native_seconds,
                  original_lower=low, increments=dict(origin=base, lower_step=step, doubled_target=target_end),
                  original_unsolved_upper=dict(iterations=int(failed_info[14]), solver_seconds=float(failed_info[5])),
                  lower=previous_lower, upper=upper, trials=outcomes, steel_limit=limit,
                  resultant_scales_mm2_mm3=scales.tolist(), source_plan_sha256=sha(OLD / 'Plan.json'))
    if upper:
        width = abs(upper['lambda_value'] - previous_lower['lambda_value'])
        rel = float(np.frombuffer((LOW / 'Input/CapacityRelativeTolerance.bin').read_bytes(), dtype='<f8', offset=4)[0])
        result['localization'] = dict(lambda_span=width, relative_percent=100*width/previous_lower['lambda_value'],
            configured_relative_percent=100*rel, within_configured_span=width <= rel*previous_lower['lambda_value'],
            strain_span=upper['governing_tensile_strain']-previous_lower['governing_tensile_strain'],
            projection_span=upper['projection_reached']-previous_lower['projection_reached'])
    files = {'Lower/'+s: LOW / s for s in (NATIVE, MAT, TASK, HISTORY)}
    for out in outcomes:
        folder = LAB / out['folder']
        for path in [folder / x for x in (NATIVE,MAT,TASK,'Measured.json','Plan.json','Closure.json',
                     'Native/ExactArcResult.txt','Native/BoundedProbe.txt.ProcessClosure.json')]:
            if path.exists():
                files[path.relative_to(LAB).as_posix()]=path
    files['OriginalUnsolved/ExactArcResult.txt'] = OLD / 'ExceededSecant/Native/ExactArcResult.txt'
    files['SourcePlan.json'] = LAB / 'SourcePlan.json'
    files['Script.py'] = Path(__file__)
    with ZipFile(ARCHIVE,'x') as out:
        for name,path in sorted(files.items()):
            out.writestr(ZipInfo(name),path.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(ARCHIVE) as out:
        assert out.testzip() is None and all(out.read(k)==v.read_bytes() for k,v in files.items())
    result.update(packet=str(ARCHIVE.relative_to(ROOT)),packet_sha256=sha(ARCHIVE),source_lab=str(OLD))
    save(REPORT,result)
    print(result['status'],native_seconds,[(s['folder'],s.get('lambda_value'),s.get('governing_tensile_strain')) for s in outcomes])


def refine():
    """Повторяет собственный верхний прогноз в той же координате с абсолютным допуском 1e-6 МПа."""
    started = time.monotonic()
    original = read(REPORT)
    source = LAB / 'Transport01'
    base = original['trials'][0]
    assert base['solved'] and base['locality'] and not base['strict']
    assert sha(source / NATIVE) == base['field_packet_sha256']
    history = packet(LOW / HISTORY,b'NDMMAINHIST00003')
    expected = [v.copy() for v in history]
    history[0] = history[0].copy()
    # SolveStep требует два положительных допуска. Фактические четыре невязки ниже проверяются независимо.
    history[0][6:8] = [5.e-7, 1.e-12]
    serialized = pack(b'NDMMAINHIST00003',history)
    info,row,_,field,_,_,_,_,controls = packet(source / NATIVE,b'NDMARCEXACT00001')
    assert abs(info[2]-base['lambda_value']) < 1.e-15 and controls[0] == original['increments']['doubled_target']
    controls = controls.copy()
    controls[1:3] = [info[2],1]
    folder, closure = probe('RefineOwnUpperPositiveTolerance',controls,row,np.r_[field,info[2]],history[-1],history[-3],
                            42,original['workbook_sha256'],serialized)
    elapsed = time.monotonic()-started
    assert elapsed <= 120 and closure['OwnExcelAbsent'] and sha(LAB / BOOK) == original['workbook_sha256']
    physical = packet(folder / HISTORY,b'NDMMAINHIST00003')
    assert all(np.array_equal(a,b) for a,b in zip(physical[1:],expected[1:],strict=True))
    assert np.array_equal(np.where(physical[0] != expected[0])[0],[6,7])
    assert all(sha(folder / 'Input' / f.name)==sha(f) for f in (LOW/'Input').iterdir() if f.name not in ('ExactArcTask.bin','SelectedHistory.bin'))
    outcome,state=check(folder,np.array(expected[5::2]),row,controls,np.array(original['resultant_scales_mm2_mm3']),original['steel_limit'])
    observed=packet(folder/NATIVE,b'NDMARCEXACT00001')
    assert np.array_equal(observed[2],field) and observed[8][1]==info[2] and outcome['revision']==original['original_lower']['revision']
    assert sha(folder / 'Native/MainCapacity.Operators.csv') == sha(LOW / 'Native/MainCapacity.Operators.csv')
    low=original['original_lower']
    crossed=(state is not None and low['valid_including_material'] and low['strict'] and
             outcome['governing_steel_point']==low['governing_steel_point'] and outcome['kind']==low['kind']
             and low['governing_tensile_strain'] < original['steel_limit'] < outcome['governing_tensile_strain'])
    result=dict(status='STRICT_NATIVE_BRACKET' if crossed else 'STRICT_NATIVE_BRACKET_UNCONFIRMED',
                experiment_seconds=elapsed,closure=closure,prior_experiment_seconds=original['native_experiment_seconds'],
                original_report=REPORT.name,original_report_sha256=sha(REPORT),workbook_sha256=sha(LAB/BOOK),
                original_strict_lower=low,own_standard_upper=base,own_refined_upper=outcome,original_unsolved_upper=original['original_unsolved_upper'],
                changed_metadata={'header_7_8_before':expected[0][6:8].tolist(),'header_7_8_after':physical[0][6:8].tolist(),
                                  'solver_multiplier_before':float(info[3]),'solver_multiplier_after':float(controls[2])},
                physical_history_83_fields_and_83_factors_equal=True,fixture_and_material_unchanged=True,intermediate_material_commits=0,
                seed_field_and_factor_from_own_upper_verified=True,unchanged_projection=True,cold_search=False,
                units='Forces N, moments N mm, residuals MPa, strains dimensionless')
    if crossed:
        width=abs(outcome['lambda_value']-low['lambda_value'])
        tol=float(np.frombuffer((LOW/'Input/CapacityRelativeTolerance.bin').read_bytes(),dtype='<f8',offset=4)[0])
        result['localization']=dict(lambda_span=width,relative_percent=100*width/low['lambda_value'],
            configured_relative_percent=100*tol,within_configured_span=width<=tol*low['lambda_value'],
            strain_span=outcome['governing_tensile_strain']-low['governing_tensile_strain'],
            coordinate_span=outcome['projection_reached']-low['projection_reached'],
            lower_steel_gap=original['steel_limit']-low['governing_tensile_strain'],
            upper_steel_excess=outcome['governing_tensile_strain']-original['steel_limit'])
        # Отдельная сверка с опубликованным независимым результатом разрешается только после закрытия Excel.
        reference=read(api['REPORTS']/'Coupled6DNativeMaterialBracket83_2026-12-01.json')['cases']['ExceededWitness']
        result['posthoc_comparison']=dict(lambda_change_from_own_standard=outcome['lambda_value']-base['lambda_value'],
            strain_change_from_own_standard=outcome['governing_tensile_strain']-base['governing_tensile_strain'],
            lambda_difference_from_independently_seeded_upper=outcome['lambda_value']-reference['native_lambda'],
            strain_difference_from_independently_seeded_upper=outcome['governing_tensile_strain']-reference['tensile_strain'])
    earlier=REPORT.with_name('Coupled6DH83NativeStrictUpper_2026-12-01.json')
    if earlier.exists():
        invalid=read(earlier)
        assert invalid['own_refined_upper']['iterations']==0 and not invalid['own_refined_upper']['solved']
        result['invalid_zero_relative_attempt']=dict(report=earlier.name,sha256=sha(earlier),
            solver_iterations=0,seconds=invalid['experiment_seconds'],reason='SolveStep requires both tolerances positive')
        result['refinement_runs_seconds_including_closures']=elapsed+invalid['experiment_seconds']
        start=(LAB/'RefineOwnUpper').stat().st_ctime
        end=(folder/'Closure.json').stat().st_mtime
        result['refinement_wall_interval_s_from_first_input_folder_to_final_closure']=end-start
    dest=REPORT.with_name('Coupled6DH83NativeStrictCorrection_2026-12-01.json')
    archive=dest.with_suffix('.zip')
    files={'Transport01/'+NATIVE:source/NATIVE, 'Lower/'+NATIVE: LOW/NATIVE,'Lower/'+MAT:LOW/MAT,
           'Original/'+HISTORY:LOW/HISTORY,'Script.py':Path(__file__)}
    for relative in (TASK,HISTORY,NATIVE,MAT,'Plan.json','Closure.json','Native/BoundedProbe.txt.ProcessClosure.json','Native/ExactArcResult.txt'):
        if (folder/relative).exists():
            files['RefineOwnUpper/'+relative]=folder/relative
    with ZipFile(archive,'x') as out:
        for name,path in sorted(files.items()):
            out.writestr(ZipInfo(name),path.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(archive) as out:
        assert out.testzip() is None and all(out.read(k)==v.read_bytes() for k,v in files.items())
    result.update(packet=str(archive.relative_to(ROOT)),packet_sha256=sha(archive))
    save(dest,result)
    print(result['status'], elapsed, outcome.get('lambda_value'), outcome.get('governing_tensile_strain'), outcome.get('errors_MPa'))


if __name__ == '__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--refine-own-upper',action='store_true')
    if parser.parse_args().refine_own_upper:
        refine()
    else:
        main()
