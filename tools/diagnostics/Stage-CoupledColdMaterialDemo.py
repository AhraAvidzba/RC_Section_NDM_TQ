"""Собирает отдельную пользовательскую книгу с проверенной ветвью полного поиска и запускает назначенный кнопке макрос."""
import argparse
from difflib import SequenceMatcher
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import shutil
import subprocess
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED


ROOT = Path(__file__).resolve().parents[2]
SCRATCH = Path('D:/CodexScratch/RC_Section_NDM_TQ')
LAB = SCRATCH/'UserFullMaterial1948_NMTQ_20261201'
REFERENCE = SCRATCH/'NativeGuidedFull1946_20261201_R18'
DEMO = SCRATCH/'UserDemo1947_NMTQ_20261201'
PUBLIC = Path('workbook/output/RC_Section_NDM.xlsm')
PRIVATE = Path('docs/regression/Diagnostic.xlsm')
MODULES = ['CCoupledNewtonSolver', 'CCoupledDeformationContinuation', 'CCoupledSectionAnalysis',
           'CAffineControlEquations', 'CCoupledASDTangent']


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def write_json(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')


def public_edits(public, baseline, candidate):
    """Вставляет только изменённые фрагменты в читаемый рабочий класс, сверяя уникальность их контекста."""
    original = baseline.splitlines()
    tested = candidate.splitlines()
    result = public.splitlines()
    changes = SequenceMatcher(None, original, tested, autojunk=False).get_opcodes()
    for kind, a, b, c, d in reversed(changes):
        if kind == 'equal':
            continue
        if a == b == len(original):
            result.extend(tested[c:d])
            continue
        lo, hi = max(0, a-2), min(len(original), b+2)
        match = original[lo:hi]
        where = [i+a-lo for i in range(len(result)-len(match)+1) if result[i:i+len(match)] == match]
        assert len(where) == 1, (a, b, match, where)
        i = where[0]
        result[i:i+b-a] = tested[c:d]
    return ('\n'.join(result)+'\n').replace('TestSpatialMaterialUtilization', 'ReadSpatialMaterialUtilization')


def sources():
    ancestry = {MODULES[0]: 'Gate1941ASDSpatialPeakCold_20261201', MODULES[1]: 'Gate1946ASDValidatedPeak_20261201'}
    code = {}
    for name in MODULES:
        if name=='CStrengthResult':
            current=(ROOT/'src/Batch/CStrengthResult.cls').read_text('utf-8-sig')
            old='capacity.InternalStatus = rsSuccess And mCapacity.PeakLambda > 0#'
            assert current.count(old)==1
            code[name]=current.replace(old,'capacity.InternalStatus = rsSuccess And (mCapacity.PeakLambda > 0# Or mCapacity.HasMaterialLimitPoint)').replace('includePeakComment','includeCapacityComment')
            continue
        candidate = (REFERENCE/'src'/f'{name}.cls').read_text('utf-8-sig')
        if name in ancestry:
            baseline = (SCRATCH/ancestry[name]/'src'/f'{name}.cls').read_text('utf-8-sig')
            current = (ROOT/'src/Solver'/f'{name}.cls').read_text('utf-8-sig')
            candidate = public_edits(current, baseline, candidate)
            assert 'TestSpatialPeakNeighborhoods' not in candidate
            assert 'modTestSelectableMaterialCore.' not in candidate
        code[name] = candidate
    return code


def stage():
    code = sources()
    assert sha(ROOT/PUBLIC) == 'B784F692D837E6432E9CBBC9EEBCF236B168A7E35ED48D1F9462A0C3EDA979B9'
    assert json.loads((REFERENCE/'docs/regression/CodeUpdate.json').read_text('utf-8-sig'))['Compiled']
    LAB.mkdir(exist_ok=False)
    for folder in ('src', 'tests', 'Temp', 'docs/regression', 'workbook/output'):
        (LAB/folder).mkdir(parents=True)
    for book in (PUBLIC, PRIVATE):
        shutil.copyfile(ROOT/PUBLIC, LAB/book)
    shutil.copytree(REFERENCE/'tools/build_workbook', LAB/'tools/build_workbook')
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), LAB/'Guard-IsolatedOffice.ps1')
    compiler = (REFERENCE/'Compile.ps1').read_text('utf-8-sig')
    assert compiler.count(",'modTestSelectableMaterialCore'") == 1
    additional=",'CStrengthResult'" if 'CStrengthResult' in MODULES else ''
    (LAB/'Compile.ps1').write_text(compiler.replace(",'modTestSelectableMaterialCore'", additional), encoding='utf-8-sig')
    for name, text in code.items():
        (LAB/'src'/f'{name}.cls').write_text(text, encoding='utf-8-sig', newline='\r\n')
    inputs = [*(LAB/'src').iterdir(), LAB/'Compile.ps1', LAB/'Guard-IsolatedOffice.ps1']
    write_json(LAB/'Preparation.json', {'inputs': {p.relative_to(LAB).as_posix():sha(p) for p in inputs}})
    write_json(LAB/'ParentCodeUpdate.json', {'WorkbookSHA256': sha(ROOT/PUBLIC)})


def powershell(file, *args, log_folder=None):
    if log_folder is None:
        log_folder=LAB
    env = dict(os.environ, PSModulePath=str(Path(os.environ['SystemRoot'])/'System32/WindowsPowerShell/v1.0/Modules'))
    with (log_folder/(file.stem+'.console')).open('wb') as log:
        subprocess.run(['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(file), *args],
                       cwd=LAB, env=env, stdout=log, stderr=subprocess.STDOUT, check=True, creationflags=subprocess.CREATE_NO_WINDOW)


def status_dialogs(runner):
    start=runner.index('            var strings=new List<string>();')
    stop=runner.index('return false;',start)+len('return false;')
    runner=runner[:start]+'''            var strings=new List<string>();var buttons=new List<IntPtr>();
            EnumChildWindows(h,delegate(IntPtr c,IntPtr a){
                if(Read(c,true)=="Static") strings.Add(Read(c,false));
                if(Read(c,true)=="Button" && IsWindowVisible(c)) buttons.Add(c);
                return true;},IntPtr.Zero);
            if(buttons.Count!=1)return true;
            var label=Read(buttons[0],false).Replace("&","").Trim().ToUpperInvariant();
            if(label!="OK" && label!="ОК")return true;
            text=String.Join("\\n",strings.ToArray());PostMessage(buttons[0],0xF5,IntPtr.Zero,IntPtr.Zero);return false;'''+runner[stop:]
    return runner.replace('LastDialog=text;return;', 'LastDialog=text;')


def button(hoop_diameter=8, hoop_step=150, shear=1):
    compiled = json.loads((LAB/'docs/regression/CodeUpdate.json').read_text('utf-8-sig'))
    assert compiled['Compiled'] and sha(LAB/PRIVATE) == compiled['WorkbookSHA256']
    assert json.loads((LAB/'CompileVariableOrderClosure.json').read_text('utf-8-sig'))['State'] == 'Absent'
    if not 0<hoop_diameter<=hoop_step:
        raise ValueError('Проверьте диаметр и шаг хомута.')
    folder = LAB
    gate_name = LAB.name
    if (hoop_diameter,hoop_step,shear)!=(8,150,1):
        label=f'Hoop{hoop_diameter}'
        if hoop_step!=150:
            label+='Step'+format(hoop_step,'g').replace('.','p')
        if shear!=1:
            label+='Q'+format(shear,'g').replace('.','p')
        folder = LAB/label
        folder.mkdir(exist_ok=False)
        gate_name += r'[\\/]'+folder.name
    trial = folder/'Trial01'
    trial.mkdir(exist_ok=False)
    input_plan = json.loads((DEMO/'Trial03/Input.json').read_bytes())
    params = input_plan['cells']['Config']
    assert params['B158'] == ['text', 'Yes']
    params['B158'] = ['text', 'No']
    hoop = input_plan['cells']['Сечения']
    assert hoop['C71']==['n','8'] and hoop['D71']==['n','150'] and hoop['F71']==['text','A240']
    hoop['C71']=['n',str(hoop_diameter)]
    hoop['D71']=['n',format(hoop_step,'g')]
    if shear!=1:
        for key in ('P71','Q71'):
            params[key]=['n',format(float(params[key][1])*shear,'.17g')]
        params['N71']=['text',f'N = −500 кН, Mx = −50, My = +15, T = +5 кН·м, Qx = {100*shear:g}, Qy = {-80*shear:g} кН.']
        input_plan['internal_loads'][4]*=shear
        input_plan['internal_loads'][5]*=shear
    input_plan.update(source=str(LAB/PRIVATE), source_sha256=sha(LAB/PRIVATE), working_source=str(LAB/PRIVATE),
                      working_source_sha=sha(LAB/PRIVATE), prepared=False)
    write_json(trial/'Input.json', input_plan)
    target = trial/'RC_Section_NDM_NMTQ_Demo.xlsm'
    shutil.copyfile(LAB/PRIVATE, target)
    runner = (DEMO/'Run.ps1').read_text('utf-8-sig')
    assert runner.count(DEMO.name) == 1
    runner=status_dialogs(runner)
    (folder/'Run.ps1').write_text(runner.replace(DEMO.name, gate_name), encoding='utf-8-sig')
    powershell(folder/'Run.ps1', '-Folder', str(trial), log_folder=folder)


def ready():
    trial = LAB/'Trial01'
    name = 'RC_Section_NDM_NMTQ_Demo.xlsm'
    run = json.loads((trial/'Reopened.json').read_text('utf-8-sig'))
    selected = json.loads((trial/'InputsReadBack.json').read_text('utf-8-sig'))
    click = json.loads((trial/'Click.json').read_text('utf-8-sig'))
    row = run['Summary'][-1]
    reference = json.loads((ROOT/'docs/reports/Coupled6DColdSparseSpectralTangent_2026-12-01.json').read_bytes())
    assert selected['Config!B158'] == 'No' and click['OnAction'] == 'RunSectionCalculation'
    assert run['ReadOnly'] and run['SavedSHA'] == sha(trial/name)
    assert all(row[i] == 'OK' for i in (3,5,6)) and abs(row[17]-reference['capacity']['peak_lambda']) < 1.e-7
    assert 'предел деформации хомута' in row[2].lower(), row[2]
    assert run['SpatialRows'] == 208 and run['MaxAbsWarp'] > 0 and run['SelectedQuantity'] == 'Warping'
    assert run['CADButtons'] and run['SourceSHA'] == sha(LAB/PRIVATE)
    (LAB/'Ready').mkdir(exist_ok=False)
    shutil.copyfile(trial/name, LAB/'Ready'/name)
    assert sha(LAB/'Ready'/name) == run['SavedSHA']
    return run


def cad():
    ready()
    proofs = SCRATCH/'UserDemo1946_NMTQ_20261201/Native/CAD02'
    checks = LAB/'Native/CAD02'
    checks.mkdir(parents=True, exist_ok=False)
    runner = (proofs/'TestCAD.ps1').read_text('utf-8-sig')
    assert runner.count(str(proofs.parents[1])) == 1
    script = checks/'TestCAD.ps1'
    script.write_text(runner.replace(str(proofs.parents[1]), str(LAB)), encoding='utf-8-sig')
    powershell(script)


def verify():
    """Сверяет код сохранённого примера с компиляцией и фиксирует фактические тела чертежей и завершение процессов."""
    trial = LAB/'Trial01'
    evidence = LAB/'Native/CAD02'
    target = LAB/'Ready/RC_Section_NDM_NMTQ_Demo.xlsm'
    run = json.loads((trial/'Reopened.json').read_text('utf-8-sig'))
    assert sha(target) == run['SavedSHA']
    inspect = ROOT/'tmp/material-consistency/Inspect-TestResolutionVBA.py'
    api, body, read_modules = run_path(str(inspect))['TestHelpers'](ROOT)
    def modules(path):
        with ZipFile(path) as book:
            return read_modules(api['TestContainer'](book.read('xl/vbaProject.bin')))[1]
    saved = modules(target)
    compiled = modules(LAB/PRIVATE)
    assert saved == compiled
    expected = sources()
    canonical = run_path(str(ROOT/'tmp/material-consistency/Inspect-TestASDSourceMerge.py'))['TestCanonicalVBANumbers']
    for name in MODULES:
        assert canonical(body(expected[name],name)[0]).casefold() == canonical(body(saved[name],name)[0]).casefold(), name
    draws = json.loads((evidence/'CADAcceptance.json').read_text('utf-8-sig'))
    assert {(d['State'],d['Quantity']) for d in draws} == {
        ('StrengthState','Strain'),('StrengthState','Warping'),('CapacityState','Warping')}
    for drawing in draws:
        path = Path(drawing['Drawing'])
        assert path.parent == LAB/'CAD02' and drawing['Saved'] and path.stat().st_size>0
        assert drawing['Solids']==104 and drawing['Regions']==105 and drawing['ZMin']<0<drawing['ZMax']
        drawing['sha256'] = sha(path)
    # Процесс, запущенный позднее с таким же номером, также подтверждает закрытие владельца.
    closures = []
    for f in (trial/'Owner.json', evidence/'SavedDemoCADIdentity.json', evidence/'CADExcelOwner.json'):
        owner = json.loads(f.read_text('utf-8-sig'))
        pid = int(owner['PID'])
        ticks = int(owner.get('Ticks') or owner['StartTicksUTC'])
        check = f'$p=Get-Process -Id {pid} -ErrorAction SilentlyContinue; if($p -and $p.StartTime.ToUniversalTime().Ticks -eq {ticks}){{exit 1}};exit 0'
        subprocess.run(['powershell.exe','-NoProfile','-Command',check], check=True, creationflags=subprocess.CREATE_NO_WINDOW)
        closures.append(dict(pid=pid,start_ticks=ticks,closed=True))
    archive = ROOT/'docs/reports/Coupled6DFullMaterialDemo_2026-12-01.zip'
    files = [*(LAB/'src').glob('*.cls'), LAB/'Preparation.json', LAB/'CompileVariableOrderClosure.json',
             LAB/'docs/regression/CodeUpdate.json', *(p for p in trial.iterdir() if p.suffix in ('.json','.txt')),
             *evidence.glob('*.json')]
    with ZipFile(archive,'w') as bundle:
        for path in sorted(files):
            bundle.writestr(ZipInfo(path.relative_to(LAB).as_posix()),path.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(archive) as bundle:
        assert bundle.testzip() is None
    row=run['Summary'][-1]
    write_json(archive.with_suffix('.json'), dict(workbook=str(target),workbook_sha256=sha(target),compiled=sha(LAB/PRIVATE),
        original_public_workbook_sha256=sha(ROOT/PUBLIC),all_saved_modules_identical_to_compiled=len(saved),working_classes=MODULES,
        macro='RunSectionCalculation',button_seconds=run['ButtonSeconds'],lambda_peak=row[17],result_comment=row[2],status=row[6],
        materials_stop_policy='Full',spatial_rows=run['SpatialRows'],selected_state=run['SelectedState'],
        selected_quantity=run['SelectedQuantity'],max_abs_saved_warp_mm=run['MaxAbsWarp'],read_only_reopen=True,
        drawings=draws,closed_owners=closures,evidence_sha256=sha(archive)))


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action', choices=['check', 'stage', 'compile', 'button', 'cad','verify'])
    parser.add_argument('--hoop-diameter',type=int,default=8)
    parser.add_argument('--hoop-step',type=float,default=150)
    parser.add_argument('--shear',type=float,default=1.)
    parser.add_argument('--material-comment',action='store_true')
    args = parser.parse_args()
    action = args.action
    if args.material_comment:
        LAB=LAB.with_name(LAB.name+'MaterialComment')
        MODULES.append('CStrengthResult')
    if action == 'check':
        print({name:len(code.splitlines()) for name,code in sources().items()})
    elif action == 'stage':
        stage()
    elif action == 'compile':
        powershell(LAB/'Compile.ps1')
    elif action == 'button':
        button(args.hoop_diameter,args.hoop_step,args.shear)
    elif action == 'cad':
        cad()
    else:
        verify()
