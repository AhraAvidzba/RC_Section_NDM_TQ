"""ДЛЯ ТЕСТОВ. Собирает изолированную копию R01 и ставит VBA пробу H28 из 28 собственных полей."""
import argparse
import json
import os
from pathlib import Path
from runpy import run_path
import shutil
import subprocess
import time
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
import numpy as np


HERE=Path(__file__).parent.resolve()
ROOT=HERE.parents[1]
SCRATCH=Path('D:/CodexScratch/RC_Section_NDM_TQ')
SOURCE=SCRATCH/'NativeGuidedFull1946_20261201_R01'
BOOK=Path('docs/regression/Diagnostic.xlsm')
SRC=Path('src/CCoupledNewtonSolver.cls')
TEST=Path('tests/modTestSelectableMaterialCore.bas')
H=run_path(str(ROOT/'tmp/material-consistency/TestFixedProjectionVBA.py'))
sha,packet,pack=H['TestHash'],H['TestReadPacket'],H['TestPack']
write=lambda path,value:path.write_text(json.dumps(value,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
common=run_path(str(HERE/'Test-CoupledSpatialContinuation.py'))


def install(solver):
    """Переносит в активный контекст две собственные направляющие после неудачных увеличений параметра."""
    for before,after in [
        ('guide = accepted: ds = 0.25','''Dim formerGuide() As Double, formerS As Double, cuts As Long, recovered As Long, arcTried As Boolean
    guide = accepted: ds = 0.25'''),
        ('guide = found: s = station','''formerGuide = guide: formerS = s
            guide = found: s = station
            If cuts >= 2 Then recovered = recovered + 1
            If Not arcTried And recovered >= 2 Then
                arcTried = True
                If TryResidualGuideArc(equations, formerGuide, formerS, guide, s, factor, log) Then TryGuidedSpatialPoint = True: Exit For
            End If'''),
        ('            ds = ds * 0.5','            cuts = cuts + 1: ds = ds * 0.5'),
        ('    If Not TryGuidedSpatialPoint And s > lastTried','''    If Not TryGuidedSpatialPoint And Not arcTried And cuts >= 2 And s > formerS And Not WallTimeExpired Then
        If TryResidualGuideArc(equations, formerGuide, formerS, guide, s, factor, log) Then TryGuidedSpatialPoint = True
    End If
    If Not TryGuidedSpatialPoint And s > lastTried''')]:
        assert solver.count(before)==1,before
        solver=solver.replace(before,after)
    return solver+'\n'+(HERE/'NativeResidualGuideArc.vba').read_text('utf-8')


def stage(lab):
    assert sha(SOURCE/BOOK)=='E0825CF3D57247FF6C1EBBB7E50C1301CF83E3FA13B8802B603C30FD8F6BDC6D'
    lab.mkdir(exist_ok=False)
    for sub in ('src','tests','Temp','docs/regression','workbook/output','H28/Native'):
        (lab/sub).mkdir(parents=True)
    shutil.copyfile(SOURCE/BOOK,lab/BOOK)
    shutil.copyfile(SOURCE/'workbook/output/RC_Section_NDM.xlsm',lab/'workbook/output/RC_Section_NDM.xlsm')
    shutil.copytree(SOURCE/'tools',lab/'tools')
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), lab / 'Guard-IsolatedOffice.ps1')
    shutil.copyfile(SOURCE / 'Compile.ps1', lab / 'Compile.ps1')
    (lab/SRC).write_text(install((SOURCE/SRC).read_text('utf-8-sig')),encoding='utf-8-sig')
    raw=(SOURCE/TEST).read_text('utf-8-sig')
    before='started = Timer: budget.Initialize 240#'
    assert raw.count(before)==1
    (lab/TEST).write_text(raw.replace(before,'started = Timer: budget.Initialize 95#'),encoding='utf-8-sig')
    case=SOURCE/'H17'
    shutil.copytree(case/'Input',lab/'H28/Input')
    data=packet(case/'Input/SelectedHistory.bin',b'NDMMAINHIST00003')
    assert data[3][0]==17
    fields=[np.r_[x,lam[1]] for x,lam in zip(data[5::2],data[4::2],strict=True)]
    last=None
    for index in range(1,12):
        last,x,*_=packet(case/'Native'/f'Field{index:03}.bin',b'NDMGUIDEPOINT001')
        assert max(last[6:8])<=1 and last[0]>0
        fields.append(np.r_[x,last[0]])
    history=[*data[:3],[len(fields)]]
    for x in fields:history.extend(([1,x[-1]],x[:60]))
    (lab/'H28/Input/SelectedHistory.bin').write_bytes(pack(b'NDMMAINHIST00003',history))
    metric_fn=run_path(str(ROOT/'tmp/material-consistency/TestNativeSecantGuide.py'))['TestGuideMetric']
    metric_fn.__globals__['operator']=case/'Native/MainCapacity.Operators.csv'
    G=metric_fn()
    a,b=fields[-2:]; span=b-a
    length=float(np.sqrt(span[:56]@G@span[:56]))
    row=np.r_[G@span[:56]/length,np.zeros(4)]
    coordinate=sum(map(float,row*b[:60]));previous=sum(map(float,row*a[:60]))
    # Предыдущая нативная проба использовала корректор: правило R01 оставляет её фактическую длину.
    initial_chord=(fields[16]-fields[15])[:56]
    ds=min(max(np.sqrt(initial_chord@G@initial_chord),.25*np.sqrt(b[:56]@G@b[:56])),last[4])
    assert abs(ds-0.000455783748235589)<1.e-16
    guess=b+ds/length*span;target=coordinate+ds
    task=[target,guess[-1],1.,30.,coordinate,previous,target-coordinate,1.]
    (lab/'H28/Input/ExactArcTask.bin').write_bytes(pack(b'NDMEXACTTASK0001',[task,row,guess[:60],b[:60],a[:60]]))
    (lab/'H28/Input/Single.flag').touch()
    write(lab/'ParentCodeUpdate.json',{'WorkbookSHA256':sha(SOURCE/BOOK)})
    pins=[lab/SRC,lab/TEST,lab/'Compile.ps1',lab/'Guard-IsolatedOffice.ps1',*(lab/'H28/Input').iterdir()]
    write(lab/'Preparation.json',dict(inputs={p.relative_to(lab).as_posix():sha(p) for p in pins},
        original_compiled_book=sha(SOURCE/BOOK),solver_input_from='H17/Input/SelectedHistory.bin + H17/Native/Field001..011',
        future_solutions_and_guides_in_input=False,control_step=ds,projection_target=target))


def run(lab,compile_only):
    memory=common['memory']()
    assert common['has_reserve'](memory)
    ps=Path(os.environ['SystemRoot'])/'System32/WindowsPowerShell/v1.0/powershell.exe'
    env=dict(os.environ,PSModulePath=str(ps.parent/'Modules'),TMP=str(lab/'Temp'),TEMP=str(lab/'Temp'))
    name='CompileArc' if compile_only else 'H28Arc'
    cmd=[str(ps),'-ExecutionPolicy','Bypass','-NoProfile','-File']
    if compile_only:
        cmd += [str(lab/'Compile.ps1')]
    else:
        compiler=json.loads((lab/'docs/regression/CodeUpdate.json').read_text('utf-8-sig'))
        assert compiler['Compiled'] and compiler['WorkbookSHA256']==sha(lab/BOOK)
        cmd += [str(lab/'tools/build_workbook/Run-Audit03Watchdog.ps1'),'-SourceWorkbook',str(lab/BOOK),
                '-ReportPath','H28/Native/Probe.txt','-Macro','modTestSelectableMaterialCore.TestRunNativeGuided',
                '-MacroArgument1',str(lab/'H28'),'-TimeoutSeconds','106']
    start=time.monotonic()
    with (lab/(name+'.console')).open('xb') as log:
        proc=subprocess.run(cmd,cwd=lab,env=env,stdout=log,stderr=subprocess.STDOUT,creationflags=subprocess.CREATE_NO_WINDOW)
    elapsed=time.monotonic()-start
    write(lab/(name+'.json'),dict(returncode=proc.returncode,wall_s=elapsed,initial_memory=memory))
    assert proc.returncode==0 and (compile_only or elapsed<120)


def audit(lab):
    directory=lab/'H28/Native';line=(directory/'Guided.log').read_text('utf-8-sig',errors='replace')
    record=dict(workbook_sha256=sha(lab/BOOK),source_workbook_sha256=sha(SOURCE/BOOK),single_trial=True,
                history_length=28,extra_accepted_fields=0,external_solution_input=False,native_diagnostic=line,
                compile=json.loads((lab/'CompileArc.json').read_bytes()),native=json.loads((lab/'H28Arc.json').read_bytes()),
                closure=json.loads((directory/'Probe.txt.ProcessClosure.json').read_text('utf-8-sig')))
    assert record['closure']['Stage']=='AFTER_CHILD_EXIT' and record['closure']['Closure']['FinalState']['State']=='Absent'
    output=directory/'Field001.bin'
    if output.exists():
        info,field,forces,row,weak,seed=packet(output,b'NDMGUIDEPOINT001')
        h=packet(lab/'H28/Input/SelectedHistory.bin',b'NDMMAINHIST00003')
        task=packet(lab/'H28/Input/ExactArcTask.bin',b'NDMEXACTTASK0001')
        np.testing.assert_array_equal(seed,task[2]);np.testing.assert_array_equal(row,task[1])
        a,L=h[0][3:5];scales=np.array([a,a*L,a*L,a*L,a,a])
        errors=[max(abs(weak[:56])),30000*max(abs(weak[56:60])),max(abs(forces-h[1]-h[2]*info[0])/scales),30000*abs(row@field-info[1])]
        record.update(strict=bool(max(errors)<=1.e-6),local=bool(info[5]>0 and info[4]<=3*min(info[5],info[2])),
            lambda_value=info[0],distance=info[4],advance=info[5],cosine=info[5]/info[4],six_forces_N_Nmm=forces.tolist(),
            errors_MPa=dict(zip(('weak','gauge','six_forces','projection'),map(float,errors))),material_utilization=info[6],steel_utilization=info[7],invariant_revision=int(info[10]))
    record['verified']=bool('arcBegin=' in line and record.get('strict') and record.get('local') and
                            max(record['material_utilization'],record['steel_utilization'])<=1 and record['lambda_value']>0)
    report=ROOT/'docs/reports'/f'Coupled6DH28NativePseudoArc_{lab.name[-3:]}_2026-12-01.json'
    paths=[SRC,TEST,Path('Preparation.json'),Path('H28Arc.json'),Path('CompileArc.json'),
           Path('CompileVariableOrderClosure.json'),Path('docs/regression/CodeUpdate.json')]
    paths += [p.relative_to(lab) for p in [*(lab/'H28/Input').glob('*.bin'),directory/'Guided.log',
        directory/'Probe.txt',directory/'Probe.txt.ProcessClosure.json',directory/'GuidedSummary.txt',output] if p.exists()]
    with ZipFile(report.with_suffix('.zip'),'x') as out:
        for path in paths:out.writestr(ZipInfo(path.as_posix()),(lab/path).read_bytes(),compress_type=ZIP_DEFLATED)
    record.update(archive_sha256=sha(report.with_suffix('.zip')),archive=report.with_suffix('.zip').name,lab=str(lab))
    write(report,record)
    print(record['verified'],record.get('lambda_value'),record['native']['wall_s'])


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action',choices=['prepare','test','audit'])
    parser.add_argument('--revision',type=int,default=1)
    args=parser.parse_args(); lab=SCRATCH/f'NativeH28ResidualArc_20261201_R{args.revision:02}'
    if args.action=='prepare':
        stage(lab);run(lab,True)
    elif args.action=='test':
        run(lab,False);audit(lab)
    else:
        audit(lab)
