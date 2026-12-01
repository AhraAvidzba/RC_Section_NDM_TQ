"""ДЛЯ ТЕСТОВ. На той же принятой истории независимо сверяет новый нативный прогноз и эталонное равновесие."""
import json
import os
import re
from pathlib import Path
from runpy import run_path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

import numpy as np

HERE=Path(__file__).resolve().parent
driver=run_path(str(HERE/'Test-NativeGuidedBranchCandidate.py'))
LAB=driver['scratch']/'NativeGuidedFull1946_20261201_R11'
REPORTS=driver['repo']/'docs/reports'


def verify():
    frozen=REPORTS/'Coupled6DColdReducedSteelPhysicalRow_2026-12-01.json'
    panel=REPORTS/'Coupled6DCold32TensorModeStep_2026-12-01.json'
    read=driver['packets']['TestReadPacket']
    pack=driver['packets']['TestPack']
    role='H32Mode'
    case=LAB/role
    with ZipFile(frozen.with_suffix('.zip')) as archive:
        assert driver['sha'](frozen.with_suffix('.zip'))==json.loads(frozen.read_bytes())['archive_sha256']
        saved=next(n for n in archive.namelist() if '/MainCapacityHistory.bin.Accepted.' in n)
        path=LAB.with_name('NativeGuidedFull1946_20261201_R10')/saved
        assert path.read_bytes()==archive.read(saved)
        vectors=read(path,b'NDMMAINHIST00003')
        # Номер в имени журнала обозначает длину предшествующей истории.
        n=32
        log=archive.read(f'Cold/Native/MainCapacityHistory.bin.Progress.{n:06}.txt').decode('utf-8-sig')
        step=float(re.search(rf'Число принятых полей {n}; проба \d+; шаг ([\d.E+\-]+);',log)[1])
        selected=[*vectors[:3],[n],*vectors[4:4+2*n]]
        inputs={p.name:p.read_bytes() for p in (LAB/'Cold/Input').iterdir()}
        assert all(data==archive.read('Cold/Input/'+name) for name,data in inputs.items())
    metric=run_path(str(driver['helpers']/'TestNativeSecantGuide.py'))['TestGuideMetric']()
    a,b=selected[-3],selected[-1]
    move=b-a
    length=np.sqrt(move[:56]@metric@move[:56])
    row=np.r_[metric@move[:56]/length,np.zeros(4)]
    origin,prior=[sum(map(float,row*z)) for z in (b,a)]
    seed=b+step/length*move
    seed_factor=selected[-2][-1]+step/length*(selected[-2][-1]-selected[-4][-1])
    target=origin+step
    inputs.update({'SelectedHistory.bin':pack(b'NDMMAINHIST00003',selected),
                   'ExactArcTask.bin':pack(b'NDMEXACTTASK0001',[[target,seed_factor,1.,30.,origin,prior,target-origin,1.],row,seed,b,a]),
                   'Single.flag':b'', 'ShortProbe.flag':b'', 'ModeProbe.flag':b''})
    if not case.exists():
        (case/'Input').mkdir(parents=True)
        (case/'Native').mkdir()
        for name,data in inputs.items():
            (case/'Input'/name).write_bytes(data)
        driver['run'](LAB,role)
    assert inputs=={p.name:p.read_bytes() for p in (case/'Input').iterdir()}
    native=case/'Native'
    closure=json.loads((native/'Probe.txt.ProcessClosure.json').read_text('utf-8-sig'))
    assert closure['Passed'] and json.loads((LAB/(role+'-closure.json')).read_bytes())['exit_code']==0
    text=(native/'Guided.log').read_text('cp1251')
    record=dict(workbook_sha256=driver['sha'](LAB/driver['book']),inputs_from_past_fields=n,
                reference_history_sha256=driver['sha'](case/'Input/SelectedHistory.bin'), requested_RMS=step,
                solver_log=text.strip(), direct_mode_success=False, strict_oriented_solution=False)
    files=[*(case/'Input').iterdir(),*(native/k for k in ('Guided.log','GuidedSummary.txt','Probe.txt.ProcessClosure.json')),
           LAB/'docs/regression/CodeUpdate.json',LAB/(role+'-closure.json')]
    if (native/'Field001.bin').exists():
        files.append(native/'Field001.bin')
        info,x,forces,used,res,guess=read(native/'Field001.bin',b'NDMGUIDEPOINT001')
        np.testing.assert_array_equal(used,row)
        np.testing.assert_array_equal(guess,seed)
        scale=selected[0][3]*np.array([1.,*[selected[0][4]]*3,1.,1.])
        errors=[max(abs(res[:56])),30000*max(abs(res[56:60])),30000*abs(row@x-info[1]),
                max(abs(forces-selected[1]-info[0]*selected[2])/scale)]
        assert max(errors)<=1.e-6 and 0<info[5] and info[4]<=3*min(info[5],step) and info[11]==0 and max(info[6:8])<=1
        record.update(strict_oriented_solution=True, lambda_value=info[0], maximum_errors_MPa=errors, steel_use=info[7],
                      seconds=info[-1],direct_mode_success=bool(re.search(r'modeProbe=\d+ \[s=1,[^\]]+code=1\] physical=',text)))
        # Поле успешной пробы открывается только после завершения нативного запуска.
        reference=json.loads(panel.read_bytes())
        assert driver['sha'](panel.with_suffix('.npz'))==reference['fields_sha256'].upper()
        index=next(i for i,t in enumerate(reference['attempts'],1) if t['admissible'])
        with np.load(panel.with_suffix('.npz')) as archive:
            expected=archive[str(index)+'_field']
        assert np.isfinite(expected).all() and np.isfinite(x).all()
        delta=expected[:56]-x[:56]
        record.update(reference_lambda=expected[-1],lambda_difference_vs_external=info[0]-expected[-1],
                      field_RMS_difference_vs_external=np.sqrt(delta@metric@delta))
        ctx=run_path(str(driver['helpers']/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](
            case,int(selected[0][2]),native/'MainCapacity.Operators.csv')
        ctx.ops.logFile(os.devnull,'-noEcho')
        try:
            for field in selected[5::2]:
                ctx.ResponseTest(field,True)
            residual,groups,recovered,_=ctx.EvaluateTest(x,info[0],selected[1],selected[2],row,info[1],0.)
            assert max(max(abs(residual)),max(groups),max(abs(forces-recovered)/scale))<=1.e-6
            record.update(independent_errors_MPa=groups.tolist(),independent_forces=recovered.tolist())
        finally:
            ctx.CloseTest()
    out=REPORTS/'Coupled6DNativeModeStep_2026-12-01.json'
    with ZipFile(out.with_suffix('.zip'),'w') as archive:
        for f in sorted(files):
            archive.writestr(ZipInfo(f.relative_to(LAB).as_posix()),f.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(out.with_suffix('.zip')) as archive:
        assert archive.testzip() is None and all(archive.read(f.relative_to(LAB).as_posix())==f.read_bytes() for f in files)
    record['archive_sha256']=driver['sha'](out.with_suffix('.zip'))
    driver['write'](out,record)
    print(out.name,record['direct_mode_success'],record.get('seconds'))


if __name__=='__main__':
    verify()
