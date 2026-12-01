"""ДЛЯ ТЕСТОВ. Сравнивает два бюджета корректора на одной истории и цели деформации хомута."""
import json
import os
import re
from pathlib import Path
from runpy import run_path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

import numpy as np


HERE=Path(__file__).resolve().parent
driver=run_path(str(HERE/'Test-NativeGuidedBranchCandidate.py'))
reports=driver['repo']/'docs/reports'
lab=driver['scratch']/'NativeGuidedFull1946_20261201_R14'
parent=lab.with_name('NativeGuidedFull1946_20261201_R13')
digest=driver['sha']
packet=driver['packets']['TestReadPacket']


def verify():
    """Восстанавливает вход из принятых полей. Решения внешней библиотеки используются только при сверке."""
    case=parent/'Cold'
    panel=reports/'Coupled6DCold52SteelStepReducedPath03InterpolatedProximity_2026-12-01.json'
    report=json.loads(panel.read_bytes())
    reference=report['attempts'][1]
    assert reference['history']==52 and reference['fraction']==.5 and reference['admissible']
    operators=case/'Native/MainCapacity.Operators.csv'
    hist=case/'Native/MainCapacityHistory.bin.Accepted.000052.bin'
    book=lab/'docs/regression/CodeUpdate.json'
    built=json.loads(book.read_text('utf-8-sig'))
    assert built['Compiled'] and built['WorkbookSHA256']==digest(lab/driver['book'])
    with ZipFile(reports/'Coupled6DColdMaterialPacing_2026-12-01.zip') as archive:
        assert archive.read(hist.relative_to(parent).as_posix())==hist.read_bytes()
        common={p.name:p.read_bytes() for p in (case/'Input').iterdir()}
        assert all(archive.read('Cold/Input/'+n)==v for n,v in common.items())
    h=packet(hist,b'NDMMAINHIST00003')
    assert int(h[3][0])==52 and int(h[0][2])==289
    c=run_path(str(driver['helpers']/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](case,289,operators)
    c.TestForcePointCount=289
    c.ops.logFile(os.devnull,'-noEcho')
    files=[book,lab/'Preparation.json',*(lab/'src').glob('*.cls'),*(lab/'tests').glob('*.bas')]
    record=dict(workbook_sha256=built['WorkbookSHA256'],history_sha256=digest(hist),independent_panel_sha256=digest(panel),trials={})
    try:
        for field in h[5::2]:
            c.ResponseTest(field,True)
        previous,current=h[-3],h[-1]
        chord=current-previous
        axial=np.einsum('spcd,pc->spd',c.op[:,289:],c.axis[289:])
        strain=axial@current
        grades=c.test_steel_contract['grades']
        limits=[np.where(c.long,grades['A400'][side+'_limit'],grades['A240'][side+'_limit']) for side in ('tension','compression')]
        use=abs(strain)/np.where(strain>=0,*limits)
        station,bar=np.unravel_index(use.argmax(),use.shape)
        raw=axial[station,bar]*np.sign(strain[station,bar])
        delta=raw@chord
        hard=np.where(strain>=0,*limits)[station,bar]
        assert delta>0 and raw@(previous-h[-5])>0
        weight=np.sqrt(c.weights[:,None]/(3*c.weights.sum())*[1,1,1,.5,.5,.5])
        op=(c.op[:,:,:,:56]*weight[None,:,:,None]).reshape(-1,56)
        spacing=np.linalg.norm(op@chord[:56])
        row=raw*(spacing/delta)
        origin,prior=[sum(map(float,row*f)) for f in (current,previous)]
        change=.5*min(1.6*delta,.03*hard,.999*hard-raw@current)
        step=spacing*change/delta
        ratio=step/spacing
        seed=current+ratio*chord
        predicted=h[-2][-1]+ratio*(h[-2][-1]-h[-4][-1])
        common.update({'ShortProbe.flag':b'', 'Single.flag':b'', 'SteelProbe.flag':b'',
                       'SelectedHistory.bin':hist.read_bytes(),
                       'ExactArcTask.bin':driver['packets']['TestPack'](b'NDMEXACTTASK0001',
                            [[origin+step,predicted,1.,30.,origin,prior,step,1.],row,seed,current,previous])})
        record.update(steel_point=int(bar)+1,station=int(station)-1,target_strain=float(raw@current+change))
        for budget in (32,80):
            role=f'H52SteelHalf{budget}'
            folder=lab/role
            inputs=common.copy()
            if budget==80:
                inputs['ExtendedHalf.flag']=b''
            if not folder.exists():
                (folder/'Input').mkdir(parents=True)
                (folder/'Native').mkdir()
                for n,data in inputs.items():
                    (folder/'Input'/n).write_bytes(data)
                driver['run'](lab,role)
            assert {p.name:p.read_bytes() for p in (folder/'Input').iterdir()}==inputs
            native=folder/'Native'
            closure=lab/(role+'-closure.json')
            assert json.loads(closure.read_bytes())['exit_code']==0
            assert json.loads((native/'Probe.txt.ProcessClosure.json').read_text('utf-8-sig'))['Passed']
            assert (native/'MainCapacity.Operators.csv').read_bytes()==operators.read_bytes()
            assert 'stop=single; accepted=0' in (native/'GuidedSummary.txt').read_text('utf-8-sig')
            files.extend([closure,*(folder/'Input').iterdir(),*(native/n for n in ('GuidedSummary.txt','Guided.log','Probe.txt.ProcessClosure.json'))])
            log=(native/'Guided.log').read_text('utf-8-sig')
            group=re.search(r'reduced \[s=1,r=([\d.E+\-]+),f=(\d+),j=(\d+),code=(\d+)\]',log)
            sample=native/'Field001.bin'
            result=dict(solved=sample.is_file(),residual=float(group[1]),calls=int(group[2]),jacobians=int(group[3]),stop_code=int(group[4]))
            if sample.is_file():
                info,x,forces,used_row,residual,used_seed=packet(sample,b'NDMGUIDEPOINT001')
                np.testing.assert_array_equal(seed,used_seed)
                np.testing.assert_array_equal(row,used_row)
                res,errors,actual,_=c.EvaluateTest(x,info[0],h[1],h[2],row,origin+step,0.)
                force_scale=h[0][3]*np.array([1.,*[h[0][4]]*3,1.,1.])
                worst=max(max(errors),max(abs(res)),max(abs(actual-forces)/force_scale),30000*abs(row@x-origin-step),
                          max(abs(residual[:56])),30000*max(abs(residual[56:60])))
                v=op@(x-current)[:56]
                advance=v@(op@chord[:56])/spacing
                assert info[11]==0 and worst<=1.e-6 and 0<advance and np.linalg.norm(v)<=3*min(advance,step)
                assert abs(info[7]-reference['steel_use'])<1.e-7 and info[6]<1.
                result.update(lambda_value=info[0],reference_lambda=reference['lambda_value'],steel_use=info[7],
                              maximum_residual_MPa=worst,seconds=info[-1])
                files.append(sample)
            record['trials'][str(budget)]=result
    finally:
        c.CloseTest()
    out=reports/'Coupled6DNativeSteelHalf52_2026-12-01.json'
    with ZipFile(out.with_suffix('.zip'),'w') as archive:
        for f in sorted(files):
            archive.writestr(ZipInfo(f.relative_to(lab).as_posix()),f.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(out.with_suffix('.zip')) as archive:
        assert archive.testzip() is None and all(archive.read(f.relative_to(lab).as_posix())==f.read_bytes() for f in files)
    record['archive_sha256']=digest(out.with_suffix('.zip'))
    driver['write'](out,record)
    print(record['trials'])


if __name__=='__main__':
    verify()
