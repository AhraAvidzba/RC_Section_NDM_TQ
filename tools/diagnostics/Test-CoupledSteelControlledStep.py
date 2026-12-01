"""ДЛЯ ТЕСТОВ. Два физических шага VBA по деформации наиболее нагруженной стали на сохранённой истории."""
import json
import os
import sys
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
import numpy as np

HERE=Path(__file__).resolve().parent
driver=run_path(str(HERE/'Test-NativeGuidedBranchCandidate.py'))
LAB=driver['scratch']/'NativeGuidedFull1946_20261201_R07'
reports=driver['repo']/'docs/reports'
read_packet=driver['packets']['TestReadPacket']
pack=driver['packets']['TestPack']
digest=driver['sha']


def verify():
    source=LAB/'H40/Input'
    vectors=read_packet(source/'SelectedHistory.bin',b'NDMMAINHIST00003')
    task,spatial_row,*_=read_packet(source/'ExactArcTask.bin',b'NDMEXACTTASK0001')
    previous,current=vectors[-3],vectors[-1]
    concrete=int(vectors[0][2])
    total=int(vectors[0][1])
    read_ops=run_path(str(driver['helpers']/'Check-TestHardHalfSteps.py'))['TestOperators']
    operators=LAB/'H40/Native/MainCapacity.Operators.csv'
    *_,axes,B,gradient=read_ops(operators,len(current),total)
    bar_axes=axes[concrete:]
    stations=np.stack([B[concrete:]+s*.001*gradient[concrete:] for s in (-1,0,1)])
    rows=np.einsum('pc,spcd->spd',bar_axes,stations)
    strain=rows@current
    grades=json.loads((source/'SteelContract.json').read_bytes())['grades']
    limits=[np.where(bar_axes[:,2]==1,grades['A400'][side+'_limit'],grades['A240'][side+'_limit']) for side in ('tension','compression')]
    uses=abs(strain)/np.where(strain>=0,*limits)
    side,point=np.unravel_index(uses.argmax(),uses.shape)
    row=rows[side,point]*np.sign(strain[side,point])
    incoming=current-previous
    advance=task[6]*float(row@incoming)/float(spatial_row@incoming)
    origin=float(row@current)
    assert advance>0 and int(vectors[3][0])==40
    record=dict(source_sha256=digest(source/'SelectedHistory.bin'),station=int(side)-1,
                steel_point=int(point)+1,initial_strain=float(strain[side,point]),initial_use=float(uses[side,point]),
                steel_increment=advance,runs=[])
    files=[]
    for role,fraction in [('H40SteelMid',.5),('H41SteelEnd',1.)]:
        path=LAB/role
        path.mkdir()
        inp=path/'Input'
        inp.mkdir()
        native=path/'Native'
        native.mkdir()
        for src in (LAB/'Cold/Input').iterdir():
            (inp/src.name).write_bytes(src.read_bytes())
        for flag in ('Single.flag','ShortProbe.flag'):
            (inp/flag).touch()
        target=origin+fraction*advance
        current=vectors[-1]
        previous=vectors[-3]
        # Прогноз использует только последние два собственных поля и их множители. Цель остаётся фиксированной.
        last=float(row@current)
        prior=float(row@previous)
        ratio=(target-last)/(last-prior)
        assert ratio>0
        seed=current+ratio*(current-previous)
        factor=vectors[-2][-1]+ratio*(vectors[-2][-1]-vectors[-4][-1])
        (inp/'SelectedHistory.bin').write_bytes(pack(b'NDMMAINHIST00003',vectors))
        (inp/'ExactArcTask.bin').write_bytes(pack(b'NDMEXACTTASK0001',[[target,factor,1.,30.,last,prior,target-last,1.],row,seed,current,previous]))
        driver['run'](LAB,role)
        assert json.loads((native/'Probe.txt.ProcessClosure.json').read_text('utf-8-sig'))['Passed']
        fields=native/'Field001.bin'
        log=(native/'Guided.log').read_text('cp1251')
        entry=dict(history=int(vectors[3][0]),requested_strain=target,strict_local=False,
                   wall_seconds=json.loads((LAB/(role+'-closure.json')).read_bytes())['wall_s'])
        record['runs'].append(entry)
        files.extend(inp.iterdir())
        files.extend(native/n for n in ('GuidedSummary.txt','Guided.log','Probe.txt.ProcessClosure.json'))
        if not fields.exists():
            break
        files.append(fields)
        info,x,forces,used_row,residual,guess=read_packet(fields,b'NDMGUIDEPOINT001')
        scales=vectors[0][3]*np.array([1.,*[vectors[0][4]]*3,1.,1.])
        errors=[max(abs(residual[:56])),30000*max(abs(residual[56:60])),30000*abs(row@x-target),
                max(abs(forces-vectors[1]-info[0]*vectors[2])/scales)]
        assert np.array_equal(row,used_row) and np.array_equal(seed,guess)
        assert max(errors)<=1.e-6 and info[11]==0 and max(info[6:8])<=1
        # Ориентация и расстояние измеряются в тензорной метрике, отдельно от величины приращения деформации стержня.
        metric=run_path(str(driver['helpers']/'TestNativeSecantGuide.py'))['TestGuideMetric']()
        chord=(current-previous)[:56]
        delta=(x-current)[:56]
        length=np.sqrt(chord@metric@chord)
        forward=delta@metric@chord/length
        distance=np.sqrt(delta@metric@delta)
        local=0<forward and distance<=3*min(forward,ratio*length)
        entry.update(strict_local=bool(local),lambda_value=info[0],errors_MPa=errors,steel_use=info[7],
                     concrete_use=info[6],seconds=info[-1],native_oriented='oriented=True' in log)
        if not local or not entry['native_oriented']:
            break
        vectors=list(vectors)
        vectors[3]=[len(vectors[4::2])+1]
        vectors.extend(([1.,info[0]],x))
    # Эталон читается после нативных проб и закрытия Excel.
    proof=json.loads((reports/'Coupled6DCold40SteelControl_2026-12-01.json').read_bytes())
    assert proof['steel_control']['station']==record['station'] and proof['steel_control']['point_after_concrete']==record['steel_point']
    ref=proof['subdivision']
    for item,expected in zip(record['runs'],(ref['midpoint_lambda'],ref['updated_end']['lambda_value'])):
        item['external_lambda']=expected
        if item['strict_local']:
            item['lambda_difference']=item['lambda_value']-expected
    output=reports/'Coupled6DNativeSteelControl_2026-12-01.json'
    with ZipFile(output.with_suffix('.zip'),'w') as archive:
        for p in sorted(files):
            archive.writestr(ZipInfo(p.relative_to(LAB).as_posix()),p.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(output.with_suffix('.zip')) as archive:
        assert archive.testzip() is None and all(archive.read(p.relative_to(LAB).as_posix())==p.read_bytes() for p in files)
    record['archive_sha256']=digest(output.with_suffix('.zip'))
    driver['write'](output,record)
    print(output.name)


def replay():
    """Повторно собирает шесть усилий с фактически принятым первым полем VBA и проверяет плотный бетонный набор."""
    output=reports/'Coupled6DNativeSteelControl_2026-12-01.json'
    record=json.loads(output.read_bytes())
    case=LAB/'H40SteelMid'
    history=read_packet(case/'Input/SelectedHistory.bin',b'NDMMAINHIST00003')
    concrete=int(history[0][2])
    assert digest(case/'Input/SelectedHistory.bin')==record['source_sha256']
    operators=case/'Native/MainCapacity.Operators.csv'
    assert operators.read_bytes()==(LAB/'Cold/Native/MainCapacity.Operators.csv').read_bytes()
    ctx=run_path(str(driver['helpers']/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](case,concrete,operators)
    ctx.ops.logFile(os.devnull,'-noEcho')
    dense=run_path(str(HERE/'Test-CoupledDenseASDSpeed.py'))
    op,_=dense['archive']()
    model=run_path(str(HERE/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](op,
        json.loads((case/'Input/MaterialContract.json').read_bytes()),json.loads((dense['lab']/'Adjusted.json').read_bytes()))
    try:
        for x in history[5::2]:
            ctx.ResponseTest(x,True)
            model.commit(model.evaluate(x))
        for role,entry in zip(('H40SteelMid','H41SteelEnd'),record['runs']):
            if not entry['strict_local']:
                break
            info,x,forces,row,*_=read_packet(LAB/role/'Native/Field001.bin',b'NDMGUIDEPOINT001')
            res,errors,actual,_=ctx.EvaluateTest(x,info[0],history[1],history[2],row,entry['requested_strain'],0.)
            assert max(max(abs(res)),max(errors))<1.e-6
            trial=model.evaluate(x)
            concrete_use=float(trial[-1][:,1].max()/.0035)
            assert abs(concrete_use-entry['concrete_use'])<1.e-8
            entry.update(independent_errors_MPa=errors.tolist(),independent_concrete_use=concrete_use,
                         independent_actual_forces=actual.tolist(),dense_concrete_locations=int(np.prod(op.shape[:2])))
            model.commit(trial)
            ctx.ResponseTest(x,True)
    finally:
        ctx.CloseTest()
    driver['write'](output,record)


if __name__=='__main__':
    if sys.argv[1:]!=['--replay']:
        verify()
    replay()
