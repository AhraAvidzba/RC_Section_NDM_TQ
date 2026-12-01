"""ДЛЯ ТЕСТОВ. Сравнивает нормальные плоскости в пространстве поля и множителя на одной материальной истории."""
import json
import os
from pathlib import Path
from runpy import run_path
import struct
import time

import numpy as np
from scipy.optimize import root

HERE=Path(__file__).resolve().parent
driver=run_path(str(HERE/'Test-NativeGuidedBranchCandidate.py'))
lab=driver['scratch']/'NativeGuidedFull1946_20261201_R10/Cold'
reports=driver['repo']/'docs/reports'


def study():
    frozen=reports/'Coupled6DCold32TensorStep_2026-12-01.json'
    panel=json.loads(frozen.read_bytes())
    assert driver['sha'](frozen.with_suffix('.npz'))==panel['fields_sha256'].upper()
    with np.load(frozen.with_suffix('.npz')) as archive:
        history=archive['history']
    read=driver['packets']['TestReadPacket']
    source=lab/'Native/MainCapacityHistory.bin.Accepted.000031.bin'
    head,offset,load,count,*pairs=read(source,b'NDMMAINHIST00003')
    assert count[0]==32 and len(history)==32
    np.testing.assert_array_equal(history, [np.r_[x,fac[-1]] for x,fac in zip(pairs[1::2],pairs[::2],strict=True)])
    ctx=run_path(str(driver['helpers']/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](lab, int(head[2]), lab/'Native/MainCapacity.Operators.csv')
    ctx.TestForcePointCount=int(head[2])
    ctx.ops.logFile(os.devnull,'-noEcho')
    tangent=run_path(str(driver['helpers']/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    dense=run_path(str(HERE/'Test-CoupledDenseASDSpeed.py'))
    dense_ops,_=dense['archive']()
    adjusted={k:list(ctx.ops.NDTest('GetResponse',1,k)) for k in ('Te','Ts','Tq','Ce','Cs','Cq')}
    model=run_path(str(HERE/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](dense_ops,json.loads((lab/'Input/MaterialContract.json').read_bytes()),adjusted)
    _, compression_limit, tension_limit, _ = struct.unpack('<i2di',(lab/'Input/PhysicalLimits.bin').read_bytes())
    assert compression_limit>0 and tension_limit==0
    grades=ctx.test_steel_contract['grades']
    steel_limits=[np.where(ctx.long,grades['A400'][side+'_limit'],grades['A240'][side+'_limit']) for side in ('tension','compression')]
    bars=np.einsum('pc,spcd->spd',ctx.axis[ctx.TestForcePointCount:],ctx.op[:,ctx.TestForcePointCount:])
    metric=run_path(str(driver['helpers']/'TestNativeSecantGuide.py'))['TestGuideMetric']()
    a,b=history[-2:]
    chord=b-a
    spacing=np.sqrt(chord[:56]@metric@chord[:56])
    geom=np.r_[metric@chord[:56]/spacing,np.zeros(4)]
    load_scale=spacing/chord[-1]
    scales=np.r_[.001/np.max(abs(ctx.op),axis=(0,1,2))[:56],np.ones(5)]
    trials=[]
    fields={}
    try:
        for z in history:
            ctx.ResponseTest(z[:60],True)
            model.commit(model.evaluate(z[:60]))
        for share in (1.,.5,.25,.75):
            row=(1.-share)*geom
            arc=share*load_scale
            for fraction in (1.,.5,2.,.25,1.5,3.,.125):
                requested=fraction*panel['step']
                target=row@b[:60]+arc*b[-1]+requested
                seed=b+chord*(requested/spacing)
                # Для ненулевой доли нагрузки исключаем lambda. Все 60 координат поля остаются независимыми.
                def lift(y):
                    field=y*scales[:60]
                    return np.r_[field,(target-row@field)/arc]
                def fun(y):
                    x=lift(y)
                    return ctx.EvaluateTest(x[:60],x[-1],offset,load,row,target,arc)[0][:60]
                def jac(y):
                    x=lift(y)
                    ctx.ResponseTest(x[:60])
                    load_column=-(ctx.L@load)*np.r_[np.ones(56),np.full(4,30000.)]
                    return (tangent(ctx,x[:60])-np.outer(load_column,row/arc))*scales[:60]
                started=time.monotonic()
                sol=root(fun,seed[:60]/scales[:60],jac=jac,method='hybr',options=dict(factor=.1,xtol=1.e-10,maxfev=90))
                x=lift(sol.x)
                residual,err,forces,_=ctx.EvaluateTest(x[:60],x[-1],offset,load,row,target,arc)
                delta=x[:56]-b[:56]
                distance=np.sqrt(delta@metric@delta)
                advance=geom[:56]@delta
                steel=bars@x[:60]
                concrete_use=model.evaluate(x[:60])[-1][:,1].max()/compression_limit
                steel_use=np.max(abs(steel)/np.where(steel>=0,*steel_limits))
                strict=max(max(abs(residual)),max(err))<=1.e-6
                local=advance>0 and distance<=3*min(advance,requested)
                trial=dict(load_share=share,fraction=fraction,lambda_value=x[-1],strict=bool(strict),local=bool(local),
                           usable=bool(strict and local and x[-1]>0 and max(concrete_use,steel_use)<=1),advance=advance,
                           distance=distance,requested=requested,errors_MPa=err.tolist(),steel_use=steel_use,concrete_use=concrete_use,
                           calls=sol.nfev,seconds=time.monotonic()-started)
                trials.append(trial)
                fields[str(len(trials))]=x
    finally:
        ctx.CloseTest()
    output=reports/'Coupled6DCold32MixedArc_2026-12-01.json'
    np.savez_compressed(output.with_suffix('.npz'),**fields)
    driver['write'](output,dict(history_sha256=driver['sha'](source),incoming_load_increment=chord[-1],
            incoming_RMS=spacing,control_target=panel['step'],fields_sha256=driver['sha'](output.with_suffix('.npz')),trials=trials))
    print(output.name,[(r['load_share'],r['fraction'],round(r['lambda_value'],5)) for r in trials if r['usable']])


if __name__=='__main__':
    study()
