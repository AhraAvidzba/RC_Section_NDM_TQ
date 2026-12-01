"""Ищет локальное продолжение загруженной ветви по тому же явному пути с независимым откликом OpenSees."""
import argparse
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
from time import monotonic

import numpy as np


here=Path(__file__).resolve().parent
driver=run_path(str(here/'Test-CoupledConfiguredLimits.py'))


def tangent_step(ctx,previous,current,direction,last_factor,prior_factor):
    """Строит касательную всех уравнений равновесия с переменным множителем."""
    native=run_path(str(driver['HELPERS']/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    operators=ctx.op.reshape(-1,60)
    scale=np.ones(60)
    scale[:56]=.001/np.max(abs(operators[:,:56]),axis=0)
    ctx.ResponseTest(current)
    matrix=np.column_stack((native(ctx,current)*scale,-ctx.L@direction))
    _,singular,rows=np.linalg.svd(matrix,full_matrices=True)
    field=scale*rows[-1,:60]
    incoming=operators@(current-previous)
    outgoing=operators@field
    before=float(np.linalg.norm(incoming))
    after=float(np.linalg.norm(outgoing))
    if not before or not after:
        raise ValueError('Касательная или предыдущий шаг не меняют физическое поле.')
    cosine=float((incoming@outgoing)/(before*after))
    if abs(cosine)<.05:
        return current-previous,last_factor-prior_factor,dict(direction='secant',tangent_cosine=abs(cosine))
    multiplier=np.copysign(before/after,cosine)
    return field*multiplier,rows[-1,-1]*multiplier,dict(direction='tangent',
           tangent_cosine=abs(cosine),second_singular_relative=singular[-1]/singular[0])


def continue_tail(group,key,reference,control='secant',force_only=False):
    root=driver['ROOT']
    case=json.loads((root/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())['cases'][key]
    outcome=json.loads((group/'Results.json').read_bytes())['cases'][key]
    assert not outcome['has_ultimate'] and outcome['terminal_lambda']>0
    data=(group/key/'History.bin').read_bytes()
    width,=struct.unpack_from('<i',data)
    history=np.frombuffer(data[4:],'<f8').reshape(-1,width)
    assert len(history)>2 and width==60
    select=run_path(str(here/'Run-CoupledCapacityRegression.py'))['SCALED'][case['path']]
    mask=np.array([i in select for i in range(6)])
    x,y=case['reference_mm']
    def center(v):
        n,mx,my,t,qx,qy=v
        return np.array([n,mx+y*n,my+x*n,t+x*qy-y*qx,qx,qy])
    direction=center(np.where(mask,case['loads'],0))
    offset=center(np.where(mask,0,case['loads']))
    helpers=driver['HELPERS']
    packet=run_path(str(helpers/'TestFixedProjectionVBA.py'))['TestReadPacket'](reference/'Native/MainCapacityHistory.bin',b'NDMMAINHIST00003')
    n=int(packet[0][2])
    fc,ft,modulus=outcome['steel_MPa']
    context=run_path(str(helpers/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext']
    full_operators=None
    if force_only:
        sampler=run_path(str(helpers/'Native-TestASDForceContext.py'))['TestForceContext']
        control_context=context(reference,n,reference/'Native/MainCapacity.Operators.csv')
        try:
            omitted=np.flatnonzero(control_context.weights[:n]==0)
            assert len(omitted)>0 and not control_context.w[omitted].any() and not control_context.v[omitted].any()
            full_operators=control_context.op[:,:n].copy()
            hardening=control_context.H
        finally:
            control_context.CloseTest()
        dense_type=run_path(str(here/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures']
        benchmark=run_path(str(here/'Test-CoupledDenseASDSpeed.py'))['lab']
        contract=json.loads((reference/'Input/MaterialContract.json').read_bytes())
        adjusted=json.loads((benchmark/'Adjusted.json').read_bytes())
    def replay(prefix,reduced):
        if reduced:
            ctx=sampler(reference,n)
            ctx.H=hardening
            dense=dense_type(full_operators,contract,adjusted)
        else:
            ctx=context(reference,n,reference/'Native/MainCapacity.Operators.csv')
            ctx.TestForcePointCount=n
            dense=None
        ctx.ops.logFile(os.devnull,'-noEcho')
        assert ctx.E==modulus
        ctx.fy_c[:,ctx.long]=fc;ctx.fy_t[:,ctx.long]=ft
        for field in history[:prefix]:
            ctx.ResponseTest(field,True)
            if dense is not None:
                dense.commit(dense.evaluate(field))
        return ctx,dense
    def usage_at(ctx,field,dense):
        if dense is None:
            return driver['measures'](ctx,field,case['limits'])
        concrete=dense.evaluate(field)[2][:,1].max()/case['limits'][2]
        count=ctx.TestForcePointCount
        eps=np.einsum('spcd,d,pc->sp',ctx.op[:,count:],field,ctx.axis[count:])
        bars=eps[:,ctx.long]
        return dict(concrete_compression=concrete,bar_compression=max(0.,-bars.min())/case['limits'][0],
                    bar_tension=max(0.,bars.max())/case['limits'][1],hoop=np.max(abs(eps[:,~ctx.long]))/.02)
    def commit(ctx,field,dense):
        ctx.ResponseTest(field,True)
        if dense is not None:
            dense.commit(dense.evaluate(field))
    accepted=[]; rejected=[]; fields=[]; terminal='budget';started=monotonic()
    ctx=None
    try:
        for prefix in range(len(history)-1,max(1,len(history)-8),-1):
            ctx,dense=replay(prefix,force_only)
            previous,seed=history[prefix-1:prefix+1]
            _,_,forces,_=ctx.EvaluateTest(seed,0.,offset,direction,np.zeros(60),0.,0.)
            scaled=direction/ctx.force_scales
            factor=((forces-offset)/ctx.force_scales)@scaled/(scaled@scaled)
            try:
                current,row=driver['correct'](ctx,seed,previous,factor,direction,offset)
                break
            except AssertionError as error:
                rejected.append(dict(prefix=prefix,error=str(error)))
                ctx.CloseTest();ctx=None
        if ctx is None:
            raise RuntimeError(f'Нет независимого начального равновесия для последних участков {key}: {rejected}')
        row.update(usage_at(ctx,current,dense))
        row['source_prefix']=prefix
        commit(ctx,current,dense)
        accepted.append(row)
        fields.append(current)
        prior=row['factor']
        ratio=.5
        step=current-previous; load_step=0.; orientation={}
        select_direction=control=='tangent'
        while monotonic()-started<85 and len(accepted)<60:
            if select_direction:
                step,load_step,orientation=tangent_step(ctx,previous,current,direction,accepted[-1]['factor'],prior)
                select_direction=False
            trial=current+ratio*step
            factor=accepted[-1]['factor']+ratio*load_step
            try:
                field,info=driver['correct'](ctx,trial,current,factor,direction,offset)
                if info['factor']<=0:
                    ratio*=.5
                    if ratio<1/512:
                        terminal='positive-load-range'
                        break
                    continue
                usage=usage_at(ctx,field,dense)
                if max(usage.values())>1:
                    ratio*=.5
                    if ratio<1/512:
                        terminal='material-unresolved'
                        break
                    continue
            except AssertionError as error:
                rejected.append(dict(ratio=ratio,error=str(error)))
                ratio*=.5
                if ratio<1/512:
                    terminal='local-unresolved'
                    break
                continue
            info.update(usage)
            info.update(orientation)
            info['tensor_increment']=float(np.linalg.norm(np.einsum('spcd,d->spc',ctx.op,field-current)))
            remaining=max(usage.values())
            preceding=max(accepted[-1][name] for name in usage)
            prior=accepted[-1]['factor']
            accepted.append(info)
            fields.append(field)
            commit(ctx,field,dense)
            previous,current=current,field
            if .99<=remaining<=1 and preceding<remaining:
                estimate=abs(info['factor']-prior)*(1-remaining)/(remaining-preceding)
                if estimate<=.02*info['factor']:
                    info['endpoint_factor_estimate']=estimate
                    terminal='material'
                    break
            ratio=1.25
            step=current-previous; load_step=accepted[-1]['factor']-prior
            select_direction=control=='tangent'
    finally:
        if ctx is not None:
            ctx.CloseTest()
    result=dict(path=key,control=control,force_only=force_only,source_states=len(history),termination=terminal,
                seconds=monotonic()-started,accepted=accepted,rejected=rejected)
    if force_only:
        checked,_=replay(prefix,False)
        try:
            max_residual=0.
            max_measure_difference=0.
            for field,row in zip(fields,accepted,strict=True):
                _,residual,_,_=checked.EvaluateTest(field,row['factor'],offset,direction,np.zeros(60),0.,0.)
                max_residual=max(max_residual,max(residual[:3]))
                proof=driver['measures'](checked,field,case['limits'])
                max_measure_difference=max(max_measure_difference,max(abs(row[k]-v) for k,v in proof.items()))
                checked.ResponseTest(field,True)
            assert max_residual<=1.e-6 and max_measure_difference<=1.e-6
            result['full_point_replay']=dict(maximum_residual_MPa=max_residual,maximum_utilization_difference=max_measure_difference)
        finally:
            checked.CloseTest()
    name='IndependentTangentTail' if control=='tangent' else 'IndependentTail'
    if force_only:
        name+='ForceOnly'
    data=group/key/(name+'.npz')
    np.savez_compressed(data,fields=fields)
    result['fields_sha256']=hashlib.sha256(data.read_bytes()).hexdigest().upper()
    out=data.with_suffix('.json')
    out.write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(key,terminal,len(accepted),accepted[-1])


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('group',type=Path)
    parser.add_argument('key')
    parser.add_argument('reference',type=Path)
    parser.add_argument('--control',choices=('secant','tangent'),default='secant')
    parser.add_argument('--force-only',action='store_true',help='Исключить точки нулевого веса из сборки с полным независимым повтором.')
    parser.add_argument('--worker',action='store_true',help=argparse.SUPPRESS)
    args=parser.parse_args()
    if not args.worker:
        # Нативный пересчёт материала выполняется в том же дочернем процессе.
        # Если один вызов не вернётся, срок проверки не зависит от цикла Python.
        try:
            completed=subprocess.run([sys.executable,'-B',__file__,*sys.argv[1:],'--worker'],timeout=160)
        except subprocess.TimeoutExpired:
            raise SystemExit('Независимая проба прервана после 160 с. Предел остаётся открытым.') from None
        raise SystemExit(completed.returncode)
    continue_tail(args.group,args.key,args.reference,args.control,args.force_only)
