"""Ищет локальное продолжение загруженной ветви по тому же явному пути с независимым откликом OpenSees."""
import argparse
import json
import os
from pathlib import Path
from runpy import run_path
import struct
from time import monotonic

import numpy as np


here=Path(__file__).resolve().parent
driver=run_path(str(here/'Test-CoupledConfiguredLimits.py'))


def continue_tail(group,key,reference):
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
    def replay(prefix):
        ctx=context(reference,n,reference/'Native/MainCapacity.Operators.csv')
        ctx.ops.logFile(os.devnull,'-noEcho')
        ctx.TestForcePointCount=n
        assert ctx.E==modulus
        ctx.fy_c[:,ctx.long]=fc;ctx.fy_t[:,ctx.long]=ft
        for field in history[:prefix]:
            ctx.ResponseTest(field,True)
        return ctx
    accepted=[]; rejected=[]; terminal='budget';started=monotonic()
    ctx=None
    try:
        for prefix in range(len(history)-1,max(1,len(history)-8),-1):
            ctx=replay(prefix)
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
        row.update(driver['measures'](ctx,current,case['limits']))
        row['source_prefix']=prefix
        ctx.ResponseTest(current,True)
        accepted.append(row)
        prior=row['factor']
        ratio=.5
        while monotonic()-started<85 and len(accepted)<60:
            trial=current+ratio*(current-previous)
            factor=accepted[-1]['factor']+ratio*(accepted[-1]['factor']-prior)
            try:
                field,info=driver['correct'](ctx,trial,current,factor,direction,offset)
                usage=driver['measures'](ctx,field,case['limits'])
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
            remaining=max(usage.values())
            preceding=max(accepted[-1][name] for name in usage)
            prior=accepted[-1]['factor']
            accepted.append(info)
            ctx.ResponseTest(field,True)
            previous,current=current,field
            if .99<=remaining<=1 and preceding<remaining:
                estimate=abs(info['factor']-prior)*(1-remaining)/(remaining-preceding)
                if estimate<=.02*info['factor']:
                    info['endpoint_factor_estimate']=estimate
                    terminal='material'
                    break
            ratio=1.25
    finally:
        if ctx is not None:
            ctx.CloseTest()
    result=dict(path=key,source_states=len(history),termination=terminal,
                seconds=monotonic()-started,accepted=accepted,rejected=rejected)
    out=group/key/'IndependentTail.json'
    out.write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(key,terminal,len(accepted),accepted[-1])


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('group',type=Path)
    parser.add_argument('key')
    parser.add_argument('reference',type=Path)
    args=parser.parse_args()
    continue_tail(args.group,args.key,args.reference)
