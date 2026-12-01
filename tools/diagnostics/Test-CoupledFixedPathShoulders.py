"""Проверяет сохранённый локальный максимум на двух разбиениях с одной материальной историей."""
import argparse
import json
import os
from pathlib import Path
from runpy import run_path
import struct

import numpy as np


here=Path(__file__).resolve().parent
driver=run_path(str(here/'Test-CoupledConfiguredLimits.py'))


def verify(group,key):
    results=json.loads((group/'Results.json').read_bytes())
    source=json.loads((group/f'OpenSeesCapacityEvidence-{key}.json').read_bytes())['cases'][key]
    assert not results['cases'][key]['has_ultimate'] and source['peak'] is None
    data=(group/key/'History.bin').read_bytes()
    width,=struct.unpack_from('<i',data)
    history=np.frombuffer(data[4:],'<f8').reshape(-1,width)
    peak=source['peak_index']-1
    assert 0<peak<len(history)-1
    case=json.loads((driver['ROOT']/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())['cases'][key]
    selected=run_path(str(here/'Run-CoupledCapacityRegression.py'))['SCALED'][case['path']]
    mask=np.array([i in selected for i in range(6)])
    x,y=case['reference_mm']
    def center(v):
        n,mx,my,t,qx,qy=v
        return np.array([n,mx+y*n,my+x*n,t+x*qy-y*qx,qx,qy])
    direction=center(np.where(mask,case['loads'],0))
    offset=center(np.where(mask,0,case['loads']))
    helpers=driver['HELPERS']
    reference=group/'Independent/Cold'
    packet=run_path(str(helpers/'TestFixedProjectionVBA.py'))['TestReadPacket'](reference/'Native/MainCapacityHistory.bin',b'NDMMAINHIST00003')
    concrete_count=int(packet[0][2])
    build=run_path(str(helpers/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext']
    trials=[]
    for subdivisions in (1,2,4):
        ctx=build(reference,concrete_count,reference/'Native/MainCapacity.Operators.csv')
        ctx.ops.logFile(os.devnull,'-noEcho')
        ctx.TestForcePointCount=concrete_count
        rsc,rs,modulus=results['cases'][key]['steel_MPa']
        assert ctx.E==modulus
        ctx.fy_c[:,ctx.long]=rsc
        ctx.fy_t[:,ctx.long]=rs
        first=peak-1
        resolved=[]
        error=None
        try:
            for field in history[:first+1]:
                ctx.ResponseTest(field,True)
            scaled=direction/ctx.force_scales
            previous=history[first]
            for side in (peak,peak+1):
                left,right=history[side-1:side+1]
                for step in range(1,subdivisions+1):
                    sample=left+(right-left)*step/subdivisions
                    _,_,force,_=ctx.EvaluateTest(sample,0.,offset,direction,np.zeros(60),0.,0.)
                    guess=((force-offset)/ctx.force_scales)@scaled/(scaled@scaled)
                    field,row=driver['correct_witness'](ctx,sample,previous,guess,direction,offset)
                    row.update(driver['measures'](ctx,field,case['limits']))
                    assert max(row[name] for name in ('bar_compression','bar_tension','hoop','concrete_compression'))<=1.
                    row.update(side=side+1,part=step/subdivisions)
                    resolved.append(row)
                    ctx.ResponseTest(field,True)
                    previous=field
        except AssertionError as failed:
            error=str(failed)
        finally:
            ctx.CloseTest()
        trials.append(dict(subdivisions=subdivisions,states=resolved,complete=error is None,error=error))
    destination=group/key/'IndependentShoulders.json'
    destination.write_text(json.dumps(dict(path=key,source_peak_index=peak+1,trials=trials),ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(key,[(x['subdivisions'],x['complete'],[s['factor'] for s in x['states']]) for x in trials])


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('group',type=Path)
    parser.add_argument('key')
    args=parser.parse_args()
    verify(args.group,args.key)
