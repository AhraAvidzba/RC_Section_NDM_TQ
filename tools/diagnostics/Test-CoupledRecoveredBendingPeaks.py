"""Перепроверяет отдельные развороты нагрузки My на двух разрешениях от одной принятой истории."""
import argparse
import json
from pathlib import Path
from runpy import run_path

import numpy as np
from scipy.optimize import root


here=Path(__file__).resolve().parent
driver=run_path(str(here/'Test-CoupledConcreteLoadDirections.py'))
solver_type=run_path(str(here/'Test-CoupledRecoveryMaterialRoot.py'))['MaterialRoot']


def shoulder(case,file,full,index,divisions):
    # index — индекс локального максимума в массиве с нулевой нумерацией.
    # В префикс включены состояния до левого плеча включительно.
    solver=solver_type(case,history_file=file,prefix=index)
    left,middle,right=full[index-1:index+2]
    span=right[:56]-left[:56]
    distance=np.sqrt(span@solver.metric@span)
    row=solver.metric@span/distance
    records=[]
    try:
        for a,b in ((left,middle),(middle,right)):
            step=(row@(b[:56]-a[:56]))/divisions
            if step<=0:
                return dict(complete=False,end='nonmonotone-control',points=records)
            for i in range(1,divisions+1):
                guess=a+(b-a)*i/divisions
                solver.origin=solver.basis@np.linalg.lstsq(solver.basis,solver.states[-1][:56],rcond=None)[0]
                seed=np.linalg.lstsq(solver.basis,guess[:56]-solver.origin,rcond=None)[0]
                solver.linear_control=(row,row@guess[:56])
                solver.last_q=None
                fit=root(solver.evaluate,seed,jac=solver.matrix,method='hybr',options={'maxfev':100,'xtol':1.e-10})
                residual=solver.evaluate(fit.x)
                z=solver.state.copy()
                _,err,forces,_=solver.ctx.EvaluateTest(z[:60],z[-1],solver.base,solver.direction,np.zeros(60),0.,0.)
                dx=z[:56]-solver.states[-1][:56]
                length=np.sqrt(dx@solver.metric@dx)
                offset=z[:56]-guess[:56]
                gap=np.sqrt(offset@solver.metric@offset)
                use=solver.dense.evaluate(z[:60])[2][:,1].max()/solver.limit
                eps=np.einsum('spcd,d,pc->sp',solver.ctx.op[:,solver.count:],z[:60],solver.ctx.axis[solver.count:])
                grades=solver.ctx.test_steel_contract['grades']
                positive,negative=[np.where(solver.ctx.long,grades['A400'][side+'_limit'],grades['A240'][side+'_limit'])
                                   for side in ('tension','compression')]
                steel=abs(eps)/np.where(eps>=0,positive,negative)
                ok=bool(max(err[:3])<=1.e-6 and abs(residual[-1])<=1.e-6 and z[-1]>0 and
                        row@dx>0 and length<=3*step and gap<=step and max(use,steel.max())<=1.)
                records.append(dict(accepted=ok,lambda_value=z[-1],maximum_residual_MPa=max(err[:3]),
                                    resultant_N_Nmm=forces.tolist(),control_MPa=residual[-1],concrete_use=use,
                                    steel_use=steel.max(),field_difference=gap,step=step,distance=length))
                if not ok:
                    return dict(complete=False,end='unresolved',points=records)
                solver.commit(z)
                solver.states.append(z)
        return dict(complete=True,end='right-shoulder',points=records,
                    maximum=max([left[-1]]+[r['lambda_value'] for r in records]))
    finally:
        solver.ctx.CloseTest()


def run(key):
    case=driver['driver']['scratch']/'ConcretePeakPrecision_20261201/Directions'/key
    data=json.loads((case/'NativeEvidence.json').read_bytes())['runs']['Cold']['longest_accepted']
    native=case/'Cold/Native'/data['file']
    assert driver['sha'](native)==data['sha256']
    packets=driver['read_packet'](native,b'NDMMAINHIST00003')
    full=np.array([np.r_[x,lam[1]] for x,lam in zip(packets[5::2],packets[4::2],strict=True)])
    peaks=[i for i in range(1,len(full)-1) if full[i-1,-1]<full[i,-1]>full[i+1,-1]]
    historical=full[peaks[0],-1]
    late=[i for i in peaks if full[i,-1]>historical]
    result=dict(source_SHA256=data['sha256'],first_peak=historical,last=full[-1,-1],checked={})
    for i in late:
        result['checked'][str(i+1)]=dict(original=full[i,-1],resolutions=[
            shoulder(case,data['file'],full,i,n) for n in (1,2)])
    dest=driver['reports']/f'Coupled6DRecoveredPeaks{key}_2026-12-01.json'
    driver['driver']['write'](dest,result)
    print(key,[(k,[r['complete'] for r in v['resolutions']]) for k,v in result['checked'].items()])


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('case',choices=('MyPlus','MyMinus'))
    run(parser.parse_args().case)
