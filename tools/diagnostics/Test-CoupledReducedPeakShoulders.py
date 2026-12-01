"""Проверяет вершину на фиксированной пространственной координате с точным исключением калибровок и нагрузки."""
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
from scipy.linalg import null_space
from scipy.optimize import least_squares, root


here=Path(__file__).resolve().parent
driver=run_path(str(here/'Test-CoupledConfiguredLimits.py'))


class ReducedEquilibrium:
    """Исключает только линейные условия и восстанавливает все уравнения перед принятием."""
    def __init__(self,ctx,offset,direction,projection):
        self.ctx=ctx
        self.offset=offset
        self.direction=direction
        self.projection=projection
        self.zero=np.zeros(60)
        amplitude=np.max(abs(ctx.op),axis=(0,1,2))
        assert np.all(amplitude[56:]==0) and np.all(ctx.g[56:,56:]==0) and np.all(ctx.L[56:]==0)
        assert np.all(ctx.w[:,:,56:]==0) and np.all(ctx.v[:,:,56:]==0)
        scale=.001/amplitude[:56]
        self.basis=scale[:,None]*null_space(ctx.g[56:,:56]*scale)
        columns=np.column_stack((ctx.g[:56,56:],-(ctx.L@direction)[:56]))
        self.project=null_space(columns.T).T
        self.recover=np.linalg.pinv(columns)
        np.testing.assert_allclose(self.recover@columns,np.eye(5),atol=1.e-10)
        assert self.basis.shape==(56,52) and self.project.shape==(51,56)
        self.tangent=run_path(str(driver['HELPERS']/'Native-TestASDForceContext.py'))['TestNativeJacobian']
        self.state=None
        self.last_q=None

    def restart(self,anchor,target):
        self.origin=self.basis@np.linalg.lstsq(self.basis,anchor[:56],rcond=None)[0]
        self.target=target
        self.last_q=None

    def seed(self,field):
        return np.linalg.lstsq(self.basis,field[:56]-self.origin,rcond=None)[0]

    def residual(self,q):
        if self.last_q is not None and np.array_equal(self.last_q,q):
            return self.last_error
        field=np.r_[self.origin+self.basis@q,np.zeros(4)]
        weak=self.ctx.EvaluateTest(field,0.,self.offset,self.direction,self.zero,0.,0.)[0][:56]
        self.state=np.r_[field[:56],self.recover@(-weak)]
        self.last_q=q.copy()
        self.last_error=np.r_[self.project@weak,30000*(self.projection@field[:56]-self.target)]
        return self.last_error

    def matrix(self,q):
        self.residual(q)
        tangent=self.tangent(self.ctx,self.state[:60])
        return np.vstack((self.project@tangent[:56,:56]@self.basis,30000*self.projection@self.basis))


def recorded_shoulders(ctx,history,peak,offset,direction,limits):
    """Проверяет каждое сохранённое плечо при неизменной предшествующей истории."""
    rows = []
    scaled = direction/ctx.force_scales
    for index,field in enumerate(history[:peak+2]):
        if index >= peak-1:
            _,_,forces,_ = ctx.EvaluateTest(field,0.,offset,direction,np.zeros(60),0.,0.)
            factor = ((forces-offset)/ctx.force_scales)@scaled/(scaled@scaled)
            row = dict(index=index+1,recorded_lambda=factor)
            previous = history[index-1] if index else np.zeros(60)
            try:
                corrected,witness = driver['correct_witness'](ctx,field,previous,factor,direction,offset)
            except AssertionError as error:
                row['failure'] = str(error)
            else:
                row.update(witness)
                row.update(driver['measures'](ctx,corrected,limits))
            rows.append(row)
        ctx.ResponseTest(field,True)
    return rows


def verify(group,key,resolution,recorded_history):
    source=json.loads((group/f'OpenSeesCapacityEvidence-{key}.json').read_bytes())['cases'][key]
    assert not source['vba_confirmed_capacity'] and source['peak'] is None
    result=json.loads((group/'Results.json').read_bytes())['cases'][key]
    case=json.loads((driver['ROOT']/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())['cases'][key]
    data=(group/key/'History.bin').read_bytes()
    width,=struct.unpack_from('<i',data)
    history=np.frombuffer(data[4:],'<f8').reshape(-1,width)
    peak=source['peak_index']-1
    assert width==60 and 0<peak<len(history)-1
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
    n=int(packet[0][2])
    ctx=run_path(str(helpers/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](reference,n,reference/'Native/MainCapacity.Operators.csv')
    ctx.TestForcePointCount=n
    ctx.ops.logFile(os.devnull,'-noEcho')
    rsc,rs,modulus=result['steel_MPa']
    assert ctx.E==modulus
    ctx.fy_c[:,ctx.long]=rsc
    ctx.fy_t[:,ctx.long]=rs
    if recorded_history:
        try:
            rows=recorded_shoulders(ctx,history,peak,offset,direction,case['limits'])
        finally:
            ctx.CloseTest()
        summary=dict(path=key,source_history_sha256=hashlib.sha256(data).hexdigest().upper(),rows=rows)
        (group/key/'RecordedShoulders.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
        print(key,[(row['index'],row.get('factor')) for row in rows],flush=True)
        return
    weight=np.sqrt(ctx.weights/(ctx.weights.sum()*3))
    operators=(ctx.op[:,:,:,:56]*weight[None,:,None,None]*
               np.sqrt([1,1,1,.5,.5,.5])[None,None,:,None]).reshape(-1,56)
    def norm(field):
        return np.linalg.norm(operators@field[:56])
    left=peak-1
    right=peak+1
    samples=history[left:right+1]
    span=norm(samples[-1]-samples[0])
    row=operators.T@(operators@(samples[-1]-samples[0])[:56])/span
    arc=samples[:,:56]@row
    assert np.all(np.diff(arc)>0),arc
    solver=ReducedEquilibrium(ctx,offset,direction,row)
    time_start=monotonic()
    attempts=[]
    fields=[]
    accepted=[]
    last=samples[0]
    complete=True
    try:
        for field in history[:left+1]:
            ctx.ResponseTest(field,True)
        for side in range(2):
            for step in range(1,resolution+1):
                fraction=step/resolution
                prediction=(1-fraction)*samples[side]+fraction*samples[side+1]
                coordinate=prediction[:56]@row
                increment=(arc[side+1]-arc[side])/resolution
                solver.restart(last,coordinate)
                guess=solver.seed(prediction)
                fits=[]
                for method in ('hybr','trf','restarted-hybr'):
                    if monotonic()-time_start>100:
                        break
                    if method=='trf':
                        solution=least_squares(solver.residual,guess,jac=solver.matrix,x_scale='jac',
                                               max_nfev=70,ftol=1.e-12,gtol=1.e-12,xtol=1.e-12)
                    else:
                        solution=root(solver.residual,guess,jac=solver.matrix,method='hybr',options={'maxfev':110,'xtol':1.e-10})
                    error=solver.residual(solution.x)
                    guess=solution.x
                    state=solver.state.copy()
                    _,residual,forces,_=ctx.EvaluateTest(state[:60],state[-1],offset,direction,np.r_[row,np.zeros(4)],coordinate,0.)
                    motion=norm(state[:60]-last)
                    gap=norm(state[:60]-prediction)
                    # Локальная окрестность определяется общими плечами и продвижением по координате.
                    local=motion<=3*increment and gap<=.5*span
                    entry=dict(side=side+1,part=fraction,method=method,lambda_value=state[-1],
                               tensor_step=motion,tensor_gap=gap,control_increment=increment,local=bool(local),
                               normalized_residual_MPa=max(residual),reduced_residual_MPa=max(abs(error)),
                               resultants_N_Nmm=forces.tolist())
                    fits.append(entry)
                    if local and state[-1]>0 and max(residual)<=1.e-6:
                        use=driver['measures'](ctx,state[:60],case['limits'])
                        entry.update(use)
                        if max(use.values())<=1.:
                            accepted.append(entry)
                            fields.append(state)
                            ctx.ResponseTest(state[:60],True)
                            last=state[:60]
                            break
                attempts.append(fits)
                if len(accepted)!=side*resolution+step:
                    complete=False
                    break
            if not complete:
                break
    finally:
        ctx.CloseTest()
    out=group/key/f'ReducedShoulders{resolution}.json'
    packet=out.with_suffix('.npz')
    np.savez_compressed(packet,states=np.asarray(fields))
    summary=dict(path=key,source_history_sha256=hashlib.sha256(data).hexdigest().upper(),
                 fields_sha256=hashlib.sha256(packet.read_bytes()).hexdigest().upper(),
                 source_peak_index=peak+1,subdivisions=resolution,complete=complete,
                 seconds=monotonic()-time_start,accepted=accepted,attempts=attempts)
    out.write_text(json.dumps(summary,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(key,resolution,complete,[row['lambda_value'] for row in accepted],flush=True)


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('group',type=Path)
    parser.add_argument('key')
    parser.add_argument('resolution',type=int,choices=(1,2,4,8),nargs='?')
    parser.add_argument('--recorded-history',action='store_true',help='Проверить три сохранённых поля без изменения их истории.')
    parser.add_argument('--worker',action='store_true',help=argparse.SUPPRESS)
    args=parser.parse_args()
    if args.recorded_history == (args.resolution is not None):
        parser.error('Выберите число подшагов или повтор сохранённой истории.')
    if not args.worker:
        try:
            answer=subprocess.run([sys.executable,'-B',__file__,*sys.argv[1:],'--worker'],
                                  timeout=135,stderr=subprocess.DEVNULL)
        except subprocess.TimeoutExpired:
            raise SystemExit('Достигнут лимит независимой проверки 135 с.') from None
        raise SystemExit(answer.returncode)
    verify(args.group,args.key,args.resolution,args.recorded_history)
