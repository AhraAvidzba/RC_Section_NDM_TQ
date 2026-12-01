"""Один ограниченный пространственный проход от принятого конца уточнённой холодной ветви NMTQ."""
import argparse
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
import time
import traceback
from types import SimpleNamespace

repo=Path(__file__).resolve().parents[2]
tools=repo/'tmp/material-consistency'
reports=repo/'docs/reports'
scratch=Path('D:/CodexScratch/RC_Section_NDM_TQ')
lab=scratch/'FullNMTQFromColdSpatialTail_20261201'
case=scratch/'Gate1946ASDValidatedPeak_20261201/NMTQFirstPeak'
dense=scratch/'Verify1925ASDFusedNMTQGroup01_20261130'
fields=reports/'Coupled6DSpatialPeakColdFields_2026-12-01.json'
bound=1e-6
groups=3

def load(p):return json.loads(p.read_bytes())
def sha(p):return hashlib.sha256(p.read_bytes()).hexdigest().upper()
def write(p,data):
    tmp=p.with_suffix('.tmp.json');tmp.write_text(json.dumps(data,ensure_ascii=False,allow_nan=False,indent=2),encoding='utf-8');tmp.replace(p)
def waitfile(p,stop):
    while not p.is_file():
        if time.monotonic()>stop or (lab/'halt').exists():raise TimeoutError(str(p.name))
        time.sleep(.025)
def supervise():
    common=run_path(str(Path(__file__).with_name('Test-CoupledSpatialContinuation.py')))
    sample=common['memory']();assert common['has_reserve'](sample),sample
    lab.mkdir();beg=time.monotonic();end=beg+240
    base=Path(os.environ['LOCALAPPDATA'])/'Programs/Python/Python312/python.exe'
    env=dict(os.environ,PYTHONPATH=os.pathsep.join(map(str,[scratch/'CoupledEvidencePython',scratch/'OpenSeesCoupled/Lib/site-packages'])),OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1',PYTHONDONTWRITEBYTECODE='1')
    write(lab/'Plan.json',dict(deadline_monotonic=end,begin_monotonic=beg,limit_seconds=240,working_stop_seconds=231,
        max_probes=48,min_fraction_incoming=1/64,max_fraction_incoming=8,positive_lambda_required=True,criterion='strict+oriented+physical; dense material before commit; equilibrium material bracket or near-boundary load estimate',initial_memory=sample))
    children=[];reason='completed'
    try:
        for role in ['solve',*[str(i) for i in range(groups)]]:
            children.append(subprocess.Popen([str(base),'-B',__file__,role],env=env,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,creationflags=subprocess.CREATE_NO_WINDOW))
        while children[0].poll() is None:
            sample=common['memory']()
            if time.monotonic()>=end-.6 or not common['has_reserve'](sample) or any(p.poll() not in (None,0) for p in children[1:]):
                reason='deadline' if time.monotonic()>=end-.6 else 'memory_or_material_worker_failure'
                break
            time.sleep(.15)
    finally:
        (lab/'halt').touch()
        for p in children:
            if p.poll() is None:
                try:p.wait(timeout=min(.12,max(.001,end-time.monotonic())))
                except subprocess.TimeoutExpired:p.kill()
            p.wait()
        write(lab/'Closure.json',dict(reason=reason,wall_s=time.monotonic()-beg,exit_codes=[p.returncode for p in children],pids=[p.pid for p in children]))

def material(part):
    import numpy as np
    import openseespy.opensees as ops
    stop=load(lab/'Plan.json')['deadline_monotonic']-.7
    waitfile(lab/'Setup.npz',stop)
    with np.load(lab/'Setup.npz') as z:op=z['op'][part];prefix=z['prefix']
    contract=load(case/'Input/MaterialContract.json');args=[contract['concrete_E_MPa'],contract['poisson']]
    for branch,seq in contract['uniaxial_tables'].items():
        for k,q in enumerate(('e','s','d')):args.extend(['-'+branch+q,*[r[k] for r in seq]])
    assert ops.version()=='3.8.0' and len(op)==567
    ops.wipe();ops.model('basic','-ndm',3,'-ndf',3);ops.logFile(os.devnull,'-noEcho')
    for tag in range(1,len(op)+1):ops.nDMaterial('ASDConcrete3D',tag,*args,'-tangent')
    def apply(state,probe,commit):
        strains=np.einsum('pcd,d->pc',op,state)
        total=np.zeros((len(op),2)) if probe else None
        for tag,(xx,yy,zz,xy,xz,yz) in enumerate(strains,1):
            ops.NDTest('SetStrain',tag,xx,yy,zz,xy,yz,xz)
            if probe:total[tag-1]=ops.NDTest('GetResponse',tag,'equivalentTotalStrain')
            if commit:ops.NDTest('CommitState',tag)
        if probe:
            assert np.isfinite(total).all()
            k=int(np.argmax(total[:,1]))
            return dict(Xt=float(total[:,0].max()),Xc=float(total[k,1]),point=k,station=part-1)
    for i,st in enumerate(prefix):
        rec=apply(st,i==len(prefix)-1,True)
    write(lab/f'mat{part}_0.json',rec)
    seq=0
    try:
        while not (lab/'halt').exists():
            seq+=1;p=lab/f'request{seq}.json'
            try:waitfile(p,stop)
            except TimeoutError:return
            req=load(p)
            if req['action']=='probe':rec=apply(req['field'],True,False)
            else:
                assert req['action']=='commit'
                for tag in range(1,len(op)+1):ops.NDTest('CommitState',tag)
                rec={'committed':True}
            write(lab/f'mat{part}_{seq}.json',rec)
    finally:ops.wipe()

def solve():
    import numpy as np
    from scipy.optimize import root
    plan=load(lab/'Plan.json');beg=plan['begin_monotonic'];stop=beg+231
    def check():
        if time.monotonic()>stop:raise TimeoutError('working budget')
    base=run_path(str(Path(__file__).with_name('Test-CoupledColdPeakBoundary.py')))
    args=SimpleNamespace(case=case,helpers=tools,fields=fields)
    prefix,last,actual0,row0,info,offset,direction=base['TestReadColdState'](args,'r2_p029')
    _,previous,_,_,infop,_,_=base['TestReadColdState'](args,'r2_p028')
    assert np.array_equal(previous,prefix[-1]) and len(prefix)==16
    history=np.vstack((prefix,last));x0=np.r_[last,info[3]];x1=np.r_[previous,infop[3]]
    denseproof=load(dense/'DenseOperatorSelection.json')
    old_material=load(reports/'Coupled6DColdPeakCompleteMaterialHistory_2026-12-01.json')
    assert old_material['verified'] and old_material['source_capture_sha256']==sha(case/'Native/ArcControllerCapture.bin')
    operator=dense/'Native/MainCapacity.Operators.csv'
    assert denseproof['merged_SHA256']==old_material['operator_sha256']==sha(operator)
    assert denseproof['source_SHA256']==sha(case/'Native/MainCapacity.Operators.csv')
    _,_,_,_,coords,_,B,G=run_path(str(tools/'Check-TestHardHalfSteps.py'))['TestOperators'](operator,60,587)
    denseop=np.array([B[:567]+i*.001*G[:567] for i in (-1,0,1)])
    dat=lab/'Setup.tmp.npz';np.savez(dat,op=denseop,prefix=history);dat.replace(lab/'Setup.npz')
    ctx=run_path(str(tools/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](case,289,case/'Native/MainCapacity.Operators.csv')
    ctx.ops.logFile(os.devnull,'-noEcho');ctx.TestForcePointCount=289
    jac=run_path(str(tools/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    weights=ctx.weights/(3*ctx.weights.sum())
    metric_factor=(ctx.op[:,:,:,:56]*np.sqrt(weights[:,None]*[1,1,1,.5,.5,.5])[None,:,:,None]).reshape(-1,56)
    metric=metric_factor.T@metric_factor
    length=lambda v:float(np.sqrt(v@metric@v))
    d0=length((x0-x1)[:56]);step=d0
    loadcol=-(ctx.L@direction)*np.r_[np.ones(56),np.full(4,30000)]
    scales=np.r_[.001/np.max(abs(ctx.op),axis=(0,1,2))[:56],np.ones(5)]
    grades=ctx.test_steel_contract['grades']
    steel_t=np.where(ctx.long,grades['A400']['tension_limit'],grades['A240']['tension_limit'])
    steel_c=np.where(ctx.long,grades['A400']['compression_limit'],grades['A240']['compression_limit'])
    assert struct.unpack('<i2di',(case/'Input/PhysicalLimits.bin').read_bytes())[1:3]==(.0035,0.)
    def steel(state):
        eps=np.einsum('spcd,d,pc->sp',ctx.op[:,289:],state[:60],ctx.axis[289:])
        utilization=abs(eps)/np.where(eps>=0,steel_t,steel_c)
        s,p=np.unravel_index(int(np.argmax(utilization)),utilization.shape)
        return dict(use=float(utilization[s,p]),grade='A400' if ctx.long[p] else 'A240',strain=float(eps[s,p]),station=int(s)-1,point=int(p))
    def responses(seq):
        out=[]
        for j in range(groups):
            p=lab/f'mat{j}_{seq}.json';waitfile(p,stop);out.append(load(p))
        return out
    def concrete(out):
        rec=max(out,key=lambda a:a['Xc']).copy();rec.update(peak_tensile_measure=max(x['Xt'] for x in out),use=rec['Xc']/.0035,xy_mm=coords[rec['point'],:2].tolist())
        return rec
    report=dict(status='restoring',source_case=str(case),source_capture_sha256=old_material['source_capture_sha256'],operators_sha256=denseproof['source_SHA256'],dense_operator_sha256=sha(operator),
        material_sha256=sha(case/'Input/MaterialContract.json'),steel_sha256=sha(case/'Input/SteelContract.json'),forced_path='λ*All6',initial_lambda=x0[-1],prefix_count=17,
        initial_secant_length=d0,given_lambda_peak=float(load(fields)['summary'][1]['peak']['lambda_value']),records=[],material_confirmed=False)
    def save(status):
        report['status']=status;report['elapsed_seconds']=time.monotonic()-beg;write(lab/'Run.json',report)
    seq=0
    try:
        for st in prefix:check();ctx.ResponseTest(st,True)
        residual,errors,restored,_=ctx.EvaluateTest(last,x0[-1],offset,direction,row0,info[8],info[7])
        assert max(max(errors),max(abs(residual)),max(abs(restored-actual0)/ctx.force_scales))<=bound
        ctx.ResponseTest(last,True)
        c0=concrete(responses(0));s0=steel(x0)
        original=old_material['histories']['2'];assert original['end']=='r2_p029' and abs(c0['Xc']-original['max_Xt_Xc_per_step'][-1][1])<1e-14
        use0=max(c0['use'],s0['use']);report['anchor']=dict(concrete=c0,steel=s0,errors_MPa=errors.tolist(),resultants=restored.tolist(),material_log_checked_location_steps=original['checked_location_steps'])
        save('anchor_verified');lastaccepted=0;upper=None;prev_use=None
        for j in range(1,49):
            check();movement=(x0-x1)[:56];spacing=length(movement);row=np.r_[metric@movement/spacing,np.zeros(4)]
            target=float(row@x0[:60]+step);pred=x0+step/spacing*(x0-x1);lastq=None;record=None;calls=0
            def f(q):
                nonlocal lastq,record,calls
                check();state=q*scales
                if lastq is None or not np.array_equal(lastq,q):
                    record=ctx.EvaluateTest(state[:60],state[-1],offset,direction,row,target,0.);lastq=q.copy();calls+=1
                return record[0]
            def J(q):
                f(q);mat=np.zeros((61,61));mat[:60,:60]=jac(ctx,(q*scales)[:60]);mat[:60,60]=loadcol;mat[60,:56]=30000*row[:56]
                return mat*scales[None,:]
            answer=root(f,pred/scales,jac=J,method='hybr',options=dict(xtol=1e-10,maxfev=75,factor=.1))
            f(answer.x);state=answer.x*scales;res,err,forces,_=record
            d=(state-x0)[:56];dist=length(d);advance=float(row[:56]@d)
            strict=max(max(abs(res)),max(err))<=bound
            local=dist>0 and advance>0 and dist<=3*step and advance/dist>=1/3
            item=dict(trial=j,from_trial=lastaccepted,step=step,lambda_value=float(state[-1]),resultants=forces.tolist(),errors_MPa=err.tolist(),max_abs_60_MPa=float(max(abs(res[:60]))),
                projection_error_MPa=float(abs(res[60])),advance=advance,distance=dist,cosine=(advance/dist if dist else 0.),equilibrium=bool(strict),local=bool(local),calls=calls,accepted=False)
            report['records'].append(item)
            np.savez(lab/f'Probe{j:02}.npz',state=state,predictor=pred,projection=row,target=target,all_residuals=res,six_resultants=forces,target_forces=offset+state[-1]*direction)
            if strict and local:
                seq+=1;write(lab/f'request{seq}.json',dict(action='probe',field=state[:60].tolist()));cv=concrete(responses(seq));sv=steel(state)
                u=max(cv['use'],sv['use']);item.update(concrete=cv,steel=sv,material_use=u,dense_location_checks=1701)
                if state[-1]<=0:
                    save('positive_load_range_ended_before_material');break
                if u>1:
                    upper=dict(step=step,u=u,lam=float(state[-1]),trial=j);item['reason']='outside_material_uncommitted'
                    step*=min(.85,max(.15,(1-use0)/(u-use0)*.998))
                    save('localizing_material');continue
                if u>=.99 and upper and upper['step']>=step:
                    delta=abs(state[-1]-upper['lam']);tol=min(.1,.02*abs(state[-1]))
                    item.update(remaining_lambda_bound=delta,remaining_lambda_tolerance=tol,material_bracket_high=upper['trial'])
                    if delta<=tol:
                        report.update(material_confirmed=True,material_limit_trial=j,governing='concrete_compression' if cv['use']>=sv['use'] else sv['grade'])
                        save('localized_material_on_admissible_equilibrium');break
                seq+=1;write(lab/f'request{seq}.json',dict(action='commit'));responses(seq);ctx.ResponseTest(state[:60],True)
                item['accepted']=True;item['lambda_increased']=bool(state[-1]>x0[-1]);lastaccepted=j
                x1,x0=x0,state;prev_use,use0=use0,u
                upper=None
                factor=1.35 if item['cosine']>.8 and calls<=35 else (1. if item['cosine']>.58 else .7)
                step=min(8*d0,dist*factor)
            else:step*=.5
            save('continuing')
            if step<d0/64:save('minimum_step_without_local_strict_equilibrium');break
        else:save('probe_limit')
    except TimeoutError:save('time_budget')
    finally:ctx.CloseTest()

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('role',choices=['run','solve','0','1','2']);args=p.parse_args()
    try:
        if args.role=='run':supervise()
        elif args.role=='solve':solve()
        else:material(int(args.role))
    except Exception:
        if lab.exists():(lab/(args.role+'.error')).write_text(traceback.format_exc(),encoding='utf-8')
        raise
