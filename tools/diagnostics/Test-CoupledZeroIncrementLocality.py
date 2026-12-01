"""Контроль одной точки NMTQ до/после commit и пробных корней из замороженной истории."""
import json
import os
from pathlib import Path
from runpy import run_path
import subprocess
import sys
import time
import traceback

here=Path(__file__).resolve().parent
h=run_path(str(here/'Test-CoupledFullBranchDenseRestart.py'))
repo,tools,case,tail=h['repo'],h['tools'],h['case'],h['lab']
lab=h['prior']['scratch']/'FullNMTQZeroIncrementLocality_20261201'
load,write,sha=h['load'],h['write'],h['sha']

def audit():
    import numpy as np
    from scipy.optimize import root
    beg=time.monotonic();ctx=run_path(str(tools/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](case,289,case/'Native/MainCapacity.Operators.csv');ctx.TestForcePointCount=289;ctx.ops.logFile(os.devnull,'-noEcho')
    jac=run_path(str(tools/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    raw=load(tail/'Run.json');rec=[r for r in raw['records'] if r['accepted']];last,pre=rec[-1],rec[-2]
    with np.load(tail/'Selected.npz') as z:history=z['history'];assert len(history)==32
    with np.load(tail/f"Probe{last['trial']:03}.npz") as z:
        x=z['state'];oldrow=z['projection'];oldt=float(z['target']);loads=z['target_forces']
    with np.load(tail/f"Probe{pre['trial']:03}.npz") as z:xprev=z['state']
    assert np.array_equal(history[-1],x[:60]) and np.array_equal(history[-2],xprev[:60])
    import struct
    direction=np.array(struct.unpack('<i6di',(case/'Input/CapacityLoad.bin').read_bytes())[1:7]);zero=np.zeros(6);assert np.array_equal(direction*x[-1],loads)
    factors=np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum())*[1,1,1,.5,.5,.5]);fac=(ctx.op[:,:,:,:56]*factors[None,:,:,None]).reshape(-1,56);metric=fac.T@fac
    norm=lambda d:float(np.sqrt(d[:56]@metric@d[:56]));sec=x-xprev;ds=norm(sec);proj=np.r_[metric@sec[:56]/ds,np.zeros(4)];target=float(proj@x[:60])
    scales=np.r_[.001/np.max(abs(ctx.op),axis=(0,1,2))[:56],np.ones(5)];loadcol=-(ctx.L@direction)*np.r_[np.ones(56),np.full(4,30000)]
    parts={};r=dict(start_lambda=float(x[-1]),incoming_spatial_RMS=ds,accepted_history_length=len(history),source_archive_sha=sha(tail/'Selected.npz'))
    def observe(state,row=proj,t=target):
        return ctx.EvaluateTest(state[:60],state[-1],zero,direction,row,t,0.)
    def matrix(state,row):
        a=np.zeros((61,61));a[:60,:60]=jac(ctx,state[:60]);a[:60,60]=loadcol;a[60,:56]=30000*row[:56]
        return a
    def describe(label,state,result,row=proj):
        residual,errors,forces,net=result;mat=matrix(state,row);vals=np.linalg.svd(mat*scales[None,:],compute_uv=False)
        parts.update({label+'_residual':residual.copy(),label+'_forces':forces.copy(),label+'_state':state.copy(),label+'_singular':vals.copy(),label+'_jacobian':mat.copy()})
        return dict(errors_MPa=errors.tolist(),max_abs_residual_MPa=float(max(abs(residual))),forces=forces.tolist(),singular_max=float(vals[0]),singular_min=float(vals[-1]),condition=float(vals[0]/vals[-1]),numerical_rank=int(np.linalg.matrix_rank(mat*scales)))
    def true_stress():
        return np.array([ctx.ops.NDTest('GetStress',tag) for tag in range(1,3*len(ctx.coords)+1)]).reshape(3,len(ctx.coords),6)[...,[0,1,2,3,5,4]]
    for st in history[:-1]:ctx.ResponseTest(st,True)
    before=observe(x,oldrow,oldt);r['before_commit']=describe('old',x,before,oldrow);sigold=true_stress()
    before2=observe(x,oldrow,oldt);assert np.array_equal(before[0],before2[0])
    net_commit=ctx.ResponseTest(x[:60],True);committed=true_stress()
    r['max_native_stress_change_at_commit_MPa']=float(abs(committed-sigold).max())
    r['max_composite_stress_change_at_commit_MPa']=float(abs(net_commit-before[3]).max())
    post=observe(x);newstress=true_stress();r['zero_increment_after_commit']=describe('post',x,post)
    r['zero_increment_post_stress_change_by_station_MPa']=abs(newstress-committed).max(axis=(1,2)).tolist()
    netdiff=post[3]-net_commit;parts['concrete_stress_before']=sigold;parts['concrete_stress_after_zero']=newstress;parts['composite_stress_delta']=netdiff
    steelchange=(post[3][:,289:]+newstress[:,289:])-(net_commit[:,289:]+committed[:,289:])
    r['max_steel_axial_constitutive_change_MPa']=float(abs(steelchange).max())
    contrib=[]
    for key,sel in [('concrete',slice(0,289)),('steel_replacing_concrete',slice(289,None))]:
        weak=np.einsum('pcd,pc->d',ctx.w[sel],netdiff[1,sel])+np.einsum('pcd,pc->d',ctx.v[sel],(netdiff[2,sel]-netdiff[0,sel])/.002)
        weak[56:]*=30000;parts[key+'_delta_weak']=weak;contrib.append(dict(group=key,max_weak_change_MPa=float(max(abs(weak))),governing_row=int(abs(weak).argmax()+1)))
    r['zero_increment_weak_delta_groups']=contrib
    r['force_jump_N_Nmm']=(post[2]-before[2]).tolist()
    r['repeat_zero_trial_identical_without_commit']=bool(np.array_equal(post[0],observe(x)[0]))
    mat=matrix(x,proj);right=np.linalg.solve(mat*scales[None,:],np.r_[np.zeros(60),30000.])*scales
    ray=sec/ds
    def info(d):
        size=norm(d)
        return dict(rms=size,projection=float(proj@d[:60]),cosine=float(proj@d[:60]/size) if size else None,delta_lambda=float(d[-1]))
    r['analytic_right_tangent_per_unit_projected_RMS']=info(right);parts['right']=right;parts['incoming_unit_secant']=ray
    r['initial_linear_zero_projection_correction']=info(np.linalg.solve(mat*scales[None,:],-post[0])*scales)
    fd=[]
    for frac in [1e-1,1e-2,1e-3,1e-4,1e-5,1e-6]:
        delta=ds*frac;state=x+ray*delta
        val=observe(state,proj,target+delta)
        deriv=(val[0][:60]-post[0][:60])/delta;expected=(mat@ray)[:60]
        fd.append(dict(fraction_of_incoming=frac,errors_MPa=val[1].tolist(),max_delta_from_zero_MPa=float(max(abs(val[0][:60]-post[0][:60]))),
            relative_tangent_difference=float(np.linalg.norm(deriv-expected)/max(1.,np.linalg.norm(expected)))))
    r['incoming_finite_differences']=fd
    def solve(seed,mode,local_target):
        n=60 if mode=='fixed_lambda' else 61;lastq=None;ob=None
        def f(q):
            nonlocal lastq,ob
            if time.monotonic()-beg>65:raise TimeoutError('fixed-history audit budget')
            if lastq is None or not np.array_equal(q,lastq):
                full=q*scales[:n];state=np.r_[full,x[-1]] if n==60 else full
                ob=observe(state,proj,local_target);lastq=q.copy()
            return ob[0][:n]
        def J(q):
            f(q);full=q*scales[:n];state=np.r_[full,x[-1]] if n==60 else full
            return (matrix(state,proj)*scales[None,:])[:n,:n]
        ans=root(f,seed[:n]/scales[:n],jac=J,method='hybr',options=dict(maxfev=100,xtol=1.e-10,factor=.1))
        f(ans.x);state=ans.x*scales[:n];state=np.r_[state,x[-1]] if n==60 else state
        return state,ob
    with np.load(tail/'Probe015.npz') as z:lastrejected=z['state']
    roots={}
    for name,seed,mode in [('same_plane_from_current',x,'arc'),('same_plane_from_last_rejected',lastrejected,'arc'),('fixed_lambda_from_current',x,'fixed_lambda')]:
        state,out=solve(seed,mode,target);root_info=describe(name,state,out)
        root_info.update(info(state-x));root_info['strict']=bool(max(out[1][:3] if mode=='fixed_lambda' else out[1])<=1.e-6);roots[name]=root_info
    r['roots']=roots
    for a in raw['records'][-3:]:
        with np.load(tail/f"Probe{a['trial']:03}.npz") as z:st=z['state']
        r.setdefault('old_small_steps',[]).append(dict(trial=a['trial'],requested=a['step'],from_origin=info(st-x),from_zero_plane_found_root=info(st-parts['same_plane_from_last_rejected_state'])))
    write(lab/'Audit.json',r);np.savez_compressed(lab/'Audit.npz',**parts);ctx.CloseTest()

if __name__=='__main__':
    try:
        if sys.argv[1]=='run':
            m=run_path(str(here/'Test-CoupledSpatialContinuation.py'));assert m['has_reserve'](m['memory']());lab.mkdir();beg=time.monotonic()
            py=Path(os.environ['LOCALAPPDATA'])/'Programs/Python/Python312/python.exe'
            env=dict(os.environ,PYTHONPATH=os.pathsep.join(map(str,[h['prior']['scratch']/'CoupledEvidencePython',h['prior']['scratch']/'OpenSeesCoupled/Lib/site-packages'])),OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1',PYTHONDONTWRITEBYTECODE='1')
            p=subprocess.Popen([str(py),'-B',__file__,'worker'],env=env,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,creationflags=subprocess.CREATE_NO_WINDOW)
            try:
                while p.poll() is None:
                    if time.monotonic()-beg>75 or not m['has_reserve'](m['memory']()):raise TimeoutError()
                    time.sleep(.15)
            finally:
                if p.poll() is None:p.kill()
                p.wait();write(lab/'Closure.json',dict(pid=p.pid,exit_code=p.returncode,wall_s=time.monotonic()-beg))
            if p.returncode:raise RuntimeError('See worker.error')
        else:audit()
    except Exception:
        if lab.exists():(lab/(sys.argv[1]+'.error')).write_text(traceback.format_exc(),encoding='utf-8')
        raise
