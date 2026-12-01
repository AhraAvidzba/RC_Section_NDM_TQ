"""Проверка разрешения известного равновесия H28 половинным физическим шагом в той же плоскости управления."""
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import subprocess
import sys
import time

ROOT=Path(__file__).resolve().parents[2]
REPORTS=ROOT/'docs/reports'
HERE=ROOT/'tools/diagnostics'
HELPERS=ROOT/'tmp/material-consistency'
SCRATCH=Path('D:/CodexScratch/RC_Section_NDM_TQ')
CASE=SCRATCH/'NativeGuidedFull1946_20261201_R01/H17'
def report(name):
    return REPORTS/('Coupled6DH28'+name+'_2026-12-01.json')
OUT=report('StepResolution')
def read(p):
    return json.loads(p.read_bytes())
def sha(p):
    return hashlib.sha256(p.read_bytes()).hexdigest().upper()
def write(p,v):
    p.write_text(json.dumps(v,ensure_ascii=False,indent=2,allow_nan=False)+'\n',encoding='utf-8')
def worker(start):
    import numpy as np
    from scipy.optimize import root
    load=report('Projection');arc=report('ArcMaterialTangent');orig=read(load);reference=read(arc)
    pins={str(p.relative_to(ROOT)):sha(p) for p in (load,load.with_suffix('.npz'),arc,arc.with_suffix('.npz'),Path(__file__))}
    assert reference['source_sha256']==sha(load) and reference['source_npz_sha256']==sha(load.with_suffix('.npz'))
    with np.load(load.with_suffix('.npz')) as z:
        history=z['history_28_fields_and_lambda'];row=z['projection12'];ds=float(z['vba_step'])
    with np.load(arc.with_suffix('.npz')) as z:
        end=z[f"physical{len(reference['physical_checks']):02}_state"];scales=z['scale']
    assert history.shape==(28,61) and end[-1]==reference['physical_checks'][-1]['lambda_value']
    packet=run_path(str(HELPERS/'TestFixedProjectionVBA.py'))['TestReadPacket']
    inp=packet(CASE/'Input/SelectedHistory.bin',b'NDMMAINHIST00003')
    for i,(par,field) in enumerate(zip(inp[4::2],inp[5::2],strict=True)):
        assert np.array_equal(history[i],np.r_[field,par[1]])
    for i in range(11):
        f=CASE/'Native'/f'Field{i+1:03}.bin'
        assert sha(f)==orig['accepted_field_packets_sha256'][i];meta,field,*_=packet(f,b'NDMGUIDEPOINT001')
        assert np.array_equal(history[17+i],np.r_[field,meta[0]])
    zero,direction=inp[1:3];last=history[-1];previous=history[-2]
    ctx=run_path(str(HELPERS/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](CASE,289,CASE/'Native/MainCapacity.Operators.csv')
    ctx.TestForcePointCount=289;ctx.ops.logFile(os.devnull,'-noEcho')
    adjusted={k:list(ctx.ops.NDTest('GetResponse',1,k)) for k in ('Te','Ts','Tq','Ce','Cs','Cq')}
    opfile=SCRATCH/'Verify1925ASDFusedNMTQGroup01_20261130/Native/MainCapacity.Operators.csv'
    pins['dense_operators']=sha(opfile)
    *_,B,G=run_path(str(HELPERS/'Check-TestHardHalfSteps.py'))['TestOperators'](opfile,60,587)
    denseop=np.array([B[:567]+i*.001*G[:567] for i in (-1,0,1)])
    dense=run_path(str(HERE/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](denseop,read(CASE/'Input/MaterialContract.json'),adjusted)
    sparse=run_path(str(HERE/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](ctx.op[:,:289],read(CASE/'Input/MaterialContract.json'),adjusted)
    for v in history:
        ctx.ResponseTest(v[:60],True);dense.commit(dense.evaluate(v[:60]));sparse.commit(sparse.evaluate(v[:60]))
    limit_file=CASE/'Input/PhysicalLimits.bin'
    import struct
    _,clim,tlim,_=struct.unpack('<i2di',limit_file.read_bytes());assert clim==.0035 and tlim==0
    grades=ctx.test_steel_contract['grades']
    pos,neg=[np.where(ctx.long,grades['A400'][side+'_limit'],grades['A240'][side+'_limit']) for side in ('tension','compression')]
    weights=np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum())*[1,1,1,.5,.5,.5])
    wm=(ctx.op[:,:,:,:56]*weights[None,:,:,None]).reshape(-1,56);metric=wm.T@wm
    def norm(v):
        return float(np.sqrt(v[:56]@metric@v[:56]))
    def cosine(v,w):
        return float(v[:56]@metric@w[:56]/(norm(v)*norm(w)))
    def angle(v,w):
        return float(np.degrees(np.arccos(np.clip(cosine(v,w),-1,1))))
    assert np.allclose(row[:56],metric@(last-previous)[:56]/norm(last-previous),atol=1e-14)
    c=float(row@last[:60]);assert c+ds==orig['full_target']
    tangent=run_path(str(HELPERS/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    column=-(ctx.L@direction)*np.r_[np.ones(56),np.full(4,30000)]
    attempts=[];arrays=dict(projection=row,scale=scales,H28=last,H27=previous,original_endpoint=end)
    result=dict(source_SHA256=pins,H28_lambda=float(last[-1]),ds=ds,row_at_H28=c,incoming_RMS=norm(last-previous),load_direction=direction.tolist(),
       history_count=28,extra_commits=0,commit_ids=[],attempts=attempts,force_order=['N','Mx','My','T','Qx','Qy'],
       material_coverage=dict(sparse_concrete_per_station=289,dense_strength_points=225,dense_boundary_points=342,stations=[-1,0,1],steel_per_station=20,compression_limit=clim,steel_grades=grades),
       groups=['weak_56','gauges_4','six_resultants','projection'],projection_fixed_for_both_segments=True,budget_s=120)
    def save(status):
        result.update(status=status,worker_s=time.monotonic()-start)
        write(OUT,result);np.savez_compressed(OUT.with_suffix('.npz'),**arrays)
    def elapsed_check():
        if time.monotonic()-start>113:raise TimeoutError()
    def mat(x):
        m=dense.evaluate(x[:60]);eps=np.einsum('spcd,d,pc->sp',ctx.op[:,289:],x[:60],ctx.axis[289:]);su=abs(eps)/np.where(eps>=0,pos,neg)
        i,j=np.unravel_index(su.argmax(),su.shape)
        v=m[-1];k=int(v[:,1].argmax());return m,dict(Xt=float(v[:,0].max()),Xc=float(v[k,1]),compression_use=float(v[k,1]/clim),
             maximum_point_1based=k%567+1,maximum_station=k//567-1,steel_use=float(su[i,j]),steel_grade='A400' if ctx.long[j] else 'A240',steel_station=int(i)-1,steel_point_1based=int(j)+1,steel_epsilon=float(eps[i,j]))
    def jac(x):
        mat0=np.zeros((61,61));mat0[:60,:60]=tangent(ctx,x[:60]);mat0[:60,-1]=column;mat0[-1,:56]=30000*row[:56]
        return mat0*scales
    start_state=last;incoming=last-previous;count=28
    def assess(x,label,fraction,seed,elapsed,nf,nj,status):
        target=c+fraction*ds
        res,err,f,_=ctx.EvaluateTest(x[:60],x[-1],zero,direction,row,target,0.)
        delta=x-start_state;dist=norm(delta);advance=float(row@delta[:60]);h=target-float(row@start_state[:60]);orient=advance>0 and dist<=3*min(advance,h) and cosine(delta,incoming)>0
        strict=max(max(abs(res)),max(err))<=1e-6
        m,materials=mat(x);valid=bool(strict and orient and x[-1]>0 and max(materials['steel_use'],materials['compression_use'])<=1)
        if strict:
            sm=sparse.evaluate(x[:60])[-1];w=list(map(int,sm.argmax(axis=0)))
            direct=np.array([ctx.ops.NDTest('GetResponse',(i//289)*309+i%289+1,'equivalentTotalStrain') for i in w])
            materials['sparse_dominant_native_minus_vector_max_abs']=float(np.max(abs(direct-sm[w])))
            assert materials['sparse_dominant_native_minus_vector_max_abs']<=1e-10
        n=len(attempts)+1;pref=f'trial{n:02}_'
        attempts.append(dict(id=n,history=count,method=label,target_fraction=fraction,delta_projection=h,lambda_value=float(x[-1]),strict=bool(strict),locally_oriented=bool(orient),
            admissible=valid,signed_projection=advance,RMS=dist,angle_to_original_projection_deg=angle(delta,last-previous),angle_to_incoming_segment_deg=angle(delta,incoming),
            angle_to_known_full_chord_deg=angle(delta,end-last),errors_MPa=err.tolist(),max_abs_full_residual_MPa=float(max(abs(res))),forces=f.tolist(),target_forces=(x[-1]*direction).tolist(),
            material=materials,function_calls=nf,jacobian_calls=nj,solver_code=status,seconds=elapsed))
        for key,val in dict(state=x,seed=seed,residual=res,forces=f,material_measures=m[-1]).items():arrays[pref+key]=val.copy()
        save('checking');return (x.copy(),n) if valid else None
    def solve(label,fraction,seed):
        elapsed_check();target=c+fraction*ds;t=time.monotonic();cache=[None,None]
        def F(q):
            elapsed_check()
            if cache[0] is None or not np.array_equal(q,cache[0]):
                x=q*scales;cache[:]=[q.copy(),ctx.EvaluateTest(x[:60],x[-1],zero,direction,row,target,0.)[0].copy()]
            return cache[1]
        def J(q):
            F(q);return jac(q*scales)
        sol=root(F,seed/scales,jac=J,method='hybr',options=dict(xtol=1e-10,maxfev=100,factor=.1))
        return assess(sol.x*scales,label,fraction,seed,time.monotonic()-t,int(sol.nfev),int(sol.njev),int(sol.status))
    def tangent_seed(x,from_fraction,to_fraction):
        ctx.EvaluateTest(x[:60],x[-1],zero,direction,row,c+from_fraction*ds,0.)
        rhs=np.zeros(61);rhs[-1]=30000*(to_fraction-from_fraction)*ds
        return x+scales*np.linalg.solve(jac(x),rhs)
    try:
        one=assess(end,'reintegrated original physical endpoint',1.,end,0.,0,0,0)
        assert one is not None
        half=solve('linear interpolation on full chord',.5,last+.5*(end-last))
        if not half:half=solve('backward material tangent from one-step root',.5,tangent_seed(end,1,.5))
        known={1.:end}
        for f in (.75,.875,.75,.625,.5,.375,.25):
            if half:break
            if f in known:continue
            near=min(known,key=lambda x:abs(x-f));v=known[near]
            found=solve('same H28 backward tangent from '+str(near),f,tangent_seed(v,near,f))
            if not found:found=solve('linear interpolation on full chord',f,last+f*(end-last))
            if found:
                known[f]=found[0]
                if f==.5:half=found
                else:
                    half=solve('same H28 backward tangent from '+str(f),.5,tangent_seed(found[0],f,.5))
        if half:
            mid,idx=half
            for f in (.25,.75):
                if f in known or time.monotonic()-start>50:continue
                probe=solve('frozen H28 interpolation between neighboring known fields',f,(last+mid)*.5 if f==.25 else (mid+end)*.5)
                if probe:known[f]=probe[0]
            ctx.ResponseTest(mid[:60],True);dense.commit(dense.evaluate(mid[:60]));sparse.commit(sparse.evaluate(mid[:60]));count=29
            result['extra_commits']=1;result['commit_ids']=[idx];start_state=mid;incoming=mid-last
            save('half committed in independent copy')
            full=solve('previous full physical root on the updated history',1.,end)
            if not full:full=solve('half-step chord extrapolation on updated history',1.,mid+(mid-last))
            if not full:full=solve('updated material tangent from midpoint',1.,tangent_seed(mid,.5,1.))
            if not full:
                bridge=solve('three-quarter predictor after sole midpoint commit',.75,mid+.5*(end-mid))
                if bridge:full=solve('uncommitted three-quarter tangent to full target',1.,tangent_seed(bridge[0],.75,1.))
            if full:
                other,index=full
                e0,e1=attempts[0],attempts[index-1]
                result['comparison']=dict(one_step_trial=1,midpoint_trial=idx,two_step_trial=index,
                    lambda_difference=float(other[-1]-end[-1]),lambda_relative_difference=float((other[-1]-end[-1])/end[-1]),field_difference_RMS=norm(other-end),
                    RMS_relative_to_full_chord=norm(other-end)/norm(end-last),increment_1_RMS=norm(mid-last),increment_2_RMS=norm(other-mid),
                    midpoint_to_end_turn_deg=angle(mid-last,other-mid),one_step_angle_deg=angle(end-last,last-previous),
                    first_increment_angle_deg=angle(mid-last,last-previous),whole_chord_angle_difference_deg=angle(other-last,end-last),
                    material_difference={k:e1['material'][k]-e0['material'][k] for k in ['Xt','Xc','compression_use','steel_use']},
                    max_pairwise_material_measure_differences=np.max(abs(arrays[f'trial{index:02}_material_measures']-arrays['trial01_material_measures']),axis=0).tolist())
                save('two_step_endpoint_reached')
            else:save('midpoint_only_updated_full_unresolved')
        else:save('no_admissible_midpoint_in_tested_trials')
    except TimeoutError:
        save('time_limit')
    finally:ctx.CloseTest()
if __name__=='__main__':
    if len(sys.argv)>1:worker(float(sys.argv[1]))
    else:
        common=run_path(str(HERE/'Test-CoupledSpatialContinuation.py'))
        assert common['has_reserve'](common['memory']()) and not OUT.exists() and not OUT.with_suffix('.npz').exists()
        env=dict(os.environ,PYTHONPATH=os.pathsep.join(map(str,[SCRATCH/'CoupledEvidencePython',SCRATCH/'OpenSeesCoupled/Lib/site-packages'])),OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1',PYTHONDONTWRITEBYTECODE='1')
        t=time.monotonic();proc=subprocess.Popen([sys.executable,'-B',__file__,str(t)],env=env,stdout=subprocess.DEVNULL,stderr=subprocess.PIPE,creationflags=subprocess.CREATE_NO_WINDOW)
        try:
            _,logs=proc.communicate(timeout=max(.1,118-(time.monotonic()-t)))
        except subprocess.TimeoutExpired:
            proc.kill();_,logs=proc.communicate()
        elapsed=time.monotonic()-t
        if proc.returncode:raise RuntimeError(logs[-2400:])
        data=read(OUT);data.update(complete_wall_s=elapsed,worker_pid=proc.pid,worker_exit=proc.returncode,within_120s=elapsed<=120)
        write(OUT,data);print(data['status'],len(data['attempts']),elapsed)

