"""Один полный независимый restart NMTQ с проверенной реализацией Xt/Xc и прямым материальным контролем конца."""
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import subprocess
import sys
import time
import traceback

here=Path(__file__).resolve().parent
prior=run_path(str(here/'Test-CoupledFullBranchFromPeak.py'))
bench=run_path(str(here/'Test-CoupledDenseASDSpeed.py'))
repo,tools,old,case=map(prior.get,('repo','tools','lab','case'))
lab=prior['scratch']/'FullNMTQCertifiedDenseRestart_20261201'
load,write,sha=map(prior.get,('load','write','sha'))
M=30000.;bound=1e-6

def supervisor():
    common=run_path(str(here/'Test-CoupledSpatialContinuation.py'))
    assert common['has_reserve'](common['memory']()) and load(bench['lab']/'All.json')['certified']
    lab.mkdir();beg=time.monotonic();end=beg+240
    write(lab/'Plan.json',dict(begin=beg,end=end,solver_soft_stop=beg+183,hard_s=240,max_probes=100,step_upper_relative_to_incoming=8,
             full_native_endpoint_audit_groups=4,force_point_count=225,boundary_count=342,starting_length=26))
    child=[];reason='completed'
    py=Path(os.environ['LOCALAPPDATA'])/'Programs/Python/Python312/python.exe'
    env=dict(os.environ,PYTHONPATH=os.pathsep.join(map(str,[prior['scratch']/'CoupledEvidencePython',prior['scratch']/'OpenSeesCoupled/Lib/site-packages'])),OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1',PYTHONDONTWRITEBYTECODE='1')
    def launch(role):
        p=subprocess.Popen([str(py),'-B',__file__,str(role)],env=env,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,creationflags=subprocess.CREATE_NO_WINDOW);child.append(p)
    def wait():
        while any(p.poll() is None for p in child):
            if time.monotonic()>end-.7:raise TimeoutError('global 240 s')
            if not common['has_reserve'](common['memory']()):raise MemoryError('RAM/commit reserve')
            time.sleep(.15)
        if any(p.returncode for p in child):raise RuntimeError('worker failed')
    try:
        launch('solve');wait()
        for i in range(4):launch(i)
        wait()
        r=load(lab/'Run.json');audit=[load(lab/f'Native{i}.json') for i in range(4)]
        for key in audit[0]['errors']:
            assert sum(a['count'] for a in audit)==1701
            assert max(max(a['errors'][key]) for a in audit)<1e-11
        r['native_endpoint_audit']=audit;r['native_end_verified']=True
        r['material_limit_confirmed']=bool(r.get('bracket_certified_by_dense_model') and 'low' in audit[0]['errors'] and 'high' in audit[0]['errors'])
        if time.monotonic()>end:raise TimeoutError('completion deadline')
        write(lab/'Run.json',r)
    except Exception as e:reason=repr(e);raise
    finally:
        for p in child:
            if p.poll() is None:p.kill()
            p.wait()
        write(lab/'Closure.json',dict(reason=reason,wall_s=time.monotonic()-beg,pids=[p.pid for p in child],exit_codes=[p.returncode for p in child]))

def solve():
    import numpy as np
    from scipy.optimize import root
    plan=load(lab/'Plan.json');beg=plan['begin'];deadline=plan['solver_soft_stop']
    def check():
        if time.monotonic()>deadline:raise TimeoutError()
    op,hist=bench['archive']()
    prior_rows=[a for a in load(old/'Run.json')['records'] if a['accepted']]
    idx=prior_rows[-1]['trial'];assert idx==10 and len(hist)==26
    last_two=[]
    for r in prior_rows[-2:]:
        with np.load(old/f"Probe{r['trial']:02}.npz") as z:last_two.append(z['state'])
    prev,cur=last_two;assert np.array_equal(cur[:60],hist[-1])
    model=run_path(str(here/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](op,load(case/'Input/MaterialContract.json'),load(bench['lab']/'Adjusted.json'))
    modelhash=sha(here/'Test-CoupledDenseASDMeasures.py')
    native=run_path(str(tools/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](case,289,case/'Native/MainCapacity.Operators.csv')
    native.ops.logFile(os.devnull,'-noEcho');native.TestForcePointCount=289
    jac=run_path(str(tools/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    for st in hist[:-1]:
        check();native.ResponseTest(st,True);model.commit(model.evaluate(st))
    with np.load(old/f'Probe{idx:02}.npz') as z:
        direction=z['target_forces']/cur[-1]
        import struct
        load_from_file=np.asarray(struct.unpack('<i6di',(case/'Input/CapacityLoad.bin').read_bytes())[1:7]);np.testing.assert_allclose(direction,load_from_file,rtol=3e-15,atol=1.e-10);direction=load_from_file
        zero=np.zeros(6);base_res,base_err,base_forces,_=native.EvaluateTest(cur[:60],cur[-1],zero,direction,z['projection'],float(z['target']),0.)
        assert max(max(abs(base_res)),max(base_err))<=bound
    native.ResponseTest(cur[:60],True);model.commit(model.evaluate(cur[:60]))
    assert abs(model.measures[:,1].max()/.0035-prior_rows[-1]['concrete']['use'])<1e-11
    metric_weights=np.sqrt(native.weights[:,None]/(3*native.weights.sum())*[1,1,1,.5,.5,.5])
    fac=(native.op[:,:,:,:56]*metric_weights[None,:,:,None]).reshape(-1,56);metric=fac.T@fac
    norm=lambda m:float(np.sqrt(m@metric@m))
    d0=norm((cur-prev)[:56]);step=d0
    scale=np.r_[.001/np.max(abs(native.op),axis=(0,1,2))[:56],np.ones(5)]
    loadcol=-(native.L@direction)*np.r_[np.ones(56),np.full(4,M)]
    grades=native.test_steel_contract['grades']
    tension=np.where(native.long,grades['A400']['tension_limit'],grades['A240']['tension_limit'])
    compression=np.where(native.long,grades['A400']['compression_limit'],grades['A240']['compression_limit'])
    records=[];chain=[];states={};art={}
    report=dict(status='restored',records=records,initial_lambda=float(cur[-1]),incoming_step=d0,full_native_equilibrium_anchor=base_err.tolist(),
        checkpoint_archive_sha=sha(repo/'docs/reports/Coupled6DFullBranchFromColdTail_2026-12-01.npz'),benchmark_sha=sha(bench['lab']/'All.json'),measure_model_sha=modelhash,
        start_prefix=26,initial_Xt_Xc=model.measures.max(axis=0).tolist(),global_cold_peak=load(old/'Run.json')['given_lambda_peak'],
        material_limit_confirmed=False,native_end_verified=False)
    def save(status):
        report['status']=status;report['last_committed_trial']=chain[-1] if chain else 0
        report['elapsed_s']=time.monotonic()-beg
        write(lab/'Run.json',report)
    def point(u,state,values,num,h):
        return dict(u=u,state=state.copy(),values=values.copy(),trial=num,h=h)
    low=None;high=None
    def try_bracket():
        if low is None or high is None:return False
        diff=abs(low['state'][-1]-high['state'][-1]);tol=min(.1,.02*abs(low['state'][-1]))
        if not (.99<=low['u']<=1<high['u'] and diff<=tol):return False
        report.update(bracket_certified_by_dense_model=True,material_low_trial=low['trial'],material_high_trial=high['trial'],bracket_delta_lambda=float(diff),bracket_lambda_tolerance=float(tol))
        for name,pt in [('low',low),('high',high)]:art[name+'_field']=pt['state'][:60];art[name+'_expected']=pt['values']
        return True
    try:
        for j in range(1,101):
            check();sec=(cur-prev)[:56];length=norm(sec);proj=np.r_[metric@sec/length,np.zeros(4)]
            target=float(proj@cur[:60]+step);pred=cur+step/length*(cur-prev)
            if high is not None and low is not None:pred=low['state']+(step-low['h'])/(high['h']-low['h'])*(high['state']-low['state'])
            last=None;response=None;calls=0
            def f(q):
                nonlocal last,response,calls
                check()
                if last is None or not np.array_equal(last,q):
                    state=q*scale;response=native.EvaluateTest(state[:60],state[-1],zero,direction,proj,target,0.);calls+=1;last=q.copy()
                return response[0]
            def J(q):
                f(q);mat=np.zeros((61,61));mat[:60,:60]=jac(native,(q*scale)[:60]);mat[:60,60]=loadcol;mat[60,:56]=M*proj[:56]
                return mat*scale[None,:]
            sol=root(f,pred/scale,jac=J,method='hybr',options=dict(xtol=1.e-10,maxfev=90,factor=.1));f(sol.x)
            state=sol.x*scale;res,err,forces,_=response;d=(state-cur)[:56];distance=norm(d);advance=float(proj[:56]@d)
            strict=bool(max(max(abs(res)),max(err))<=bound);local=bool(advance>0 and distance<=3*step and advance>=distance/3)
            item=dict(trial=j,from_trial=chain[-1] if chain else 0,lambda_value=float(state[-1]),step=step,distance=distance,advance=advance,cos=advance/distance if distance else 0.,
                calls=calls,elapsed_s=time.monotonic()-beg,errors_MPa=err.tolist(),forces=forces.tolist(),strict=strict,local=local,accepted=False);records.append(item)
            np.savez(lab/f'Probe{j:03}.npz',state=state,predictor=pred,projection=proj,target=target,all_residuals=res,six_resultants=forces,target_forces=direction*state[-1])
            if strict and local:
                field_result=model.evaluate(state[:60]);m=field_result[-1];assert np.isfinite(m).all() and np.all(m>=model.measures)
                steel=np.einsum('spcd,d,pc->sp',native.op[:,289:],state[:60],native.axis[289:])
                steeluse=abs(steel)/np.where(steel>=0,tension,compression);s,p=np.unravel_index(np.argmax(steeluse),steeluse.shape)
                cc=int(np.argmax(m[:,1]));u=max(float(m[cc,1]/.0035),float(steeluse[s,p]))
                item.update(material_use=u,Xt=float(m[:,0].max()),Xc=float(m[cc,1]),concrete_use=float(m[cc,1]/.0035),governing_concrete_station=cc//567-1,governing_concrete_point=cc%567,
                    steel_use=float(steeluse[s,p]),steel_strain=float(steel[s,p]),steel_grade='A400' if native.long[p] else 'A240',steel_station=int(s)-1,steel_point=int(p),checked_concrete_locations=len(m))
                ref=point(u,state,m,j,step)
                if state[-1]<=0:save('positive_lambda_range_ended');break
                if u>1:
                    high=ref
                    if low is None:
                        u0=records[[r['trial'] for r in records].index(chain[-1])]['material_use'] if chain else max(prior_rows[-1]['concrete']['use'],prior_rows[-1]['steel']['use'])
                        low=point(u0,cur,model.measures,chain[-1] if chain else 0,0.)
                elif high is not None:low=ref
                else:
                    native.ResponseTest(state[:60],True);model.commit(field_result);chain.append(j);states[j]=state[:60].copy()
                    item['accepted']=True;item['lambda_increased']=bool(state[-1]>cur[-1]);prev,cur=cur,state
                    growth=1.35 if item['cos']>.8 and calls<=35 else (1. if item['cos']>.58 else .7)
                    step=min(d0*8,distance*growth)
                if high is not None:
                    if try_bracket():save('material_bracket_awaiting_direct_audit');break
                    assert 0<=low['h']<high['h']
                    fmid=np.clip((.998-low['u'])/(high['u']-low['u']),.15,.85)
                    step=float(low['h']+fmid*(high['h']-low['h']))
            else:
                if high is not None:save('bracket_corrector_unresolved');break
                step*=.5
            save('continuing')
            if step<d0/128:save('minimum_step_without_strict_oriented_solution');break
        else:save('probe_limit')
    except TimeoutError:save('working_time_budget')
    finally:
        native.CloseTest()
        art.update(history=np.vstack([*hist,*[states[j] for j in chain]]),end_expected=model.measures)
        np.savez(lab/'Selected.npz',**art)

def audit(group):
    import numpy as np
    op,_=bench['archive']();allop=op.reshape(1701,6,60)
    indices=np.array_split(np.arange(1701),4)[group];ro=allop[indices];ops=bench['create_materials'](len(indices))
    start=time.monotonic()
    with np.load(lab/'Selected.npz') as z:
        def evalf(field,collect,commit):
            values=np.zeros((len(indices),2))
            for tag,(xx,yy,zz,xy,xz,yz) in enumerate(np.einsum('pcd,d->pc',ro,field),1):
                ops.NDTest('SetStrain',tag,xx,yy,zz,xy,yz,xz)
                if collect:values[tag-1]=ops.NDTest('GetResponse',tag,'equivalentTotalStrain')
                if commit:ops.NDTest('CommitState',tag)
            return values
        hist=z['history']
        for j,field in enumerate(hist):v=evalf(field,j==len(hist)-1,True)
        err={'end':abs(v-z['end_expected'][indices]).max(axis=0).tolist()}
        maxima={'end':v.max(axis=0).tolist()}
        for key in ('low','high'):
            if key+'_field' in z:
                v=evalf(z[key+'_field'],True,False);err[key]=abs(v-z[key+'_expected'][indices]).max(axis=0).tolist();maxima[key]=v.max(axis=0).tolist()
    ops.wipe();write(lab/f'Native{group}.json',dict(count=len(indices),errors=err,maxima=maxima,seconds=time.monotonic()-start,history_length=len(hist),start_point=int(indices[0]),end_point=int(indices[-1])))

if __name__=='__main__':
    role=sys.argv[1]
    try:
        if role=='run':supervisor()
        elif role=='solve':solve()
        else:audit(int(role))
    except Exception:
        if lab.exists():(lab/(role+'.error')).write_text(traceback.format_exc(),encoding='utf-8')
        raise
