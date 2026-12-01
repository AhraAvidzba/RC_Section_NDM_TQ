"""Подводящие пробы при фиксированном материале перед принятием обычного локального шага NMTQ."""
import json
from pathlib import Path
from runpy import run_path
import struct
import sys
import time
import traceback

here=Path(__file__).resolve().parent
h=run_path(str(here/'Test-CoupledFullBranchDenseRestart.py'))
origin=h['lab'];scratch=h['prior']['scratch'];lab=scratch/'FullNMTQFixedHistoryLocalGuide_20261201'
zero_audit=scratch/'FullNMTQZeroIncrementLocality_20261201'
case=h['case'];tools=h['tools'];load,write,sha=h['load'],h['write'],h['sha']

def solver():
    import numpy as np
    from scipy.optimize import root
    plan=load(lab/'Plan.json');beg=plan['begin'];deadline=plan['solver_soft_stop']
    last_progress=None
    def check():
        if time.monotonic()>deadline:raise TimeoutError()
    with np.load(origin/'Selected.npz') as z:base_history=z['history']
    rr=load(origin/'Run.json');chosen=[v for v in rr['records'] if v['accepted']]
    assert rr['native_end_verified'] and len(base_history)==32
    def oldstate(v):
        with np.load(origin/f"Probe{v['trial']:03}.npz") as z:return z['state']
    current=oldstate(chosen[-1]);prev=oldstate(chosen[-2]);assert np.array_equal(base_history[-1],current[:60]) and np.array_equal(base_history[-2],prev[:60])
    op,_=h['bench']['archive']()
    matcls=run_path(str(here/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures']
    mat=matcls(op,load(case/'Input/MaterialContract.json'),load(h['bench']['lab']/'Adjusted.json'))
    ctx=run_path(str(tools/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](case,289,case/'Native/MainCapacity.Operators.csv');ctx.TestForcePointCount=289;ctx.ops.logFile(h['os'].devnull,'-noEcho')
    jac=run_path(str(tools/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    for field in base_history:
        check();ctx.ResponseTest(field,True);mat.commit(mat.evaluate(field))
    loads=np.array(struct.unpack('<i6di',(case/'Input/CapacityLoad.bin').read_bytes())[1:7]);zero=np.zeros(6)
    mfac=(ctx.op[:,:,:,:56]*np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum())*[1,1,1,.5,.5,.5])[None,:,:,None]).reshape(-1,56)
    metric=mfac.T@mfac;norm=lambda v:float(np.sqrt(v[:56]@metric@v[:56]))
    scales=np.r_[.001/np.max(abs(ctx.op),axis=(0,1,2))[:56],np.ones(5)];loadcol=-(ctx.L@loads)*np.r_[np.ones(56),np.full(4,30000)]
    grades=ctx.test_steel_contract['grades']
    steel_t=np.where(ctx.long,grades['A400']['tension_limit'],grades['A240']['tension_limit'])
    steel_c=np.where(ctx.long,grades['A400']['compression_limit'],grades['A240']['compression_limit'])
    records=[];history=[];accepted=[];extra={};probe_count=0;initial=norm(current-prev);use=chosen[-1]['material_use']
    report=dict(status='restored',records=records,starting_committed_history=32,initial_lambda=float(current[-1]),source_design='fixed material history for all guide trials; accept a positive equilibrium at requested incoming projection only when distance <=3*advance and cos>=1/3 and dense concrete and steel are admissible',
                dense_locations=1701,no_guide_trial_committed=True,material_limit_confirmed=False,native_end_verified=False)
    def save(status):
        report['status']=status;report['elapsed_solver_s']=time.monotonic()-beg;report['accepted_trials']=accepted.copy();write(lab/'Run.json',report)
    def candidate(seed,row,target,advance,role):
        nonlocal probe_count
        probe_count+=1;check()
        if probe_count>120:raise StopIteration()
        lastq=None;response=None;calls=0
        def f(q):
            nonlocal lastq,response,calls
            check()
            if lastq is None or not np.array_equal(lastq,q):
                b=q*scales;response=ctx.EvaluateTest(b[:60],b[-1],zero,loads,row,target,0.);calls+=1;lastq=q.copy()
            return response[0]
        def J(q):
            f(q);a=np.zeros((61,61));a[:60,:60]=jac(ctx,(q*scales)[:60]);a[:60,60]=loadcol;a[60,:56]=30000*row[:56]
            return a*scales[None,:]
        sol=root(f,seed/scales,jac=J,method='hybr',options=dict(xtol=1.e-10,maxfev=100,factor=.1));f(sol.x)
        x=sol.x*scales;res,err,forces,_=response;d=x-current;length=norm(d);t=float(row@d[:60]);cos=t/length if length else 0
        item=dict(trial=probe_count,role=role,from_trial=accepted[-1] if accepted else 0,lambda_value=float(x[-1]),advance_requested=advance,advance=t,distance=length,cos=cos,
                  strict=bool(max(max(err),max(abs(res)))<=1e-6),local=bool(advance>0 and t>0 and length<=3*advance and cos>=1/3),errors_MPa=err.tolist(),forces=forces.tolist(),calls=calls,accepted=False)
        records.append(item);np.savez(lab/f'Probe{probe_count:03}.npz',state=x,predictor=seed,row=row,target=target,all_residuals=res,six_resultants=forces,target_forces=x[-1]*loads)
        return x,item
    def checkmat(state,item):
        answer=mat.evaluate(state[:60]);m=answer[-1];assert np.isfinite(m).all() and (m>=mat.measures).all()
        steel=np.einsum('spcd,d,pc->sp',ctx.op[:,289:],state[:60],ctx.axis[289:]);suse=abs(steel)/np.where(steel>=0,steel_t,steel_c)
        j,k=np.unravel_index(np.argmax(suse),suse.shape);u=max(float(m[:,1].max()/.0035),float(suse[j,k]))
        item.update(material_use=u,Xt=float(m[:,0].max()),Xc=float(m[:,1].max()),concrete_use=float(m[:,1].max()/.0035),steel_use=float(suse[j,k]),steel_grade='A400' if ctx.long[k] else 'A240',steel_strain=float(steel[j,k]))
        return u,answer
    try:
        for stage in range(40):
            sec=current-prev;d=norm(sec);row=np.r_[metric@sec[:56]/d,np.zeros(4)];t0=float(row@current[:60])
            def at(xseed,ds,role):return candidate(xseed,row,t0+ds,ds,role)
            out=None
            if stage>0:
                # Сначала обычный прогноз собственной секущей без повторных принятий.
                ds=min(d,4*initial)
                for fraction in (1.,.5):
                    delta=ds*fraction;state,item=at(current+sec*delta/d,delta,'ordinary')
                    if item['strict'] and item['local']:
                        out=(state,item);break
            if out is None:
                base_seed=current
                if stage==0:
                    with np.load(zero_audit/'Audit.npz') as bundle:base_seed=bundle['same_plane_from_current_state']
                guide,gi=at(base_seed,0.,'zero_probe');save('guiding_on_frozen_history')
                if not gi['strict']:save('zero_probe_unresolved');break
                grid=[d*a for a in (.125,.25,.375,.5,.75,1,1.25,1.5)]
                rightmat=np.zeros((61,61));rightmat[:60,:60]=jac(ctx,guide[:60]);rightmat[:60,60]=loadcol;rightmat[60,:56]=30000*row[:56]
                tangent=np.linalg.solve(rightmat*scales[None,:],np.r_[np.zeros(60),30000.])*scales
                oldg=guide;prevh=0.
                for delta in grid:
                    state,item=at(oldg+(delta-prevh)*tangent,delta,'fixed_history_projection')
                    if not item['strict']:continue
                    if item['local']:
                        out=(state,item);break
                    tangent=(state-oldg)/(delta-prevh);oldg=state;prevh=delta
            if out is None:save('no_strict_local_step_in_frozen_family');break
            state,item=out
            if state[-1]<=0:save('positive_lambda_range_ended');break
            u,answer=checkmat(state,item)
            if u>1:
                lo=(0.,current.copy(),use,mat.measures.copy());hi=(item['advance_requested'],state,u,answer[-1].copy())
                for k in range(12):
                    if .99<=lo[2]<=1 and abs(lo[1][-1]-hi[1][-1])<=min(.1,.02*abs(lo[1][-1])):
                        report['bracket_certified_by_dense_model']=True
                        for label,point in [('low',lo),('high',hi)]:extra[label+'_field']=point[1][:60];extra[label+'_expected']=point[3]
                        break
                    ratio=float(np.clip((.998-lo[2])/(hi[2]-lo[2]),.15,.85));delta=lo[0]+ratio*(hi[0]-lo[0])
                    state,item=at(lo[1]+ratio*(hi[1]-lo[1]),delta,'material_localization')
                    if not item['strict'] or not item['local']:break
                    v,data=checkmat(state,item);point=(delta,state.copy(),v,data[-1].copy())
                    if v>1:hi=point
                    else:lo=point
                save('material_bracket_awaiting_direct_audit' if report.get('bracket_certified_by_dense_model') else 'material_bracket_unresolved');break
            ctx.ResponseTest(state[:60],True);mat.commit(answer);history.append(state[:60].copy());accepted.append(item['trial']);item.update(accepted=True,lambda_rebounded=bool(state[-1]>current[-1]))
            use=u;prev,current=current,state;save('continuing')
        else:save('accepted_step_limit')
    except TimeoutError:save('working_time_budget')
    except StopIteration:save('probe_limit')
    finally:
        ctx.CloseTest();np.savez(lab/'Selected.npz',history=np.vstack([*base_history,*history]),end_expected=mat.measures,**extra)

if __name__=='__main__':
    role=sys.argv[1]
    try:
        if role=='solve':solver()
        else:
            # Общий надзор времени, памяти и прямой повтор конечного поля по 1701 позиции.
            f=h['supervisor'] if role=='run' else h['audit']
            def save_file(p,data):
                if p.name=='Plan.json':
                    data.update(starting_length=32,max_probes=120,max_accepted=40,ordinary_or_fixed_history_guide=True)
                    data.pop('step_upper_relative_to_incoming',None)
                write(p,data)
            f.__globals__.update(lab=lab,__file__=str(Path(__file__).resolve()),write=save_file)
            if role=='run':f()
            else:f(int(role))
    except Exception:
        if lab.exists():(lab/(role+'.error')).write_text(traceback.format_exc(),encoding='utf-8')
        raise
