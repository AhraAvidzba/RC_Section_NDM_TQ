"""Автономное продолжение после подтверждённого первого пика; исходные поля берутся только из холодной записи VBA."""
import os
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
import time
import traceback

here=Path(__file__).resolve().parent
resume=run_path(str(here/'Test-CoupledPositiveBranchResume.py'))
h=resume['h']
read,write=h['load'],h['write']
case=h['case']
scratch=h['prior']['scratch']
lab=scratch/'AutonomousFullNMTQAfterColdPeak17_20261201'


def prefix():
    import numpy as np
    packet=run_path(str(h['tools']/'TestFixedProjectionVBA.py'))['TestReadPacket']
    raw=packet(case/'Native/ArcControllerCapture.bin',b'NDMARCCTRL000001')
    primary=packet(case/'Native/MainCapacityHistory.bin',b'NDMMAINHIST00003')
    nodes=[raw[j:j+7] for j in range(1,len(raw),7) if raw[j][1]==51 and raw[j][2]==2]
    nodes.sort(key=lambda point:point[0][3])
    node,row,current,_,_,info,prior=nodes[-1]
    history=np.vstack([prior.reshape(-1,60),current])
    lookup={primary[j+1].tobytes():primary[j][1] for j in range(4,len(primary),2)}
    for data in nodes:
        lookup[data[2].tobytes()]=data[0][4]
    lams=np.array([lookup[f.tobytes()] for f in history])
    assert len(history)==17 and np.array_equal(nodes[-2][2],history[-2]) and lams[-1]==info[3]
    return history,lams,row,info,node


def prepare_dense():
    import numpy as np
    dense=h['prior']['dense']
    bounds=read(dense/'DenseOperatorSelection.json')
    source=dense/'Native/MainCapacity.Operators.csv'
    assert h['sha'](source)==bounds['merged_SHA256'] and h['sha'](case/'Native/MainCapacity.Operators.csv')==bounds['source_SHA256']
    _,_,_,_,_,_,b,g=run_path(str(h['tools']/'Check-TestHardHalfSteps.py'))['TestOperators'](source,60,587)
    operators=np.asarray([b[:567]+i*.001*g[:567] for i in (-1,0,1)])
    ops=h['bench']['create_materials'](1)
    adjusted={k:list(ops.NDTest('GetResponse',1,k)) for k in ('Te','Ts','Tq','Ce','Cs','Cq')}
    ops.wipe()
    np.save(lab/'Operators.npy',operators)
    return operators,adjusted


def solve():
    import numpy as np
    from scipy.optimize import root
    plan=read(lab/'Plan.json')
    def check():
        if time.monotonic()>plan['solver_soft_stop']:
            raise TimeoutError()
    history,lams,oldrow,info,node=prefix()
    op,tables=prepare_dense()
    matcls=run_path(str(here/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures']
    mat=matcls(op,read(case/'Input/MaterialContract.json'),tables)
    ctx=resume['guided']['new_context']()
    jac=run_path(str(h['tools']/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    zero=np.zeros(6)
    direction=np.array(struct.unpack('<i6di',(case/'Input/CapacityLoad.bin').read_bytes())[1:7])
    _,elim_c,elim_t,_=struct.unpack('<i2di',(case/'Input/PhysicalLimits.bin').read_bytes())
    grades=ctx.test_steel_contract['grades']
    ls=[np.where(ctx.long,grades['A400'][side+'_limit'],grades['A240'][side+'_limit']) for side in ('tension','compression')]
    for n,field in enumerate(history):
        if n==len(history)-1:
            res,err,f,_=ctx.EvaluateTest(field,lams[-1],zero,direction,oldrow,info[8],info[7])
            assert max(max(abs(res)),max(err),max(abs(f-node[9:15])/ctx.force_scales))<=1e-6
        mat.commit(mat.evaluate(field))
        ctx.ResponseTest(field,True)
    np.savez(lab/'ColdPrefix.npz',history=history,lambdas=lams,final_row=oldrow,info=info)
    weights=np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum())*[1,1,1,.5,.5,.5])
    weighted=(ctx.op[:,:,:,:56]*weights[None,:,:,None]).reshape(-1,56)
    metric=weighted.T@weighted
    norm=lambda d:float(np.sqrt(d[:56]@metric@d[:56]))
    scales=np.r_[.001/np.max(abs(ctx.op),axis=(0,1,2))[:56],np.ones(5)]
    load_col=-(ctx.L@direction)*np.r_[np.ones(56),np.full(4,30000)]
    previous,current=[np.r_[history[i],lams[i]] for i in (-2,-1)]
    first=norm(current-previous)
    step=first
    accepted,physical,auxiliary=[],[],[]
    data,bracket={},{}
    r=dict(starting_fields=len(history),retained_cold_peak=float(max(lams)),starting_lambda=float(lams[-1]),
           accepted_history=accepted,physical_trials=physical,artificial_trials=auxiliary,artificial_commits=0,
           starting_secant_RMS=first,input_resultant_mismatch_MPa=float(max(abs(f-node[9:15])/ctx.force_scales)),
           initial_prefix_source=str(case/'Native/ArcControllerCapture.bin'),initial_capture_sha256=h['sha'](case/'Native/ArcControllerCapture.bin'),
           material_limits=[elim_c,elim_t],start_controls=err.tolist())
    def save(reason):
        r.update(status=reason,elapsed_solver_s=time.monotonic()-plan['begin'])
        write(lab/'Run.json',r)
    def candidate(row,advance,seed,method,feedback=None):
        target=float(row@current[:60])+advance
        count=0
        lastq=None
        value=None
        def F(q):
            nonlocal count,lastq,value
            check()
            if lastq is None or not np.array_equal(q,lastq):
                lastq=q.copy();x=q*scales
                value=ctx.EvaluateTest(x[:60],x[-1],zero,direction,row,target,0.)
                count+=1
            return value[0]
        def J(q):
            F(q)
            a=np.zeros((61,61))
            a[:60,:60]=jac(ctx,(q*scales)[:60])
            a[:60,60]=load_col
            a[60,:56]=30000*row[:56]
            return a*scales
        def actual(guess,kind):
            sol=root(F,guess/scales,jac=J,method='hybr',options=dict(xtol=1.e-10,maxfev=75,factor=.1))
            x=sol.x*scales
            F(sol.x)
            res,errors,forces,_=value
            dist=norm(x-current)
            prog=float(row@(x-current)[:60])
            item=dict(trial=len(physical)+1,history_before=len(history)+len(accepted),method=kind,target=target,requested=advance,
                      rms=dist,advance=prog,cos=prog/dist if dist else 0.,lambda_value=float(x[-1]),calls=sol.nfev,
                      strict=bool(max(max(errors),max(abs(res)))<=1e-6),local=bool(advance>0 and prog>0 and dist<=3*min(advance,prog)),
                      errors_MPa=errors.tolist(),forces=forces.tolist(),committed=False)
            k=f"trial{item['trial']:03}_"
            for name,v in dict(state=x,seed=guess,row=row,residual=res,forces=forces,target_forces=x[-1]*direction).items():
                data[k+name]=v.copy()
            physical.append(item)
            return x,item
        out=actual(seed,method)
        if out[1]['strict'] or feedback is False:
            return out
        # Устраняем только измеренный дефект текущей точки на текущей фиксированной истории.
        q=current/scales;s=0.;ds=.25;tested=0.
        defect=F(q).copy()
        if max(abs(defect[:60]))<=1e-6:
            return out
        for _ in range(12):
            t=min(.95,s+ds)
            if ds<1/128 or t<=s:
                break
            try:
                guess=q+(t-s)*np.linalg.solve(J(q),-defect)
            except np.linalg.LinAlgError:
                break
            G=lambda a:F(a)-(1.-t)*defect
            sol=root(G,guess,jac=J,method='hybr',options=dict(xtol=1.e-10,maxfev=50,factor=.1))
            merr=float(max(abs(G(sol.x))))
            index=len(auxiliary)+1
            auxiliary.append(dict(probe=index,s=t,target=target,history=len(history)+len(accepted),modified_error_MPa=merr,committed=False))
            data[f'artificial{index:03}_state']=sol.x*scales
            if merr>1e-8:
                ds*=.5
                continue
            q,s=sol.x.copy(),t
            if s-tested>=.24 or s==.95:
                out=actual(q*scales,'homotopy_seed')
                out[1]['seed_parameter']=s
                tested=s
                if out[1]['strict']:
                    return out
        if s>tested:
            out=actual(q*scales,'homotopy_seed')
            out[1]['seed_parameter']=s
        return out
    def measures(x,item):
        ans=mat.evaluate(x[:60]);m=ans[-1]
        assert np.isfinite(m).all() and (m>=mat.measures).all()
        eps=np.einsum('spcd,d,pc->sp',ctx.op[:,289:],x[:60],ctx.axis[289:])
        usage=abs(eps)/np.where(eps>=0,*ls)
        s,p=np.unravel_index(usage.argmax(),usage.shape)
        xt,xc=m.max(axis=0)
        item.update(Xt=float(xt),Xc=float(xc),concrete_use=float(max(xc/elim_c,xt/elim_t if elim_t>0 else 0.)),
                    steel_use=float(usage[s,p]),steel_strain=float(eps[s,p]),steel_grade='A400' if ctx.long[p] else 'A240',
                    steel_station=int(s)-1,steel_point_1based=int(p)+1)
        return max(item['steel_use'],item['concrete_use']),ans
    save('autonomous_start')
    try:
        while True:
            check()
            sec=current-previous;d=norm(sec)
            row=np.r_[metric@sec[:56]/d,np.zeros(4)]
            x,item=candidate(row,step,current+sec*(step/d),'secant')
            if item['strict'] and not item['local']:
                # Для поперечного смещения строгого корня дробление может ухудшить угол.
                # Пробуем увеличить продвижение, сохраняя исходную проекцию и материал.
                oldx=x.copy();oldh=step
                for _ in range(4):
                    h1=min(3*d,max(1.35*oldh,.5*item['rms']))
                    if h1<=oldh*(1+1e-8):
                        break
                    x,item=candidate(row,h1,oldx+(h1-oldh)*sec/d,'fixed_history_projection',False)
                    if not item['strict'] or item['local']:
                        break
                    oldx,oldh=x,h1
            if not (item['strict'] and item['local']):
                step*=.5
                if step<d/64:
                    save('minimum_step_without_strict_oriented_solution')
                    break
                save('step_reduced')
                continue
            use,ans=measures(x,item)
            if x[-1]<=0. and use<=1:
                r['out_of_positive_range_trial']=item['trial']
                bracket.update(low_field=x[:60],low_expected=ans[-1])
                save('admissible_nonpositive_trial')
                break
            if use>1:
                high=(item['requested'],x,item,use,ans[-1]);low=None
                for _ in range(14):
                    if low is not None and low[3]>=.99 and abs(low[1][-1]-high[1][-1])<=min(.1,.02*abs(low[1][-1])) and min(low[1][-1],high[1][-1])>0:
                        for label,point in [('low',low),('high',high)]:
                            bracket[label+'_field']=point[1][:60]
                            bracket[label+'_expected']=point[4]
                        r.update(bracket_certified_by_dense_model=True,material_bracket_physical_trials=[low[2]['trial'],high[2]['trial']])
                        break
                    a0,x0,u0=(0.,current,0.) if low is None else (low[0],low[1],low[3])
                    frac=.5 if low is None else np.clip((.998-u0)/(high[3]-u0),.15,.85)
                    hh=a0+frac*(high[0]-a0)
                    xx,rr=candidate(row,hh,x0+frac*(high[1]-x0),'material_localization')
                    if not (rr['strict'] and rr['local']):
                        break
                    uu,aa=measures(xx,rr)
                    entry=(hh,xx,rr,uu,aa[-1])
                    if uu<=1:low=entry
                    else:high=entry
                save('material_bracket_awaiting_direct_audit' if bracket else 'material_crossing_unlocalized')
                break
            ctx.ResponseTest(x[:60],True);mat.commit(ans)
            item.update(committed=True,lambda_rebounded=bool(x[-1]>current[-1]),above_first_peak=bool(x[-1]>r['retained_cold_peak']))
            accepted.append(item['trial']);previous,current=current,x
            # Пропорциональное увеличение на гладком участке ограничено текущим размером поля.
            growth=1.35 if item['method']=='secant' and item['calls']<=30 and item['cos']>.8 else 1.
            step=min(max(first,.25*norm(current)),item['rms']*growth)
            save('continuing')
    except TimeoutError:
        save('time_reserved_for_direct_replay')
    finally:
        ctx.CloseTest()
        fields=[data[f'trial{n:03}_state'][:60] for n in accepted]
        np.savez_compressed(lab/'Selected.npz',history=np.vstack([history,*fields]),end_expected=mat.measures,**bracket)
        np.savez_compressed(lab/'Trials.npz',**data)


def supervisor():
    common=run_path(str(here/'Test-CoupledSpatialContinuation.py'))
    assert common['has_reserve'](common['memory']())
    lab.mkdir()
    start=time.monotonic();end=start+240
    write(lab/'Plan.json',dict(begin=start,end=end,hard_s=240,solver_soft_stop=start+214,initial_fields=17,
          first_step='RMS of last two cold fields',cold_input_file='ArcControllerCapture.bin',future_reference_input=False))
    children=[]
    executable=Path(os.environ['LOCALAPPDATA'])/'Programs/Python/Python312/python.exe'
    env=dict(os.environ,PYTHONPATH=os.pathsep.join(map(str,[scratch/'CoupledEvidencePython',scratch/'OpenSeesCoupled/Lib/site-packages'])),OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1',PYTHONDONTWRITEBYTECODE='1')
    def run(roles):
        for role in roles:
            children.append(subprocess.Popen([str(executable),'-B',__file__,str(role)],env=env,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,creationflags=subprocess.CREATE_NO_WINDOW))
        while any(p.poll() is None for p in children):
            if time.monotonic()>end-.7 or not common['has_reserve'](common['memory']()):
                raise TimeoutError('resource or calendar limit')
            time.sleep(.15)
        assert not any(p.returncode for p in children)
    try:
        run(['solve'])
        run(range(4))
        r=read(lab/'Run.json')
        audit=[read(lab/f'Native{i}.json') for i in range(4)]
        assert sum(a['count'] for a in audit)==1701
        assert max(max(v) for a in audit for v in a['errors'].values())<1.e-11
        r.update(native_end_verified=True,native_endpoint_audit=audit,material_limit_confirmed=bool(r.get('bracket_certified_by_dense_model') and 'high' in audit[0]['errors']))
        write(lab/'Run.json',r)
    finally:
        for p in children:
            if p.poll() is None:p.kill()
            p.wait()
        write(lab/'Closure.json',dict(wall_s=time.monotonic()-start,exit_codes=[p.returncode for p in children],pids=[p.pid for p in children]))


if __name__=='__main__':
    role=sys.argv[1]
    try:
        if role=='run':supervisor()
        elif role=='solve':solve()
        else:
            import numpy as np
            bench=dict(create_materials=h['bench']['create_materials'],archive=lambda:(np.load(lab/'Operators.npy'),None))
            audit=h['audit'];audit.__globals__.update(lab=lab,bench=bench)
            audit(int(role))
            if role=='0':resume['replay'](lab)
    except Exception:
        if lab.exists():(lab/(role+'.error')).write_text(traceback.format_exc(),encoding='utf-8')
        raise
