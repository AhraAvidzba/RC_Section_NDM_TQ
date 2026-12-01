"""Возобновляет исследовательскую ветвь NMTQ225 из проверенных JSON/NPZ без повторного принятия конца."""
import argparse
import os
from pathlib import Path
from runpy import run_path
import struct
import sys
import time
import traceback

HERE=Path(__file__).resolve().parent
guided=run_path(str(HERE/'Test-CoupledFullBranchGuided36.py'))
h=guided['h']
read,write=h['load'],h['write']
reports=h['repo']/'docs/reports'


def solve(lab,source):
    import numpy as np
    from scipy.optimize import root

    plan=read(lab/'Plan.json')
    previous_run=read(source)
    assert previous_run['native_end_verified'] and previous_run['archive_sha256']==h['sha'](source.with_suffix('.npz'))
    with np.load(source.with_suffix('.npz')) as z:
        history=z['history']
        expected=z['end_expected']
        ids=z['accepted_trial_ids']
        previous,current=[z[f'trial{n:03}_state'] for n in ids[-2:]]
    assert np.array_equal(history[-1],current[:60]) and np.array_equal(history[-2],previous[:60])
    start_count=len(history)
    peak=previous_run['retained_cold_peak']
    ctx=guided['new_context']()
    jac=run_path(str(h['tools']/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    dense=run_path(str(HERE/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures']
    op,_=h['bench']['archive']()
    case=h['case']
    mat=dense(op,read(case/'Input/MaterialContract.json'),read(h['bench']['lab']/'Adjusted.json'))
    for field in history:
        ctx.ResponseTest(field,True)
        mat.commit(mat.evaluate(field))
    assert np.array_equal(mat.measures,expected)
    direction=np.array(struct.unpack('<i6di',(case/'Input/CapacityLoad.bin').read_bytes())[1:7])
    scale=np.r_[.001/np.max(abs(ctx.op),axis=(0,1,2))[:56],np.ones(5)]
    load_col=-(ctx.L@direction)*np.r_[np.ones(56),np.full(4,30000)]
    weights=np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum())*[1,1,1,.5,.5,.5])
    weighted=(ctx.op[:,:,:,:56]*weights[None,:,:,None]).reshape(-1,56)
    metric=weighted.T@weighted
    def norm(v):
        return float(np.sqrt(v[:56]@metric@v[:56]))
    grades=ctx.test_steel_contract['grades']
    limits=[np.where(ctx.long,grades['A400'][side+'_limit'],grades['A240'][side+'_limit']) for side in ('tension','compression')]
    accepted,physical,auxiliary=[],[],[]
    data,bracket={},{}
    r=dict(starting_fields=start_count,source=str(source),source_sha256=previous_run['archive_sha256'],starting_lambda=float(current[-1]),
           accepted_history=accepted,physical_trials=physical,artificial_trials=auxiliary,retained_cold_peak=peak,artificial_commits=0)
    def save(status):
        r.update(status=status,elapsed_solver_s=time.monotonic()-plan['begin'])
        write(lab/'Run.json',r)
    def check():
        if time.monotonic()>=plan['solver_soft_stop']:
            raise TimeoutError()
    def response(x,row,target):
        return ctx.EvaluateTest(x[:60],x[-1],np.zeros(6),direction,row,target,0.)
    def record(x,seed,row,target,step,mode,iterations,fix_lambda=False):
        res,err,forces,_=response(x,row,target)
        delta=x-current
        advance=float(row@delta[:60])
        distance=norm(delta)
        item=dict(trial=len(physical)+1,history_before=start_count+len(accepted),lambda_value=float(x[-1]),method=mode,target=target,
                  requested=step,advance=advance,rms=distance,cos=advance/distance if distance else 0.,calls=iterations,errors_MPa=err.tolist(),
                  strict=bool(max(max(abs(res)),max(err))<=1e-6),local=bool(advance>0 and distance<=3*min(advance,step)),committed=False,forces=forces.tolist())
        if fix_lambda:
            item['local']=bool(item['local'] and advance<=step*(1+1e-8))
        p=f"trial{item['trial']:03}_"
        data.update({p+k:v.copy() for k,v in dict(state=x,seed=seed,row=row,residual=res,forces=forces,target_forces=x[-1]*direction).items()})
        physical.append(item)
        return item
    def correct(seed,row,step,zero_load=False):
        target=float(row@current[:60]+step)
        old_q=old_res=None
        def F(q):
            nonlocal old_q,old_res
            check()
            if old_q is None or not np.array_equal(q,old_q):
                old_q=q.copy()
                old_res=response(q*scale,row,target)[0].copy()
                if zero_load:
                    old_res[-1]=q[-1]
            return old_res
        def J(q):
            F(q)
            a=np.zeros((61,61))
            a[:60,:60]=jac(ctx,(q*scale)[:60])
            a[:60,-1]=load_col
            if zero_load:
                a[-1,-1]=1.
            else:
                a[-1,:56]=30000*row[:56]
            return a*scale
        def physical_root(guess,method):
            sol=root(F,guess/scale,jac=J,method='hybr',options=dict(xtol=1.e-10,maxfev=100,factor=.1))
            state=sol.x*scale
            if zero_load:
                state[-1]=0.
            coord=float(row@state[:60]) if zero_load else target
            return state,record(state,guess,row,coord,step,method,sol.nfev,zero_load)
        out=physical_root(seed,'zero_load' if zero_load else 'ordinary')
        good=lambda item:item['strict'] and item['local']
        if zero_load or good(out[1]):
            return out
        q=current/scale
        defect=F(q).copy()
        if max(abs(defect[:60]))<=1e-6:
            return out
        s,ds,last_attempt=0.,.25,0.
        for _ in range(12):
            station=min(.95,s+ds)
            if station<=s or ds<1/128:
                break
            try:
                guess=q+(station-s)*np.linalg.solve(J(q),-defect)
            except np.linalg.LinAlgError:
                break
            G=lambda a:F(a)-(1-station)*defect
            sol=root(G,guess,jac=J,method='hybr',options=dict(xtol=1.e-10,maxfev=50,factor=.1))
            error=float(max(abs(G(sol.x))))
            index=len(auxiliary)+1
            auxiliary.append(dict(probe=index,s=station,target=target,history=start_count+len(accepted),modified_error_MPa=error,committed=False))
            data[f'artificial{index:03}_state']=sol.x*scale
            if error>1e-8:
                ds*=.5
                continue
            s,q=station,sol.x.copy()
            if s-last_attempt>=.24 or s==.95:
                out=physical_root(q*scale,'homotopy_seed')
                out[1]['seed_parameter']=s
                last_attempt=s
                if good(out[1]):
                    return out
        if last_attempt<s:
            out=physical_root(q*scale,'homotopy_seed')
            out[1]['seed_parameter']=s
        return out
    def material(x,item):
        ans=mat.evaluate(x[:60])
        measures=ans[-1]
        assert np.isfinite(measures).all() and (measures>=mat.measures).all()
        steel=np.einsum('spcd,d,pc->sp',ctx.op[:,289:],x[:60],ctx.axis[289:])
        usage=abs(steel)/np.where(steel>=0,*limits)
        side,p=np.unravel_index(usage.argmax(),usage.shape)
        item.update(Xt=float(measures[:,0].max()),Xc=float(measures[:,1].max()),concrete_use=float(measures[:,1].max()/.0035),
                    steel_use=float(usage[side,p]),steel_strain=float(steel[side,p]),steel_grade='A400' if ctx.long[p] else 'A240',
                    steel_station=int(side)-1,steel_point_1based=int(p)+1)
        return max(item['steel_use'],item['concrete_use']),ans
    def commit(x,item,ans):
        assert item['strict'] and item['local'] and max(item['concrete_use'],item['steel_use'])<=1 and not item['committed']
        ctx.ResponseTest(x[:60],True)
        mat.commit(ans)
        item.update(committed=True,lambda_rebounded=bool(x[-1]>current[-1]),above_cold_peak=bool(x[-1]>peak))
        accepted.append(item['trial'])
    first_step=norm(current-previous)
    step=first_step
    save('restored_once')
    try:
        while True:
            check()
            incoming=current-previous
            length=norm(incoming)
            row=np.r_[metric@incoming[:56]/length,np.zeros(4)]
            x,item=correct(current+step/length*incoming,row,step)
            if not (item['strict'] and item['local']):
                step*=.5
                if step<first_step/64:
                    save('minimum_step_without_strict_oriented_solution')
                    break
                save('step_reduced')
                continue
            u,ans=material(x,item)
            if x[-1]<=0. and u<=1:
                negative_id=item['trial']
                seed=current+(x-current)*(current[-1]/(current[-1]-x[-1]))
                point,zero_item=correct(seed,row,step,True)
                if zero_item['strict'] and zero_item['local']:
                    uz,az=material(point,zero_item)
                    if uz<=1:
                        commit(point,zero_item,az)
                        r.update(negative_probe=negative_id,zero_load_trial=zero_item['trial'])
                        maximum=max(abs(v) for v in point[:56])
                        sidx=int(np.argmax(abs(ctx.plastic)))
                        r['zero_load_kinematics']=dict(spatial_RMS=norm(point),max_abs_primary_coefficient=float(maximum),
                              maximum_abs_committed_steel_plastic_strain=float(max(abs(ctx.plastic.ravel()))),steel_plastic_flat_index=sidx)
                        data['zero_dense_strains']=az[0]
                        data['zero_steel_plastic_strains']=ctx.plastic.copy()
                        data['zero_concrete_equivalent_plastic_strains']=np.column_stack([az[-1][:,j]-mat.law(b,az[-1][:,j])/mat.E for j,b in enumerate(('T','C'))])
                        save('localized_zero_external_load')
                        break
                r['out_of_positive_range_trial']=negative_id
                bracket.update(low_field=x[:60],low_expected=ans[-1])
                save('admissible_nonpositive_probe_zero_localization_unresolved')
                break
            if u>1:
                high=(step,x,item,u,ans[-1]);low=None
                for _ in range(16):
                    if low:
                        if low[3]>=.99 and abs(low[1][-1]-high[1][-1])<=min(.1,.02*abs(low[1][-1])) and low[1][-1]>0 and high[1][-1]>0:
                            for label,point in [('low',low),('high',high)]:
                                bracket[label+'_field']=point[1][:60]
                                bracket[label+'_expected']=point[4]
                            r.update(bracket_certified_by_dense_model=True,material_bracket_physical_trials=[low[2]['trial'],high[2]['trial']])
                            break
                    xlo,alo,ulo=(current,0.,0.) if low is None else (low[1],low[0],low[3])
                    ratio=.5 if not low else np.clip((.998-ulo)/(high[3]-ulo),.15,.85)
                    advance=alo+ratio*(high[0]-alo)
                    xx,rr=correct(xlo+ratio*(high[1]-xlo),row,advance)
                    if not (rr['strict'] and rr['local']):
                        break
                    uu,aa=material(xx,rr)
                    p=(advance,xx,rr,uu,aa[-1])
                    if uu<=1:
                        low=p
                    else:
                        high=p
                save('material_bracket_awaiting_direct_audit' if bracket else 'material_crossing_unlocalized')
                break
            commit(x,item,ans)
            previous,current=current,x
            if item['above_cold_peak']:
                save('rebound_above_first_peak')
                break
            growth=1.35 if item['method']=='ordinary' and item['calls']<=30 and item['cos']>.8 else 1.
            step=min(4*first_step,item['rms']*growth)
            save('continuing')
    except TimeoutError:
        save('time_reserved_for_independent_endpoint_replay')
    finally:
        ctx.CloseTest()
        new=[data[f'trial{n:03}_state'][:60] for n in accepted]
        np.savez_compressed(lab/'Selected.npz',history=np.vstack([history,*new]),end_expected=mat.measures,**bracket)
        np.savez_compressed(lab/'Trials.npz',**data)


def replay(lab):
    import numpy as np
    begin=time.monotonic()
    ctx=guided['new_context']()
    direction=np.array(struct.unpack('<i6di',(h['case']/'Input/CapacityLoad.bin').read_bytes())[1:7])
    report=read(lab/'Run.json')
    ids=report['accepted_history']+report.get('material_bracket_physical_trials',[])
    if report.get('out_of_positive_range_trial'):
        ids.append(report['out_of_positive_range_trial'])
    rows={r['trial']:r for r in report['physical_trials']}
    extra={}
    with np.load(lab/'Selected.npz') as sel,np.load(lab/'Trials.npz') as arr:
        for field in sel['history'][:report['starting_fields']]:
            ctx.ResponseTest(field,True)
        for n in ids:
            item=rows[n];k=f'trial{n:03}_';x=arr[k+'state']
            res,err,f,_=ctx.EvaluateTest(x[:60],x[-1],np.zeros(6),direction,arr[k+'row'],item['target'],0.)
            assert np.array_equal(res,arr[k+'residual']) and np.array_equal(f,arr[k+'forces']) and max(max(abs(res)),max(err))<=1e-6
            if item['committed']:
                assert np.array_equal(x[:60],sel['history'][item['history_before']])
                ctx.ResponseTest(x[:60],True)
                if item['lambda_value']==0.:
                    assert np.array_equal(ctx.plastic,arr['zero_steel_plastic_strains'])
                    eps=[ctx.ops.NDTest('GetResponse',i,'equivalentPlasticStrain') for i in range(1,3*len(ctx.coords)+1)]
                    extra['native_working_concrete_plastic_Xt_Xc_max']=np.max(eps,axis=0).tolist()
    ctx.CloseTest()
    write(lab/'Equilibrium.json',dict(verified_trials=ids,seconds=time.monotonic()-begin,**extra))


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('role',choices=['run','solve','0','1','2','3'])
    parser.add_argument('--resume',type=Path)
    args=parser.parse_args()
    if args.resume:
        os.environ['NMTQ_POSITIVE_RESUME_JSON']=str(args.resume.resolve(strict=True))
    source=Path(os.environ['NMTQ_POSITIVE_RESUME_JSON'])
    lab=guided['scratch']/('PositiveResume_'+source.stem)
    try:
        if args.role=='solve':
            solve(lab,source)
        else:
            def save_file(p,data):
                if p.name=='Plan.json':
                    data.update(starting_length=read(source)['summary']['physical_history_count'],solver_soft_stop=data['begin']+214,
                                step_upper_relative_to_incoming=4,source=str(source))
                    data.pop('max_probes',None)
                write(p,data)
            action=h['supervisor'] if args.role=='run' else h['audit']
            action.__globals__.update(lab=lab,__file__=str(Path(__file__).resolve()),write=save_file)
            if args.role=='run':
                action()
            else:
                action(int(args.role))
                if args.role=='0':
                    replay(lab)
    except Exception:
        if lab.exists():
            (lab/(args.role+'.error')).write_text(traceback.format_exc(),encoding='utf-8')
        raise
