"""Один ограниченный проход NMTQ225. Журнал физических полей и журнал вспомогательных проб раздельны."""
from pathlib import Path
from runpy import run_path
import os
import struct
import sys
import time
import traceback

here = Path(__file__).resolve().parent
h = run_path(str(here/'Test-CoupledFullBranchDenseRestart.py'))
case, tools = h['case'], h['tools']
scratch = h['prior']['scratch']
lab = scratch/'FullNMTQGuidedFromPhysical36_20261201'
source = h['repo']/'docs/reports/Coupled6DResidualHomotopy35_2026-12-01.npz'
write, load = h['write'], h['load']


def new_context():
    cls = run_path(str(tools/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext']
    ctx = cls(case,289,case/'Native/MainCapacity.Operators.csv')
    ctx.TestForcePointCount = 289
    ctx.ops.logFile(os.devnull,'-noEcho')
    return ctx


def solve():
    import numpy as np
    from scipy.optimize import root

    plan = load(lab/'Plan.json')
    def check():
        if time.monotonic()>=plan['solver_soft_stop']:
            raise TimeoutError()
    ctx = new_context()
    jac = run_path(str(tools/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    assert h['sha'](source)=='DD7654E8DCD88F4D551102D1E945A49A7C02AFB6AB6F6493C881CE0510C32DA7'
    with np.load(source) as bundle:
        history = bundle['history']
        anchor = bundle['physical_candidate']
        anchor_row, anchor_target = bundle['row'],bundle['target'].item()
        anchor_res,anchor_force,anchor_mat = bundle['all_residuals'],bundle['six_resultants'],bundle['endpoint_dense_measures']
    origin_report = load(source.with_suffix('.json'))
    assert origin_report['native_end_verified'] and not origin_report['physical_trial_committed'] and len(history)==35
    material = run_path(str(here/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures']
    op,_ = h['bench']['archive']()
    mat = material(op,load(case/'Input/MaterialContract.json'),load(h['bench']['lab']/'Adjusted.json'))
    for field in history:
        ctx.ResponseTest(field,True)
        mat.commit(mat.evaluate(field))
    direction = np.array(struct.unpack('<i6di',(case/'Input/CapacityLoad.bin').read_bytes())[1:7])
    zero = np.zeros(6)
    weights = np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum())*[1,1,1,.5,.5,.5])
    weighted = (ctx.op[:,:,:,:56]*weights[None,:,:,None]).reshape(-1,56)
    metric = weighted.T@weighted
    def rms(delta):
        return float(np.sqrt(delta[:56]@metric@delta[:56]))
    scales = np.r_[.001/np.max(abs(ctx.op),axis=(0,1,2))[:56],np.ones(5)]
    load_col = -(ctx.L@direction)*np.r_[np.ones(56),np.full(4,30000)]
    grades = ctx.test_steel_contract['grades']
    limits = [np.where(ctx.long,grades['A400'][side+'_limit'],grades['A240'][side+'_limit']) for side in ('tension','compression')]
    peak = load(h['repo']/'docs/reports/Coupled6DSpatialPeakColdFields_2026-12-01.json')['summary'][1]['peak']['lambda_value']
    current = np.r_[history[-1],origin_report['start_lambda']]
    records, accepted, guides = [],[],[]
    physical_data, guide_data, bracket = {},{},{}
    report = dict(physical_trials=records,accepted_history=accepted,artificial_trials=guides,source_sha256=h['sha'](source),
                  starting_fields=35,retained_cold_peak=peak,artificial_commits=0,material_limit_confirmed=False)
    def record_state(state,row,target,advance,method,seed):
        res,err,forces,_ = ctx.EvaluateTest(state[:60],state[-1],zero,direction,row,target,0.)
        distance = rms(state-current)
        progress = float(row@(state-current)[:60])
        item = dict(trial=len(records)+1,history_before=35+len(accepted),method=method,lambda_value=float(state[-1]),
                    target=float(target),requested=float(advance),advance=progress,rms=distance,cos=progress/distance if distance else 0.,
                    strict=bool(max(max(abs(res)),max(err))<=1e-6),local=bool(progress>0 and distance<=3*min(advance,progress)),
                    raw_residual_max_MPa=float(max(abs(res))),errors_MPa=err.tolist(),forces=forces.tolist(),committed=False)
        records.append(item)
        prefix=f"trial{item['trial']:03}_"
        physical_data.update({prefix+k:v.copy() for k,v in dict(state=state,seed=seed,row=row,residual=res,forces=forces,target_forces=direction*state[-1]).items()})
        return item
    def measured(state,item):
        answer = mat.evaluate(state[:60])
        m = answer[-1]
        assert np.isfinite(m).all() and (m>=mat.measures).all()
        steel = np.einsum('spcd,d,pc->sp',ctx.op[:,289:],state[:60],ctx.axis[289:])
        usage = abs(steel)/np.where(steel>=0,*limits)
        s,p = np.unravel_index(usage.argmax(),usage.shape)
        mx = m.max(axis=0)
        item.update(Xt=float(mx[0]),Xc=float(mx[1]),concrete_use=float(mx[1]/.0035),steel_use=float(usage[s,p]),
                    steel_strain=float(steel[s,p]),steel_grade='A400' if ctx.long[p] else 'A240')
        return max(item['concrete_use'],item['steel_use']), answer
    def commit(state,item,answer):
        assert item['strict'] and item['local'] and max(item['concrete_use'],item['steel_use'])<=1 and not item['committed']
        ctx.ResponseTest(state[:60],True)
        mat.commit(answer)
        item.update(committed=True,lambda_rebounded=bool(state[-1]>current[-1]),above_cold_peak=bool(state[-1]>peak))
        accepted.append(item['trial'])
    def save(status):
        report.update(status=status,elapsed_solver_s=time.monotonic()-plan['begin'])
        write(lab/'Run.json',report)
    item=record_state(anchor,anchor_row,anchor_target,origin_report['advance'],'independently_replayed_anchor',anchor)
    u,answer=measured(anchor,item)
    assert np.array_equal(physical_data['trial001_residual'],anchor_res) and np.array_equal(physical_data['trial001_forces'],anchor_force)
    assert np.array_equal(answer[-1],anchor_mat) and u<=1
    commit(anchor,item,answer)
    previous,current=current,anchor
    initial=rms(current-previous)
    step=initial
    save('anchor_verified_and_committed_once')

    def correct(row,delta,seed,allow_guide):
        coordinate=float(row@current[:60])
        target=coordinate+delta
        last_q=None
        response=None
        def F(q):
            nonlocal last_q,response
            check()
            if last_q is None or not np.array_equal(q,last_q):
                last_q=q.copy()
                state=q*scales
                response=ctx.EvaluateTest(state[:60],state[-1],zero,direction,row,target,0.)
            return response[0]
        def J(q):
            F(q)
            a=np.zeros((61,61))
            a[:60,:60]=jac(ctx,(q*scales)[:60])
            a[:60,-1]=load_col
            a[-1,:56]=30000*row[:56]
            return a*scales
        def actual(guess,method):
            sol=root(F,guess/scales,jac=J,method='hybr',options=dict(xtol=1.e-10,maxfev=90,factor=.1))
            state=sol.x*scales
            result=record_state(state,row,target,delta,method,guess)
            result['calls']=sol.nfev
            return state,result
        result=actual(seed,'ordinary')
        direct=result[1]
        if (direct['strict'] and direct['local']) or not allow_guide:
            return result
        # Уравнения и история фиксированы. Поправка также линейно переносит контрольную координату к цели.
        q=current/scales
        start_defect=F(q).copy()
        assert abs(start_defect[-1]+30000*delta)<1.e-8
        if max(abs(start_defect[:60]))<=1.e-6:
            return result
        s,ds=0.,.25
        q_prev,s_prev=None,None
        last_tested=0.
        for _ in range(13):
            trial_s=min(1.,s+ds)
            if trial_s>=1.:
                # Последнее приближение с искусственной поправкой служит лишь стартом исходного Ньютона.
                if last_tested!=s:
                    result=actual(q*scales,'homotopy_seed')
                    result[1]['seed_parameter']=s
                break
            try:
                v=(q-q_prev)/(s-s_prev) if q_prev is not None else np.linalg.solve(J(q),-start_defect)
            except np.linalg.LinAlgError:
                break
            predicted=q+(trial_s-s)*v
            def G(x):
                return F(x)-(1-trial_s)*start_defect
            sol=root(G,predicted,jac=J,method='hybr',options=dict(xtol=1.e-10,maxfev=55,factor=.1))
            gerr=float(max(abs(G(sol.x))))
            tracked=bool(gerr<=1e-8)
            probe=len(guides)+1
            guides.append(dict(probe=probe,history_before=35+len(accepted),target=target,s=trial_s,homotopy_residual=gerr,
                               original_equation_residual=float(max(abs(F(sol.x)))),tracked=tracked,calls=sol.nfev,committed=False))
            guide_data[f'artificial{probe:03}_state']=sol.x*scales
            if tracked:
                q_prev,s_prev=q,s
                q,s=sol.x.copy(),trial_s
                if s-last_tested>=.24:
                    result=actual(q*scales,'homotopy_seed')
                    result[1]['seed_parameter']=s
                    last_tested=s
                    if result[1]['strict'] and result[1]['local']:
                        break
                ds=min(.25,ds*1.35)
            else:
                ds*=.5
                if ds<1/128:
                    if s>last_tested:
                        result=actual(q*scales,'homotopy_seed')
                        result[1]['seed_parameter']=s
                    break
        return result
    try:
        while len(accepted)<20:
            check()
            d=rms(current-previous)
            row=np.r_[metric@(current-previous)[:56]/d,np.zeros(4)]
            state,trial=correct(row,step,current+(current-previous)*step/d,True)
            if not (trial['strict'] and trial['local']):
                step*=.5
                save('step_reduced_after_failed_equilibrium_or_locality')
                if step<initial/32:
                    save('minimum_step_without_strict_oriented_solution')
                    break
                continue
            use,answer=measured(state,trial)
            if state[-1]<=0:
                save('end_of_positive_lambda_range')
                break
            if use>1:
                high=(step,state,trial,answer[-1].copy(),use)
                low=None
                for _ in range(12):
                    if low is not None and low[4]>=.99 and abs(low[1][-1]-high[1][-1])<=min(.1,.02*abs(low[1][-1])):
                        for label,point in [('low',low),('high',high)]:
                            bracket[label+'_field']=point[1][:60]
                            bracket[label+'_expected']=point[3]
                        report.update(bracket_certified_by_dense_model=True,material_bracket_physical_trials=[low[2]['trial'],high[2]['trial']])
                        break
                    if low is None:
                        delta=.5*high[0]
                        seed=(current+high[1])*.5
                    else:
                        fraction=np.clip((.998-low[4])/(high[4]-low[4]),.15,.85)
                        delta=low[0]+fraction*(high[0]-low[0])
                        seed=low[1]+fraction*(high[1]-low[1])
                    candidate,sub=correct(row,delta,seed,True)
                    if not (sub['strict'] and sub['local'] and candidate[-1]>0):
                        break
                    u,ans=measured(candidate,sub)
                    point=(delta,candidate,sub,ans[-1].copy(),u)
                    if u<=1:
                        low=point
                    else:
                        high=point
                save('material_bracket_awaiting_direct_audit' if bracket else 'material_bracket_not_certified')
                break
            commit(state,trial,answer)
            previous,current=current,state
            growth=1.3 if trial['method']=='ordinary' and trial['calls']<=30 and trial['cos']>.8 else 1.
            step=min(initial*6,trial['rms']*growth)
            save('continuing')
        else:
            save('accepted_step_limit')
    except TimeoutError:
        save('time_reserved_for_independent_endpoint_replay')
    finally:
        ctx.CloseTest()
        fields=[physical_data[f'trial{n:03}_state'][:60] for n in accepted]
        np.savez_compressed(lab/'Selected.npz',history=np.vstack([history,fields]),end_expected=mat.measures,**bracket)
        np.savez_compressed(lab/'Trials.npz',**physical_data,**guide_data)


def independent_equilibrium():
    import numpy as np
    begin=time.monotonic()
    ctx=new_context()
    direction=np.array(struct.unpack('<i6di',(case/'Input/CapacityLoad.bin').read_bytes())[1:7])
    report=load(lab/'Run.json')
    rows={r['trial']:r for r in report['physical_trials']}
    verified=[]
    with np.load(lab/'Selected.npz') as sel,np.load(lab/'Trials.npz') as all_trials:
        for field in sel['history'][:35]:
            ctx.ResponseTest(field,True)
        for n in report['accepted_history']+report.get('material_bracket_physical_trials',[]):
            item=rows[n]
            prefix=f'trial{n:03}_'
            x=all_trials[prefix+'state']
            res,errors,forces,_=ctx.EvaluateTest(x[:60],x[-1],np.zeros(6),direction,all_trials[prefix+'row'],item['target'],0.)
            assert np.array_equal(res,all_trials[prefix+'residual']) and np.array_equal(forces,all_trials[prefix+'forces'])
            assert max(max(abs(res)),max(errors))<=1e-6
            if item['committed']:
                assert np.array_equal(x[:60],sel['history'][item['history_before']])
                ctx.ResponseTest(x[:60],True)
            verified.append(n)
    ctx.CloseTest()
    write(lab/'ReplayedEquilibrium.json',dict(verified_trials=verified,seconds=time.monotonic()-begin,matching='bitwise for all residuals and six resultants'))


if __name__=='__main__':
    role=sys.argv[1]
    try:
        if role=='solve':
            solve()
        else:
            def save_file(p,data):
                if p.name=='Plan.json':
                    data.update(starting_length=35,maximum_committed_including_anchor=20,step_upper_relative_to_incoming=6,
                                solver_soft_stop=data['begin']+220,material_and_equilibrium_replay=True)
                    data.pop('max_probes',None)
                write(p,data)
            action=h['supervisor'] if role=='run' else h['audit']
            action.__globals__.update(lab=lab,__file__=str(Path(__file__).resolve()),write=save_file)
            if role=='run':
                action()
            else:
                action(int(role))
                if role=='0':
                    independent_equilibrium()
    except Exception:
        if lab.exists():
            (lab/(role+'.error')).write_text(traceback.format_exc(),encoding='utf-8')
        raise
