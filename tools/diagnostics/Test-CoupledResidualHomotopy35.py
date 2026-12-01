"""Один пробный пространственный шаг от поля 35 с гомотопией дефекта равновесия."""
from pathlib import Path
from runpy import run_path
import os
import struct
import sys
import time
import traceback

here = Path(__file__).resolve().parent
base = run_path(str(here / 'Test-CoupledFullBranchDenseRestart.py'))
case, tools = base['case'], base['tools']
scratch = base['prior']['scratch']
lab = scratch / 'FullNMTQResidualHomotopy35_20261201'
source = base['repo'] / 'docs/reports/Coupled6DFixedHistoryLocalGuide_2026-12-01.npz'
write, load = base['write'], base['load']


def solve():
    import numpy as np
    from scipy.optimize import root

    plan = load(lab / 'Plan.json')
    with np.load(source) as bundle:
        history = bundle['history']
        expected = bundle['end_expected']
        previous = bundle['probe005_state']
        origin = bundle['probe006_state']
        failed_control = bundle['probe008_target'].item()
    assert history.shape == (35, 60)
    assert np.array_equal(origin[:60], history[-1]) and np.array_equal(previous[:60], history[-2])
    assert base['sha'](source) == '90DDE0123F08CD06A671C2F08D5A863B2446CA7FDBAF0C708BB8E320F21BF41D'

    context_class = run_path(str(tools / 'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext']
    operators = case / 'Native/MainCapacity.Operators.csv'
    context = context_class(case, 289, operators)
    context.TestForcePointCount = 289
    context.ops.logFile(os.devnull, '-noEcho')
    tangent = run_path(str(tools / 'Native-TestASDForceContext.py'))['TestNativeJacobian']
    for field in history:
        context.ResponseTest(field, True)

    scales = np.r_[.001 / np.max(abs(context.op),axis=(0,1,2))[:56], np.ones(5)]
    direction = np.array(struct.unpack('<i6di',(case/'Input/CapacityLoad.bin').read_bytes())[1:7])
    loads_jac = -(context.L @ direction) * np.r_[np.ones(56), np.full(4,30000)]
    weights = np.sqrt(context.weights[:,None] / (3*context.weights.sum()) * [1,1,1,.5,.5,.5])
    weighted = (context.op[:,:,:,:56] * weights[None,:,:,None]).reshape(-1,56)
    metric = weighted.T @ weighted
    def rms(delta):
        return float(np.sqrt(delta[:56] @ metric @ delta[:56]))
    incoming = origin-previous
    incoming_length = rms(incoming)
    advance = incoming_length / 2
    row = np.r_[metric @ incoming[:56] / incoming_length, np.zeros(4)]
    initial_coordinate = row @ origin[:60]
    target = initial_coordinate + advance
    assert abs(target-failed_control) < 1.e-17
    def observe(state, coordinate):
        return context.EvaluateTest(state[:60],state[-1],np.zeros(6),direction,row,coordinate,0.)
    initial = observe(origin,initial_coordinate)
    defect = initial[0][:60].copy()
    calls = 0
    old_q = None
    old_results = None
    def physical(q):
        nonlocal old_q, old_results, calls
        if time.monotonic() > plan['solver_soft_stop']:
            raise TimeoutError('solver time budget')
        if old_q is None or not np.array_equal(q,old_q):
            old_q = q.copy()
            old_results = observe(q*scales,target)
            calls += 1
        return old_results
    def homotopy(y):
        res = physical(y[:61])[0].copy()
        res[:60] -= (1-y[-1])*defect
        res[-1] += (1-y[-1])*30000*advance
        return res
    def jacobian(y):
        physical(y[:61])
        a = np.zeros((61,62))
        a[:60,:60] = tangent(context, (y[:61]*scales)[:60])
        a[:60,60] = loads_jac
        a[60,:56] = 30000*row[:56]
        a[:,:61] *= scales
        a[:60,61] = defect
        a[60,61] = -30000*advance
        return a

    start = np.r_[origin/scales,0.]
    assert max(abs(homotopy(start))) < 1.e-9
    states = [start]
    trial_rows = []
    initial_velocity = np.linalg.solve(jacobian(start)[:,:61],-jacobian(start)[:,61])
    initial_speed = float(np.linalg.norm(np.r_[initial_velocity,1.]))
    step = .1*initial_speed
    minimum = initial_speed/4096
    prior_tangent = np.r_[initial_velocity,1.] / initial_speed
    travelled = 0.
    closest = start
    reason = 'path_evaluation_limit'
    predictor = None
    for index in range(160):
        y = states[-1]
        u, sig, vh = np.linalg.svd(jacobian(y),full_matrices=True)
        velocity = vh[-1]
        if np.dot(velocity,prior_tangent)<0:
            velocity = -velocity
        yp = y + step*velocity
        def equ(z):
            return np.r_[homotopy(z), velocity@(z-yp)]
        def derivative(z):
            return np.vstack([jacobian(z),velocity])
        sol = root(equ,yp,jac=derivative,method='hybr',options=dict(xtol=1.e-10,maxfev=70,factor=.1))
        candidate = sol.x
        residual = float(max(abs(equ(candidate))))
        correction = float(np.linalg.norm(candidate-yp))
        good = residual <= 1.e-8 and correction <= .7*step
        trial_rows.append(dict(trial=index+1,s=float(candidate[-1]),step=step,homotopy_error=residual,
                               predictor_correction=correction,followed=bool(good),calls=sol.nfev,
                               ds_per_arclength=float(velocity[-1]),smallest_singular=float(sig[-1])))
        if not good:
            step *= .5
            if step<minimum:
                reason='minimum_arclength_after_failed_corrector'
                break
            continue
        states.append(candidate.copy())
        travelled += float(np.linalg.norm(candidate-y))
        if candidate[-1]>=1:
            predictor = y[:61]+(candidate[:61]-y[:61])*(1-y[-1])/(candidate[-1]-y[-1])
            reason = 'homotopy_reached_physical_parameter'
            break
        if candidate[-1]>closest[-1]:
            closest = candidate.copy()
        if candidate[-1]<0 or travelled>6*initial_speed:
            reason = 'path_turned_below_zero' if candidate[-1]<0 else 'bounded_arclength_exhausted'
            break
        prior_tangent = velocity
        if correction<.18*step:
            step=min(.2*initial_speed,step*1.35)
        elif correction>.48*step:
            step=max(minimum,step*.75)
    if predictor is None:
        predictor = closest[:61].copy()
    def end_fun(q):
        return physical(q)[0]
    def end_jac(q):
        return jacobian(np.r_[q,1.])[:,:61]
    end = root(end_fun,predictor,jac=end_jac,method='hybr',options=dict(xtol=1.e-11,maxfev=120,factor=.1))
    state = end.x*scales
    res, errors, forces, _ = observe(state,target)
    repeat = observe(state,target)
    assert np.array_equal(res,repeat[0]) and np.array_equal(forces,repeat[2])
    actual_advance = float(row @ (state-origin)[:60])
    distance = rms(state-origin)
    strict = max(max(abs(res)),max(errors)) <= 1.e-6
    local = actual_advance>0 and distance<=3*advance and actual_advance/distance>=1/3
    material = run_path(str(here/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures']
    op,_ = base['bench']['archive']()
    mat = material(op,load(case/'Input/MaterialContract.json'),load(base['bench']['lab']/'Adjusted.json'))
    for field in history:
        mat.commit(mat.evaluate(field))
    assert np.array_equal(expected,mat.measures)
    measures = mat.evaluate(state[:60])[-1]
    assert (measures>=mat.measures).all()
    steel = np.einsum('spcd,d,pc->sp',context.op[:,289:],state[:60],context.axis[289:])
    grades = context.test_steel_contract['grades']
    limits = [np.where(context.long,grades['A400'][side+'_limit'],grades['A240'][side+'_limit']) for side in ('tension','compression')]
    steel_use = abs(steel)/np.where(steel>=0,*limits)
    cuse = float(np.max(measures[:,1])/.0035)
    suse = float(steel_use.max())
    context.CloseTest()
    status = ('strict_oriented_admissible_physical_trial' if strict and local and max(cuse,suse)<=1 and state[-1]>0
              else 'physical_trial_failed_equilibrium' if not strict else 'physical_trial_failed_admissibility_or_locality')
    report=dict(status=status,working_history_length=35,artificial_states_committed=0,physical_trial_committed=False,
                source_sha256=base['sha'](source),incoming_length=incoming_length,advance=advance,original_trial8_target=failed_control,
                start_lambda=float(origin[-1]),initial_post_commit_errors_MPa=initial[1].tolist(),control=target,
                homotopy_stop=reason,homotopy_max_followed_s=float(max(s[-1] for s in states)),arclength_progress=travelled,
                homotopy_parameter_reversals=sum(bool(states[i][-1]<states[i-1][-1]) for i in range(1,len(states))),
                trials=trial_rows,final_lambda=float(state[-1]),physical_errors_MPa=errors.tolist(),
                physical_max_abs_residual_MPa=float(max(abs(res))),actual_forces=forces.tolist(),target_forces=(state[-1]*direction).tolist(),
                strict=bool(strict),local=bool(local),cosine=actual_advance/distance,distance=distance,actual_advance=actual_advance,
                final_concrete_use=cuse,final_steel_use=suse,final_Xt_Xc=measures.max(axis=0).tolist(),
                physical_lambda_rebound=bool(state[-1]>origin[-1]) if status.startswith('strict_') else None,
                uncorrected_native_repeat_identical=True,elapsed_solver_s=time.monotonic()-plan['begin'],
                n_physical_calls=calls,material_limit_confirmed=False)
    np.savez_compressed(lab/'Search.npz',history=history,scales=scales,homotopy_followed_scaled_q_s=states,initial_physical_defect=defect,
                        row=row,target=target,final_seed=predictor*scales,physical_candidate=state,all_residuals=res,six_resultants=forces,
                        target_resultants=state[-1]*direction,endpoint_dense_measures=measures,endpoint_steel_strains=steel)
    # Native audit: replay the 35 real states, then examine the uncommitted candidate on that history.
    np.savez(lab/'Selected.npz',history=history,end_expected=expected,low_field=state[:60],low_expected=measures)
    write(lab/'Run.json',report)


if __name__=='__main__':
    role=sys.argv[1]
    try:
        if role=='solve':
            solve()
        else:
            def save_file(p,data):
                if p.name=='Plan.json':
                    data.update(starting_length=35,max_probes=160,physical_target_count=1,
                                step_relative_to_incoming=.5,hard_s=240,intermediate_commit=False)
                    data.pop('step_upper_relative_to_incoming',None)
                write(p,data)
            action=base['supervisor'] if role=='run' else base['audit']
            action.__globals__.update(lab=lab,__file__=str(Path(__file__).resolve()),write=save_file)
            if role=='run':
                action()
            else:
                action(int(role))
    except Exception:
        if lab.exists():
            (lab/(role+'.error')).write_text(traceback.format_exc(),encoding='utf-8')
        raise
