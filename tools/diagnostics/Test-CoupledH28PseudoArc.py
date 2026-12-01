"""ДЛЯ ТЕСТОВ. Прослеживает нуль G(q,s) при свободном s и фиксированном H28."""
import argparse
import json
import os
from pathlib import Path
from runpy import run_path
import subprocess
import sys
import time
import traceback


ROOT=Path(__file__).resolve().parents[2]
HERE=Path(__file__).parent
COMMON=run_path(str(HERE/'Test-CoupledH28Projection.py'))
CASE,TOOLS,SCRATCH=map(COMMON.get,('CASE','TOOLS','SCRATCH'))
SOURCE=COMMON['REPORT']
OUT=SOURCE.with_name('Coupled6DH28PseudoArc_2026-12-01.json')


def worker(start, use_material_tangent=False):
    import numpy as np
    from scipy.optimize import root
    sha=run_path(str(TOOLS/'TestFixedProjectionVBA.py'))['TestHash']
    source=json.loads(SOURCE.read_bytes())
    with np.load(SOURCE.with_suffix('.npz'),allow_pickle=False) as data:
        history=data['history_28_fields_and_lambda'];row=data['projection12']
        prior=np.r_[data['physical02_seed'],.25]
        current=np.r_[data['physical03_seed'],.2734375]
    assert history.shape==(28,61) and source['physical'][1]['mode']=='defect_guide_s=0.25'
    assert source['physical'][2]['mode']=='last_guide_s=0.273438'
    target=source['full_target']
    origin=history[-1]
    direction=np.array([-5e5,-5e7,1.5e7,5e6,1e5,-8e4])
    ctx=run_path(str(TOOLS/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](CASE,289,CASE/'Native/MainCapacity.Operators.csv')
    ctx.TestForcePointCount=289
    ctx.ops.logFile(os.devnull,'-noEcho')
    for z in history:
        ctx.ResponseTest(z[:60],True)
    jac=run_path(str(TOOLS/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    scale=np.r_[.001/np.max(abs(ctx.op),axis=(0,1,2))[:56],np.ones(5)]
    weights=np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum())*[1,1,1,.5,.5,.5])
    B=(ctx.op[:,:,:,:56]*weights[None,:,:,None]).reshape(-1,56)
    metric=B.T@B
    load_col=-(ctx.L@direction)*np.r_[np.ones(56),np.full(4,30000)]
    zero=np.zeros(6); lastq=None; response=None; calls=0
    def observe(q):
        nonlocal lastq,response,calls
        if time.monotonic()>start+112:
            raise TimeoutError
        if lastq is None or not np.array_equal(q,lastq):
            lastq=q.copy();z=q*scale
            response=ctx.EvaluateTest(z[:60],z[-1],zero,direction,row,target,0.)
            calls+=1
        return response
    def F(q):
        return observe(q)[0]
    def Jnative(q):
        observe(q);matrix=np.zeros((61,61))
        matrix[:60,:60]=jac(ctx,(q*scale)[:60])
        matrix[:60,-1]=load_col;matrix[-1,:56]=30000*row[:56]
        return matrix*scale
    defect=F(origin/scale).copy()
    def G(y):
        return F(y[:61])-(1-y[-1])*defect
    def derivatives(y):
        # Нелинейные 56 столбцов дифференцируются на той же зафиксированной истории.
        # Линейные условия и столбец нагрузки берутся из самих операторов.
        q=y[:61];A=Jnative(q)
        if use_material_tangent:
            return np.column_stack((A,defect))
        numerical=A.copy()
        for i in range(56):
            dq=1.e-6*max(1.,abs(q[i]))
            plus=q.copy();minus=q.copy();plus[i]+=dq;minus[i]-=dq
            numerical[:60,i]=(F(plus)[:60]-F(minus)[:60])/(2*dq)
        return np.column_stack((numerical,defect))
    for y in (prior,current):
        y[:61]/=scale
        assert np.max(abs(G(y)))<1e-8
    chord=current-prior
    chord_length=float(np.linalg.norm(chord))
    previous_velocity=chord/chord_length
    step=.35*chord_length; minimum=chord_length/8192
    entries=[]; physical=[]; rejected=[];length=0.;last_tried=0.;first_turn=False
    trace=[prior.copy(),current.copy()];arrays={'physical_defect':defect,'projection':row,'scale':scale}
    report=dict(method='Predictor tangent of [dF/dq,F(x0)], normal-plane corrector in scaled (q,s).',
                reference='literature/Coupled6D/Rheinboldt-Burkardt-1983-Locally-Parameterized-Continuation.pdf, pp. 218-221',
                source_sha256=sha(SOURCE),source_npz_sha256=sha(SOURCE.with_suffix('.npz')),
                original_full_target=target,physical_history_count=28,number_of_trial_commits=0,
                initial_parameters=[prior[-1],current[-1]],initial_chord_scaled_length=chord_length,
                initial_observed_ds_per_da=float((current[-1]-prior[-1])/chord_length),
                setup_s=time.monotonic()-start,followed=entries,rejected=rejected,physical_checks=physical)
    if use_material_tangent:
        report['guide_jacobian']='Assembled OpenSees material tangent and exact load, gauge and control equations'
    def save(status):
        report.update(status=status,elapsed_s=time.monotonic()-start,physical_equation_evaluations=calls,
                      travelled_scaled_arclength=length)
        OUT.write_text(json.dumps(report,indent=2,ensure_ascii=False,allow_nan=False)+'\n',encoding='utf-8')
        np.savez_compressed(OUT.with_suffix('.npz'),followed_scaled_q_s=np.asarray(trace),**arrays)
    def check_physical(seed,label):
        stamp=time.monotonic()
        trial=root(F,seed,jac=Jnative,method='hybr',options=dict(factor=.1,xtol=1.e-11,maxfev=100))
        z=trial.x*scale; residual,errors,forces,_=observe(trial.x);move=z-origin
        advance=float(row@move[:60]);distance=float(np.sqrt(move[:56]@metric@move[:56]))
        local=bool(advance>0 and distance<=3*min(advance,source['native_step']))
        strict=bool(max(max(abs(residual)),max(errors))<=1.e-6)
        record=dict(seed=label,s=float(current[-1]),lambda_value=float(z[-1]),errors_MPa=errors.tolist(),
                    forces_N_Nmm=forces.tolist(),distance=distance,signed_advance=advance,cosine=advance/distance if distance else 0.,
                    strict_equilibrium=strict,local=local,seconds=time.monotonic()-stamp,
                    function_calls=int(trial.nfev),jacobian_calls=int(trial.njev))
        physical.append(record)
        for key,value in dict(state=z,seed=seed*scale,residual=residual,forces=forces,prescribed=z[-1]*direction).items():
            arrays[f'physical{len(physical):02}_{key}']=value.copy()
        if strict and local and z[-1]>0:
            steel=np.einsum('spcd,d,pc->sp',ctx.op[:,289:],z[:60],ctx.axis[289:])
            limits=np.where(ctx.long[None,:],np.where(steel>=0,.025,.018),.02)
            record['steel_use']=float(np.max(abs(steel)/limits))
            record['sampled_concrete_compression_use']=max(ctx.ops.NDTest('GetResponse',side*309+p+1,'equivalentTotalStrain')[1]
                                                          for side in range(3) for p in range(289))/.0035
            return max(record['steel_use'],record['sampled_concrete_compression_use'])<=1
        return False
    reason='step_limit'
    A=None;velocity=None
    save('starting')
    try:
        for k in range(180):
            if time.monotonic()>start+100:
                reason='reserved_time_for_final_physical_test';break
            if A is None:
                A=derivatives(current)
                _,singular,V=np.linalg.svd(A,full_matrices=True)
                velocity=V[-1]
                if velocity@previous_velocity<0:
                    velocity=-velocity
            yp=current+step*velocity
            def equations(y):return np.r_[G(y),velocity@(y-yp)]
            fixed=np.vstack((A,velocity))
            sol=root(equations,yp,jac=lambda y:fixed,method='hybr',options=dict(factor=.1,xtol=1e-11,maxfev=42))
            candidate=sol.x;err=float(max(abs(equations(candidate))));dis=float(np.linalg.norm(candidate-yp))
            move=candidate-current;travel=float(np.linalg.norm(move));alpha=float(velocity@move)
            if err>1e-8 or dis>.65*step or alpha<=0:
                rejected.append(dict(s=float(current[-1]),step=step,error=err,correction=dis))
                step*=.5
                if step<minimum:
                    reason='minimum_step';break
                continue
            signed=float((candidate[-1]-current[-1])/travel)
            length+=travel
            record=dict(start_s=float(current[-1]),end_s=float(candidate[-1]),arclength=length,
                        tangent_ds_da=float(velocity[-1]),observed_ds_da=signed,
                        smallest_augmented_singular=float(singular[-1]),G_max_MPa=float(max(abs(G(candidate)))),
                        normal_plane_residual=float(abs(velocity@(candidate-yp))),correction_over_step=dis/step,
                        angular_continuity=float(velocity@previous_velocity),nullspace_error=float(max(abs(A@velocity))))
            entries.append(record);trace.append(candidate.copy())
            prev_s=current[-1];current=candidate;previous_velocity=velocity;A=None
            turned=not first_turn and signed<0
            first_turn=first_turn or turned
            new_max=bool(current[-1]>max(z[-1] for z in trace[:-1])+.025)
            crossing=(current[-1]-1)*(prev_s-1)<=0
            if crossing or turned or new_max or (length-last_tried>.14*chord_length and k==0) or length-last_tried>2*chord_length:
                guess=current[:61] if not crossing else current[:61]+(trace[-2][:61]-current[:61])*(1-current[-1])/(prev_s-current[-1])
                if check_physical(guess,'s=1 crossing' if crossing else 'guide root'):
                    reason='strict_local_material_admissible_physical_root';break
                last_tried=length
            if current[-1]<0:
                reason='guide_returned_below_zero';break
            if dis<.16*step:step=min(2.5*chord_length,step*1.35)
            elif dis>.45*step:step=max(minimum,step*.75)
            save('following')
        if reason!='strict_local_material_admissible_physical_root' and time.monotonic()<start+107:
            if check_physical(current[:61],'last_followed'):
                reason='strict_local_material_admissible_physical_root'
    except TimeoutError:
        reason='soft_wall_limit'
    finally:
        report.update(min_followed_s=float(min(z[-1] for z in trace)),max_followed_s=float(max(z[-1] for z in trace)),
                      measured_negative_segments=sum(e['observed_ds_da']<0 for e in entries),
                      measured_positive_segments=sum(e['observed_ds_da']>0 for e in entries))
        ctx.CloseTest()
        save(reason)


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('start',nargs='?',type=float,help=argparse.SUPPRESS)
    parser.add_argument('--material-tangent',action='store_true',
                        help='Использовать собранную касательную и сохранять результат отдельно.')
    args=parser.parse_args()
    if args.material_tangent:
        OUT=SOURCE.with_name('Coupled6DH28ArcMaterialTangent_2026-12-01.json')
    if args.start is not None:
        try:
            worker(args.start,args.material_tangent)
        except Exception:
            OUT.with_suffix('.error.log').write_text(traceback.format_exc(),encoding='utf-8')
            raise
    else:
        control=run_path(str(HERE/'Test-CoupledSpatialContinuation.py'))
        assert not OUT.exists() and control['has_reserve'](control['memory']())
        env=dict(os.environ,PYTHONPATH=os.pathsep.join(map(str,[SCRATCH/'CoupledEvidencePython',SCRATCH/'OpenSeesCoupled/Lib/site-packages'])),
                 OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1',PYTHONDONTWRITEBYTECODE='1')
        start=time.monotonic()
        command=[sys.executable,'-B',__file__,str(start)]
        if args.material_tangent:
            command.append('--material-tangent')
        subprocess.run(command,env=env,check=True,timeout=119,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
        result=json.loads(OUT.read_bytes());result['closed_wall_s']=time.monotonic()-start
        OUT.write_text(json.dumps(result,indent=2,ensure_ascii=False,allow_nan=False)+'\n',encoding='utf-8')
        print(result['status'],result['closed_wall_s'])
