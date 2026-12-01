"""ДЛЯ ТЕСТОВ. Сопоставляет прогнозы по принятым физическим полям на одной истории H30."""
import hashlib
import json
import os
import re
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
import time
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
SCRATCH = Path('D:/CodexScratch/RC_Section_NDM_TQ')
CASE = SCRATCH / 'NativeGuidedFull1946_20261201_R03/H30'
HELPERS = ROOT / 'tmp/material-consistency'
REPORT = ROOT / 'docs/reports/Coupled6DH30Predictors_2026-12-01.json'


def study(started, cold_tail=False, tangent_path=False, partial_tail=False, steel_control=False, tail50=False, eliminate=False, strain_path=0.):
    """Проверяет прогнозы на одной принятой истории с неизменными геометрией, проекцией и диаграммами."""
    import numpy as np
    from scipy.optimize import root

    packet = run_path(str(HELPERS / 'TestFixedProjectionVBA.py'))['TestReadPacket']
    read = lambda path: json.loads(path.read_bytes())
    case = SCRATCH/'NativeGuidedFull1946_20261201_R04/Cold' if cold_tail else CASE
    out = REPORT.with_name('Coupled6DCold29TangentSeed_2026-12-01.json') if cold_tail else REPORT
    expected_count=29
    if partial_tail:
        expected_count=40
        case=SCRATCH/'NativeGuidedFull1946_20261201_R06/Cold'
        out=REPORT.with_name('Coupled6DCold40Predictors_2026-12-01.json')
    if steel_control:
        out=REPORT.with_name('Coupled6DCold40SteelControl_2026-12-01.json')
    if tail50:
        expected_count=50
        case=SCRATCH/'NativeGuidedFull1946_20261201_R07/Cold'
        out=out.with_name(out.name.replace('Cold40','Cold50'))
    if eliminate:
        out=out.with_name(out.name.replace('_2026','Reduced_2026'))
    if strain_path:
        out=out.with_name(out.name.replace('_2026',f'Path{int(100*strain_path):02}_2026'))
    if tangent_path:
        out=out.with_name(out.stem.replace('_2026','TangentPath_2026')+out.suffix)
    inp = case / 'Input'
    proof = REPORT.with_name('Coupled6DColdFrozenProjection_2026-12-01.zip' if cold_tail else 'Coupled6DH30NativeArcTrial_2026-12-01.zip')
    if partial_tail:
        proof=REPORT.with_name('Coupled6DColdPartialProjection_2026-12-01.zip')
    if tail50:
        proof=REPORT.with_name('Coupled6DColdMidpointSecant_2026-12-01.zip')
    with ZipFile(proof) as archive:
        for path in inp.iterdir():
            assert archive.read(case.name+'/Input/' + path.name) == path.read_bytes()
        if cold_tail:
            snapshot=next(n for n in archive.namelist() if '/MainCapacityHistory.bin.Accepted.' in n)
            path=case.parent/snapshot
            assert path.read_bytes()==archive.read(snapshot)
            native_log=archive.read('Cold/Native/MainCapacity.txt').decode('utf-8-sig')
            step=float(re.search(rf'от H={expected_count}, lambda=[\d.E+\-]+, шаг=([\d.E+\-]+?)\. Таймер',native_log)[1])
        else:
            path=inp/'SelectedHistory.bin'
    prefix = packet(path, b'NDMMAINHIST00003')
    history = np.array([np.r_[x, fac[-1]] for fac,x in zip(prefix[4::2],prefix[5::2],strict=True)])
    if cold_tail:
        assert history.shape==(expected_count,61)
    else:
        task, row, native_seed, current, previous = packet(inp / 'ExactArcTask.bin', b'NDMEXACTTASK0001')
        assert history.shape == (30,61) and np.array_equal(history[-1,:60],current) and np.array_equal(history[-2,:60],previous)
        step=task[6]
    operators = case / 'Native/MainCapacity.Operators.csv'
    with ZipFile(ROOT / 'docs/reports/evidence/Coupled6DQuadrature_2026-11-28/NativeGuidedColdR02/Proof.zip') as archive:
        assert archive.read('Cold/Native/MainCapacity.Operators.csv') == operators.read_bytes()
    ctx = run_path(str(HELPERS / 'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](case,289,operators)
    ctx.TestForcePointCount = 289
    ctx.ops.logFile(os.devnull,'-noEcho')
    tangent = run_path(str(HELPERS / 'Native-TestASDForceContext.py'))['TestNativeJacobian']
    bench = run_path(str(HERE / 'Test-CoupledDenseASDSpeed.py'))
    dense_ops, _ = bench['archive']()
    dense_cls = run_path(str(HERE / 'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures']
    adjust = {k:list(ctx.ops.NDTest('GetResponse',1,k)) for k in ('Te','Ts','Tq','Ce','Cs','Cq')}
    concrete = dense_cls(dense_ops,read(inp/'MaterialContract.json'),adjust)
    assert dense_ops.shape[:2] == (3,567)
    _, clim, tlim, _ = struct.unpack('<i2di',(inp/'PhysicalLimits.bin').read_bytes())
    assert clim > 0 and tlim == 0
    grades = ctx.test_steel_contract['grades']
    steel_limits = [np.where(ctx.long,grades['A400'][side+'_limit'],grades['A240'][side+'_limit'])
                    for side in ('tension','compression')]
    for z in history:
        ctx.ResponseTest(z[:60],True)
        concrete.commit(concrete.evaluate(z[:60]))
    scales = np.r_[.001/np.max(abs(ctx.op),axis=(0,1,2))[:56],np.ones(5)]
    weights = np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum())*[1,1,1,.5,.5,.5])
    weighted = (ctx.op[:,:,:,:56]*weights[None,:,:,None]).reshape(-1,56)
    metric = weighted.T @ weighted
    base, load = prefix[1:3]
    column = -(ctx.L @ load)*np.r_[np.ones(56),np.full(4,30000)]
    a,b,c = history[-3:]
    if cold_tail:
        chord=(c-b)[:56]
        row=np.r_[metric@chord/np.sqrt(chord@metric@chord),np.zeros(4)]
    control={}
    if steel_control:
        bars=ctx.axis[289:]
        bar_rows=np.einsum('pc,spcd->spd',bars,ctx.op[:,289:])
        strain=bar_rows@c[:60]
        uses=abs(strain)/np.where(strain>=0,*steel_limits)
        station,bar=np.unravel_index(uses.argmax(),uses.shape)
        steel_row=bar_rows[station,bar]*np.sign(strain[station,bar])
        spacing=float(row@(c-b)[:60])
        steel_spacing=float(steel_row@(c-b)[:60])
        assert steel_spacing>0 and spacing>0
        control=dict(station=int(station)-1,point_after_concrete=int(bar)+1,grade='A400' if ctx.long[bar] else 'A240',
                     initial_strain=float(strain[station,bar]),initial_use=float(uses[station,bar]),tensor_step=step,
                     previous_increment=steel_spacing)
        # При замене управляющего уравнения сохраняем тот же начальный секущий прогноз поля и множителя.
        step=step*steel_spacing/spacing
        row=steel_row
    origin = row @ c[:60]
    h1 = row @ (c-b)[:60]
    h0 = row @ (b-a)[:60]
    assert h1 > 0 and h0 > 0
    velocity = (c-b)/h1
    if not cold_tail:
        assert abs(origin+step-task[0])<1.e-14 and np.max(abs(c[:60]+step*velocity[:60]-native_seed))<1.e-12
    # Вторая разделённая разность использует фактические неравномерные интервалы в той же проекции.
    curvature = (velocity-(b-a)/h0)/(h0+h1)
    attempts, solved, fields, strict_roots = [],{},{},{}
    anchor = c
    incoming = c-b
    commits = 0
    subdivision = None
    trajectory=None

    def correct(fraction,seed,method):
        target = origin + fraction*step
        last_q = response = None
        def F(q):
            nonlocal last_q,response
            if time.monotonic()-started>112:
                raise TimeoutError
            if last_q is None or not np.array_equal(q,last_q):
                last_q = q.copy()
                state = q*scales
                response = ctx.EvaluateTest(state[:60],state[-1],base,load,row,target,0.)[0].copy()
            return response
        def J(q):
            F(q)
            jac = np.zeros((61,61))
            jac[:60,:60] = tangent(ctx,(q*scales)[:60])
            jac[:60,-1] = column
            jac[-1,:56] = 30000*row[:56]
            return jac*scales
        tick = time.monotonic()
        start=seed/scales
        options=dict(xtol=1.e-10,maxfev=90,factor=.1)
        if eliminate:
            w=np.r_[row,0.]*scales
            pivot=int(np.argmax(abs(w)))
            keep=np.arange(len(w))!=pivot
            multipliers=w[keep]/w[pivot]
            start[pivot]+=(target-row@seed[:60])/w[pivot]
            def lift(y):
                q=start.copy()
                q[keep]=y
                q[pivot]-=multipliers@(y-start[keep])
                return q
            def reduced_jacobian(y):
                full=J(lift(y))[:-1]
                return full[:,keep]-np.outer(full[:,pivot],multipliers)
            sol=root(lambda y:F(lift(y))[:-1],start[keep],jac=reduced_jacobian,method='hybr',options=options)
            x=lift(sol.x)*scales
        else:
            sol=root(F,start,jac=J,method='hybr',options=options)
            x=sol.x*scales
        res,err,forces,_ = ctx.EvaluateTest(x[:60],x[-1],base,load,row,target,0.)
        delta = (x-anchor)[:56]
        rms = float(np.sqrt(delta @ metric @ delta))
        advance = float(row[:56] @ delta)
        strict = max(max(abs(res)),max(err))<=1.e-6
        requested = target - row @ anchor[:60]
        local = advance>0 and rms<=3*min(advance,requested) and delta @ metric @ incoming[:56]>0
        if steel_control:
            length=float(np.sqrt(incoming[:56]@metric@incoming[:56]))
            spatial_advance=float(delta@metric@incoming[:56]/length)
            expected_distance=requested*length/float(row@incoming[:60])
            local=advance>0 and spatial_advance>0 and rms<=3*min(spatial_advance,expected_distance)
        rec = dict(history=len(history)+commits,method=method,fraction=fraction,lambda_value=float(x[-1]),strict=bool(strict),
                   oriented=bool(local),distance=rms,advance=advance,errors_MPa=err.tolist(),calls=int(sol.nfev),
                   jacobians=int(sol.njev),seconds=time.monotonic()-tick,status=int(sol.status),admissible=False)
        if strict and x[-1]>0:
            strict_roots[fraction] = x.copy()
            eps = np.einsum('spcd,d,pc->sp',ctx.op[:,289:],x[:60],ctx.axis[289:])
            measure = concrete.evaluate(x[:60])[-1]
            rec['steel_use'] = float(np.max(abs(eps)/np.where(eps>=0,*steel_limits)))
            rec['concrete_use'] = float(measure[:,1].max()/clim)
            if strain_path:
                loc=np.unravel_index((abs(eps)/np.where(eps>=0,*steel_limits)).argmax(),eps.shape)
                rec.update(steel_station=int(loc[0])-1,steel_point=int(loc[1])+1)
            rec['admissible'] = bool(local and max(rec['steel_use'],rec['concrete_use'])<=1)
            if rec['admissible']:
                solved[fraction] = x.copy()
        index = str(len(attempts)+1)
        fields.update({index+'_'+k:v.copy() for k,v in dict(field=x,seed=seed,forces=forces,residual=res).items()})
        attempts.append(rec)
        return rec
    def tangent_from(fraction):
        x0=strict_roots[fraction]
        ctx.EvaluateTest(x0[:60],x0[-1],base,load,row,origin+fraction*step,0.)
        jac=np.zeros((61,61))
        jac[:60,:60]=tangent(ctx,x0[:60])
        jac[:60,-1]=column
        jac[-1,:56]=30000*row[:56]
        rhs=np.zeros(61)
        rhs[-1]=30000*step
        return scales*np.linalg.solve(jac*scales,rhs)

    status = 'completed'
    try:
        if strain_path:
            trajectory=dict(accepted=[],stop='accepted_step_budget',maximum_use_increment=strain_path,
                            starting_lambda=float(c[-1]),prior_peak=float(history[:,-1].max()))
            previous,current=b,c
            for _ in range(70):
                axial=bar_rows@current[:60]
                limits=np.where(axial>=0,*steel_limits)
                uses=abs(axial)/limits
                station,bar=np.unravel_index(uses.argmax(),uses.shape)
                row=bar_rows[station,bar]*np.sign(axial[station,bar])
                origin=float(row@current[:60])
                incoming=current-previous
                prior=float(row@incoming[:60])
                if prior<=1.e-12*origin:
                    trajectory['stop']='controlling_steel_not_advancing'
                    break
                anchor=current
                hard=limits[station,bar]
                step=min(1.6*prior,strain_path*hard,.999*hard-origin)
                if step<=0:
                    trajectory['stop']='material_near_without_bracket'
                    break
                solved.clear()
                strict_roots.clear()
                accepted=None
                for fraction in (1.,.5,.25,.125):
                    seed=current+incoming*(fraction*step/prior)
                    rec=correct(fraction,seed,'steel_secant')
                    if rec['admissible']:
                        accepted=solved[fraction]
                        break
                if accepted is None:
                    trajectory['stop']='no_local_equilibrium_in_probes'
                    break
                if rec['lambda_value']>trajectory['prior_peak']:
                    trajectory['stop']='rebound_exceeds_prior_peak'
                    break
                index=len(attempts)
                if rec['steel_use']>=.99:
                    high_fraction=(1.001*hard-origin)/step
                    guess=current+(accepted-current)*high_fraction/fraction
                    high=correct(high_fraction,guess,'material_upper_same_history')
                    same_bar=(rec['steel_point']==high.get('steel_point') and rec['steel_station']==high.get('steel_station'))
                    if (high['strict'] and high['oriented'] and high['lambda_value']>0 and same_bar and
                            high['steel_use']>1>=rec['steel_use'] and high['concrete_use']<=1):
                        trajectory['bracket']=dict(lower_trial=index,upper_trial=len(attempts),
                            lambda_interval=abs(high['lambda_value']-rec['lambda_value']))
                        trajectory['stop']='solved_material_crossing'
                        break
                concrete.commit(concrete.evaluate(accepted[:60]))
                ctx.ResponseTest(accepted[:60],True)
                trajectory['accepted'].append(index)
                previous,current=current,accepted
                commits+=1
            trajectory.update(commits=commits,last_lambda=float(current[-1]))
        sizes=(1.,.0625,.03125,.015625,.0078125,.00390625,.001953125) if cold_tail else (1.,.5,.25,.125,.0625,.03125,.015625,1.35,1.75,2.,.75)
        if partial_tail:
            sizes=(1.,.5,.25,.75,.125,.0625,.03125,.015625)
        if tangent_path:
            sizes=(1.,.0625,.03125,.015625,.0078125,.00390625,.001953125)
        if strain_path:
            sizes=()
            strict_roots.clear()
            solved.clear()
        for fraction in sizes:
            h = fraction*step
            if not tangent_path or fraction==1.:
                correct(fraction,c+h*velocity,'secant')
            if fraction not in solved and (not tangent_path or fraction!=1.):
                correct(fraction,c+h*velocity+h*(h+h1)*curvature,'quadratic')
            if tangent_path and fraction in strict_roots:
                break
        if tangent_path and strict_roots and 1. not in solved:
            f=max(strict_roots)
            increment=f
            for _ in range(32):
                to=min(1.,f+increment)
                guess=strict_roots[f]+(to-f)*tangent_from(f)
                trial=correct(to,guess,'tangent_continuation')
                if trial['strict'] and trial['lambda_value']>0:
                    f=to
                    if to==1.:
                        break
                    increment*=1.6
                else:
                    increment*=.5
                    if increment<1/2048:
                        break
        if cold_tail and not tangent_path and strict_roots and 1. not in solved:
            # Вторая точка следует касательной физических уравнений в уже решённой пробе этой же истории.
            f = max(k for k in strict_roots if k<1.)
            x0 = strict_roots[f]
            slope=tangent_from(f)
            for increment in (f,.5*f,.25*f,.125*f):
                if correct(f+increment,x0+increment*slope,'tangent_from_strict_root')['strict']:
                    break
        # Успешный соседний корень задаёт направление прогноза без коммита промежуточного поля.
        if not tangent_path and solved and 1. not in solved:
            f = min(solved,key=lambda value:abs(1-value))
            correct(1.,c+(solved[f]-c)/f,'through_root_'+str(f))
        # Корни вне конуса сохраняются только как пробные прогнозы на той же истории.
        pair = sorted(f for f in strict_roots if f<1.)[-2:]
        if not tangent_path and len(pair)==2 and 1. not in solved:
            left,right = pair
            increment = right-left
            for _ in range(32):
                to = min(1.,right+increment)
                guess = strict_roots[right]+(to-right)/(right-left)*(strict_roots[right]-strict_roots[left])
                trial = correct(to,guess,'two_uncommitted_roots')
                if trial['strict'] and trial['lambda_value']>0:
                    left,right = right,to
                    if to==1.:
                        break
                    increment *= 1.4
                else:
                    increment *= .5
                    if increment<1/2048:
                        break
        if 1. in solved and any(f<.5 for f in solved) and any(.5<f<1. for f in solved):
            low=max(f for f in solved if f<.5)
            high=min(f for f in solved if f>.5)
            midpoint_seed=solved[low]+(.5-low)/(high-low)*(solved[high]-solved[low])
            if correct(.5,midpoint_seed,'midpoint_between_physical_roots')['admissible']:
                mid=solved[.5].copy()
                original_end=solved[1.].copy()
                concrete.commit(concrete.evaluate(mid[:60]))
                ctx.ResponseTest(mid[:60],True)
                commits=1
                anchor=mid
                incoming=mid-c
                strict_roots.clear()
                solved.clear()
                end=correct(1.,original_end,'end_after_actual_midpoint_commit')
                subdivision=dict(midpoint_lambda=float(mid[-1]),original_lambda=float(original_end[-1]),
                                 updated_end=end,positive_local_end=end['admissible'])
                if partial_tail and not end['admissible']:
                    end=correct(1.,mid+incoming,'recomputed_secant_after_midpoint_commit')
                    if not end['admissible']:
                        neighbor=correct(.75,mid+.5*incoming,'neighbor_after_midpoint_commit')
                        if neighbor['admissible']:
                            guess=solved[.75]+.25*tangent_from(.75)
                            end=correct(1.,guess,'physical_tangent_after_midpoint_commit')
                    subdivision.update(recomputed_end=end,positive_local_end=end['admissible'])
                if end['admissible']:
                    delta=solved[1.]-original_end
                    subdivision.update(relative_lambda=float((solved[1.][-1]-original_end[-1])/original_end[-1]),
                                       RMS_field_difference=float(np.sqrt(delta[:56]@metric@delta[:56])))
    except TimeoutError:
        status = 'time_limit'
    finally:
        ctx.CloseTest()
    np.savez_compressed(out.with_suffix('.npz'),history=history,row=row,**fields)
    report = dict(history=len(history),predictor_commits=0,subdivision_commits=commits,subdivision=subdivision,source_sha256=hashlib.sha256(proof.read_bytes()).hexdigest(),
                  fields_sha256=hashlib.sha256(out.with_suffix('.npz').read_bytes()).hexdigest(),
                  elapsed=time.monotonic()-started,status=status,step=float(step),strict_tolerance_MPa=1.e-6,
                  material_locations=dict(concrete=1701,steel=60),attempts=attempts)
    if eliminate:
        report['eliminated_linear_coordinate']=True
    if steel_control:
        report['steel_control']=control
    if trajectory is not None:
        if status=='time_limit':
            trajectory.update(stop='time_limit',commits=commits,last_lambda=float(current[-1]))
        report['trajectory']=trajectory
    out.write_text(json.dumps(report,indent=2,allow_nan=False)+'\n',encoding='utf-8')


if __name__ == '__main__':
    if sys.argv[1:2]==['--worker']:
        partial=any(s in sys.argv for s in ('--partial-tail','--steel-control','--tail50'))
        study(float(sys.argv[2]),'--cold-next' in sys.argv or partial,'--tangent-path' in sys.argv,partial,
              '--steel-control' in sys.argv,'--tail50' in sys.argv,'--eliminate' in sys.argv,
              float(sys.argv[sys.argv.index('--strain-path')+1]) if '--strain-path' in sys.argv else 0.)
    else:
        common = run_path(str(HERE/'Test-CoupledSpatialContinuation.py'))
        assert common['has_reserve'](common['memory']())
        env = dict(os.environ,PYTHONPATH=os.pathsep.join(str(SCRATCH/p) for p in ('CoupledEvidencePython','OpenSeesCoupled/Lib/site-packages')),
                   OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1',PYTHONDONTWRITEBYTECODE='1')
        name='Coupled6DCold29TangentSeed_2026-12-01' if '--cold-next' in sys.argv else REPORT.stem
        if '--partial-tail' in sys.argv or '--tail50' in sys.argv:
            name='Coupled6DCold40Predictors_2026-12-01'
        if '--steel-control' in sys.argv:
            name='Coupled6DCold40SteelControl_2026-12-01'
        if '--tail50' in sys.argv:
            name=name.replace('Cold40','Cold50')
        if '--eliminate' in sys.argv:
            name=name.replace('_2026','Reduced_2026')
        if '--strain-path' in sys.argv:
            name=name.replace('_2026',f"Path{int(100*float(sys.argv[sys.argv.index('--strain-path')+1])):02}_2026")
        if '--tangent-path' in sys.argv:
            name=name.replace('_2026','TangentPath_2026')
        with REPORT.with_name(name+'.error.log').open('wb') as err:
            subprocess.run([sys.executable,'-B',__file__,'--worker',str(time.monotonic()),*sys.argv[1:]],env=env,stdout=subprocess.DEVNULL,stderr=err,
                           timeout=119,check=True)
        print(name)
