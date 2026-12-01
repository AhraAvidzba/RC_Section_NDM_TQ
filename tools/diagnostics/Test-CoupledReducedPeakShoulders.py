"""Проверяет вершину на фиксированной пространственной координате с точным исключением калибровок и нагрузки."""
import argparse
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
from time import monotonic

import numpy as np
from scipy.linalg import null_space
from scipy.optimize import least_squares, root


here=Path(__file__).resolve().parent
driver=run_path(str(here/'Test-CoupledConfiguredLimits.py'))
EQUILIBRIUM_TOLERANCE = 1.e-6


class ReducedEquilibrium:
    """Исключает только линейные условия и восстанавливает все уравнения перед принятием."""
    def __init__(self,ctx,offset,direction,projection,metric):
        self.ctx=ctx
        self.offset=offset
        self.direction=direction
        self.projection=projection
        self.metric=metric
        self.zero=np.zeros(60)
        amplitude=np.max(abs(ctx.op),axis=(0,1,2))
        assert np.all(amplitude[56:]==0) and np.all(ctx.g[56:,56:]==0) and np.all(ctx.L[56:]==0)
        assert np.all(ctx.w[:,:,56:]==0) and np.all(ctx.v[:,:,56:]==0)
        scale=.001/amplitude[:56]
        self.basis=scale[:,None]*null_space(ctx.g[56:,:56]*scale)
        columns=np.column_stack((ctx.g[:56,56:],-(ctx.L@direction)[:56]))
        self.project=null_space(columns.T).T
        self.recover=np.linalg.pinv(columns)
        self.load_weight=np.linalg.norm(columns[:,-1])
        np.testing.assert_allclose(self.recover@columns,np.eye(5),atol=1.e-10)
        assert self.basis.shape==(56,52) and self.project.shape==(51,56)
        self.tangent=run_path(str(driver['HELPERS']/'Native-TestASDForceContext.py'))['TestNativeJacobian']
        self.state=None
        self.last_q=None

    def restart(self,anchor,target,load_target=None,arc_radius=None):
        self.origin=self.basis@np.linalg.lstsq(self.basis,anchor[:56],rcond=None)[0]
        self.anchor=anchor[:56]
        self.target=target
        self.load_target=load_target
        self.arc_radius=arc_radius
        self.last_q=None

    def seed(self,field):
        return np.linalg.lstsq(self.basis,field[:56]-self.origin,rcond=None)[0]

    def residual(self,q):
        if self.last_q is not None and np.array_equal(self.last_q,q):
            return self.last_error
        field=np.r_[self.origin+self.basis@q,np.zeros(4)]
        residual,_,_,self.last_stress=self.ctx.EvaluateTest(field,0.,self.offset,self.direction,self.zero,0.,0.)
        weak=residual[:56]
        self.state=np.r_[field[:56],self.recover@(-weak)]
        self.last_q=q.copy()
        if self.arc_radius is not None:
            displacement=field[:56]-self.anchor
            control=15000*(displacement@self.metric@displacement-self.arc_radius**2)/self.arc_radius
        elif self.load_target is not None:
            control=self.load_weight*(self.state[-1]-self.load_target)
        else:
            control=30000*(self.projection@field[:56]-self.target)
        self.last_error=np.r_[self.project@weak,control]
        return self.last_error

    def matrix(self,q):
        self.residual(q)
        tangent=self.tangent(self.ctx,self.state[:60])[:56,:56]
        if self.arc_radius is not None:
            control=30000*(self.state[:56]-self.anchor)@self.metric@self.basis/self.arc_radius
        elif self.load_target is not None:
            control=-self.load_weight*self.recover[-1]@tangent@self.basis
        else:
            control=30000*self.projection@self.basis
        return np.vstack((self.project@tangent@self.basis,control))

    def difference_matrix(self,q,step):
        baseline = self.residual(q)
        perturbed = q.copy()
        matrix = np.empty((len(baseline),len(q)))
        for column in range(len(q)):
            perturbed[column] = q[column]+step
            matrix[:,column] = (self.residual(perturbed)-baseline)/step
            perturbed[column] = q[column]
        self.residual(q)
        return matrix

    def tangent_evidence(self,q):
        matrix = self.matrix(q)
        _,singular,rows = np.linalg.svd(matrix,full_matrices=False)
        baseline = self.residual(q)
        stress = self.last_stress
        volume = self.ctx.weights > 0
        data = []
        for direction in (rows[-1], rows[0]):
            predicted = matrix@direction
            steps = []
            for step in (1.e-3,1.e-4,1.e-5,1.e-6):
                forward = (self.residual(q+step*direction)-baseline)/step
                forward_stress = self.last_stress
                backward = (baseline-self.residual(q-step*direction))/step
                stress_gap = (forward_stress+self.last_stress-2*stress)/step
                point_gap = np.linalg.norm(stress_gap,axis=2) * volume
                station,point = np.unravel_index(point_gap.argmax(),point_gap.shape)
                steps.append(dict(step=step,predicted_norm=float(np.linalg.norm(predicted)),
                    forward_norm=float(np.linalg.norm(forward)),backward_norm=float(np.linalg.norm(backward)),
                    forward_error=float(np.linalg.norm(forward-predicted)),
                    backward_error=float(np.linalg.norm(backward-predicted)),
                    one_sided_gap=float(np.linalg.norm(forward-backward)),
                    largest_stress_slope_gap=dict(station=int(station)-1,point=int(point)+1,
                        x_mm=float(self.ctx.x[point]),y_mm=float(self.ctx.y[point]),
                        material='concrete' if point<self.ctx.TestForcePointCount else 'steel',
                        slope_gap=float(point_gap[station,point]))))
            data.append(steps)
        self.residual(q)
        return dict(relative_smallest_singular_value=float(singular[-1]/singular[0]),
                    smallest_mode=data[0],largest_mode=data[1])

    def weak_direction(self,q):
        # Проекция слабого сингулярного направления оставляет сдвиг
        # в плоскости заданной меры деформации.
        _,_,rows = np.linalg.svd(self.matrix(q),full_matrices=False)
        normal = self.projection@self.basis
        direction = rows[-1]
        return direction-normal*((direction@normal)/(normal@normal))


def recorded_shoulders(ctx,history,peak,offset,direction,limits):
    """Проверяет каждое сохранённое плечо при неизменной предшествующей истории."""
    rows = []
    scaled = direction/ctx.force_scales
    for index,field in enumerate(history[:peak+2]):
        if index >= peak-1:
            _,_,forces,_ = ctx.EvaluateTest(field,0.,offset,direction,np.zeros(60),0.,0.)
            factor = ((forces-offset)/ctx.force_scales)@scaled/(scaled@scaled)
            row = dict(index=index+1,recorded_lambda=factor)
            previous = history[index-1] if index else np.zeros(60)
            try:
                corrected,witness = driver['correct_witness'](ctx,field,previous,factor,direction,offset)
            except AssertionError as error:
                row['failure'] = str(error)
            else:
                row.update(witness)
                row.update(driver['measures'](ctx,corrected,limits))
            rows.append(row)
        ctx.ResponseTest(field,True)
    return rows


def shoulder_prediction(samples,side,fraction,increment,operators,row,last,previous,rotate):
    reference = (1-fraction)*samples[side]+fraction*samples[side+1]
    if side and rotate:
        secant = last-previous
        physical_secant = operators@secant[:56]
        length = np.linalg.norm(physical_secant)
        if length == 0.:
            raise ValueError('Касательная требует двух различных принятых полей.')
        secant=secant/length
        return operators.T@(operators@secant[:56]),last+increment*secant,reference
    return row,reference,reference


def restore_shoulders(resume,data,key,solver,samples,arc,operators,row,limits,rotate):
    """Воспроизводит сохранённое равновесие на каждом подшаге до новой пробы."""
    saved = json.loads(resume.read_bytes())
    field_data = resume.with_suffix('.npz').read_bytes()
    if (saved['path']!=key or saved['source_history_sha256']!=hashlib.sha256(data).hexdigest().upper()
            or saved['fields_sha256']!=hashlib.sha256(field_data).hexdigest().upper()
            or saved['rotated_right_control']!=rotate):
        raise ValueError('Протокол продолжения несовместим с исходной ветвью или проекцией.')
    with np.load(resume.with_suffix('.npz')) as archive:
        fields = archive['states']
    accepted = saved['accepted']
    if fields.shape!=(len(accepted),61) or not np.isfinite(fields).all() or not accepted:
        raise ValueError('Поле продолжения должно содержать конечные величины каждого принятого шага.')
    previous=last=samples[0]
    positions=[0.,0.]
    maximum_residual=0.
    span=np.linalg.norm(operators@(samples[-1]-samples[0])[:56])
    for state,entry in zip(fields,accepted,strict=True):
        side=entry['side']-1
        part=entry['part']
        if side not in (0,1) or not positions[side]<part<=1. or (side and positions[0]!=1.) or (not side and positions[1]>0.):
            raise ValueError('Сохранённые шаги продолжения нарушают последовательность плеч.')
        increment=(arc[side+1]-arc[side])*(part-positions[side])
        projection,prediction,reference=shoulder_prediction(samples,side,part,increment,operators,row,last,previous,rotate)
        target=prediction[:56]@projection
        advance=projection@(state[:60]-last)[:56]
        motion=np.linalg.norm(operators@(state[:60]-last)[:56])
        ctx=solver.ctx
        load_target=entry.get('target_lambda')
        arc_radius=entry.get('arc_radius')
        if load_target is not None or arc_radius is not None:
            target=0.
            projection=np.zeros(56)
        applied=state[-1] if load_target is None else load_target
        _,errors,forces,_=ctx.EvaluateTest(state[:60],applied,solver.offset,solver.direction,np.r_[projection,np.zeros(4)],target,0.)
        residual=max(errors)
        if load_target is not None:
            residual=max(residual,solver.load_weight*abs(state[-1]-load_target))
        if arc_radius is not None:
            residual=max(residual,15000*abs(motion**2-arc_radius**2)/arc_radius)
        if (state[-1]<=0. or state[-1]!=entry['lambda_value'] or not np.isfinite(errors).all()
                or residual>EQUILIBRIUM_TOLERANCE
                or motion>3*increment
                or np.linalg.norm(operators@(state[:60]-reference)[:56])>.5*span):
            raise ValueError(f'На подшаге {side+1}/{part:g} сохранённая история не прошла проверку равновесия или близости поля.')
        if load_target is not None and not .2*increment<=advance<=2.*increment:
            raise ValueError(f'На подшаге {side+1}/{part:g} пропало продвижение по нисходящей ветви.')
        if arc_radius is not None and advance<.2*motion:
            raise ValueError(f'На подшаге {side+1}/{part:g} дуговое решение вышло за направление принятой ветви.')
        ratios=driver['measures'](ctx,state[:60],limits)
        if any(not 0.<=ratio<=1. or abs(ratio-entry[k])>1.e-8 for k,ratio in ratios.items()):
            raise ValueError(f'На подшаге {side+1}/{part:g} изменились ограничения материала.')
        if not np.allclose(forces,entry['resultants_N_Nmm'],rtol=0.,atol=1.e-7):
            raise ValueError(f'На подшаге {side+1}/{part:g} изменились внутренние усилия.')
        maximum_residual=max(maximum_residual,residual)
        ctx.ResponseTest(state[:60],True)
        previous,last=last,state[:60]
        positions[side]=part
    return list(fields),accepted,previous,last,positions,maximum_residual


def verify(options):
    group,key,resolution=options.group,options.key,options.resolution
    recorded_history,assembled_step=options.recorded_history,options.assembled_step
    weak_mode_restart,rotate_control,refine_right=options.weak_mode_restart,options.rotate_control,options.refine_right
    right_resolution=options.right_resolution or resolution
    source=json.loads((group/f'OpenSeesCapacityEvidence-{key}.json').read_bytes())['cases'][key]
    assert not source['vba_confirmed_capacity'] and source['peak'] is None
    result=json.loads((group/'Results.json').read_bytes())['cases'][key]
    case=json.loads((driver['ROOT']/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())['cases'][key]
    data=(group/key/'History.bin').read_bytes()
    width,=struct.unpack_from('<i',data)
    history=np.frombuffer(data[4:],'<f8').reshape(-1,width)
    peak=source['peak_index']-1
    assert width==60 and 0<peak<len(history)-1
    selected=run_path(str(here/'Run-CoupledCapacityRegression.py'))['SCALED'][case['path']]
    mask=np.array([i in selected for i in range(6)])
    x,y=case['reference_mm']
    def center(v):
        n,mx,my,t,qx,qy=v
        return np.array([n,mx+y*n,my+x*n,t+x*qy-y*qx,qx,qy])
    direction=center(np.where(mask,case['loads'],0))
    offset=center(np.where(mask,0,case['loads']))
    helpers=driver['HELPERS']
    reference=group/'Independent/Cold'
    packet=run_path(str(helpers/'TestFixedProjectionVBA.py'))['TestReadPacket'](reference/'Native/MainCapacityHistory.bin',b'NDMMAINHIST00003')
    n=int(packet[0][2])
    ctx=run_path(str(helpers/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](reference,n,reference/'Native/MainCapacity.Operators.csv')
    ctx.TestForcePointCount=n
    ctx.ops.logFile(os.devnull,'-noEcho')
    rsc,rs,modulus=result['steel_MPa']
    assert ctx.E==modulus
    ctx.fy_c[:,ctx.long]=rsc
    ctx.fy_t[:,ctx.long]=rs
    if recorded_history:
        try:
            rows=recorded_shoulders(ctx,history,peak,offset,direction,case['limits'])
        finally:
            ctx.CloseTest()
        summary=dict(path=key,source_history_sha256=hashlib.sha256(data).hexdigest().upper(),rows=rows)
        (group/key/'RecordedShoulders.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
        print(key,[(row['index'],row.get('factor')) for row in rows],flush=True)
        return
    weight=np.sqrt(ctx.weights/(ctx.weights.sum()*3))
    operators=(ctx.op[:,:,:,:56]*weight[None,:,None,None]*
               np.sqrt([1,1,1,.5,.5,.5])[None,None,:,None]).reshape(-1,56)
    def norm(field):
        return np.linalg.norm(operators@field[:56])
    left=peak-1
    right=peak+1
    samples=history[left:right+1]
    span=norm(samples[-1]-samples[0])
    row=operators.T@(operators@(samples[-1]-samples[0])[:56])/span
    arc=samples[:,:56]@row
    assert np.all(np.diff(arc)>0),arc
    solver=ReducedEquilibrium(ctx,offset,direction,row,operators.T@operators)
    if assembled_step is None:
        jacobian = solver.matrix
    else:
        def jacobian(q):
            return solver.difference_matrix(q,assembled_step)
    time_start=monotonic()
    attempts=[]
    fields=[]
    accepted=[]
    failure_tangent=None
    last=samples[0]
    previous=last
    positions=[0.,0.]
    resumed_states=0
    replay_residual=None
    replay_seconds=0.
    complete=True
    try:
        for field in history[:left+1]:
            ctx.ResponseTest(field,True)
        if options.resume:
            fields,accepted,previous,last,positions,replay_residual=restore_shoulders(
                options.resume,data,key,solver,samples,arc,operators,row,case['limits'],rotate_control)
            resumed_states=len(fields)
            replay_seconds=monotonic()-time_start
            print(f'Воспроизведено {resumed_states} принятых состояний, максимальная невязка {replay_residual:.3g} МПа.',flush=True)
            if options.load_control and (positions[0]!=1. or len([a for a in accepted if a['side']==2])<2
                                         or fields[-2][-1]<=fields[-1][-1]):
                raise ValueError('Для продолжения по нагрузке нужны два последних принятых состояния на спаде правого плеча.')
            if options.arc_control and (positions[0]!=1. or positions[1]==0.):
                raise ValueError('Для дугового продолжения требуется принятое состояние за исходной вершиной.')
        deadline=time_start+min(210.,100.+replay_seconds)
        for side,parts in enumerate((resolution,right_resolution)):
            position=positions[side]
            spacing=1./parts
            minimum=spacing/8. if side and refine_right else spacing
            while position<1.:
                fraction=min(1.,position+spacing)
                increment=(arc[side+1]-arc[side])*(fraction-position)
                solver.projection,prediction,reference_prediction=shoulder_prediction(
                    samples,side,fraction,increment,operators,row,last,previous,rotate_control)
                coordinate=prediction[:56]@solver.projection
                load_target=None
                arc_radius=increment if options.arc_control else None
                if options.load_control:
                    prior,most_recent=fields[-2:]
                    ratio=increment/norm(last-previous)
                    prediction=last+ratio*(last-previous)
                    load_target=most_recent[-1]+ratio*(most_recent[-1]-prior[-1])
                    if not 0.<load_target<most_recent[-1]:
                        complete=False
                        break
                solver.restart(last,coordinate,load_target,arc_radius)
                guess=solver.seed(prediction)
                fits=[]
                methods = ['hybr','trf','restarted-hybr']
                if weak_mode_restart:
                    methods.extend((fraction,sign) for fraction in (.125,.5,1.) for sign in (-1,1))
                retry_origin = None
                for method in methods:
                    if monotonic()>=deadline:
                        break
                    if isinstance(method,tuple):
                        if retry_origin is None:
                            retry_origin = guess.copy()
                            weak = solver.weak_direction(retry_origin)
                            weak_motion = norm(solver.basis@weak)
                            if weak_motion <= np.finfo(float).eps:
                                break
                            weak = weak * (increment / weak_motion)
                        shift_fraction,sign = method
                        seed = retry_origin+sign*shift_fraction*weak
                        label = f'weak-mode-{sign*shift_fraction:g}'
                    else:
                        seed = guess
                        label = method
                    if method=='trf':
                        solution=least_squares(solver.residual,guess,jac=jacobian,x_scale='jac',
                                               max_nfev=70,ftol=1.e-12,gtol=1.e-12,xtol=1.e-12)
                    else:
                        solution=root(solver.residual,seed,jac=jacobian,method='hybr',options={'maxfev':110,'xtol':1.e-10})
                    error=solver.residual(solution.x)
                    guess=solution.x
                    state=solver.state.copy()
                    if load_target is None and arc_radius is None:
                        verification_projection=np.r_[solver.projection,np.zeros(4)]
                        verification_coordinate=coordinate
                        applied=state[-1]
                    else:
                        verification_projection=solver.zero
                        verification_coordinate=0.
                        applied=state[-1] if load_target is None else load_target
                    _,residual,forces,_=ctx.EvaluateTest(state[:60],applied,offset,direction,
                                                        verification_projection,verification_coordinate,0.)
                    motion=norm(state[:60]-last)
                    gap=norm(state[:60]-prediction)
                    reference_gap=norm(state[:60]-reference_prediction)
                    # Локальная окрестность определяется общими плечами и продвижением по координате.
                    local=motion<=3*increment and reference_gap<=.5*span
                    advance=solver.projection@(state[:60]-last)[:56]
                    if load_target is not None:
                        local &= .2*increment<=advance<=2.*increment
                    if arc_radius is not None:
                        local &= advance>=.2*motion
                    entry=dict(side=side+1,part=fraction,method=label,lambda_value=state[-1],
                               target_lambda=load_target,arc_radius=arc_radius,projected_advance=advance,
                               tensor_step=motion,tensor_gap=gap,reference_gap=reference_gap,
                               control_increment=increment,local=bool(local),
                               normalized_residual_MPa=max(residual),reduced_residual_MPa=max(abs(error)),
                               resultants_N_Nmm=forces.tolist())
                    fits.append(entry)
                    if (local and state[-1]>0 and np.isfinite(residual).all()
                            and max(residual)<=EQUILIBRIUM_TOLERANCE and abs(error[-1])<=EQUILIBRIUM_TOLERANCE):
                        use=driver['measures'](ctx,state[:60],case['limits'])
                        entry.update(use)
                        if all(0.<=ratio<=1. for ratio in use.values()):
                            accepted.append(entry)
                            fields.append(state)
                            ctx.ResponseTest(state[:60],True)
                            previous=last
                            last=state[:60]
                            position=fraction
                            break
                attempts.append(fits)
                if position<fraction:
                    if spacing>minimum and monotonic()<deadline:
                        spacing*=.5
                        continue
                    failure_tangent=solver.tangent_evidence(guess)
                    complete=False
                    break
            if not complete:
                break
    finally:
        ctx.CloseTest()
    suffix = '' if assembled_step is None else f'-assembled-{assembled_step:g}'
    if weak_mode_restart:
        suffix += '-weak-mode'
    if right_resolution!=resolution:
        suffix += f'-right{right_resolution}'
    if rotate_control:
        suffix += '-rotated'
    if refine_right:
        suffix += '-refined'
    if options.resume:
        suffix += f'-resume{resumed_states}'
    if options.load_control:
        suffix += '-load'
    if options.arc_control:
        suffix += '-arc'
    out=group/key/f'ReducedShoulders{resolution}{suffix}.json'
    if options.resume and out.resolve()==options.resume.resolve():
        out=out.with_stem(out.stem+'-continued')
    packet=out.with_suffix('.npz')
    np.savez_compressed(packet,states=np.asarray(fields))
    summary=dict(path=key,source_history_sha256=hashlib.sha256(data).hexdigest().upper(),
                 fields_sha256=hashlib.sha256(packet.read_bytes()).hexdigest().upper(),
                 source_peak_index=peak+1,subdivisions=resolution,right_subdivisions=right_resolution,complete=complete,
                 seconds=monotonic()-time_start,assembled_difference_step=assembled_step,weak_mode_restart=weak_mode_restart,
                 rotated_right_control=rotate_control,refined_right=refine_right,
                 resumed_states=resumed_states,replayed_residual_MPa=replay_residual,replay_seconds=replay_seconds,
                 postpeak_load_control=options.load_control,
                 postpeak_arc_control=options.arc_control,
                 accepted=accepted,attempts=attempts,failure_tangent=failure_tangent)
    out.write_text(json.dumps(summary,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(key,resolution,complete,[row['lambda_value'] for row in accepted],flush=True)


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('group',type=Path)
    parser.add_argument('key')
    parser.add_argument('resolution',type=int,choices=(1,2,4,8),nargs='?')
    parser.add_argument('--recorded-history',action='store_true',help='Проверить три сохранённых поля без изменения их истории.')
    parser.add_argument('--assembled-step',type=float,help='Шаг разности по собранной невязке в нормированных переменных.')
    parser.add_argument('--weak-mode-restart',action='store_true',help='Повторить непринятый шаг с двух сторон вдоль слабого сингулярного направления.')
    parser.add_argument('--right-resolution',type=int,choices=(1,2,4,8,16,32,64),
                        help='Отдельное число подшагов правого плеча.')
    parser.add_argument('--rotate-control',action='store_true',help='Обновлять проекцию правого плеча по последнему принятому приращению.')
    parser.add_argument('--refine-right',action='store_true',help='Делить непринятый правый шаг до восьми раз по длине.')
    parser.add_argument('--resume',type=Path,help='Протокол с принятыми состояниями для проверяемого продолжения.')
    parser.add_argument('--load-control',action='store_true',help='На подтверждённом спаде задавать следующее усилие по секущей.')
    parser.add_argument('--arc-control',action='store_true',help='Задавать длину шага по среднеквадратичному изменению тензорного поля.')
    parser.add_argument('--worker',action='store_true',help=argparse.SUPPRESS)
    args=parser.parse_args()
    if args.recorded_history == (args.resolution is not None):
        parser.error('Выберите число подшагов или повтор сохранённой истории.')
    if args.assembled_step is not None and (args.recorded_history or not 1.e-8 <= args.assembled_step <= 1.e-2):
        parser.error('Для разностной касательной задайте подшаги и приращение от 1e-8 до 1e-2.')
    if args.recorded_history and (args.weak_mode_restart or args.right_resolution or args.rotate_control or args.refine_right or args.resume):
        parser.error('Уточнение направления и правого плеча доступно только при делении плеч.')
    if (args.load_control or args.arc_control) and not (args.resume and args.rotate_control):
        parser.error('Нагрузка и длина дуги требуют сохранённого продолжения с обновляемой пространственной проекцией.')
    if args.load_control and args.arc_control:
        parser.error('Задайте одну меру продолжения: нагрузку или длину дуги.')
    if not args.worker:
        watchdog=240 if args.resume else 135
        try:
            answer=subprocess.run([sys.executable,'-B','-X','utf8',__file__,*sys.argv[1:],'--worker'],
                                  timeout=watchdog,stderr=subprocess.DEVNULL)
        except subprocess.TimeoutExpired:
            raise SystemExit(f'Достигнут лимит независимой проверки {watchdog} с.') from None
        raise SystemExit(answer.returncode)
    try:
        verify(args)
    except (OSError,ValueError) as error:
        print(f'Проверка прервана. {error}',flush=True)
        raise SystemExit(1) from None
