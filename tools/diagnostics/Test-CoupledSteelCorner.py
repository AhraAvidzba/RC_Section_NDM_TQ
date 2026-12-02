"""ДЛЯ ТЕСТОВ. Продолжение смешанного My у текучести стали и проверка найденного участка делением шага."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
from time import monotonic

import numpy as np
from scipy.linalg import null_space, solve_triangular
from scipy.optimize import least_squares


TOOLS = Path(__file__).parent
SHEAR = run_path(str(TOOLS/'Test-CoupledShearReturn.py'))
CONTROL = run_path(str(TOOLS/'Test-CoupledMyCurvatureControl.py'))


def TestMetric(model):
    """Взвешивает физические деформации трёх станций по площади и учитывает инженерные сдвиги."""
    weight=model.coords[:,2]
    voigt=np.array([1.,1.,1.,.5,.5,.5])
    return (model.op*np.sqrt(weight[None,:,None,None]*voigt[None,None,:,None]/(3.*weight.sum()))).reshape(-1,60)


def TestCompressionProjection(model,anchor):
    """Линеаризация текущего x⁻ в наиболее сжатой точке. Фактическое использование проверяется исходным законом."""
    raw=model.TestRawCompression(anchor)[:,:model.nc]
    point=np.unravel_index(raw.argmax(),raw.shape)
    operator=model.op[point]
    inverse=np.linalg.pinv(operator)
    assert np.linalg.norm(operator@inverse-np.eye(6))<1.e-8
    h=1.e-9
    gradient=np.array([(model.TestRawCompression(anchor+h*d)[point]-model.TestRawCompression(anchor-h*d)[point])/(2*h)
                       for d in inverse.T])
    return gradient@operator


class TestEquilibriumTangent:
    """ДЛЯ ТЕСТОВ. Односторонняя касательная кривой равновесий при смене активных участков стали."""

    def __init__(self, model, metric):
        """Геометрическая метрика, связи и столбец нагрузки фиксированы на всём выбранном пути."""
        self.model = model
        self.metric = metric
        scale = model.scale[:56]
        free = scale[:, None] * null_space(model.g[56:, :56] * scale)
        _, triangular = np.linalg.qr(metric[:, :56] @ free, mode='reduced')
        self.basis = solve_triangular(triangular.T, free.T, lower=True).T
        columns = np.column_stack((model.g[:56, 56:], -(model.L @ model.direction)[:56]))
        self.left = null_space(columns.T).T
        self.inverse = np.linalg.pinv(columns)
        self.steel = np.einsum('spcd,pc->spd', model.op[:, model.nc:], model.axis[model.nc:])

    def TestFractions(self, anchor, increment):
        """Делит прогноз в местах первого достижения положительного или отрицательного порога любой стали."""
        model = self.model
        stress = model.E * (self.steel @ anchor - model.plastic) - model.back
        change = model.E * (self.steel @ increment)
        fractions = []
        for boundary in (model.fyt, -model.fyc):
            crossing = np.divide(boundary - stress, change, out=np.full_like(stress, np.inf), where=change != 0.)
            fractions.extend(crossing[(crossing > 0.) & (crossing < 1.)])
        knots = np.unique(np.r_[0., fractions, 1.])
        return (knots[1:] + knots[:-1]) * .5

    def TestPredict(self, prior, anchor, step):
        """Сравнивает истинные невязки касательных прогнозов одинаковой физической длины без принятия истории."""
        model = self.model
        incoming = anchor - prior
        incoming = incoming / np.linalg.norm(self.metric @ incoming)
        incoming[56:] = 0.
        directions = [incoming]
        fractions = self.TestFractions(anchor, step * incoming)
        for fraction in fractions:
            trial = anchor + fraction * step * incoming
            tangent = SHEAR['TestTangent'](model, trial)
            reduced = self.left @ tangent[:56, :56] @ self.basis
            _, values, right = np.linalg.svd(reduced, full_matrices=True)
            if values[-1] <= values[0] * np.finfo(float).eps * max(reduced.shape):
                continue
            direction = np.r_[self.basis @ right[-1], np.zeros(4)]
            if (self.metric @ direction) @ (self.metric @ incoming) < 0.:
                direction = -direction
            directions.append(direction)

        scores = []
        for direction in directions:
            prediction = anchor + step * direction
            prediction[56:] = 0.
            raw = model.TestEvaluate(prediction, 0.)[0][:56]
            extra = -self.inverse @ raw
            prediction[56:] = extra[:4]
            _, errors, tolerance, *_ = model.TestEvaluate(prediction, extra[-1])
            scores.append(float(max(errors) / tolerance) if extra[-1] > 0. else float('inf'))
        selected = int(np.argmin(scores))
        if not np.isfinite(scores[selected]):
            return None
        direction = directions[selected]
        projection = self.metric.T @ (self.metric @ direction)
        return anchor - step * direction, projection, dict(
            interval_midpoints=fractions.tolist(), residual_over_tolerance=[s if np.isfinite(s) else None for s in scores], selected=selected,
            cosine=float((self.metric @ direction) @ (self.metric @ incoming)))


class TestCorner:
    """Исключает связи, нагрузку и её реакции. Радиус поправки задан в средней тензорной норме трёх станций."""

    def __init__(self, model, prior, anchor, projection, bar, target, shear_resultants=False):
        """Исключает линейные связи и реакции на одной неизменной материальной истории."""
        self.model, self.target, self.projection = model, target, projection
        self.shear_resultants=shear_resultants
        self.point = bar['point']-1
        self.bar = self.point-model.nc
        self.axis = model.axis[self.point]
        self.stations = np.einsum('scd,c->sd',model.op[:,self.point],self.axis)
        self.metric = TestMetric(model)
        direction = anchor-prior
        self.prediction = anchor+direction*((target-projection@anchor)/(projection@direction))
        self.radius = np.linalg.norm(self.metric@(self.prediction-anchor))
        if self.radius <= 0.:
            raise ValueError('Нулевая длина секущей.')
        # Четыре связи сечения и одна управляемая осевая деформация должны выполняться точно.
        scale = model.scale[:56]
        constraints = np.vstack((model.g[56:,:56],projection[:56]))
        scaled = constraints*scale
        desired = np.r_[np.zeros(4),target]
        self.center = self.prediction[:56]+scale*np.linalg.lstsq(scaled,desired-constraints@self.prediction[:56],rcond=None)[0]
        free = scale[:,None]*null_space(scaled)
        _, r = np.linalg.qr(self.metric[:,:56]@free,mode='reduced')
        self.basis = solve_triangular(r.T,free.T,lower=True).T*self.radius
        self.columns = np.column_stack((model.g[:56,56:],-(model.L@model.direction)[:56]))
        if shear_resultants:
            self.columns=np.vstack((self.columns,np.column_stack((np.zeros((2,4)),-model.direction[4:]/model.force_scales[4:]))))
        self.inverse = np.linalg.pinv(self.columns)
        self.left = null_space(self.columns.T).T
        assert self.basis.shape == (56,51) and self.left.shape[1]-self.left.shape[0]==5
        self.steel_weak = np.column_stack((-model.v[self.point].T@self.axis/.002,
                                            model.w[self.point].T@self.axis,model.v[self.point].T@self.axis/.002))[:56]
        if shear_resultants:
            shear=np.zeros((2,3))
            shear[:,1]=model.coords[self.point,2]*self.axis[4:]/model.area
            self.steel_weak=np.vstack((self.steel_weak,shear))

    def TestCoordinates(self,q,local):
        """Отображает весь допустимый шар без ограничения отдельных коэффициентов B-сплайна."""
        if not local:
            return self.center+self.basis@q,self.basis
        length = 1.+q@q
        scale = .75/np.sqrt(length)
        return self.center+self.basis@(scale*q),scale*(self.basis-np.outer(self.basis@q,q)/length)

    def TestSteel(self,field,mask):
        """Разность между выбранными гладкими продолжениями закона и точным возвратом трёх станций."""
        m, j = self.model,self.bar
        elastic = m.E*(self.stations@field-m.plastic[:,j])
        over = elastic-m.back[:,j]-m.fyt[0,j]
        if mask is None:
            return np.zeros(3), np.zeros(3), (over>0.) | (elastic-m.back[:,j]<-m.fyc[0,j])
        if np.any(elastic-m.back[:,j] <= -m.fyc[0,j]):
            raise ValueError('Проверка перехода в растяжении вышла на ветвь сжатия.')
        active = over>0.
        selected = mask
        ratio = m.E/(m.E+m.H)
        difference = ratio*(np.maximum(over,0.)-selected*over)
        modulus_change = ratio*m.E*(active.astype(float)-selected)
        return difference,modulus_change,active

    def TestField(self,free,mask):
        """При заданном поле минимизирует невязку по четырём реакциям и множителю выбранного пути."""
        m = self.model
        field = np.r_[free,np.zeros(4)]
        evaluation = m.TestEvaluate(field,0.,signed_forces=self.shear_resultants)
        raw = evaluation[0][:56]
        if self.shear_resultants:
            raw=np.r_[raw,evaluation[-1][4:]]
        delta,_,active = self.TestSteel(field,mask)
        smooth = raw+self.steel_weak@delta
        extra = -self.inverse@smooth
        field[56:] = extra[:4]
        return field,float(extra[-1]),self.left@smooth,active

    def TestPhaseCoordinates(self,mask):
        """При заданной ε+ три условия текучести ограничивают один общий наклон осевой деформации."""
        rates=self.stations[:,:56]@self.basis
        axis=rates[0]/np.linalg.norm(rates[0])
        slopes=rates@axis
        assert np.linalg.norm(rates-np.outer(slopes,axis))<=1.e-10*np.linalg.norm(rates)
        m,j=self.model,self.bar
        gaps=self.stations[:,:56]@self.center-m.plastic[:,j]-(m.back[:,j]+m.fyt[0,j])/m.E
        low,high=-np.inf,np.inf
        for gap,slope,plastic in zip(gaps,slopes,mask,strict=True):
            if not plastic:
                gap,slope=-gap,-slope
            if abs(slope)<1.e-10*np.linalg.norm(rates):
                if gap < -1.e-14:
                    return None
            elif slope>0.:
                low=max(low,-gap/slope)
            else:
                high=min(high,-gap/slope)
        if low>=high:
            return None
        rotation=np.column_stack((axis,null_space(axis.reshape(1,-1))))
        bounds=(np.r_[low,np.full(50,-np.inf)],np.r_[high,np.full(50,np.inf)])
        # Начало внутри выбранного интервала, включая полубесконечные участки.
        start=np.zeros(51)
        if np.isfinite(low) and np.isfinite(high):
            start[0]=.5*(low+high)
        elif np.isfinite(low):
            start[0]=max(0.,low+.05)
        elif np.isfinite(high):
            start[0]=min(0.,high-.05)
        return self.basis@rotation,start,bounds

    def TestSolve(self,ctx,mask,local,seconds,accuracy,phase_bounds):
        """Находит равновесную пробу. В свободном поиске принадлежность ветви требует проверки делением шага."""
        started = monotonic()
        best, selected = None,None
        calls = 0
        start=np.zeros(51)
        bounds=(-np.inf,np.inf)
        rotated=None
        if phase_bounds and mask is not None:
            phase=self.TestPhaseCoordinates(mask)
            if phase is None:
                return None,dict(mask=mask.tolist(),bounded=local,stop='InfeasiblePhase',calls=0,best=None,seconds=0.)
            rotated,start,bounds=phase

        def TestChart(q):
            """Возвращает поле и производную выбранного отображения координат."""
            if rotated is not None:
                return self.center+rotated@q,rotated
            return self.TestCoordinates(q,local)

        class TestAccepted(Exception):
            """Заканчивает внутренний поиск после проверки в нативном материале."""

        def TestResidual(q):
            """Выбирает пробу по исходной силовой и материальной проверке независимо от касательной."""
            nonlocal calls,best,selected
            if monotonic()-started>seconds:
                raise TimeoutError
            calls+=1
            free,_ = TestChart(q)
            field,factor,projected,active = self.TestField(free,mask)
            _,errors,tol,concrete,steel,_ = self.model.TestEvaluate(field,factor)
            distance = np.linalg.norm(self.metric@(field-self.prediction))/self.radius
            score = max(errors)/tol
            if factor>0. and (best is None or score<best['relative_residual']):
                best=dict(factor=factor,relative_residual=float(score),residuals_MPa=errors.tolist(),
                          correction_over_prediction=float(distance),active=active.tolist(),concrete=concrete,steel=steel)
            if factor>0. and score<=accuracy and max(concrete,steel)<=1. and (not local or distance<=.75) and abs(self.projection@field-self.target)*30000.<=.0001:
                _,native,_,_ = ctx.EvaluateTest(field,factor,self.model.offset,self.model.direction,self.projection,self.target,0.)
                assert max(native[:3])<=tol and native[3]<=.0001
                selected=field.copy(),factor
                raise TestAccepted
            return projected

        def TestDerivative(q):
            """Собирает согласованную касательную для выбранной материальной ветви и координат."""
            if monotonic()-started>seconds:
                raise TimeoutError
            free,basis = TestChart(q)
            field=np.r_[free,np.zeros(4)]
            matrix=SHEAR['TestTangent'](self.model,field,shear_resultants=self.shear_resultants)
            matrix=np.vstack((matrix[:56,:56],matrix[60:,:56]))
            _,delta,_=self.TestSteel(field,mask)
            return self.left@(matrix+(self.steel_weak*delta)@self.stations[:,:56])@basis

        try:
            least_squares(TestResidual,start,bounds=bounds,jac=TestDerivative,method='trf',x_scale='jac',
                          max_nfev=100,ftol=1.e-12,xtol=1.e-12,gtol=1.e-12)
            stop='NumericalStop'
        except TestAccepted:
            stop='Accepted'
        except TimeoutError:
            stop='TimeOut'
        return selected,dict(mask=None if mask is None else mask.tolist(),bounded=local,stop=stop,
                             best=best,calls=calls,seconds=monotonic()-started)


def TestAcceptedFields(source,data):
    """Читает последовательные точки и сверяет записанный множитель с журналом этой серии."""
    if 'records' in data:
        fields=np.load(source/'Accepted.npy')
        for i,(trial,record) in enumerate(zip(fields,data['records'],strict=True)):
            if trial.shape!=(61,) or trial[-1]!=record['factor']:
                raise ValueError('Сохранённое поле не соответствует журналу продолжения.')
            yield i,trial
    elif data['follow']:
        for i,entry in enumerate(data['tests']):
            if 'verified' in entry:
                yield i,np.load(source/f'Accepted{i}.npy')
    else:
        raise ValueError('Нужна последовательная история.')


def TestSubdivide(source,out,case,count,seconds,accuracy,budget,shear_resultants,chord_seed):
    """Повторяет каждую найденную хорду мелкими шагами с собственной историей. Исходные поля служат прогнозом."""
    data=json.loads((source/'Proof.json').read_bytes())
    for name,digest in data['source'].items():
        assert hashlib.sha256((case/name).read_bytes()).hexdigest()==digest
    model=SHEAR['TestModel'](out,case)
    limits=np.fromfile(case/'ReadBack.bin','<f8')[:3]
    fields=np.fromfile(case/'History.bin','<f8',offset=4).reshape(-1,60)[:data['prefix']]
    trace=np.fromfile(case/'LoadTrace.bin','<f8',offset=4).reshape(-1,2)[:len(fields)]
    bar=data['bar']
    ctx=run_path(str(TOOLS/'Test-CoupledASDStrainControl.py'))['TestCreateNativeContext'](model,0,out)
    metric=TestMetric(model)
    record=SHEAR['TestRecord']
    coords=np.zeros((3,model.nc,2))
    if data.get('resume'):
        raise ValueError('Укажите исходную последовательность с полным префиксом.')
    result=dict(source=data['source'],prefix=len(fields),subdivisions=count,accuracy=accuracy,segments=[],budget=budget,
                shear_resultants=shear_resultants,chord_seed=chord_seed)
    started=monotonic()
    try:
        for field,(fraction,factor) in zip(fields,trace,strict=True):
            _,coords=record(ctx,model,field,factor,fraction*model.offset,model.direction,limits,np.zeros(60),coords)
        anchor=reference=fields[-1]
        for i,trial in TestAcceptedFields(source,data):
            start=anchor if chord_seed else reference
            chord=trial[:60]-start
            length=float(np.linalg.norm(metric@chord))
            tangent=metric.T@(metric@chord)/length
            source_chord=metric@(trial[:60]-reference)
            alignment=float((metric@chord)@source_chord/(length*np.linalg.norm(source_chord)))
            segment=dict(index=i,factor=float(trial[-1]),length=length,source_cosine=alignment,substeps=[])
            result['segments'].append(segment)
            refined=[anchor.copy()]
            for sub in range(1,count+1):
                interpolation=start+chord*(sub/count)
                target=tangent@interpolation
                solution=None
                details=[]
                if target<=tangent@anchor:
                    segment['failure']='Проекция предыдущего уточнённого поля уже за новой целью'
                    break
                forecast=interpolation-anchor if chord_seed else chord
                part=TestCorner(model,anchor-forecast,anchor,tangent,bar,target,shear_resultants)
                for mask in [None,np.array([False,False,True]),np.array([False,True,True])]:
                    remaining=budget-(monotonic()-started)
                    if remaining<=0.:
                        break
                    solution,attempt=part.TestSolve(ctx,mask,True,min(remaining,seconds),accuracy,False)
                    details.append(attempt)
                    if solution is not None:
                        break
                step=dict(attempts=details)
                segment['substeps'].append(step)
                if solution is None:
                    segment['failure']='Нет локального равновесия' if remaining>0. else 'Время'
                    break
                step['verified'],coords=record(ctx,model,*solution,model.offset,model.direction,limits,tangent,coords)
                np.save(out/f'Segment{i}Part{sub}.npy',np.r_[solution[0],solution[1]])
                anchor=solution[0]
                refined.append(anchor.copy())
            if 'failure' not in segment:
                segment['endpoint_difference_over_chord']=float(np.linalg.norm(metric@(anchor-trial[:60]))/length)
                segment['load_difference']=float(solution[1]-trial[-1])
                halves=[]
                stride=count
                while stride>=2:
                    for j in range(0,count,stride):
                        halves.append(np.linalg.norm(metric@(refined[j+stride//2]-refined[j]))/
                                      np.linalg.norm(metric@(refined[j+stride]-refined[j])))
                    stride//=2
                segment['max_half_ratio']=float(max(halves))
            result['seconds']=monotonic()-started
            (out/'Subdivision.json').write_text(json.dumps(result,indent=2),encoding='utf-8')
            print(i,segment.get('failure','Equilibrium'),segment.get('endpoint_difference_over_chord'),flush=True)
            if 'failure' in segment:
                break
            reference=trial[:60]
        actual=SHEAR['TestReadCoordinates'](ctx)
        result['max_native_coordinate_difference']=float(abs(actual-coords).max())
        assert result['max_native_coordinate_difference']<1.e-10
        (out/'Subdivision.json').write_text(json.dumps(result,indent=2),encoding='utf-8')
    finally:
        ctx.CloseTest()


def TestMain():
    """Повторяет холодный префикс, проверяет несколько целей и сохраняет уравновешенные поля для независимого повторения."""
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case',type=Path,required=True)
    parser.add_argument('--out',type=Path,required=True)
    parser.add_argument('--prefix',type=int,default=88)
    parser.add_argument('--steps',type=float,nargs='+')
    parser.add_argument('--subdivide',type=Path,help='Каталог отдельной последовательной истории для повторения.')
    parser.add_argument('--resume',type=Path,help='Каталог принятой последовательности равновесий для продолжения.')
    parser.add_argument('--through',type=int,help='Последняя принятая проба возобновляемой истории.')
    parser.add_argument('--parts',type=int,choices=(2,4,8),default=2)
    parser.add_argument('--seconds',type=float,default=5.)
    parser.add_argument('--explore',action='store_true',help='Искать также вне секущего прогноза для сравнения разбиений.')
    parser.add_argument('--follow',action='store_true',help='Сохранять историю после каждого решённого приращения.')
    parser.add_argument('--accuracy',type=float,default=1.,help='Доля штатного силового допуска для приёма проб.')
    parser.add_argument('--control',choices=('bar','arc','curvature','gradient','compression','tangent'),default='bar')
    parser.add_argument('--phase-bounds',action='store_true',help='Точно удерживать три станции на проверяемых участках стали.')
    parser.add_argument('--shear-resultants',action='store_true',help='Учитывать интегральные Qx и Qy также при вычислении поправки.')
    parser.add_argument('--chord-seed',action='store_true',help='При делении предсказывать поле интерполяцией исходной хорды.')
    parser.add_argument('--max-step',type=float,help='Адаптивное продолжение с делением неудачной пробы и верхним шагом.')
    parser.add_argument('--budget',type=float,default=240.)
    args=parser.parse_args()
    if not 0.<args.seconds<=20. or not 0.<args.accuracy<=1. or not 0.<args.budget<=240.:
        parser.error('Недопустимый бюджет либо точность.')
    if args.subdivide:
        args.out.mkdir(parents=True,exist_ok=False)
        TestSubdivide(args.subdivide,args.out,args.case,args.parts,args.seconds,args.accuracy,args.budget,args.shear_resultants,args.chord_seed)
        return
    if not args.steps or any(not np.isfinite(s) or s<=0. for s in args.steps):
        parser.error('Нужны положительные приращения и бюджет одной поправки до 20 с.')
    if not 0.<args.budget<=240. or (args.max_step is not None and
            (not args.follow or len(args.steps)!=1 or not args.steps[0]<=args.max_step or not np.isfinite(args.max_step))):
        parser.error('Адаптация требует одного начального шага, --follow, допустимого верхнего шага и бюджета до 240 с.')
    if args.phase_bounds and (args.control!='bar' or not args.explore):
        parser.error('Для точных фазовых интервалов требуется --control bar --explore.')
    if bool(args.resume)!=(args.through is not None):
        parser.error('Для возобновления укажите каталог и номер последней пробы.')
    args.out.mkdir(parents=True,exist_ok=False)
    path_code, = np.fromfile(args.case/'Input.bin','<i4',count=1,offset=48)
    if path_code != 3:
        raise ValueError('Ожидается смешанный путь с масштабированием My.')
    model=SHEAR['TestModel'](args.out,args.case)
    readback=np.fromfile(args.case/'ReadBack.bin','<f8')
    assert tuple(readback[:3])==(.018,.025,.001)
    assert np.fromfile(args.case/'History.bin','<i4',count=1)[0]==60
    fields=np.fromfile(args.case/'History.bin','<f8',offset=4).reshape(-1,60)
    trace=np.fromfile(args.case/'LoadTrace.bin','<f8',offset=4).reshape(-1,2)
    if not 2<=args.prefix<=len(fields) or len(trace)!=len(fields) or len(trace)!=np.fromfile(args.case/'LoadTrace.bin','<i4',count=1)[0]:
        raise ValueError('Префикс находится вне исходной истории.')
    ctx=run_path(str(TOOLS/'Test-CoupledASDStrainControl.py'))['TestCreateNativeContext'](model,0,args.out)
    started=monotonic()
    proof=dict(prefix=args.prefix,explore=args.explore,follow=args.follow,accuracy=args.accuracy,control=args.control,
               phase_bounds=args.phase_bounds,shear_resultants=args.shear_resultants,max_step=args.max_step,budget=args.budget,readback=readback.tolist(),source={n:hashlib.sha256((args.case/n).read_bytes()).hexdigest()
               for n in ('History.bin','LoadTrace.bin','Input.bin','Limits.bin','ReadBack.bin')},tests=[])
    try:
        anchor=fields[args.prefix-1]
        row,bar=CONTROL['TestBarProjection'](model,anchor,readback[:3])
        assert model.long[bar['point']-1-model.nc] and bar['station']==1
        proof['bar']=bar
        coordinates=np.zeros((3,model.nc,2))
        record=SHEAR['TestRecord']
        for field,(fraction,factor) in zip(fields[:args.prefix],trace[:args.prefix],strict=True):
            _,coordinates=record(ctx,model,field,factor,fraction*model.offset,model.direction,readback[:3],row,coordinates)
        prior=fields[args.prefix-2]
        old,factor=trace[args.prefix-2:args.prefix,1]
        if args.resume:
            saved=json.loads((args.resume/'Proof.json').read_bytes())
            assert saved['follow'] and saved['prefix']==args.prefix and saved['source']==proof['source']
            assert 'verified' in saved['tests'][args.through] and not saved.get('resume')
            for i,entry in enumerate(saved['tests'][:args.through+1]):
                if 'verified' in entry:
                    accepted=np.load(args.resume/f'Accepted{i}.npy')
                    checked,coordinates=record(ctx,model,accepted[:60],accepted[-1],model.offset,model.direction,
                                               readback[:3],row,coordinates)
                    for key in ('factor','compression_use','bar_use','hoop_use','max_error_MPa'):
                        assert abs(checked[key]-entry['verified'][key])<1.e-10
                    prior,anchor=anchor,accepted[:60]
                    old,factor=factor,accepted[-1]
            proof['resume']=dict(through=args.through,source_folder=args.resume.name,compression_use=checked['compression_use'])
        metric=TestMetric(model)
        tangent=TestEquilibriumTangent(model,metric) if args.control=='tangent' else None
        step=args.steps[0]
        for index in range(len(args.steps) if args.max_step is None else 200):
            if args.max_step is None:
                step=args.steps[index]
            predictor_prior=prior
            direction_test=None
            if tangent is not None:
                predictor=tangent.TestPredict(prior,anchor,step)
                if predictor is None:
                    proof['tests'].append(dict(step=step,attempts=[],rejection='NoPositiveLoadPredictor'))
                    proof['seconds']=monotonic()-started
                    retry = args.max_step is not None and step*.5>=args.steps[0]/64. and proof['seconds']<args.budget
                    if not retry:
                        proof['stop']='NoPositiveLoadPredictor'
                    (args.out/'Proof.json').write_text(json.dumps(proof,indent=2),encoding='utf-8')
                    if retry:
                        step*=.5
                        continue
                    break
                predictor_prior,row,direction_test=predictor
            elif args.control=='arc':
                previous=metric@(anchor-prior)
                row=metric.T@(previous/np.linalg.norm(previous))
            elif args.control=='curvature':
                row=CONTROL['TestProjection'](model)
            elif args.control=='compression':
                row=TestCompressionProjection(model,anchor)
            elif args.control=='gradient':
                point=bar['point']-1
                row=model.axis[point]@(model.op[2,point]-model.op[0,point])
            target=row@anchor+step
            problem=TestCorner(model,predictor_prior,anchor,row,bar,target,args.shear_resultants)
            probe=problem.prediction
            if tangent is not None:
                probe,probe_factor,_,_=problem.TestField(probe[:56],None)
            else:
                probe_factor=factor+step*(factor-old)/(row@(anchor-prior))
            raw,errors,tol,*_=model.TestEvaluate(probe,probe_factor)
            entry=dict(step=step,target=float(target),radius=float(problem.radius),seed_gradient_MPa=raw[52:56].tolist(),
                       seed_residuals_MPa=errors.tolist(),seed_tolerance_MPa=tol,attempts=[])
            proof['tests'].append(entry)
            if direction_test is not None:
                entry['directions']=direction_test
            solution=None
            masks=[None] if tangent is not None else [None,(False,False,True),(False,True,True),(True,True,True),(True,False,True)]
            for mask in masks:
                remaining=args.budget-(monotonic()-started)
                if remaining<=0.:
                    break
                mask=None if mask is None else np.array(mask)
                solution,report=problem.TestSolve(ctx,mask,not args.explore,min(args.seconds,remaining),args.accuracy,args.phase_bounds)
                entry['attempts'].append(report)
                if solution is not None:
                    np.save(args.out/f'Accepted{index}.npy',np.r_[solution[0],solution[1]])
                    if args.follow:
                        entry['verified'],coordinates=record(ctx,model,*solution,model.offset,model.direction,
                                                             readback[:3],row,coordinates)
                        prior,anchor=anchor,solution[0]
                        old,factor=factor,solution[1]
                    entry['station_strains']=(problem.stations@solution[0]).tolist()
                    break
            proof['seconds']=monotonic()-started
            (args.out/'Proof.json').write_text(json.dumps(proof,indent=2),encoding='utf-8')
            print(step,[(r['stop'],round(r['best']['relative_residual'],4) if r['best'] else None) for r in entry['attempts']],flush=True)
            if proof['seconds']>=args.budget:
                break
            if args.max_step is not None:
                if solution is not None and entry['verified']['compression_use']>=.99:
                    break
                step=min(args.max_step,step*1.5) if solution is not None else step*.5
                if step<args.steps[0]/64.:
                    break
            elif args.follow and solution is None:
                break
    finally:
        ctx.CloseTest()


if __name__=='__main__':
    TestMain()
