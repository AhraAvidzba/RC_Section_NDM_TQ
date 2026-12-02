"""ДЛЯ ТЕСТОВ. Полный холодный путь My при управлении средней кривизной и пяти фиксированных усилиях."""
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
CORNER = run_path(str(TOOLS/'Test-CoupledSteelCorner.py'))
SHEAR = CORNER['SHEAR']


class TestCurvatureStep:
    """Исключает четыре кинематические связи, одну заданную кривизну, четыре реакции и множитель пути."""

    def __init__(self, model, projection, metric):
        self.model = model
        self.projection = projection
        self.metric = metric
        scale = model.scale[:56]
        constraints = np.vstack((model.g[56:,:56], projection[:56])) * scale
        self.lift = scale*np.linalg.lstsq(constraints, np.r_[np.zeros(4),1.], rcond=None)[0]
        free = scale[:,None]*null_space(constraints)
        _, triangular = np.linalg.qr(metric[:,:56]@free, mode='reduced')
        self.basis = solve_triangular(triangular.T, free.T, lower=True).T
        columns = np.column_stack((model.g[:56,56:], -(model.L@model.direction)[:56]))
        columns = np.vstack((columns, np.column_stack((np.zeros((2,4)), -model.direction[4:]/model.force_scales[4:]))))
        self.inverse = np.linalg.pinv(columns)
        self.left = null_space(columns.T).T

    def TestField(self, physical):
        field = np.r_[physical,np.zeros(4)]
        evaluated = self.model.TestEvaluate(field,0.,signed_forces=True)
        raw = np.r_[evaluated[0][:56], evaluated[-1][4:]]
        extra = -self.inverse@raw
        field[56:] = extra[:4]
        return field,float(extra[-1]),self.left@raw

    def TestSolve(self, anchor, previous, step, deadline, accuracy, correction_ratio, normalize):
        """Принимает только полное равновесие и ограничивает тензорную поправку текущего прогноза."""
        movement = anchor-previous
        expected = movement*(step/(self.projection@movement))
        seed = anchor[:56]+expected[:56]
        target = self.projection@anchor+step
        seed += self.lift*(target-self.projection[:56]@seed)
        length = np.linalg.norm(self.metric@expected)
        basis = self.basis*length
        # Уравнения оптимизации безразмерны, чтобы остановка по градиенту не зависела от единицы напряжений или длины шага.
        stress_unit = self.model.TestEvaluate(anchor,0.)[2] if normalize else 1.
        best = [None]

        class Accepted(Exception):
            pass

        def residual(q):
            if monotonic() >= deadline:
                raise TimeoutError
            field,factor,projected = self.TestField(seed+basis@q)
            _,errors,tolerance,cuse,suse,_ = self.model.TestEvaluate(field,factor)
            score = max(errors)/tolerance
            if best[0] is None or score<best[0]['residual_ratio']:
                best[0] = dict(residual_ratio=float(score),factor=factor,correction=float(np.linalg.norm(q)),
                               concrete=cuse,steel=suse)
            within_prediction = correction_ratio is None or np.linalg.norm(q) <= correction_ratio
            if factor > 0. and score <= accuracy and within_prediction and abs(self.projection@field-target) < 1.e-11:
                raise Accepted(field,factor,cuse,suse,float(np.linalg.norm(q)))
            return projected/stress_unit

        def jacobian(q):
            if monotonic() >= deadline:
                raise TimeoutError
            matrix = SHEAR['TestTangent'](self.model,np.r_[seed+basis@q,np.zeros(4)],shear_resultants=True)
            return (self.left@np.vstack((matrix[:56,:56],matrix[60:,:56]))@basis)/stress_unit

        try:
            least_squares(residual,np.zeros(basis.shape[1]),jac=jacobian,x_scale='jac',max_nfev=60)
        except Accepted as accepted:
            return accepted.args,best[0]
        except TimeoutError:
            pass
        return None,best[0]


def TestInputDigest(case):
    """Фиксирует фактический путь, характеристики стали и пределы для проверки повторов."""
    return {name:hashlib.sha256((case/name).read_bytes()).hexdigest() for name in ('Input.bin','Limits.bin','ReadBack.bin')}


def TestShearIdentity(model):
    """Проверяет на операторах данной сетки связь интегральных Q с полной системой для произвольных напряжений."""
    size = model.g.shape[0]
    weights = model.coords[:,2]/model.area
    resultant = np.zeros((len(weights),6,2))
    resultant[:,4,0] = resultant[:,5,1] = weights
    center = model.w.reshape(-1,size)
    gradient = model.v.reshape(-1,size)
    matrix = np.vstack((center,gradient,model.g.T,(model.L*model.force_scales).T))
    right = np.vstack((resultant.reshape(-1,2),np.zeros((len(gradient)+size,2)),np.eye(6)[:,4:]))
    coefficients = np.linalg.lstsq(matrix,right,rcond=1.e-12)[0]
    error = np.max(abs(matrix@coefficients-right),axis=0)
    if max(error)>1.e-12:
        raise ValueError('Интегральные поперечные силы не воспроизводятся из операторов данного контрольного сечения.')
    return dict(max_operator_difference=error.tolist(),coefficient_absolute_sums=np.sum(abs(coefficients),axis=0).tolist())


def TestReplay(source, case, model, native, limits):
    """Воспроизводит напряжения каждого поля и проверяет координаты ASD в пиковом и конечном состояниях."""
    proof = json.loads((source/'Proof.json').read_bytes())
    if 'source' in proof and proof['source'] != TestInputDigest(case):
        raise ValueError('Входные данные отличаются от исходной серии.')
    offset = model.offset.copy()
    coordinates = np.zeros((3,model.nc,2))
    maximum = 0.
    peak = 0.
    with np.load(source/'Fields.npz') as data:
        controls = {int(np.argmax(data['trace'][:,1])),len(data['trace'])-1}
        for index,(field,(fraction,factor),expected) in enumerate(zip(data['fields'],data['trace'],proof['records'],strict=True)):
            model.offset = offset*fraction
            row,coordinates = SHEAR['TestRecord'](native,model,field,factor,model.offset,model.direction,limits,np.zeros(60),coordinates)
            for key in ('factor','max_error_MPa','compression_use','bar_use','hoop_use'):
                if abs(row[key]-expected[key])>1.e-9:
                    raise ValueError(f'Расхождение при повторе: {key}.')
            if index in controls:
                error = np.max(abs(SHEAR['TestReadCoordinates'](native)-coordinates))
                maximum = max(maximum,float(error))
            peak = max(peak,float(factor))
    if maximum>1.e-10:
        raise ValueError('Расхождение с нативными координатами ASD.')
    return dict(count=len(proof['records']),peak=peak,coordinate_control_indices=sorted(controls),shear=TestShearIdentity(model),
                max_native_coordinate_difference=maximum,source=TestInputDigest(case))


def TestMain():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case',type=Path,required=True)
    parser.add_argument('--out',type=Path,required=True)
    parser.add_argument('--step',type=float,help='Верхний шаг приведённой кривизны.')
    parser.add_argument('--replay',type=Path,help='Повторить сохранённые поля вместо нового поиска.')
    parser.add_argument('--seconds',type=float,default=200.)
    parser.add_argument('--accuracy',type=float,default=.1)
    parser.add_argument('--correction-ratio',type=float,default=1.,help='Предельная поправка в длинах секущего прогноза.')
    parser.add_argument('--allow-branch-change',action='store_true',help='Исследовательская серия со свободной поправкой. Проверить ветвь делением шага.')
    parser.add_argument('--residual-mpa',action='store_true',help='Сравнение с внутренней минимизацией в МПа при том же контроле приёмки.')
    parser.add_argument('--arc-recovery',action='store_true',help='После наблюдаемого спада при отказе кривизны продолжить по секущей тензорного поля.')
    args = parser.parse_args()
    if not args.replay and (not 0.<args.seconds<=240. or args.step is None or not 0.<args.step<.001
                            or not 0.<args.accuracy<=1. or not 0.<args.correction_ratio<=4.):
        parser.error('Проверьте шаг, точность и время (до 240 с).')
    args.out.mkdir(parents=True,exist_ok=False)
    started = monotonic()
    model = SHEAR['TestModel'](args.out,args.case)
    assert np.flatnonzero(model.direction).tolist()==[2]
    limits = np.fromfile(args.case/'ReadBack.bin','<f8')[:3]
    assert tuple(limits)==(.018,.025,.001)
    native = run_path(str(TOOLS/'Test-CoupledASDStrainControl.py'))['TestCreateNativeContext'](model,0,args.out)
    if args.replay:
        try:
            result = TestReplay(args.replay,args.case,model,native,limits)
            (args.out/'Replay.json').write_text(json.dumps(result,indent=2),encoding='utf-8')
            print(result)
        finally:
            native.CloseTest()
        return
    offset = model.offset.copy()
    projection = CORNER['CONTROL']['TestProjection'](model)
    metric = CORNER['TestMetric'](model)
    coords = np.zeros((3,model.nc,2))
    fields,trace,entries,attempts = [],[],[],[]

    def record(field,factor,fraction):
        nonlocal coords
        row,coords = SHEAR['TestRecord'](native,model,field,factor,model.offset,model.direction,limits,projection,coords)
        row['curvature_measure'] = float(projection@field)
        fields.append(field.copy())
        trace.append((fraction,factor))
        entries.append(row)

    stop = 'Error'
    try:
        anchor = np.zeros(60)
        for fraction,factor in [(i/4.,0.) for i in range(1,5)]+[(1.,.25)]:
            model.offset = offset*fraction
            field,_,_ = SHEAR['TestSolve'](model,anchor,factor)
            record(field,factor,fraction)
            anchor = field
        projection *= np.sign(projection@(fields[-1]-fields[-2]))
        control = TestCurvatureStep(model,projection,metric)
        arc = False
        step = min(args.step,projection@(fields[-1]-fields[-2]))
        while monotonic()-started < args.seconds:
            if arc:
                movement = metric@(fields[-1]-fields[-2])
                length = np.linalg.norm(movement)
                control = TestCurvatureStep(model,metric.T@(movement/length),metric)
            correction_limit = None if args.allow_branch_change else args.correction_ratio
            result,best = control.TestSolve(fields[-1],fields[-2],step,min(started+args.seconds,monotonic()+3.),
                                           args.accuracy,correction_limit,not args.residual_mpa)
            attempts.append(dict(step=float(step),best=best,accepted=False,used_arc=arc))
            if result is None or max(result[2:4])>1.:
                descending_seen = any(trace[i][1]<trace[i-1][1] for i in range(1,len(trace)))
                if result is None and args.arc_recovery and not arc and descending_seen:
                    arc = True
                    step = min(args.step,np.linalg.norm(metric@(fields[-1]-fields[-2])))
                    continue
                step *= .5
                if step < args.step/2048:
                    stop = 'StepResolution'
                    break
                continue
            field,factor,_,_,correction = result
            record(field,factor,1.)
            attempts[-1]['accepted'] = True
            attempts[-1]['accepted_correction_ratio'] = correction
            if max(result[2:4])>=.99:
                stop = 'NearMaterialLimit'
                break
            step = min(step*1.5,args.step)
        else:
            stop = 'TimeOut'
    finally:
        native.CloseTest()
        np.savez_compressed(args.out/'Fields.npz',fields=fields,trace=trace)
        proof = dict(stop=stop,seconds=monotonic()-started,step=args.step,accuracy=args.accuracy,correction_ratio=args.correction_ratio,
                     allow_branch_change=args.allow_branch_change,arc_recovery=args.arc_recovery,
                     residual_mpa=args.residual_mpa,source=TestInputDigest(args.case),records=entries,attempts=attempts)
        (args.out/'Proof.json').write_text(json.dumps(proof,indent=2),encoding='utf-8')
        if entries:
            print(stop,proof['seconds'],len(entries),max(r['factor'] for r in entries),entries[-1]['compression_use'])


if __name__=='__main__':
    TestMain()
