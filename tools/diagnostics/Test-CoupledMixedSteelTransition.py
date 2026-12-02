"""ДЛЯ ТЕСТОВ. Сравнение исключённого и явного пластического приращения у начала текучести."""
import argparse
import hashlib
import itertools
import json
from pathlib import Path
from runpy import run_path
from time import monotonic

import numpy as np
from scipy.linalg import null_space
from scipy.optimize import least_squares


TOOLS = Path(__file__).parent
CORNER = run_path(str(TOOLS/'Test-CoupledSteelCorner.py'))
SHEAR = CORNER['SHEAR']


class TestHistoryDirection:
    """Направление необратимого изменения бетонных координат на площадных точках."""

    def __init__(self, model, prior, anchor, previous):
        self.model = model
        self.current = model.state[2][:, :, :model.nc]
        weights = model.coords[:model.nc, 2]
        change = self.current-previous.transpose(2, 0, 1)
        self.weights = np.maximum(0., change)*weights
        total = self.weights.sum()
        if total>0.:
            self.weights /= total
        self.previous_step = float(np.sum(self.weights*change))
        # Отделяем движение от реакции материала при нулевом шаге и возврате в предыдущее поле.
        self.baseline = max(self.TestMeasure(model.TestResponse(f)[1]) for f in (prior, anchor))
        self.threshold = max(2.*self.baseline, np.finfo(float).eps*max(1., abs(self.current).max()))

    def TestMeasure(self, state):
        return float(np.sum(self.weights*(state[2][:, :, :self.model.nc]-self.current)))

    def TestGradient(self, field):
        model = self.model
        strain = model.op@field
        result = np.zeros(56)
        h = 2.e-10
        for component, increment in enumerate(np.eye(6)*h):
            plus = model.kernel.SingleTest(strain+increment, model.state)[1][2]
            minus = model.kernel.SingleTest(strain-increment, model.state)[1][2]
            local = (self.weights*(plus-minus)[:, :, :model.nc]).sum(axis=0)/(2.*h)
            result += np.einsum('sp,spd->d', local, model.op[:, :model.nc, component, :56])
        return result


class TestHistoryStep:
    """Задаёт прирост необратимого состояния бетона, решая остальные неизвестные по равновесию."""

    def __init__(self, part, history, base, anchor, prior, step, deadline, accuracy):
        self.part, self.history = part, history
        self.step, self.deadline, self.accuracy = step, deadline, accuracy
        measure = history.TestMeasure(part.model.TestResponse(anchor)[1])
        self.target = measure+step
        self.calls, self.best = 0, None
        secant = (anchor-prior)*step/max(history.previous_step, history.threshold)
        self.radius = np.linalg.norm(part.metric@secant)
        self.center = base@((part.metric[:, :56]@base).T@(part.metric@(anchor+secant)))
        self.basis = self.radius*base

    def TestSolve(self):
        part = self.part
        model = part.model

        def equations(vector, derivative=False):
            if monotonic()>=self.deadline:
                raise TimeoutError
            physical = self.center+self.basis@vector
            field, factor, reduced, _ = part.TestField(physical, None)
            if derivative:
                matrix = SHEAR['TestTangent'](model, field, shear_resultants=True)
                weak = part.left@np.vstack((matrix[:56, :56], matrix[60:, :56]))
                return np.vstack((weak, 30000.*self.history.TestGradient(field)))@self.basis
            self.calls += 1
            _, errors, tolerance, concrete, steel, state = model.TestEvaluate(field, factor)
            delta = self.history.TestMeasure(state)-self.target
            score = max(max(errors)/(tolerance*self.accuracy), abs(delta)/(.01*self.step))
            if self.best is None or score<self.best['ratio']:
                self.best = dict(ratio=float(score), factor=factor, concrete=concrete, steel=steel,
                                 correction=float(np.linalg.norm(vector)), history_error=float(delta))
            if score<=1. and factor>0. and max(concrete,steel)<=1. and np.linalg.norm(vector)<=2.:
                raise TestAccepted(field, factor)
            return np.r_[reduced, 30000.*delta]

        try:
            least_squares(equations, np.zeros(52), jac=lambda q: equations(q, True),
                          x_scale='jac', max_nfev=50, gtol=1.e-12)
        except TestAccepted as accepted:
            return accepted.args
        except TimeoutError:
            pass
        return None


class TestSphere:
    """Сфера заданной длины в метрике трёх станций, с точным исключением кинематических связей."""

    def __init__(self, metric, basis, anchor, incoming, step, history):
        self.history = history
        image = metric[:, :56]@basis
        location = metric@anchor
        coordinates = image.T@location
        self.center = basis@coordinates
        distance = np.linalg.norm(location-image@coordinates)
        if distance >= step:
            raise ValueError('Шаг меньше невязки исходных кинематических связей в тензорной метрике.')
        radius = np.sqrt((step-distance)*(step+distance))
        normal = image.T@incoming
        normal /= np.linalg.norm(normal)
        self.axes = radius*basis
        self.normal = normal
        self.rotation = null_space(normal[None, :])
        self.pole = self.axes@normal
        self.tangent = self.axes@self.rotation

    def TestChart(self, q):
        length = q@q
        factor = 2./(1.+length)
        offset = (factor-1.)*self.pole+factor*(self.tangent@q)
        gradient = factor*self.tangent-factor*np.outer(self.pole+offset, q)
        return self.center+offset, gradient

    def TestPredict(self, part):
        """Пересекает линеаризованные ветви равновесия со сферой, оценивает кандидатов исходным законом."""
        origin = np.r_[self.center, np.zeros(4)]
        tangent = SHEAR['TestTangent'](part.model, origin, shear_resultants=True)
        physical = np.vstack((tangent[:56, :56], tangent[60:, :56]))
        directions = [self.normal]
        for values in itertools.product((False, True), repeat=3):
            mask = np.array(values)
            residual = part.TestField(self.center, mask)[2]
            _, slope, _ = part.TestSteel(origin, mask)
            matrix = part.left@(physical+(part.steel_weak*slope)@part.stations[:, :56])@self.axes
            left, singular, right = np.linalg.svd(matrix, full_matrices=False)
            if singular[-2] <= np.finfo(float).eps*max(matrix.shape)*singular[0]:
                continue
            correction = -right[:-1].T@((left[:, :-1].T@residual)/singular[:-1])
            length = np.linalg.norm(correction)
            if length > 1.:
                directions.append(correction/length)
                continue
            remaining = np.sqrt((1.-length)*(1.+length))
            for sign in (-1., 1.):
                directions.append(correction+sign*remaining*right[-1])
        best, selected = np.inf, np.zeros(51)
        for direction in directions:
            cosine = self.normal@direction
            if cosine<=-1.+1.e-10 or (cosine<=0. and self.history is None):
                continue
            q = self.rotation.T@direction/(1.+cosine)
            field, factor, _, _ = part.TestField(self.TestChart(q)[0], None)
            _, errors, tolerance, _, _, state = part.model.TestEvaluate(field, factor)
            if cosine<=0. and self.history.TestMeasure(state)<=self.history.threshold:
                continue
            score = max(errors)/tolerance
            if factor>0. and score<best:
                selected, best = q, score
        return selected


class TestMixedStep:
    """Шесть неизвестных в МПа задают E·Δεᵖ для двух знаков на трёх станциях выбранного стержня."""

    def __init__(self, corner, mode, start, deadline, accuracy, sphere):
        self.part = corner
        self.mode = mode
        self.deadline = deadline
        self.model = model = corner.model
        self.accuracy = accuracy
        self.sphere = sphere
        self.scale = model.TestEvaluate(start, 0.)[2]
        self.hardening = 1.+model.H/model.E
        self.signs = np.tile([1., -1.], 3)
        self.coupling = corner.left @ corner.steel_weak
        self.best = None
        self.calls = 0

    def TestChart(self, q):
        if self.sphere is not None:
            return self.sphere.TestChart(q)
        return self.part.center+self.part.basis@q, self.part.basis

    def TestPlastic(self, field):
        model, part = self.model, self.part
        trial = model.E*(part.stations@field-model.plastic[:, part.bar])-model.back[:, part.bar]
        gaps = np.column_stack((model.fyt[0, part.bar]-trial, model.fyc[0, part.bar]+trial))
        exact = np.maximum(-gaps, 0.)/self.hardening
        return gaps, exact

    def TestEquations(self, vector, smoothing=0., derivative=False):
        if monotonic() >= self.deadline:
            raise TimeoutError
        part = self.part
        free, basis = self.TestChart(vector[:51])
        field, factor, reduced, _ = part.TestField(free, None)
        gaps, exact = self.TestPlastic(field)
        mixed = self.mode == 'mixed'
        if mixed:
            plastic = vector[51:].reshape(3, 2)
            net = plastic[:, 0]-plastic[:, 1]
            correction = exact[:, 0]-exact[:, 1]-net
            gap = gaps+self.hardening*net[:, None]*np.array([1., -1.])
            norm = np.hypot(np.hypot(plastic, gap), np.sqrt(2.)*smoothing)
        if derivative:
            matrix = SHEAR['TestTangent'](self.model, field, shear_resultants=True)
            elastic_plastic = part.left @ np.vstack((matrix[:56, :56], matrix[60:, :56])) @ basis
            if not mixed:
                return elastic_plastic/self.scale
            active = (gaps.min(axis=1)<0.)/self.hardening
            stress_basis = part.stations[:, :56]@basis*self.model.E
            top_field = elastic_plastic+(self.coupling*active)@stress_basis
            top_plastic = -np.repeat(self.coupling, 2, axis=1)*self.signs
            # В вершине конуса используем центральный элемент обобщённой производной.
            a = np.divide(plastic, norm, out=np.full_like(norm, 2.**-.5), where=norm>0.).ravel()-1.
            b = np.divide(gap, norm, out=np.full_like(norm, 2.**-.5), where=norm>0.).ravel()-1.
            lower_field = (-self.signs*b)[:, None]*np.repeat(stress_basis, 2, axis=0)
            local = np.kron(np.eye(3), [[1., -1.], [-1., 1.]])
            lower_plastic = np.diag(a)+self.hardening*b[:, None]*local
            return np.block([[top_field, top_plastic], [lower_field, lower_plastic]])/self.scale

        self.calls += 1
        _, errors, tolerance, concrete, steel, state = self.model.TestEvaluate(field, factor)
        score = float(max(errors)/tolerance)
        local_error = float(np.max(abs(plastic-exact))) if mixed else 0.
        if self.best is None or score < self.best['ratio']:
            self.best = dict(ratio=score, factor=factor, concrete=concrete, steel=steel,
                             plastic_mismatch_MPa=local_error, correction=float(np.linalg.norm(vector[:51])))
        # TestField и TestEvaluate уже восстановили точные пластические приращения по полю.
        # Состояние-кандидат обеих форм проверяется по одинаковой физической невязке.
        local = (np.linalg.norm(vector[:51]) < 1. if self.sphere else
                 np.linalg.norm(vector[:51]) <= .75 and abs(part.projection@field-part.target)*30000. < .0001)
        if not local and self.sphere and self.sphere.history:
            local = self.sphere.history.TestMeasure(state)>self.sphere.history.threshold
        if smoothing == 0. and score <= self.accuracy and factor > 0. and max(concrete, steel) <= 1. and local:
            raise TestAccepted(field, factor)
        if mixed:
            return np.r_[reduced+self.coupling@correction, (norm-plastic-gap).ravel()]/self.scale
        return reduced/self.scale

    def TestSolve(self, smoothing, predict):
        x = self.sphere.TestPredict(self.part) if predict else np.zeros(51)
        if self.mode == 'mixed':
            _, exact = self.TestPlastic(np.r_[self.TestChart(x)[0], np.zeros(4)])
            x = np.r_[x, exact.ravel()]
        stages = (smoothing, 0.) if self.mode == 'mixed' and smoothing > 0. else (0.,)
        try:
            for width in stages:
                solved = least_squares(self.TestEquations, x, args=(width,),
                                       jac=lambda v, w: self.TestEquations(v, w, True),
                                       max_nfev=12 if width else 40, x_scale='jac')
                x = solved.x
            return None
        except TestAccepted as accepted:
            return accepted.args
        except TimeoutError:
            return None


class TestAccepted(Exception):
    """Контроль исходных уравнений пройден при нулевом сглаживании."""


def TestMain():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case', type=Path, required=True)
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--mode', choices=('mixed', 'eliminated'), required=True)
    parser.add_argument('--control', choices=('bar', 'arc', 'sphere', 'history'), default='bar')
    parser.add_argument('--prefix', type=int, default=88)
    parser.add_argument('--step', type=float, default=2.e-6)
    parser.add_argument('--smoothing', type=float, default=0., help='Начальная ширина сглаживания, МПа.')
    parser.add_argument('--predict', action='store_true', help='Прогноз пересечением сферы с односторонними касательными.')
    parser.add_argument('--history-turn', action='store_true', help='Разрешить обратную проекцию при развитии ранее активной истории бетона.')
    parser.add_argument('--seconds', type=float, default=50.)
    parser.add_argument('--accuracy', type=float, default=.25)
    args = parser.parse_args()
    if not (0.<args.seconds<=240. and args.step>0. and args.smoothing>=0. and 0.<args.accuracy<=1.) or ((args.predict or args.history_turn) and args.control!='sphere'):
        parser.error('Недопустимый шаг, время или точность.')
    if args.control=='history' and args.mode!='eliminated':
        parser.error('Для управления по истории укажите --mode eliminated.')
    args.out.mkdir(parents=True, exist_ok=False)
    start = monotonic()
    model = SHEAR['TestModel'](args.out, args.case)
    limits = np.fromfile(args.case/'ReadBack.bin', '<f8')[:3]
    fields = np.fromfile(args.case/'History.bin', '<f8', offset=4).reshape(-1, 60)
    trace = np.fromfile(args.case/'LoadTrace.bin', '<f8', offset=4).reshape(-1, 2)
    assert 2<=args.prefix<=len(fields)==len(trace) and np.flatnonzero(model.direction).tolist()==[2]
    anchor, prior = fields[args.prefix-1], fields[args.prefix-2]
    measure, bar = CORNER['CONTROL']['TestBarProjection'](model, anchor, limits)
    metric = CORNER['TestMetric'](model)
    free = CORNER['TestEquilibriumTangent'](model, metric).basis if args.control in ('sphere','history') else None
    native = run_path(str(TOOLS/'Test-CoupledASDStrainControl.py'))['TestCreateNativeContext'](model, 0, args.out)
    coords = np.zeros((3, model.nc, 2))
    records, accepted, attempts = [], [], []
    prefix = []
    try:
        for field, (fraction, factor) in zip(fields[:args.prefix], trace[:args.prefix], strict=True):
            offset = fraction*model.offset
            previous = coords
            row, coords = SHEAR['TestRecord'](native, model, field, factor, offset, model.direction, limits, measure, coords)
            prefix.append(row)
        step = args.step
        stop = 'TimeOut'
        while monotonic()<start+args.seconds:
            sphere = None
            history = None
            if args.control in ('arc','sphere','history'):
                movement = metric@(anchor-prior)
                incoming = movement/np.linalg.norm(movement)
                measure = metric.T@incoming
                if args.history_turn or args.control=='history':
                    history = TestHistoryDirection(model, prior, anchor, previous)
                if args.control=='sphere':
                    sphere = TestSphere(metric, free, anchor, incoming, step, history)
            target = measure@anchor+step
            corner = CORNER['TestCorner'](model, prior, anchor, measure, bar, target, True)
            deadline = min(start+args.seconds, monotonic()+4.)
            if args.control=='history':
                problem = TestHistoryStep(corner, history, free, anchor, prior, step, deadline, args.accuracy)
                solution = problem.TestSolve()
            else:
                problem = TestMixedStep(corner, args.mode, anchor, deadline, args.accuracy, sphere)
                solution = problem.TestSolve(args.smoothing, args.predict)
            attempts.append(dict(step=step, calls=problem.calls, best=problem.best, accepted=solution is not None))
            if solution is None:
                if monotonic()>=start+args.seconds:
                    break
                step *= .5
                if step<args.step/64.:
                    stop='StepResolution'
                    break
                continue
            field, factor = solution
            if history:
                turn_measure = history.TestMeasure(model.TestResponse(field)[1])
                if args.control=='history':
                    assert abs(turn_measure-problem.target)<=.01*step
            if sphere is not None:
                movement = metric@(field-anchor)
                assert abs(np.linalg.norm(movement)-step) < 1.e-10*step+1.e-16
                assert incoming@movement > 0. or (history and turn_measure>history.threshold)
            previous = coords
            row, coords = SHEAR['TestRecord'](native, model, field, factor, model.offset, model.direction, limits, measure, coords)
            if sphere is not None:
                row['incoming_cosine'] = float(incoming@movement/np.linalg.norm(movement))
                row['step'] = step
            if history:
                row['history_projection'] = turn_measure
                row['history_threshold'] = history.threshold
                if args.control=='history':
                    row['history_target'] = problem.target
                    row['step'] = step
            records.append(row)
            accepted.append(np.r_[field,factor])
            prior, anchor = anchor, field
            if max(row[k] for k in ('compression_use','bar_use','hoop_use'))>=.99:
                stop='NearMaterialLimit'
                break
            step = min(8.*args.step, 1.5*step)
        error = float(np.max(abs(SHEAR['TestReadCoordinates'](native)-coords)))
        assert error < 1.e-10
    finally:
        native.CloseTest()
    np.save(args.out/'Accepted.npy', np.array(accepted))
    source = {n:hashlib.sha256((args.case/n).read_bytes()).hexdigest() for n in ('History.bin','LoadTrace.bin','Input.bin','Limits.bin','ReadBack.bin')}
    proof=dict(source=source, mode=args.mode, control=args.control, prefix=args.prefix, accuracy=args.accuracy,
               prefix_terminal=prefix[-1], bar=bar, start_step=args.step, smoothing_MPa=args.smoothing,
               predicted=args.predict, history_turn=args.history_turn, budget=args.seconds, seconds=monotonic()-start, stop=stop, attempts=attempts, records=records,
               maximum_native_strain_difference=error)
    (args.out/'Proof.json').write_text(json.dumps(proof, indent=2),encoding='utf-8')
    rows=[prefix[-1], *records]
    print(stop, len(records), 'peak',max(r['factor'] for r in rows),'x-',max(r['compression_use'] for r in rows), flush=True)


if __name__=='__main__':
    TestMain()
