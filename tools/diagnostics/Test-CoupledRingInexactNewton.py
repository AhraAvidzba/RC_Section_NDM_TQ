"""ДЛЯ ТЕСТОВ. Сравнивает плотный корректор и предобусловливание на редкой квадратуре."""

import argparse
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from time import perf_counter
from zipfile import ZipFile

import numpy as np
from scipy.linalg import lu_factor, lu_solve
from scipy.optimize import root
from scipy.sparse.linalg import LinearOperator, gmres


HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
CUBATURE = run_path(str(HERE/'Test-CoupledRingWeakCubature.py'))
DENSE = run_path(str(HERE/'Test-CoupledRingDenseContinuation.py'))
WEAK = DENSE['WEAK']
FIXTURES = ROOT/'tests/fixtures'
HISTORIES = {
    'Qx': ('CoupledRingQxOriginStep_20261217.zip', 'Excel/OriginStep/From68'),
    'Qy': ('CoupledRingDenseContinuation_20261217.zip', 'Order64'),
}
METHODS = ('Adaptive', 'GMRES', 'Chord', 'Powell')
LINEAR_DEFECT_LIMIT = .3


class TestPhaseEquations:
    """Масштабирует поле и множитель, задавая одну известную фазовую плоскость."""

    def __init__(self, dense, fields, path, index, *, advance_fraction=None, fixed_origin=False):
        self.dense = dense
        self.reference = fields[index] if advance_fraction is None else None
        self.reference_factor = float(path[index, 1]) if advance_fraction is None else None
        self.anchor = fields[index-1]
        self.factor = float(path[index-1, 1])
        self.zero = fixed_origin or self.reference_factor == 0.
        movement = (self.anchor-fields[index-2])/dense.scale
        movement[56:] = 0.
        length = np.linalg.norm(movement)
        assert length > 0.
        self.phase = movement/length
        if self.zero:
            self.travel = 0.
        elif advance_fraction is None:
            self.travel = float(self.phase@((self.reference-self.anchor)/dense.scale))
        else:
            self.travel = advance_fraction*length
        if not self.zero and self.travel <= 0.:
            raise ValueError('Проекция принятого шага на предыдущую секущую неположительна.')
        if self.zero:
            last_drop = float(path[index-2, 1])-self.factor
            assert last_drop > 0.
            self.initial = (self.anchor-fields[index-2])/dense.scale * (self.factor/last_drop)
        else:
            first = (self.anchor-fields[index-2])/dense.scale * (self.travel/length)
            delta = (self.factor-float(path[index-2, 1]))*self.travel/length
            self.load_scale = max(abs(delta), .2)
            self.initial = np.r_[first, max(delta,-.95*self.factor)/self.load_scale]
        self.normalization = .0001+.001*np.max(abs(dense.Target(self.factor)/dense.scales))

    def TestDecode(self, step):
        factor = 0. if self.zero else self.factor+self.load_scale*step[-1]
        return self.anchor+self.dense.scale*step[:60], factor

    def TestEvaluate(self, system, coordinates):
        field, factor = self.TestDecode(coordinates)
        residual, use = system.Probe(field, system.Target(factor))
        phase_error = 0. if self.zero else (self.phase@coordinates[:60]-self.travel)/self.travel
        equation = residual/self.normalization if self.zero else np.r_[residual/self.normalization, phase_error]
        limits = np.fromiter(use.values(), dtype=float)
        accepted = (0. <= factor <= 300. and np.isfinite(limits).all()
                    and limits.max() <= 1. and abs(phase_error) <= 1.e-4)
        return equation, use, accepted


def TestDifference(evaluate, x, at_x, direction):
    """Вычисляет действие касательной по одной дополнительной пробе на той же предыстории."""
    norm = np.linalg.norm(direction)
    if norm == 0.:
        return np.zeros_like(at_x)
    step = 1.e-5*max(1., np.linalg.norm(x))/norm
    return (evaluate(x+step*direction)-at_x)/step


def TestFactorization(problem, sparse, start):
    """Собирает и разлагает касательную разреженного правила один раз на корректирующую пробу."""
    def residual(coordinates):
        return problem.TestEvaluate(sparse, coordinates)[0]

    initial = residual(start)
    columns = [TestDifference(residual, start, initial, unit) for unit in np.eye(len(start))]
    matrix = np.column_stack(columns)
    condition = float(np.linalg.cond(matrix))
    if not np.isfinite(condition):
        raise ArithmeticError('Вырождена разреженная касательная.')
    return lu_factor(matrix), condition


def TestSolve(problem, sparse, method, seconds):
    """Ограничивает число итераций и принимает только пробу по плотным уравнениям."""
    dense = problem.dense
    before_dense, before_sparse = dense.calls, sparse.calls
    began = perf_counter()
    x = problem.initial.copy()
    events = []
    reason = 'исчерпан лимит внешних поправок'
    accepted = False
    use = None
    condition = None
    initial_use = None

    def measured(coordinates):
        if perf_counter()-began >= seconds:
            raise DENSE['TestClockExpired']()
        return problem.TestEvaluate(dense, coordinates)

    def residual(coordinates):
        return measured(coordinates)[0]

    try:
        values, use, accepted = measured(x)
        initial_use = max(use.values())
        if accepted:
            reason = 'секущий прогноз прошёл плотную проверку'
        elif method == 'Powell':
            solved = root(residual, x, method='hybr', options=dict(xtol=1.e-8, maxfev=180, eps=1.e-11))
            x = solved.x
            _, use, accepted = measured(x)
            reason = str(solved.message).strip()
        else:
            factors, condition = TestFactorization(problem, sparse, x)
            for _ in range(14):
                norm = np.linalg.norm(values)
                if not np.isfinite(norm) or norm == 0.:
                    reason = 'невязка не задаёт допустимую линейную поправку'
                    break

                def solve_coarse(vector):
                    return lu_solve(factors, vector)

                def product(vector):
                    return TestDifference(residual, x, values, vector)

                krylov = method == 'GMRES'
                if not krylov:
                    correction = solve_coarse(-values)
                    linear_error = float(np.linalg.norm(values+product(correction))/norm)
                    krylov = method == 'Adaptive' and linear_error > LINEAR_DEFECT_LIMIT
                if krylov:
                    # Правое предобусловливание сохраняет измерение невязки исходной плотной системы.
                    operator = LinearOperator((len(x), len(x)), matvec=lambda v: product(solve_coarse(v)), dtype=float)
                    transformed, _ = gmres(operator, -values, atol=0., rtol=.12, restart=12, maxiter=1)
                    correction = solve_coarse(transformed)
                    linear_error = float(np.linalg.norm(values+product(correction))/norm)
                event = dict(norm=float(norm), linear_error=linear_error, krylov=krylov)
                events.append(event)
                if krylov and linear_error > LINEAR_DEFECT_LIMIT:
                    reason = 'не подтверждено линейное направление'
                    break
                for damping in (1., .5, .25, .125, .0625):
                    trial = x+damping*correction
                    candidate, trial_use, trial_accepted = measured(trial)
                    if trial_accepted or np.linalg.norm(candidate) < (1.-.001*damping)*norm:
                        x, values, use, accepted = trial, candidate, trial_use, trial_accepted
                        event['damping'] = damping
                        break
                else:
                    reason = 'плотная невязка не уменьшилась'
                    break
                if accepted:
                    reason = 'подтверждено плотное равновесие'
                    break
    except DENSE['TestClockExpired']:
        reason = 'истёк срок корректирующей пробы'
        accepted = False
    field, factor = problem.TestDecode(x)
    distance = DENSE['TestSpatialDistance']
    forecast, _ = problem.TestDecode(problem.initial)
    forecast_length = distance(dense, forecast, problem.anchor)
    correction_length = distance(dense, field, forecast)
    correction_ratio = correction_length/forecast_length if forecast_length > 0. else None
    relative = None
    if problem.reference is not None:
        relative = distance(dense, field, problem.reference)/distance(dense, problem.anchor, problem.reference)
    if accepted and correction_length > 3.*forecast_length:
        accepted = False
        reason = 'поправка вышла за окрестность фазового прогноза'
    elapsed = perf_counter()-began
    if elapsed >= seconds:
        accepted = False
        reason = 'истёк срок корректирующей пробы'
    return dict(method=method, accepted=bool(accepted), reason=reason, factor=float(factor), initial_use=initial_use,
                reference_factor=problem.reference_factor, spatial_error=relative, correction_ratio=correction_ratio,
                dense_calls=dense.calls-before_dense, sparse_calls=sparse.calls-before_sparse,
                seconds=elapsed, condition=condition, steps=events, use=use), field


def TestInputHistory(path_key):
    archive_name, folder = HISTORIES[path_key]
    with ZipFile(FIXTURES/archive_name) as archive:
        return WEAK['TestArchivedHistory'](archive, folder)


def TestSystems(path_key, work):
    """Готовит две квадратуры в одном базисе с общими материальными ограничениями на контуре."""
    base, operators, dense_model, material, screens = CUBATURE['TestInputModels'](work, screen_orders=(8,))
    kernel = DENSE['TestKernel'](work, material)
    boundary = base['points'][:base['concrete'], :3]
    boundary = boundary[boundary[:, 2] == 0.]
    dense_model, sparse_model = (
        WEAK['TestModel'](base, operators, np.vstack((model['points'][:model['concrete'], :3], boundary)))
        for model in (dense_model, screens[0][1])
    )
    reference = DENSE['TestRingEquations'](dense_model, material, kernel, path_key)
    sparse = DENSE['TestRingEquations'](sparse_model, material, kernel, path_key)
    return reference, sparse, material, len(boundary)


def TestOpenSees(path_key, model, history, curve, material):
    applied, scales, tolerance = WEAK['LOADS'](curve, model, path_key)
    residual, forces, _, _ = WEAK['TestWeakHistory'](model, history, applied, material)
    return WEAK['TestStatistics'](residual, forces, applied, scales, tolerance)['all']


def TestBench(path_key, samples, output, seconds, methods):
    """На каждом опыте использует одни принятые состояния и проверяет новый результат в OpenSees."""
    fields, path = TestInputHistory(path_key)
    assert 3 <= min(samples) <= max(samples) <= len(fields)
    comparisons = []
    steps = []
    prefix_use = 0.
    prefix_length = 0
    with TemporaryDirectory(dir=output.parent) as temp:
        reference, sparse, material, boundary_count = TestSystems(path_key, Path(temp))
        for sample in sorted(set(samples)):
            index = sample-1
            prefix_use = max(prefix_use, DENSE['TestSeed'](reference, fields[prefix_length:index], path[prefix_length:index]))
            for field, (fraction, factor) in zip(fields[prefix_length:index], path[prefix_length:index], strict=True):
                # Подтверждённое плотное поле восстанавливает материал дешёвого оператора.
                sparse.Probe(field, sparse.Target(factor, fraction), replay_material=True)
            prefix_length = index
            try:
                problem = TestPhaseEquations(reference, fields, path, index)
            except ValueError as error:
                comparisons.append(dict(state=sample, reason=str(error)))
                continue
            for method in methods:
                evidence, solved = TestSolve(problem, sparse, method, seconds)
                evidence['state'] = sample
                if evidence['accepted'] and method in ('Adaptive','GMRES'):
                    history = np.vstack((fields[:index], solved))
                    curve = np.vstack((path[:index], [1., evidence['factor']]))
                    stats = TestOpenSees(path_key, reference.model, history, curve, material)
                    evidence['opensees'] = dict(first=stats['first'], maximum=stats['maximum'], last=stats['values'][-1])
                    steps.append(np.r_[sample,METHODS.index(method),evidence['factor'],solved])
                comparisons.append(evidence)
                print(sample, method, evidence['accepted'], evidence['dense_calls'], round(evidence['seconds'],2),
                      evidence.get('opensees'), evidence['reason'], flush=True)
                output.write_text(json.dumps(dict(path=path_key, sparse_points=sparse.concrete-boundary_count,
                                                  dense_points=reference.concrete-boundary_count, boundary_points=boundary_count,
                                                  prefix_use=prefix_use, comparisons=comparisons),
                                             ensure_ascii=False,indent=2)+'\n','utf-8')
        # Сохранённые поля служат для отдельного повторного интегрирования.
        np.save(output.with_suffix('.npy'), np.array(steps))


def TestAdvance(path_key, prefix, count, output, seconds, resume, phase_solver=TestSolve, growth=1.):
    """Продолжает подтверждённый префикс собственными полями без использования его будущих состояний."""
    if resume is None:
        fields, path = TestInputHistory(path_key)
        assert 3 <= prefix <= len(fields)
        fields, path = fields[:prefix], path[:prefix]
    else:
        fields, path = CUBATURE['TRACE']['test_history'](resume)
        prior = json.loads((resume/'Advance.json').read_bytes())
        assert prior['path'] == path_key and prior['states'] == len(fields)
        assert prior['dense_points'] == 16384 and prior['opensees']['first'] is None
        prefix = len(fields)
    assert path[-1, 0] == 1.
    events = []
    with TemporaryDirectory(dir=output) as temp:
        reference, sparse, material, boundary_count = TestSystems(path_key, Path(temp))
        prefix_use = DENSE['TestSeed'](reference, fields, path)
        for field, (fraction, factor) in zip(fields, path, strict=True):
            sparse.Probe(field, sparse.Target(factor, fraction), replay_material=True)
        correction_end = perf_counter()+seconds
        last_step = None
        for _ in range(count):
            earlier, previous, current = path[-3:, 1]
            if current == 0. and previous > 0.:
                break
            descending = np.all(path[-3:, 0] == 1.) and earlier > previous > current > 0.
            close_origin = descending and current <= previous-current
            easy = (last_step is not None and last_step['fraction_of_last_step'] >= 1.
                    and len(last_step['steps']) <= 1 and last_step['correction_ratio'] <= .25)
            trials = (1., .5, .25)
            if close_origin:
                trials = (0., *trials)
            elif descending and easy and growth > 1.:
                trials = (growth, *trials)
            for fraction in trials:
                problem = TestPhaseEquations(reference, fields, path, len(fields),
                                             advance_fraction=fraction, fixed_origin=(fraction == 0.))
                evidence, solved = phase_solver(problem, sparse, 'Adaptive', correction_end-perf_counter())
                if fraction == 0. and evidence['accepted'] and evidence['correction_ratio'] > .25:
                    evidence.update(accepted=False, reason='поправка нуля вышла за четверть длины секущего прогноза')
                evidence.update(state=len(fields)+1, fraction_of_last_step=fraction)
                events.append(evidence)
                print(evidence['state'], fraction, evidence['accepted'], evidence['factor'],
                      evidence['dense_calls'], flush=True)
                if evidence['accepted'] or perf_counter() >= correction_end:
                    break
            if not evidence['accepted']:
                break
            target = reference.Target(evidence['factor'])
            reference.Probe(solved, target, accept=True)
            sparse.Probe(solved, target, replay_material=True)
            fields = np.vstack((fields, solved))
            path = np.vstack((path, [1., evidence['factor']]))
            last_step = evidence
            if evidence['factor'] == 0.:
                break
        DENSE['TestSaveHistory'](output, fields, path)
        stats = TestOpenSees(path_key, reference.model, fields, path, material)
        summary = dict(path=path_key, start=prefix, states=len(fields), attempts=events, prefix_use=prefix_use,
                       sparse_points=sparse.concrete-boundary_count, dense_points=reference.concrete-boundary_count,
                       boundary_points=boundary_count, opensees=stats)
    (output/'Advance.json').write_text(json.dumps(summary, ensure_ascii=False, indent=2)+'\n','utf-8')
    print('OpenSees', summary['states'], stats['maximum'], stats['first'], flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--path', choices=HISTORIES, required=True)
    selection = parser.add_mutually_exclusive_group(required=True)
    selection.add_argument('--states', type=int, nargs='+')
    selection.add_argument('--advance-prefix', type=int)
    selection.add_argument('--resume', type=Path, help='Подтверждённая папка предыдущего продолжения')
    parser.add_argument('--advance-steps', type=int, default=5)
    parser.add_argument('--output', type=Path, required=True)
    parser.add_argument('--seconds', default=100., type=float)
    parser.add_argument('--methods', choices=METHODS, nargs='+', default=METHODS)
    args = parser.parse_args()
    if args.states is not None:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        TestBench(args.path, args.states, args.output, args.seconds, args.methods)
    else:
        args.output.mkdir(parents=True, exist_ok=True)
        TestAdvance(args.path, args.advance_prefix, args.advance_steps, args.output, args.seconds, args.resume)
