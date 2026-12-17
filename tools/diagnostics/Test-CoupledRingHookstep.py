"""ДЛЯ ТЕСТОВ. Испытывает поправку Крылова внутри доверительной области деформаций."""

import argparse
from functools import partial
from pathlib import Path
from runpy import run_path
from time import perf_counter

import numpy as np
from scipy.linalg import lu_solve


HERE = Path(__file__).resolve().parent
EXPERIMENT = run_path(str(HERE/'Test-CoupledRingInexactNewton.py'))
DENSE = EXPERIMENT['DENSE']


def TestMetric(problem, sparse, forecast_length):
    """Готовит тензорную метрику приращения в масштабированных координатах корректора."""
    weight = sparse.weight/(3.*sparse.weight.sum())
    tensor = np.sqrt(weight[:, None]*np.array([1., 1., 1., .5, .5, .5])[None, :])
    operator = sparse.stations[..., :56]*problem.dense.scale[None,None,None,:56]
    samples = (operator*tensor[None,:,:,None]).reshape(-1,56)/forecast_length
    size = len(problem.initial)
    metric = np.zeros((size,size))
    metric[:56,:56] = samples.T@samples
    # Множители связей не входят в норму деформаций. Малый вес нужен для обращения метрики в подпространстве.
    metric[56:60,56:60] = np.eye(4)*1.e-10
    if not problem.zero:
        step = max(abs(problem.initial[-1]), 1.)
        metric[-1,-1] = 1./(step*step)
    return metric


def TestArnoldi(residual, x, at_x, factors, limit):
    """Сохраняет правопредобусловленные направления и их плотные образы."""
    vectors = [-at_x/np.linalg.norm(at_x)]
    directions, images = [], []
    for _ in range(limit):
        direction = lu_solve(factors, vectors[-1])
        image = EXPERIMENT['TestDifference'](residual, x, at_x, direction)
        if not np.isfinite(image).all():
            raise ArithmeticError('Недопустимый образ плотной касательной.')
        directions.append(direction)
        images.append(image)
        basis = np.column_stack(vectors)
        remainder = image-basis@(basis.T@image)
        remainder -= basis@(basis.T@remainder)
        length = np.linalg.norm(remainder)
        if length <= 1.e-10*np.linalg.norm(image):
            break
        vectors.append(remainder/length)
    return np.column_stack(directions), np.column_stack(images)


class TestConstrainedStep:
    """Минимизирует линейную невязку при заданном радиусе в физической метрике."""

    def __init__(self, directions, images, metric, at_x):
        gram = directions.T@metric@directions
        values, axes = np.linalg.eigh(.5*(gram+gram.T))
        keep = values > 1.e-12*values[-1]
        assert np.any(keep)
        basis = axes[:,keep]/np.sqrt(values[keep])
        self.directions = directions@basis
        self.images = images@basis
        left, singular, right = np.linalg.svd(self.images, full_matrices=False)
        self.coefficient = left.T@at_x
        self.singular = singular
        self.right = right

    def TestRead(self, radius):
        """Находит множитель ограничения бисекцией в уже построенном подпространстве."""
        sig = self.singular
        keep = sig > 1.e-12*sig[0]
        raw = np.divide(-self.coefficient, sig, out=np.zeros_like(sig), where=keep)
        if np.linalg.norm(raw) > radius:
            linear = -sig*self.coefficient
            lower, upper = 0., np.linalg.norm(linear)/radius
            for _ in range(42):
                middle = .5*(lower+upper)
                raw = linear/(sig*sig+middle)
                if np.linalg.norm(raw) > radius:
                    lower = middle
                else:
                    upper = middle
            raw = linear/(sig*sig+upper)
        scaled = self.right.T@raw
        return self.directions@scaled, self.images@scaled, float(np.linalg.norm(scaled))


def TestSolveHook(problem, sparse, _method, seconds, *, krylov_limit=12):
    """Принимает только плотное равновесие, меняя радиус по измеренному снижению невязки."""
    dense = problem.dense
    before_dense, before_sparse = dense.calls, sparse.calls
    began = perf_counter()
    x = problem.initial.copy()
    accepted = False
    use = None
    steps = []
    reason = 'исчерпан лимит внешних поправок'
    forecast, _ = problem.TestDecode(x)
    distance = DENSE['TestSpatialDistance']
    forecast_length = distance(dense, forecast, problem.anchor)
    metric = TestMetric(problem, sparse, forecast_length)
    radius = 1.

    def measured(coordinates):
        if perf_counter()-began >= seconds:
            raise DENSE['TestClockExpired']()
        return problem.TestEvaluate(dense, coordinates)

    def residual(coordinates):
        return measured(coordinates)[0]

    try:
        values, use, accepted = measured(x)
        if accepted:
            reason = 'секущий прогноз прошёл плотную проверку'
        else:
            factors, _ = EXPERIMENT['TestFactorization'](problem, sparse, x)
            for _ in range(18):
                norm = np.linalg.norm(values)
                directions, images = TestArnoldi(residual, x, values, factors, krylov_limit)
                model = TestConstrainedStep(directions, images, metric, values)
                event = dict(norm=float(norm), vectors=directions.shape[1], trial=[])
                steps.append(event)
                for _ in range(8):
                    delta, change, measure = model.TestRead(radius)
                    expected = norm-np.linalg.norm(values+change)
                    if expected <= 1.e-12*norm:
                        reason = 'касательная не даёт измеримого снижения'
                        break
                    candidate, trial_use, trial_accepted = measured(x+delta)
                    actual = norm-np.linalg.norm(candidate)
                    ratio = actual/expected
                    event['trial'].append(dict(radius=radius, step=measure, ratio=float(ratio),
                                               weak_use=trial_use['weak'], force_use=trial_use['forces']))
                    if trial_accepted or ratio >= .1:
                        x, values, use, accepted = x+delta, candidate, trial_use, trial_accepted
                        if ratio >= .75 and measure >= .9*radius:
                            radius = min(3., 1.5*radius)
                        elif ratio < .25:
                            radius *= .5
                        break
                    radius *= .5
                else:
                    reason = 'плотная невязка не уменьшилась в доверительной области'
                    break
                if expected <= 1.e-12*norm:
                    break
                if accepted:
                    reason = 'подтверждено плотное равновесие'
                    break
    except DENSE['TestClockExpired']:
        reason = 'истёк срок корректирующей пробы'
        accepted = False
    field, factor = problem.TestDecode(x)
    correction = distance(dense, field, forecast)/forecast_length
    elapsed = perf_counter()-began
    if accepted and correction > 3.:
        accepted = False
        reason = 'поправка вышла за окрестность фазового прогноза'
    if elapsed >= seconds:
        accepted = False
        reason = 'истёк срок корректирующей пробы'
    return dict(method='Hook', accepted=bool(accepted), reason=reason, factor=float(factor),
                correction_ratio=correction, dense_calls=dense.calls-before_dense,
                sparse_calls=sparse.calls-before_sparse, seconds=elapsed, krylov_limit=krylov_limit,
                steps=steps, use=use), field


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--path', choices=EXPERIMENT['HISTORIES'], required=True)
    start = parser.add_mutually_exclusive_group(required=True)
    start.add_argument('--resume', type=Path)
    start.add_argument('--advance-prefix', type=int)
    parser.add_argument('--advance-steps', type=int, default=5)
    parser.add_argument('--seconds', default=100., type=float)
    parser.add_argument('--output', type=Path, required=True)
    parser.add_argument('--krylov-limit', type=int, default=12)
    parser.add_argument('--growth', type=float, default=1.)
    args = parser.parse_args()
    if not 2 <= args.krylov_limit <= 30:
        parser.error('Число векторов Крылова должно быть от 2 до 30.')
    if not 1. <= args.growth <= 2.:
        parser.error('Множитель роста шага должен быть от 1 до 2.')
    args.output.mkdir(parents=True, exist_ok=True)
    solver = partial(TestSolveHook, krylov_limit=args.krylov_limit)
    EXPERIMENT['TestAdvance'](args.path, args.advance_prefix, args.advance_steps, args.output, args.seconds,
                              args.resume, solver, growth=args.growth)
