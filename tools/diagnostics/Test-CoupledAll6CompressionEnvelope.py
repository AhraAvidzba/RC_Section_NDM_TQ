"""ДЛЯ ТЕСТОВ. Проверяет продолжение тяжёлого All6 с ограничением сжатия во всех бетонных точках."""

import argparse
import json
from pathlib import Path
from runpy import run_path
from time import monotonic

import numpy as np
from scipy.optimize import linprog


TOOLS = Path(__file__).resolve().parent
REPLAY = run_path(str(TOOLS / 'Test-CoupledAll6Continuation.py'))
MINIMAX = REPLAY['MINIMAX']


class TestCompressionEnvelope:
    """Линеаризует текущую меру сжатия, оставляя необратимую историю неизменной во время пробы."""

    def __init__(self, model, chart):
        self.model = model
        self.operator = model.kernel.D @ model.op[:, :model.nc]
        self.projection = self.operator @ chart

    def TestGradient(self, field):
        previous, effective, _ = self.model.state
        kernel = self.model.kernel
        count = self.model.nc
        stress = effective[:, :count] + self.operator @ field - previous[:, :count] @ kernel.D.T
        tensor = np.empty((*stress.shape[:-1], 3, 3))
        for component, (i, j) in enumerate(kernel.components):
            tensor[..., i, j] = tensor[..., j, i] = stress[..., component]
        values, vectors = np.linalg.eigh(tensor)
        compressed = np.minimum(values, 0.)
        deviator = compressed - compressed.mean(axis=-1, keepdims=True)
        equivalent = np.sqrt(1.5 * (deviator**2).sum(axis=-1, keepdims=True))
        derivative = kernel.alpha + np.divide(1.5 * deviator, equivalent, out=np.zeros_like(deviator), where=equivalent > 0.)
        derivative[..., -1] += 3.
        derivative *= (values < 0.) / ((1. - kernel.alpha) * kernel.E)
        spectral = np.stack([(1 if i == j else 2) * np.sum(derivative * vectors[..., i, :] * vectors[..., j, :], axis=-1)
                             for i, j in kernel.components], axis=-1)
        return (spectral[..., None, :] @ self.projection).squeeze(axis=-2)

    def TestDirectionalDerivative(self, field, chart):
        """Сверяет производную по каждой координате в каждой бетонной точке со срединной разностью."""
        step = 1.e-5
        read = self.model.TestRawCompression
        count = self.model.nc
        numerical = np.stack([(read(field + step * direction)[:, :count] - read(field - step * direction)[:, :count]) / (2. * step)
                              for direction in chart.T], axis=-1)
        analytical = self.TestGradient(field)
        error = float(np.max(abs(numerical - analytical)))
        reference = float(np.max(abs(numerical)))
        if not np.isfinite(error) or error > 1.e-4 * reference:
            raise ValueError(f'Производная сжатия не воспроизведена: {error:g} при масштабе {reference:g}.')
        return dict(error=error, reference=reference)


def TestCorrect(problem, envelope, anchor, base_load, incoming, metric, cap, deadline, *, arc_fraction=None,
                score_limit=.97, seed=None, backtrack_only=False, finite_cuts=False):
    """Подбирает поправку с допустимым продвижением и проверяет точный нелинейный отклик перед принятием."""
    model = problem.model
    radius = 1.
    incoming_length = float(np.sqrt(incoming @ metric @ incoming))
    axis = metric @ incoming / incoming_length**2
    forward_row = np.r_[axis @ problem.chart, 0.]
    minimum = .05
    arc_tolerance = 1.e-5
    field, load = (anchor.copy(), base_load) if seed is None else seed
    trials = []

    def evaluate(candidate, factor, advance):
        residual, info = problem.TestEvaluate(candidate, factor)
        if arc_fraction is not None:
            residual[-1] = (advance - arc_fraction) / arc_tolerance
            info['score'] = max(*info['force_ratios'], abs(residual[-1]))
        return residual, info

    for _ in range(120):
        if monotonic() >= deadline:
            break
        advance = axis @ (field - anchor)
        raw = model.TestRawCompression(field)[:, :model.nc]
        residual, info = evaluate(field, load, advance)
        if (info['score'] <= score_limit and 0. < load <= 100. and max(info['concrete'], info['steel']) <= 1.
                and raw.max() <= cap and advance + 1.e-10 >= minimum):
            return (field, load), trials
        matrix = problem.TestJacobian(field)
        if arc_fraction is not None:
            matrix[-1] = forward_row / arc_tolerance
        scale = np.maximum(1., np.max(abs(matrix), axis=0))
        scaled = matrix / scale
        balance_rows = np.c_[np.vstack((scaled, -scaled)), -np.ones(2 * len(residual))]
        constraints = np.vstack((balance_rows, np.r_[-forward_row / scale, 0.]))
        advance_gap = advance - minimum
        if abs(advance_gap) < 1.e-10:
            advance_gap = 0.
        limits = np.r_[-residual, residual, advance_gap]
        # Ограничиваем физические координаты поля. Четыре реакции связей и множитель остаются свободными.
        widths = np.r_[np.full(52, radius), np.full(5, np.inf)] * scale
        bounds = [(-width, width) for width in widths] + [(0., None)]
        selected = np.zeros(raw.size, dtype=bool)
        if not backtrack_only:
            stress_gradient = model.kernel.E * envelope.TestGradient(field).reshape(raw.size, -1) / scale[:-1]
            extra = np.c_[stress_gradient, np.zeros((raw.size, 2))]
            gaps = model.kernel.E * (cap - raw.ravel())
            if not finite_cuts:
                constraints = np.vstack((constraints, extra))
                limits = np.r_[limits, gaps]
        for cut in range(9):
            optimum = linprog(np.r_[np.zeros(matrix.shape[1]), 1.], A_ub=constraints, b_ub=limits,
                              bounds=bounds, method='highs', options={'time_limit': max(.01, deadline - monotonic())})
            if not optimum.success or not finite_cuts:
                break
            violation = extra @ optimum.x - gaps
            worst = int(np.argmax(violation))
            if violation[worst] <= 1.e-7 or selected[worst] or cut == 8 or monotonic() >= deadline:
                break
            constraints = np.vstack((constraints, extra[worst]))
            limits = np.r_[limits, gaps[worst]]
            selected[worst] = True
        record = dict(radius=radius, score=info['score'], projection=float(advance), status=int(optimum.status),
                      compression=float(raw.max()), cap=cap, generated_planes=np.flatnonzero(selected).tolist())
        trials.append(record)
        if not optimum.success:
            break
        change = optimum.x[:-1] / scale
        movement = problem.chart @ change[:-1]
        if not backtrack_only:
            linear_use = raw.ravel() + (stress_gradient @ optimum.x[:56]) / model.kernel.E
            record['active_points'] = np.flatnonzero(cap - linear_use <= 1.e-9).tolist()
            if finite_cuts and violation[worst] > 1.e-7:
                radius *= .3
                if radius < 1.e-5:
                    break
                continue
        record['compression_rejections'] = 0
        previous = float(max(abs(residual)))
        expected = previous - optimum.x[-1]
        for attempt in range(7):
            fraction = 2.**(-attempt)
            candidate = field + fraction * movement
            update = candidate - anchor
            new_load = load + fraction * change[-1]
            new_advance = axis @ update
            if not (0. < new_load <= 100. and new_advance + 1.e-10 >= minimum and update @ metric @ update <= 9. * incoming_length**2):
                continue
            if model.TestRawCompression(candidate)[:, :model.nc].max() > cap:
                record['compression_rejections'] += 1
                continue
            new_residual, new_info = evaluate(candidate, new_load, new_advance)
            actual = float(max(abs(new_residual)))
            if new_info['steel'] <= 1. and actual < previous - 1.e-6 * max(previous, 1.):
                field, load = candidate, new_load
                gain = (previous - actual) / max(fraction * expected, 1.e-14)
                radius = min(8., radius * (1.7 if gain > .65 and attempt == 0 else .8))
                record.update(new_score=new_info['score'], fraction=fraction, new_projection=float(new_advance))
                break
        else:
            radius *= .3
            if radius < 1.e-5:
                break
    return None, trials


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('cold', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--seconds', type=float, default=45.)
    parser.add_argument('--control', choices=('material', 'arc'), default='material')
    envelope_options = parser.add_mutually_exclusive_group()
    envelope_options.add_argument('--backtrack-only', action='store_true', help='Контрольный вариант без линеаризации границы сжатия.')
    envelope_options.add_argument('--finite-cuts', action='store_true', help='Добавляет только нарушенные плоскости, сохраняя проверку всех точек.')
    parser.add_argument('--feasible-seed', action='store_true', help='Начинает с допустимого прогноза по входящей секущей для прямого симплекс-метода VBA.')
    args = parser.parse_args()
    if not 0. < args.seconds <= 240.:
        parser.error('Продолжительность проверки должна быть больше нуля и не более 240 с.')
    model = REPLAY['prepare'](args.output, args.cold, REPLAY['ARCHIVE'])
    prefix = len(model.fields)
    model.TestReset(prefix)
    strains = MINIMAX['CORNER']['TestMetric'](model)
    basis = MINIMAX['CORNER']['TestEquilibriumTangent'](model, strains).basis
    metric = strains.T @ strains
    metric[56:, :] = 0.
    metric[:, 56:] = 0.
    started = monotonic()
    deadline = started + args.seconds
    trials = []
    step = .00010
    arc_fraction = .45
    gradient_audit = None
    for _ in range(14):
        if monotonic() >= deadline:
            break
        anchor, incoming = model.fields[-1], model.fields[-1] - model.fields[-2]
        factor = float(model.trace[-1, 1])
        raw = model.TestRawCompression(anchor)[:, :model.nc]
        point = np.unravel_index(raw.argmax(), raw.shape)
        limit = model.compression_limit
        target = min(raw[point] + step, .9999 * limit)
        if args.control == 'material' and target <= raw[point]:
            break
        problem = MINIMAX['TestMinimax'](model, basis, anchor, factor, target, step, point)
        envelope = TestCompressionEnvelope(model, problem.chart)
        if gradient_audit is None:
            gradient_audit = envelope.TestDirectionalDerivative(anchor, problem.chart)
        # Допуск управления одной точкой совместим с ограничением на максимум по всему сечению.
        cap = min(target + 1.e-7, limit) if args.control == 'material' else limit
        arc = arc_fraction if args.control == 'arc' else None
        seed = None
        if args.feasible_seed:
            seed = (anchor + .05 * incoming, factor + .05 * (factor - float(model.trace[-2, 1])))
        trial_deadline = min(deadline, monotonic() + 10.)
        if seed is not None and model.TestRawCompression(seed[0])[:, :model.nc].max() > cap:
            solution, iterations = None, []
        else:
            solution, iterations = TestCorrect(problem, envelope, anchor, factor, incoming, metric, cap, trial_deadline,
                                                arc_fraction=arc, backtrack_only=args.backtrack_only, finite_cuts=args.finite_cuts, seed=seed)
        trial = dict(target=float(target), step=step, arc=arc, accepted=solution is not None, iterations=iterations)
        trials.append(trial)
        if solution is None:
            step *= .5
            arc_fraction *= .5
            if step < 3.125e-6 or (arc is not None and arc_fraction < .05):
                break
            continue
        field, load = solution
        _, errors, allowance, concrete, steel, _ = model.TestEvaluate(field, load)
        terminal = None
        if concrete >= .99:
            prior = dict(factor=factor, compression_use=float(model.state[2][1, :, :model.nc].max() / limit))
            if concrete > prior['compression_use']:
                terminal = MINIMAX['TestTerminalSensitivity'](model, field, load, concrete, prior, .02, componentwise=True)
                if not terminal['local_accuracy_passed'] and monotonic() < deadline:
                    refined, refinement = TestCorrect(problem, envelope, anchor, factor, incoming, metric, cap,
                                                      min(deadline, monotonic() + 10.), arc_fraction=arc,
                                                      score_limit=.12, seed=(field, load), backtrack_only=args.backtrack_only,
                                                      finite_cuts=args.finite_cuts)
                    trial['refinement'] = refinement
                    if refined is not None:
                        field, load = refined
                        _, errors, allowance, concrete, steel, _ = model.TestEvaluate(field, load)
                        terminal = MINIMAX['TestTerminalSensitivity'](model, field, load, concrete, prior, .02, componentwise=True)
        advance = float((field - anchor) @ metric @ incoming / np.sqrt(incoming @ metric @ incoming))
        ratio = float(max(errors) / allowance)
        assert advance > 0. and ratio <= 1. and max(concrete, steel) <= 1.
        trial.update(lambda_value=load, concrete=concrete, steel=steel, ratio=ratio, advance=advance, terminal=terminal)
        model.fields = np.vstack((model.fields, field))
        model.trace = np.vstack((model.trace, [1., load]))
        model.TestResponse(field, True)
        if terminal and terminal['local_accuracy_passed']:
            break
        step = min(1.5e-4, 1.5 * step)
        arc_fraction = min(.9, 1.5 * arc_fraction)
    elapsed = monotonic() - started
    np.savez_compressed(args.output / 'Accepted.npz', fields=model.fields, trace=model.trace)
    proof = dict(prefix=prefix, accepted=len(model.fields) - prefix, seconds=elapsed, control=args.control,
                 backtrack_only=args.backtrack_only, finite_cuts=args.finite_cuts, feasible_seed=args.feasible_seed,
                 gradient=gradient_audit, trials=trials)
    report = args.output / 'Proof.json'
    report.write_text(json.dumps(proof, indent=2, allow_nan=False) + '\n', 'utf-8')
    if len(model.fields) > prefix:
        verify = run_path(str(TOOLS / 'Test-CoupledASDPostPeakHistory.py'))['verify_sequence']
        proof['independent'] = verify(model, model.fields, model.trace, .02, prefix, args.output, componentwise_terminal=True)
        report.write_text(json.dumps(proof, indent=2, allow_nan=False) + '\n', 'utf-8')
    print(json.dumps({key: value for key, value in proof.items() if key != 'trials'}), flush=True)


if __name__ == '__main__':
    main()
