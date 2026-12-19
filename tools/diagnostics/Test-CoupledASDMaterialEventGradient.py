"""ДЛЯ ТЕСТОВ. Сравнивает касательные у материального предела и проверяет поправку сопряжённой оценки."""

import argparse
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np
from scipy.linalg import null_space
from scipy.optimize import NonlinearConstraint, linprog, minimize


WARM = run_path(str(Path(__file__).with_name('Test-CoupledASDWarmMetricPhase.py')))
PAIR, GUIDE, NATIVE, CASE = (WARM[key] for key in ('PAIR', 'GUIDE', 'NATIVE', 'CASE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardMaterialEventGradient20261219.zip')
INDICES = (85, 86, 87, 88)
MODES = 24
ABSOLUTE = .0001


class Event:
    """Локальные уравнения на одной истории и для одного определяющего бетонного узла."""

    def __init__(self, engine, model, field):
        self.engine = engine
        self.model = model
        self.size = model.size
        self.n = model.n
        self.weak = model.s.physical
        self.scale = model.dense.kernel.E * model.dense.limit / model.b.tol
        self.floor = ABSOLUTE / model.b.tol
        self.row = np.eye(self.size)[self.n]
        self.index = int(model.evaluate(field)[-1].argmax())
        self.station, self.point = divmod(self.index, model.s.nc)
        self.prior, _ = self.measure(model.dense.state[0])
        self.aim, _ = self.measure(model.evaluate(field)[3])

    def measure(self, strain):
        """Читает текущую, а не накопленную координату выбранного узла."""
        values, gradients = self.engine['K']['compression_drive'](self.model.dense, strain,
                                                                 np.array([self.index]), True)
        gradient = np.zeros(self.size)
        gradient[:self.n] = gradients[0] @ self.model.strain_basis[self.station, self.point]
        return float(values[0]), gradient

    def system(self, field):
        data = self.model.evaluate(field)
        value, gradient = self.measure(data[3])
        jacobian = self.model.mechanical_jacobian(field)
        matrix = np.vstack((jacobian[:self.weak], gradient * self.scale))
        residual = np.r_[data[4][:self.weak], (value - self.aim) * self.scale]
        return data, matrix, residual, jacobian

    def objective(self, field, include_adjoint_gradient):
        """Возвращает оценку и производную, включая изменение касательной матрицы."""
        data, matrix, residual, _ = self.system(field)
        value = self.aim + residual[-1] / self.scale
        if value <= self.prior + 1.e-10 or data[1] <= 0.:
            return 1.e8, -self.measure(data[3])[1]
        dual = np.linalg.solve(matrix.T, self.row)
        terms = np.maximum(abs(residual), self.floor)
        gradient = matrix.T @ (abs(dual) * np.sign(residual) * (abs(residual) > self.floor))
        if include_adjoint_gradient:
            direction = np.linalg.solve(matrix, np.sign(dual) * terms)
            distance = np.linalg.norm(direction[:self.n])
            if distance > 0.:
                step = 1.e-5
                perturbation = np.zeros(self.size)
                perturbation[:self.n] = direction[:self.n] * step / distance
                plus = self.system(field + perturbation)[1]
                minus = self.system(field - perturbation)[1]
                gradient -= (plus - minus).T @ dual * (distance / (2. * step))
        diff = data[1] - self.model.b.factor
        gap = value - self.prior
        remainder = (1. - value) * abs(diff) / gap
        gradient += self.row * (1. - value) * np.sign(diff) / gap
        gradient -= matrix[-1] * (1. - self.prior) * abs(diff) / (self.scale * gap**2)
        total = abs(dual) @ terms + remainder
        return float(total / data[1]), (gradient - self.row * total / data[1]) / data[1]

    def read(self, field, width):
        """Независимо проверяет точку, область шага и тот же критерий подтверждения."""
        state = self.engine['A']['inspect'](self.model, field)
        score = self.engine['assess'](self.model, field, self.index, self.aim)
        assert state['point'] == self.index + 1 and state['factor'] > 0.
        assert max(*state['equilibrium'].values(), state['concrete'], state['longitudinal'], state['hoop']) <= 1.
        assert .99 <= score['use'] <= 1. and score['use'] > score['prior']
        assert abs(score['use'] - self.aim) * self.scale <= self.floor
        assert state['length'] <= 2. * width
        assert state['length'] * state['cosine'] >= .5 * max(state['length'], width)
        return dict(state=state, score=score)


def compare_coordinates(event, field):
    """Разделяет чувствительность равновесия и эффект замены одной управляющей строки."""
    model = event.model
    _, material, residual, _ = event.system(field)
    phase = np.zeros(event.size)
    phase[:event.n] = model.b.axis * model.dense.kernel.E * model.b.last_length / model.b.tol
    spatial = np.vstack((material[:-1], phase))
    unit = np.eye(event.size)[-1]
    tangent = np.linalg.solve(spatial, unit)
    spatial_dual = np.linalg.solve(spatial.T, event.row)
    material_dual = np.linalg.solve(material.T, event.row)
    projection = material[-1] @ tangent
    transfer = np.linalg.solve(spatial.T, material[-1])
    rebuilt = spatial_dual - tangent[event.n] / projection * transfer
    rebuilt[-1] = tangent[event.n] / projection
    np.testing.assert_allclose(material_dual, rebuilt, rtol=2.e-6, atol=1.e-9)
    terms = np.maximum(abs(residual), event.floor)
    return dict(projection=float(projection),
                spatial_condition=float(np.linalg.cond(spatial)), material_condition=float(np.linalg.cond(material)),
                spatial_error=float(abs(spatial_dual) @ terms), material_error=float(abs(material_dual) @ terms),
                spatial_floor=float(sum(abs(spatial_dual)) * event.floor),
                material_floor=float(sum(abs(material_dual)) * event.floor))


def improve(event, seed, width, with_gradient, origin=None):
    """Испытывает при одном ограничении шага две производные той же оценки нагрузки."""
    _, matrix, _, jacobian = event.system(seed)
    radius = .15 * width
    origin = seed if origin is None else origin
    # Реакции и множитель нормируются по столбцам силовой системы. Поле уже выражено в тензорной метрике.
    norms = np.linalg.norm(jacobian, axis=0)
    scale = np.median(norms[:event.n]) / np.maximum(norms, np.finfo(float).tiny)
    scale[:event.n] = 1.
    _, _, directions = np.linalg.svd(matrix * scale[None, :], full_matrices=False)
    basis = radius * (scale[:, None] * directions[-MODES:].T)
    admitted = [dict(coordinates=seed.tolist(), **event.read(seed, width))]

    def field(step):
        return seed + basis @ step

    def loss(step):
        value, gradient = event.objective(field(step), with_gradient)
        return value, gradient @ basis

    def constraints(step, derivative=False):
        point = field(step)
        data, matrix, _, jacobian = event.system(point)
        delta = (point[:event.n] - origin[:event.n]) / radius
        if derivative:
            return np.vstack((jacobian @ basis, matrix[-1] @ basis / event.floor,
                              2. * delta @ basis[:event.n] / radius))
        value, _ = event.measure(data[3])
        return np.r_[data[4], (value - event.aim) * event.scale / event.floor, delta @ delta]

    def record(step):
        point = field(step)
        try:
            result = event.read(point, width)
        except (AssertionError, np.linalg.LinAlgError):
            return
        if result['score']['ratio'] < admitted[-1]['score']['ratio']:
            admitted.append(dict(coordinates=point.tolist(), **result))
        if result['score']['ratio'] <= .02:
            raise StopIteration

    zero = np.zeros(MODES)
    cap = .99 * event.engine['A']['OPS']['tolerance'](event.model.evaluate(seed)[2], event.model.s) / event.model.b.tol
    balance_count = len(event.model.evaluate(seed)[4])
    bounds = NonlinearConstraint(constraints, np.r_[np.full(balance_count, -cap), -.95, 0.],
                                 np.r_[np.full(balance_count, cap), .95, 1.],
                                 jac=lambda step: constraints(step, True))
    try:
        result = minimize(loss, zero, jac=True, method='SLSQP', bounds=[(-.8, .8)] * MODES,
                          constraints=[bounds], callback=record, options={'maxiter': 65, 'ftol': 1.e-7})
        record(result.x)
    except StopIteration:
        pass
    return admitted[-1]


def switch_at_event(event, seed, width):
    """Испытывает соседние ветви закона сжатия при прежнем множителе и цели."""
    model = event.model
    radius = .15 * width
    material = model.dense
    atoms = np.flatnonzero(np.tile(np.asarray(model.s.points)[:model.s.nc, 2] > 0., 3))
    atoms = atoms[atoms != event.index]
    stations, points = np.divmod(atoms, model.s.nc)
    previous = material.state[2][1, stations, points] / material.limit
    start = seed.copy()
    best = dict(coordinates=seed.tolist(), **event.read(seed, width))
    switches = []
    for _ in range(3):
        data, matrix, _, jacobian = event.system(start)
        scale = np.ones(event.size)
        scales = np.linalg.norm(jacobian, axis=0)
        scale[event.n + 1:] = np.median(scales[:event.n]) / scales[event.n + 1:]
        axes = scale[:, None] * null_space(np.vstack((matrix[-1], event.row)) * scale[None, :])
        _, _, vectors = np.linalg.svd(matrix[:-1] @ axes, full_matrices=False)
        directions = axes @ vectors[-MODES:].T
        values, gradients = event.engine['K']['compression_drive'](material, data[3], atoms, True)
        local = np.einsum('pi,pij->pj', gradients, model.strain_basis[stations, points])
        projected = local @ directions[:event.n]
        gaps = values - previous
        move = (-gaps / np.maximum(np.sum(projected**2, axis=1), 1.e-30))[:, None] * (projected @ directions.T)
        distance = np.linalg.norm(move[:, :event.n], axis=1)
        rank = np.argsort(distance)
        selected = None
        for i in rank[(0. < distance[rank]) & (distance[rank] <= radius)][:48]:
            for share in (1.1, 1.5):
                candidate = start + share * move[i]
                strain = model.evaluate(candidate)[3]
                value, gradient = event.measure(strain)
                # Восстанавливаем целевую деформацию вдоль её градиента при фиксированной нагрузке.
                if gradient @ gradient > 0.:
                    candidate += (event.aim - value) * gradient / (gradient @ gradient)
                if np.linalg.norm(candidate[:event.n] - seed[:event.n]) > radius:
                    continue
                strain = model.evaluate(candidate)[3]
                after, = event.engine['K']['compression_drive'](material, strain, atoms[i:i+1])
                if (after - previous[i]) * gaps[i] >= 0.:
                    continue
                try:
                    checked = event.read(candidate, width)
                except (AssertionError, np.linalg.LinAlgError):
                    continue
                if checked['score']['ratio'] < best['score']['ratio']:
                    best = dict(coordinates=candidate.tolist(), **checked)
                    selected = candidate
                    switches.append(dict(atom=int(atoms[i]), ratio=checked['score']['ratio'],
                                         before=float(gaps[i]), after=float(after - previous[i])))
                    if checked['score']['ratio'] <= .02:
                        break
            if best['score']['ratio'] <= .02:
                break
        if selected is None or best['score']['ratio'] <= .02:
            break
        start = selected
    return dict(best, switches=switches)


def balance_fixed_field(event, field, width):
    """Минимизирует оценку при неизменных деформациях, меняя только λ и реакции."""
    data, matrix, residual, jacobian = event.system(field)
    initial = dict(coordinates=field.tolist(), **event.read(field, width))
    dual = np.linalg.solve(matrix.T, event.row)
    derivative = jacobian[:, event.n:]
    controls = derivative.shape[1]
    count = len(data[4])
    terms = event.weak
    cap = .99 * event.engine['A']['OPS']['tolerance'](data[2], event.model.s) / event.model.b.tol
    balance = np.column_stack((np.vstack((derivative, -derivative)), np.zeros((2 * count, terms + 1))))
    magnitude = np.column_stack((np.vstack((derivative[:terms], -derivative[:terms])),
                                 -np.tile(np.eye(terms), (2, 1)), np.zeros(2 * terms)))
    remainder = np.zeros((2, controls + terms + 1))
    remainder[:, 0] = [1., -1.]
    remainder[:, -1] = -1.
    previous_delta = data[1] - event.model.b.factor
    rhs = np.r_[cap-data[4], cap+data[4], -residual[:terms], residual[:terms], -previous_delta, previous_delta]
    current_measure, _ = event.measure(data[3])
    coefficient = (1. - current_measure) / (current_measure - event.prior)
    weights = np.r_[np.zeros(controls), abs(dual[:terms]), coefficient]
    extent = 1.8 * width
    bounds = [(-extent, extent)] + [(None, None)] * (controls - 1) + [(event.floor, cap)] * terms + [(0., None)]
    solved = linprog(weights, A_ub=np.vstack((balance, magnitude, remainder)), b_ub=rhs,
                     bounds=bounds, method='highs')
    if not solved.success:
        return initial
    candidate = field.copy()
    candidate[event.n:] += solved.x[:controls]
    checked = event.read(candidate, width)
    if checked['score']['ratio'] >= initial['score']['ratio']:
        return initial
    return dict(coordinates=candidate.tolist(), **checked)


def setup(engine, case, reference, field_list, index):
    _, *inputs = engine['A']['PAIR']['load_states'](case, reference, index - 1)
    model = engine['T']['model'](inputs)
    seed = model.coordinates(field_list[index - 1, 2:], field_list[index - 1, 1])
    return Event(engine, model, seed), seed


def run(root, engine, records=None, switch_only=False):
    reference = root / 'Singles/Circle/full/Tplus'
    case = root / WARM['PILOT'] / CASE
    control = root / PAIR['CONTROL'] / CASE
    fields = GUIDE['SENS']['DATA']['ORDER']['fields'](case)
    baseline = GUIDE['SENS']['DATA']['ORDER']['fields'](control)
    comparison = {}
    for label, folder, states, indices in (('control', control, baseline, (116,)), ('trial', case, fields, (88, 98, 100))):
        for index in indices:
            event, seed = setup(engine, folder, reference, states, index)
            comparison[f'{label}_{index}'] = compare_coordinates(event, seed)
            row = comparison[f'{label}_{index}']
            print(f'{label} {index}: оценка фазы {row["spatial_error"]:.4f}, '
                  f'материальной координаты {row["material_error"]:.4f} по λ.', flush=True)
    trace = np.loadtxt(case / 'TestCompressionPhaseCosts.csv', delimiter=',')
    trials = []
    for slot, index in enumerate(INDICES):
        event, seed = setup(engine, case, reference, fields, index)
        step, = trace[(trace[:, 0] == index - 1) & (trace[:, 5] == 1)]
        width = step[9] * 1000. / event.model.b.last_length
        initial = event.read(seed, width)
        row = dict(index=index, width=width, initial=initial, probes={})
        variants = {'switch': lambda: switch_at_event(event, seed, width)} if switch_only else {
            'residual': lambda: improve(event, seed, width, False),
            'adjoint': lambda: improve(event, seed, width, True),
        }
        for label, search in variants.items():
            if records is None:
                trial = search()
            else:
                previous = records['trials'][slot]['probes'][label]
                field = np.asarray(previous['coordinates'])
                trial = dict(coordinates=previous['coordinates'], **event.read(field, width))
                if label == 'switch' and previous['switches']:
                    np.testing.assert_allclose(field[event.n], seed[event.n], atol=1.e-12)
                    assert np.linalg.norm(field[:event.n] - seed[:event.n]) <= .15 * width
                    assert all(record['before'] * record['after'] < 0. for record in previous['switches'])
                    switch = previous['switches'][-1]
                    material = event.model.dense
                    strain = event.model.evaluate(field)[3]
                    station, point = divmod(switch['atom'], event.model.s.nc)
                    after, = event.engine['K']['compression_drive'](material, strain, np.array([switch['atom']]))
                    np.testing.assert_allclose(after - material.state[2][1, station, point] / material.limit,
                                               switch['after'], rtol=2.e-8, atol=1.e-10)
            row['probes'][label] = trial
            print(f'{index} {label}: {initial["score"]["ratio"]:.5%} → {trial["score"]["ratio"]:.5%}.', flush=True)
        trials.append(row)
    result = dict(comparison=comparison, trials=trials)
    if records is not None:
        for label, row in result['comparison'].items():
            np.testing.assert_allclose(list(row.values()), list(records['comparison'][label].values()), rtol=2.e-5)
        for recorded, recomputed in zip(records['trials'], trials, strict=True):
            assert recorded['index'] == recomputed['index']
            np.testing.assert_allclose(recorded['width'], recomputed['width'], rtol=1.e-12)
            for label, probe in recomputed['probes'].items():
                np.testing.assert_allclose(list(probe['score'].values()),
                                           list(recorded['probes'][label]['score'].values()), rtol=2.e-5, atol=1.e-9)
    return result


def refine_switches(root, engine, source, recorded=None):
    """Уточняет две лучшие пробы и независимо перепроверяет их при воспроизведении."""
    reference = root / 'Singles/Circle/full/Tplus'
    case = root / WARM['PILOT'] / CASE
    fields = GUIDE['SENS']['DATA']['ORDER']['fields'](case)
    order = sorted(source['trials'], key=lambda row: row['probes']['switch']['score']['ratio'])[:2]
    results = []
    for slot, row in enumerate(order):
        index, width = row['index'], row['width']
        event, seed = setup(engine, case, reference, fields, index)
        original = row['probes']['switch']
        if recorded is None:
            refined = improve(event, np.asarray(original['coordinates']), width, True, seed)
        else:
            item = recorded[slot]
            assert item['index'] == index
            coords = np.asarray(item['refined']['coordinates'])
            assert np.linalg.norm(coords[:event.n] - seed[:event.n]) <= .15 * width * (1. + 1.e-6)
            refined = dict(coordinates=coords.tolist(), **event.read(coords, width))
        balanced = balance_fixed_field(event, np.asarray(refined['coordinates']), width)
        if recorded is not None:
            for label, probe in (('refined', refined), ('balanced', balanced)):
                np.testing.assert_allclose(list(probe['score'].values()),
                                           list(item[label]['score'].values()), rtol=2.e-5, atol=1.e-9)
        results.append(dict(index=index, refined=refined, balanced=balanced))
        print(f'{index} уточнение после переключений: {original["score"]["ratio"]:.5%} → '
              f'{refined["score"]["ratio"]:.5%} → {balanced["score"]["ratio"]:.5%}.', flush=True)
        if recorded is not None:
            verify_newton_direction(event, np.asarray(balanced['coordinates']), width, balanced['score']['correction'])
    return results


def verify_newton_direction(event, field, width, load_correction):
    """Проверяет длину полной линейной поправки и фактическую невязку при её уменьшении."""
    data, matrix, residual, _ = event.system(field)
    delta = np.linalg.solve(matrix, -residual)
    travel = np.linalg.norm(delta[:event.n]) / width
    np.testing.assert_allclose(delta[event.n], load_correction, rtol=2.e-6, atol=1.e-8)
    _, _, _, _, trial_residual, trial_use = event.model.evaluate(field + .125 * delta)
    initial = float(max(abs(data[4])))
    after = float(max(abs(trial_residual)))
    assert travel > 60. and after > 30. * initial
    print(f'Поправка Ньютона: {travel:.2f} ширины шага, δλ = {delta[event.n]:.6f}. '
          f'На 1/8 поправки невязка {initial:.5f} → {after:.5f}, сжатие {np.max(trial_use):.5%}.', flush=True)


def main(output=None, switch_only=False, refine_from=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PAIR['ARCHIVE'])
        NATIVE['load_runs'](root, WARM['ARCHIVE'])
        if output is None:
            NATIVE['load_runs'](root, ARCHIVE)
        names = {False: 'MaterialEventGradient.json', True: 'MaterialEventSwitch.json'}
        if refine_from is not None:
            data = refine_switches(root, engine, GUIDE['read'](refine_from))
        else:
            records = None if output else GUIDE['read'](root / names[switch_only])
            data = run(root, engine, records, switch_only)
            if switch_only and records is not None:
                refine_switches(root, engine, records, GUIDE['read'](root / 'RefinedMaterialEventSwitch.json'))
        if output is not None:
            with output.open('x', encoding='utf-8') as stream:
                json.dump(data, stream, ensure_ascii=False, indent=2, allow_nan=False)
                stream.write('\n')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out', type=Path, help='Новый JSON журнала проб.')
    modes = parser.add_mutually_exclusive_group()
    modes.add_argument('--switch-only', action='store_true', help='Проверить переходы между ветвями сжатия.')
    modes.add_argument('--refine-from', type=Path, help='Уточнить две лучшие пробы сохранённого журнального файла.')
    args = parser.parse_args()
    if args.refine_from and not args.out:
        parser.error('Для уточнения задайте --out.')
    main(args.out, args.switch_only, args.refine_from)
