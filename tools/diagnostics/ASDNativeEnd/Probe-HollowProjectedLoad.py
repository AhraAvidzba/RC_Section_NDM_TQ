"""ДЛЯ ТЕСТОВ. Сравнивает исключение множителя в двух нормах силовой невязки."""

import argparse
from itertools import combinations
import json
from pathlib import Path
from runpy import run_path
from struct import pack_into, unpack_from
from tempfile import TemporaryDirectory
from time import perf_counter

import numpy as np
from scipy.linalg import null_space
from scipy.optimize import brentq, linprog, minimize


PROGRESS = run_path(str(Path(__file__).parents[1] / 'Test-CoupledASDHollowPhaseProgress.py'))
BASE, PREPARE, NATIVE, GUIDE = (PROGRESS[name] for name in ('BASE', 'PREPARE', 'NATIVE', 'GUIDE'))
BRANCH = run_path(str(Path(__file__).with_name('Refine-HollowCompressionBranches.py')))


class ProjectedLoad:
    """Вычисляет минимальный остаток по λ при фиксированных деформациях."""

    def __init__(self, model, method):
        self.model = model
        self.method = method
        self.load_row = model.mechanical_jacobian(np.zeros(model.size))[:, -1]
        self.norm = float(self.load_row @ self.load_row)
        assert self.norm > 0.
        threshold = 64. * np.finfo(float).eps * np.max(abs(self.load_row))
        fixed = np.flatnonzero(abs(self.load_row) <= threshold)
        self.active = np.flatnonzero(abs(self.load_row) > threshold)
        self.projector = np.eye(len(self.load_row)) - np.outer(self.load_row, self.load_row) / self.norm
        if method == 'minimax':
            rows = []
            for first, second in combinations(self.active, 2):
                a, b = self.load_row[[first, second]]
                # Пересечение двух интервалов допустимых λ задаёт эту строку эпиграфа.
                row = np.zeros(len(self.load_row))
                row[first] = np.sign(a) * abs(b) / (abs(a) + abs(b))
                row[second] = -np.sign(b) * abs(a) / (abs(a) + abs(b))
                rows.append(row)
            self.projector = np.vstack((np.eye(len(self.load_row))[fixed], rows))

    def read(self, field):
        """Читает все силовые строки при λ последнего принятого состояния."""
        return self.model.evaluate(np.r_[field, 0.])[4]

    def restore_load(self, field):
        """Восстанавливает λ минимальных квадратов внутри точного интервала минимакса."""
        residual = self.read(field)
        factor = -float(self.load_row @ residual) / self.norm
        if self.method == 'minimax':
            optimum = np.max(abs(self.projector @ residual))
            load = self.load_row[self.active]
            centers = -residual[self.active] / load
            half = optimum / abs(load)
            low, high = float(np.max(centers-half)), float(np.min(centers+half))
            assert low <= high + 1.e-10
            factor = float(np.clip(factor, low, max(low, high)))
        return np.r_[field, factor]

    def solve(self, initial, width, target, phase_scale, seconds):
        """Оптимизирует физическое поле и перепроверяет исходное равновесие."""
        deadline = perf_counter() + seconds
        model = self.model
        axis = model.b.axis
        point = int(model.indices[0])

        def cone(field):
            length = np.linalg.norm(field)
            return np.r_[2.*width-length, axis@field-.5*length]

        def constraints(z):
            field, bound = z[:-1], z[-1]
            projected = self.projector @ self.read(field)
            return np.r_[bound-projected, bound+projected, 100.*cone(field)]

        def constraint_gradient(z):
            field = z[:-1]
            matrix = model.mechanical_jacobian(np.r_[field, 0.])
            np.testing.assert_allclose(matrix[:, -1], self.load_row, atol=1.e-10, rtol=0.)
            transformed = self.projector @ matrix[:, :-1]
            along = field / max(1.e-15, np.linalg.norm(field))
            return np.vstack((np.column_stack((np.vstack((-transformed, transformed)),
                                               np.ones(2*len(transformed)))),
                              100.*np.stack((np.r_[-along, 0.], np.r_[axis-.5*along, 0.]))))

        def phase(z):
            return (model.phase_value(np.r_[z[:-1], 0.], point)-target) / phase_scale

        def phase_gradient(z):
            return model.material_jacobian(np.r_[z[:-1], 0.], point) / phase_scale

        best, score, evaluations = initial.copy(), float('inf'), 0

        def save(z):
            nonlocal best, score, evaluations
            evaluations += 1
            if perf_counter() >= deadline:
                raise TimeoutError
            if abs(phase(z)) <= 1.e-5 / phase_scale and min(cone(z[:-1])) >= 0.:
                value = np.max(abs(self.projector @ self.read(z[:-1])))
                if value < score:
                    best, score = z[:-1].copy(), value
                    if value < .97 and model.check(self.restore_load(best), width, target, point)['accepted']:
                        raise StopIteration

        guess = self.restore_load(initial)
        start = np.r_[initial, np.max(abs(self.projector @ self.read(initial)))]
        status = 'time limit'
        try:
            save(start)
            result = minimize(lambda z: z[-1], start, jac=lambda z: np.r_[np.zeros(model.n), 1.],
                              method='SLSQP', bounds=[*[(None, None)]*model.n, (0., None)],
                              constraints=[dict(type='ineq', fun=constraints, jac=constraint_gradient),
                                           dict(type='eq', fun=phase, jac=phase_gradient)],
                              callback=save, options={'maxiter':160, 'ftol':1.e-10})
            status = str(result.message)
        except StopIteration:
            status = 'accepted'
        except TimeoutError:
            pass
        checked = model.check(self.restore_load(best), width, target, point)
        return dict(method=self.method, prediction=float(model.b.factor+guess[-1]), target=target,
                    predictedError=float(start[-1]), score=float(score) if np.isfinite(score) else None,
                    evaluations=evaluations, status=status, activeRows=len(self.active), **checked)


def refine(projected, spectral, initial, width, target, seconds):
    """Доводит поле по касательным границам материалов, радиуса и направления."""
    model = projected.model
    axis = model.b.axis
    point = int(model.indices[0])
    deadline = perf_counter() + seconds
    coordinates = projected.restore_load(initial)
    radius = .008 * width
    trace = []
    for iteration in range(24):
        if perf_counter() >= deadline:
            break
        phase = model.material_jacobian(coordinates, point)[:-1]
        normal = np.r_[phase / np.linalg.norm(phase), 0.]
        basis = np.vstack((null_space(phase[None, :]), np.zeros(model.n-1)))
        matrix = model.mechanical_jacobian(coordinates)
        _, jacobian, planes, bounds = BRANCH['linearized_problem'](
            model, coordinates, basis, matrix, radius, spectral)
        fitted = projected.projector @ projected.read(coordinates[:-1])
        derivative = projected.projector @ jacobian
        length = np.linalg.norm(coordinates[:-1])
        along = coordinates[:-1] / length
        radial = along @ basis[:-1]
        cone = (.5*along-axis) @ basis[:-1]
        geometry = np.vstack((radial, cone))
        room = np.maximum(0., [2.*width-length, axis@coordinates[:-1]-.5*length])
        rows = np.vstack((np.column_stack((np.vstack((derivative, -derivative)), -np.ones(2*len(derivative)))),
                          np.column_stack((planes, np.zeros(len(bounds)))),
                          np.column_stack((geometry, np.zeros(2)))))
        minimum = linprog(np.r_[np.zeros(model.n-1), 1.], A_ub=rows,
                          b_ub=np.r_[-fitted, fitted, bounds, room],
                          bounds=[(-radius, radius)]*(model.n-1)+[(0., None)], method='highs')
        assert minimum.success
        change = basis @ minimum.x[:-1]
        old = float(np.max(abs(fitted)))
        for portion in 2.**-np.arange(12):
            trial = PREPARE['restore_forecast_phase'](
                model, coordinates + portion*change, normal, width, point, target)
            if trial is None:
                continue
            score = float(np.max(abs(projected.projector @ projected.read(trial[:-1]))))
            if score < old:
                coordinates = projected.restore_load(trial[:-1])
                break
        else:
            radius *= .3
            continue
        checked = model.check(coordinates, width, target, point)
        trace.append(dict(step=iteration+1, portion=float(portion), old=old, score=score,
                          planes=len(bounds), factor=checked['factor'], equilibrium=checked['equilibrium']))
        if checked['accepted']:
            break
        if portion == 1.:
            radius = min(.012*width, 1.4*radius)
        elif portion < .125:
            radius *= .55
    return model.check(coordinates, width, target, point), trace


def pack_trial(destination, root, model, plan, seed, witness):
    """Записывает прогноз и отдельно подтверждённое поле для локальной сверки VBA."""
    header = bytearray(plan)
    _, degrees, count, _, width, _, _, _, _ = unpack_from('<4i5d', plan)
    pack_into('<3d', header, 32, seed['target']*model.dense.limit, seed['factor'], witness['factor'])
    first = 56+16*count
    header[first:] = np.asarray((seed['field'], witness['field']), dtype='<f8').reshape((2, degrees)).tobytes()
    assert width > 0. and seed['target'] == witness['target'] and witness['accepted']
    destination.mkdir(parents=True, exist_ok=True)
    prefix = root / BASE['PILOT'] / 'HollowPhaseQuarter/docs/regression/CondensedPrefix.bin'
    (destination / 'CondensedPrefix.bin').write_bytes(prefix.read_bytes())
    (destination / 'HollowCompressionProbe.bin').write_bytes(header)


def study(destination, seconds, refine_from=None, native_packet=None):
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREPARE['EXPERIMENT'])
        NATIVE['load_runs'](root, PROGRESS['ARCHIVE'])
        reference = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', reference, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        group = PREPARE['load_group_code'](root / 'Checks')
        normalized = root / 'Hollow34StepEconomy20261219/Normalized'
        section, law, dense, offset, direction, prefix, _ = group['ARC']['original_history'](
            normalized / 'Cases/full-34-1', reference, 48)
        model, scale = PROGRESS['compression_model'](group, section, law, dense, offset, direction, prefix)
        plan = (root / BASE['PILOT'] / 'HollowPhaseQuarter/docs/regression/HollowCompressionProbe.bin').read_bytes()
        _, degrees, count, _, width, before, aim, guess, _ = unpack_from('<4i5d', plan)
        forecast = np.frombuffer(plan[56+16*count:], '<f8').reshape((2, degrees))[0]
        factor = float(prefix[-1, 1])
        ray = model.coordinates(forecast, guess)
        start = model.phase_value(np.zeros(model.size), int(model.indices[0]))
        np.testing.assert_allclose(start, before/dense.limit, atol=1.e-13)
        span = width * 1000. / scale
        if refine_from is not None:
            prior = GUIDE['read'](refine_from)
            refined = []
            for record in prior:
                if max(record['equilibrium'].values()) > 3.:
                    continue
                projected = ProjectedLoad(model, record['method'])
                initial = model.coordinates(np.array(record['field']), record['factor'])
                result, trace = refine(projected, group['TANGENT'], initial[:-1], span, record['target'], seconds)
                refined.append(dict(fraction=record['fraction'], method=record['method'],
                                    initialFactor=record['factor'], target=record['target'], trace=trace, **result))
                print(f'{record["fraction"]:.3f}, {record["method"]}: λ = {result["factor"]:.9f}, '
                      f'невязки {result["equilibrium"]}, принята {result["accepted"]}.', flush=True)
                if native_packet is not None and record['fraction'] == .5 and result['accepted']:
                    pack_trial(native_packet, root, model, plan, record, refined[-1])
            destination.write_text(json.dumps(refined, ensure_ascii=False), encoding='utf-8')
            return
        rows = []
        for fraction in (.125, .25, .5, 1.):
            target = start + fraction*(aim/dense.limit - start)
            crossing = brentq(lambda q: model.phase_value(q*ray, int(model.indices[0]))-target,
                              0., 1.75, xtol=1.e-12)
            for method in ('minimax', 'least_squares'):
                projected = ProjectedLoad(model, method)
                probe = projected.solve(crossing*ray[:-1], span, target, target-start, seconds)
                probe.update(fraction=fraction, width=width*1000., anchor=factor)
                rows.append(probe)
                print(f'{fraction:.3f}, {method}: λ = {probe["factor"]:.9f}, '
                      f'невязки {probe["equilibrium"]}, принята {probe["accepted"]}.', flush=True)
        destination.write_text(json.dumps(rows, ensure_ascii=False), encoding='utf-8')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('destination', type=Path)
    parser.add_argument('--seconds', type=float, default=5.)
    parser.add_argument('--refine-from', type=Path)
    parser.add_argument('--native-packet', type=Path)
    arguments = parser.parse_args()
    if arguments.native_packet and not arguments.refine_from:
        parser.error('Для пробы VBA требуется исходное приближение.')
    study(arguments.destination, arguments.seconds, arguments.refine_from, arguments.native_packet)
