"""ДЛЯ ТЕСТОВ. Сверяет правую касательную и малые шаги от общей опоры Mx+Qy."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np
from scipy.linalg import lstsq, null_space
from scipy.optimize import least_squares


GAP = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowWindowGap.py')))
HOLLOW, PREPARE, NATIVE, GUIDE = (GAP[name] for name in ('HOLLOW', 'PREPARE', 'NATIVE', 'GUIDE'))
PROGRESS = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowPhaseProgress.py')))
REFERENCE = 'HollowColdCurrentWindowCoreIntegratedMaterial20261220'
RESUMED = 'HollowReplayPhasePreferShortWindow129Native20261220'


def plane_basis(normal, load_scale):
    """Задаёт ортонормированные координаты поля на плоскости и масштаб λ отдельно."""
    size = len(normal)
    basis = np.zeros((size + 1, size))
    basis[:size, :size - 1] = null_space(normal[None, :])
    basis[-1, -1] = load_scale
    return basis


def solve_plane(model, normal, phase, seed, load_scale, *, portion=1., defect=0., calls=120):
    """Уточняет поле на заданной фазе. При малой доле вычисляет направленную невязку в опоре."""
    origin = np.r_[normal * phase, 0.]
    basis = plane_basis(normal, load_scale)

    def field(coordinates):
        return origin + basis @ coordinates

    result = least_squares(
        lambda x: (model.evaluate(portion * field(x))[4] - defect) / portion,
        np.linalg.pinv(basis) @ (seed - origin),
        jac=lambda x: model.mechanical_jacobian(portion * field(x)) @ basis,
        x_scale='jac', max_nfev=calls, xtol=1.e-10, gtol=1.e-9, ftol=1.e-10,
    )
    return field(result.x), np.linalg.norm(result.fun)


def solve_direction_qr(model, normal, seed, load_scale, portion, defect):
    """Проверяет дешёвую поправку Ньютона в точной фазе с чтением ветви в пробном поле."""
    basis = plane_basis(normal, load_scale)
    field = seed.copy()
    residual = (model.evaluate(portion * field)[4] - defect) / portion
    reads = 1
    for iteration in range(12):
        norm = np.linalg.norm(residual)
        if norm <= 1.e-5:
            return field, norm, iteration, reads
        columns = model.mechanical_jacobian(portion * field) @ basis
        delta, _, rank, _ = lstsq(columns, -residual, lapack_driver='gelsy')
        if rank != basis.shape[1]:
            break
        movement = basis @ delta
        for fraction in (1., .5, .25, .125, .0625):
            trial = field + fraction * movement
            trial_residual = (model.evaluate(portion * trial)[4] - defect) / portion
            reads += 1
            if np.linalg.norm(trial_residual) < norm:
                field, residual = trial, trial_residual
                break
        else:
            break
    raise AssertionError('Направление в точной фазе не уточнилось в пределах бюджета.')


def verify_steel_switch(model, state, group, pilot):
    """Отделяет вклад стали и бетона в разность касательных на неизменной предыстории."""
    _, _, dense, _, _, prefix, _ = state
    zero = np.zeros(model.size)
    data = model.evaluate(zero)
    strain, residual = data[3], data[4].copy()
    matrix = model.mechanical_jacobian(zero)
    stress = dense.response(strain).copy()
    material = group['TANGENT']['material_tangent'](dense, strain)
    half_station = group['ARC']['OPS']['HALF_STATION']
    read = HOLLOW['WINDOW']['read_field_trace']
    section = model.s
    for label in (REFERENCE, RESUMED):
        trace = read(pilot / label / 'Cases/full-34-1/TestAcceptedBranch.bin')
        np.testing.assert_array_equal(trace[:48], prefix)
        direction = model.coordinates(trace[48, 2:], trace[48, 1])
        direction /= np.linalg.norm(direction[:model.n])
        for portion in (1.e-3, 1.e-4, 1.e-5):
            probe = model.evaluate(portion * direction)
            right = (probe[4] - residual) / portion
            at_anchor = np.linalg.norm(matrix @ direction - right) / np.linalg.norm(right)
            on_right = np.linalg.norm(model.mechanical_jacobian(portion * direction) @ direction - right)
            on_right /= np.linalg.norm(right)
            assert at_anchor > 1. and on_right < .005

        portion = 1.e-4
        probe_strain = model.evaluate(portion * direction)[3]
        measured = (dense.response(probe_strain) - stress) / portion
        exact_increment = model.strain_basis @ direction[:model.n]
        discrepancy = measured - (material @ exact_increment[..., None])[..., 0]
        station, point = np.unravel_index(np.argmax(np.linalg.norm(discrepancy, axis=-1)), discrepancy.shape[:2])
        assert station == 2 and point >= dense.nc
        steel = point - dense.nc
        trial = []
        for field in (strain, probe_strain):
            axial = np.dot(field[station, point], dense.axis[steel])
            trial.append(dense.es[steel] * (axial - dense.plastic[station, steel]) - dense.back[station, steel])
        assert abs(trial[0] - dense.fyt[steel]) < 1.e-9 < trial[1] - dense.fyt[steel]

        against = []
        for points in (slice(None, dense.nc), slice(dense.nc, None)):
            part = discrepancy[:, points]
            gradient = (part[2] - part[0]) / (2. * half_station)
            weak = (np.einsum('pcd,pc->d', section.w[points], part[1])
                    + np.einsum('pcd,pc->d', section.v[points], gradient)) * section.row_scale
            force = np.einsum('npc,pc->n', section.integrate[:, points], part[1]) / section.scale
            against.append(np.linalg.norm(np.r_[model.b.weak_projection @ weak, force] / model.b.tol))
        assert against[1] > 100. * against[0]
        print(f'{label}. Пробное напряжение {trial[0]:.10f} → {trial[1]:.6f} МПа. '
              f'Вклады бетона и арматуры в норму разности {against[0]:.4f}, {against[1]:.4f}.')


def turn_direction(model, history, *, compare_qr=False):
    """Находит направление из последнего принятого шага, сохраняя исходный материал."""
    zero = np.zeros(model.size)
    residual = model.evaluate(zero)[4].copy()
    columns = np.linalg.norm(model.mechanical_jacobian(zero), axis=0)
    load_scale = np.median(columns[:-1]) / columns[-1]
    shaft = model.b.axis.copy()
    before = model.b.law.coordinates(history[-2, 2:])
    last = model.b.law.coordinates(history[-1, 2:])
    movement = np.linalg.solve(model.b.transform, last - before)
    seed = np.r_[movement, history[-1, 1] - history[-2, 1]]
    phase = 1.
    seed *= phase / float(shaft @ seed[:-1])
    angles = []
    for portion in (1.e-3, 1.e-4, 1.e-5):
        field, mismatch = solve_plane(model, shaft, phase, seed, load_scale,
                                      portion=portion, defect=residual, calls=170)
        cosine = phase / np.linalg.norm(field[:-1])
        assert mismatch < 1.e-4 and .35 < cosine < .40
        angles.append(cosine)
        if compare_qr and portion >= 1.e-4:
            short, error, steps, reads = solve_direction_qr(model, shaft, seed, load_scale, portion, residual)
            np.testing.assert_allclose(short, field, atol=1.e-6, rtol=0.)
            assert error < 3.e-6 and steps <= 4 and reads <= 9
            print(f'Масштаб {portion:g}. QR-поправок {steps}, чтений остатка {reads}, норма {error:.3g}.')
        if portion == 1.e-3:
            forward = model.b.transform @ field[:-1]
            distance = model.b.law.norm(forward)
            slope = field[-1] / distance
            forward /= distance
    print('Косинусы направленной касательной с осью окна', ', '.join(f'{value:.7f}' for value in angles))
    return forward, slope, load_scale


def follow_turn(arc, group, state, refinement, limit, orientation, slope, load_scale, *, refresh=False):
    """Проверяет и принимает малые шаги, обновляя историю после каждого равновесия."""
    section, law, dense, offset, direction, prefix, _ = state
    history = prefix.copy()
    widths = np.array([.004, .008, .016, .024, .032]) / refinement
    advancement = 0.
    accepted_forecasts = 0
    for step in range(8 if refresh else 48):
        if advancement >= limit - 1.e-12:
            break
        model, scale = PROGRESS['compression_model'](group, section, law, dense, offset, direction, history)
        normal = np.linalg.solve(model.b.transform, orientation)
        normal /= np.linalg.norm(normal)
        previous = law.coordinates(history[-2, 2:])
        last = law.coordinates(history[-1, 2:])
        movement = np.linalg.solve(model.b.transform, last - previous)
        increment = np.r_[movement, history[-1, 1] - history[-2, 1]]
        if refresh and step:
            length = np.linalg.norm(movement)
            incoming = movement / length
            defect = model.evaluate(np.zeros(model.size))[4].copy()
            candidate, mismatch = solve_plane(model, incoming, 1., increment / length, load_scale,
                                              portion=1.e-3, defect=defect, calls=100)
            if mismatch < .005:
                increment = candidate
                normal = candidate[:-1] / np.linalg.norm(candidate[:-1])
                orientation = model.b.transform @ normal
                orientation /= law.norm(orientation)
        model.b.axis = normal
        model.phase_value = lambda x, _: float(normal @ x[:-1])
        candidates = sorted({min(width, limit - advancement) for width in widths[:step // 2 + 1]}, reverse=True)
        if refresh:
            candidates = [.002, .001, .0005]
        for width in candidates:
            phase = width / scale
            seed = (phase * increment / (normal @ increment[:-1]) if step else
                    np.r_[phase * normal, slope * width])
            checked = model.check(seed, phase, phase, 0) if refresh else None
            forecast_ready = checked is not None and checked['accepted']
            if not forecast_ready:
                trial, _ = solve_plane(model, normal, phase, seed, load_scale)
                checked = model.check(trial, phase, phase, 0)
            if not checked['accepted']:
                continue
            factor, field = checked['factor'], np.array(checked['field'])
            review = arc['CHECK']['verify_trial'](section, law, dense, field, offset + factor * direction)
            assert review['accepted']
            arc['CHECK']['take'](section, law, dense, field)
            history = np.vstack((history, np.r_[1., factor, field]))
            advancement += width
            accepted_forecasts += int(forecast_ready)
            break
        else:
            break
    factors = history[len(prefix):, 1]
    assert len(factors)
    label = 'Повторный выбор оси' if refresh else f'Делитель шага {refinement}'
    print(f'{label}. Принято {len(factors)} полей, сумма фазовых шагов {advancement:.6f} ‰, '
          f'максимум λ = {max(factors):.9f}, последнее λ = {factors[-1]:.9f}.')
    return advancement, factors, accepted_forecasts


def load_study(root):
    """Готовит исходную книгу в виде проверенных матриц, поля и операторы независимого расчёта."""
    GUIDE['SENS']['load'](root)
    for archive in (PREPARE['EXPERIMENT'], GAP['BASE']['ARCHIVE']):
        NATIVE['load_runs'](root, archive)
    ref = root / 'HollowReference'
    HOLLOW['BASE']['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
        'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
    initial = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
    return PREPARE['load_group_code'](root / 'Checks'), initial, ref


def main():
    """Поднимает исходный пакет и повторяет опыт без подстановки будущих полей в прогноз."""
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        group, initial, ref = load_study(root)
        arc = group['ARC']
        state = arc['original_history'](initial, ref, 48)
        model, _ = PROGRESS['compression_model'](group, *state[:-1])
        verify_steel_switch(model, state, group, root / HOLLOW['BASE']['PILOT'])
        orientation, slope, load_scale = turn_direction(model, state[-2], compare_qr=True)
        advanced, factors, _ = follow_turn(arc, group, state, 1, .168, orientation, slope, load_scale)
        np.testing.assert_allclose(advanced, .168, atol=1.e-12, rtol=0.)
        assert max(factors) > state[-2][-1, 1] and factors[-1] < 112.
        refined = arc['original_history'](initial, ref, 48)
        _, fine, _ = follow_turn(arc, group, refined, 2, .168, orientation, slope, load_scale)
        assert abs(fine[0] - factors[0]) < .02
        renewed = arc['original_history'](initial, ref, 48)
        _, adaptive, forecasts = follow_turn(arc, group, renewed, 2, .168, orientation, slope, load_scale, refresh=True)
        print(f'Равновесные прогнозы приняты после полной проверки {forecasts} раз.')
        assert len(adaptive) > 2 and forecasts > 0


if __name__ == '__main__':
    main()
