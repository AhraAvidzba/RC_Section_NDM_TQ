"""ДЛЯ ТЕСТОВ. Продолжает принятую ветвь кольца независимым корректором OpenSees."""

import argparse
from collections import deque
from hashlib import sha256
import json
from pathlib import Path
from runpy import run_path
from time import monotonic
from types import SimpleNamespace
from zipfile import Path as ArchivePath, ZipFile

import numpy as np
from scipy.optimize import linprog


HERE = Path(__file__).resolve().parent
REFERENCE = HERE.parents[1] / 'tests' / 'fixtures' / 'CircleOpening20261219.zip'
REPLAY = run_path(str(HERE / 'Test-CoupledAnnulusQy.py'))
OPERATORS = run_path(str(HERE / 'Test-CoupledCompositeMyQx.py'))


def load_path(reference, center, mask=32):
    """Разделяет силы в точке приложения, затем переносит обе части к центру сечения."""
    at_point = np.array(reference['loadsAtPoint']) * [1.e3, 1.e6, 1.e6, 1.e6, 1.e3, 1.e3]
    chosen = [bool(mask & (1 << component)) for component in range(6)]
    x, y = np.array(reference['offset']) - center

    def at_center(loads):
        n, mx, my, torque, qx, qy = loads
        return np.array([n, mx + n * y, my + n * x, torque - y * qx + x * qy, qx, qy])

    return at_center(np.where(chosen, 0., at_point)), at_center(np.where(chosen, at_point, 0.))


def isolated_load_path(passport, center):
    """Восстанавливает одиночную нагрузку контрольного кольца в Н и Н·мм."""
    path = passport['WorksheetPath']
    assert passport['ReadOnly'] and not passport.get('FollowRecordedWorksheet', False)
    assert not passport.get('ForcePointQuarterTurn', False), 'Для повёрнутого плана нужна отдельная выгрузка операторов.'
    assert passport['SourceSHA256'] == REPLAY['SOURCE_SHA']
    assert path['SingleComponent'] and path['Offset'] == [0., 0.]
    assert path['Mask'] in (1, 2, 4, 8, 16, 32)
    flags = [float(path['Mask'] == 1 << axis) for axis in range(6)]
    assert path['Flags'] == flags
    inputs = np.asarray(path['Loads'], dtype=float)
    assert np.isfinite(inputs).all() and np.array_equal(inputs != 0., flags)
    np.testing.assert_allclose(center, [0., 0.], atol=1.e-10, rtol=0.)
    return np.zeros(6), inputs * [1.e3, 1.e6, 1.e6, 1.e6, 1.e3, 1.e3]


def masked_load_path(passport, reference, center, *, follow_recorded=False):
    """Проверяет записанные силы, эксцентриситет и флаги пути."""
    path = passport['WorksheetPath']
    assert passport['ReadOnly'] and passport.get('FollowRecordedWorksheet', False) == follow_recorded
    assert passport['SourceSHA256'] == REPLAY['SOURCE_SHA'] and not passport.get('ForcePointQuarterTurn', False)
    mask = path['Mask']
    assert 0 < mask <= 63 and path['Flags'] == [float(bool(mask & (1 << i))) for i in range(6)]
    assert not path.get('SingleComponent', False) and path['Loads'] == reference['loadsAtPoint']
    assert path.get('Offset', reference['offset']) == reference['offset']
    return load_path(reference, center, mask)


def read_isolated_operators(witness):
    """Читает материал и операторы исходной силовой квадратуры кольца."""
    fixtures = REFERENCE.parent
    with ZipFile(fixtures / 'CoupledAnnulusQyColdLateMaterial20261220.zip') as cold, \
            ZipFile(fixtures / 'CoupledAnnulusQyEarlySecant20261220.zip') as operators:
        datasets = ArchivePath(cold) / 'MaterialReplay'
        grid = witness['DATA']['read_grid'](datasets / 'TestHollowGrid100.bin')
        material, limit = witness['DATA']['read_material'](datasets / 'TestHollowMaterial.bin')
        equations = ArchivePath(operators) / 'MaterialReplay/TestHollowEquations.bin'
        section = witness['REBALANCE']['Operator'](equations, grid)
    return grid, material, limit, section


def read_native_case(folder, witness, isolated):
    """Восстанавливает тензоры принятой ветви по операторам её контрольного сечения."""
    grid, material, limit, section = read_isolated_operators(witness)
    passport = json.loads((folder / 'NativeRun.json').read_bytes())
    follow_recorded = passport.get('FollowRecordedWorksheet', False)
    if isolated:
        offset, direction = isolated_load_path(passport, grid[1])
    else:
        with ZipFile(REFERENCE) as archive:
            reference = json.loads(archive.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
        offset, direction = masked_load_path(passport, reference, grid[1], follow_recorded=follow_recorded)
    branch_file = 'TestFollowedWorksheetBranch.bin' if follow_recorded else 'TestAcceptedBranch.bin'
    recorded = (folder / branch_file).read_bytes()
    rows = np.array(REPLAY['read_states'](recorded))
    assert rows.shape[1] == section.n + 2 and 0. < rows[0, 0] == rows[0, 1] < 1.
    if follow_recorded:
        payload = (folder / 'TestReplayInput.bin').read_bytes()
        assert sha256(payload).hexdigest().upper() == passport['ReplayInputSHA256']
        seed = np.array(REPLAY['read_states'](payload))
        np.testing.assert_array_equal(rows[:len(seed)], seed)
    strains = np.moveaxis(section.b @ rows[:, 2:].T, -1, 0)
    return (*grid[:-1], strains), material, limit, section, rows, offset, direction, sha256(recorded).hexdigest()


def native_tangents(law, witness, require_time, *, raw_weak=False):
    """Собирает производные слабых уравнений и физических усилий за один проход по точкам."""
    material = law.material
    ops, order = witness['OPS'], witness['ORDER']
    matrices = np.empty((3, material.count, 6, 6))
    for tag, matrix in enumerate(matrices.reshape(-1, 6, 6), 1):
        if tag % 32 == 1:
            require_time()
        native = np.asarray(ops.NDTest('GetTangentStiffness', tag)).reshape(6, 6)
        matrix[:] = native[np.ix_(order, order)]
    relative = material.es * (material.axial - material.plastic) - material.back
    plastic = (relative < material.fyc) | (relative > material.fyt)
    hardening = np.where(relative > material.fyt, material.ht, material.hc)
    steel_tangent = np.where(plastic, material.es * hardening / (material.es + hardening), material.es)
    axis = np.einsum('pi,pj->pij', material.axis, material.axis)
    matrices[:, material.nc:] = steel_tangent[..., None, None] * axis - matrices[:, material.nc:]
    stress_gradient = matrices @ law.strain
    linear, weights = (law.linear, law.weights) if raw_weak else (law.projected_linear, law.projected_weights)
    weak = linear + np.einsum('spci,spcj->ij', weights, stress_gradient, optimize=True)
    force = np.einsum('ipc,pcj->ij', law.section.integrate, stress_gradient[1], optimize=True)
    law.njev += 1
    return weak, force / law.section.scale[:, None]


def scaled_force_differences(law, value, target, direction, load_scale, physical_basis, width, tolerance, require_time):
    """Строит производную на масштабе текущего шага при неизменной принятой истории."""
    def residual(field):
        require_time()
        weak = law.free @ law.evaluate(field, target)
        forces = np.einsum('npc,pc->n', law.section.integrate, law.material.sigma[1], optimize=True)
        return np.r_[weak, (forces - target) / law.section.scale] / tolerance

    field = value[:-1]
    reference = residual(field)
    fraction = .125
    spatial = [(residual(field + fraction * width * axis) - reference) / fraction for axis in physical_basis.T]
    load = np.r_[law.free @ law.load_column, direction / law.section.scale]
    law.njev += 1
    return reference, np.c_[np.array(spatial).T, -width * load * load_scale / tolerance]


def center_affine_load(residual, column, minimum, maximum):
    """Минимизирует максимальную невязку по одной нагрузочной координате."""
    active = np.abs(column) > 1.e-14
    if not np.any(active):
        return min(max(0., minimum), maximum)
    signed = residual[active] * np.sign(column[active])
    slope = np.abs(column[active])
    # При заданной норме каждая строка задаёт интервал допустимого приращения нагрузки.
    # Нижняя граница нормы следует из попарного пересечения интервалов и границ шага.
    pair = (signed[:, None] * slope - slope[:, None] * signed) / (slope[:, None] + slope)
    radius = max(np.max(np.abs(residual[~active]), initial=0.), np.max(pair),
                 np.max(signed - maximum * slope), np.max(minimum * slope - signed))
    lower = max(minimum, np.max((signed - radius) / slope))
    upper = min(maximum, np.min((signed + radius) / slope))
    return float(min(max(0., lower), upper))


def correct_load_coordinate(law, value, seed, width, offset, direction, scale, check):
    """Проверяет поправку λ на точном материальном отклике в прежней фазе."""
    target = offset + value[-1] * scale * direction
    residual = np.r_[law.free @ law.evaluate(value[:-1], target),
                     (np.array(check['forces']) - target) / law.section.scale] / check['tolerance']
    column = np.r_[law.free @ law.load_column, direction / law.section.scale] * (width * scale / check['tolerance'])
    shift = (seed[-1] - value[-1]) / width
    lower = max(shift - 1., (.5 * seed[-1] - value[-1]) / width)
    upper = shift + 1.
    delta = width * center_affine_load(residual, column, lower, upper)
    if abs(delta) < 1.e-8 * width:
        return value, check
    candidate = value.copy()
    candidate[-1] += delta
    proof = law.evaluate(candidate[:-1], offset + candidate[-1] * scale * direction, verify=True)
    old_ratio = max(check['weak'], check['force_error']) / check['tolerance']
    new_ratio = max(proof['weak'], proof['force_error']) / proof['tolerance']
    if new_ratio < old_ratio:
        return candidate, proof
    return value, check


def minimize_weak_reactions(reaction, weak, tolerance, scale, require_time=None):
    """Ищет поправку линейных реакций по максимуму абсолютных слабых остатков."""
    columns = reaction / scale
    count = reaction.shape[1]
    options = {} if require_time is None else {'time_limit': require_time()}
    inequalities = np.c_[np.vstack((columns, -columns)), -np.ones(2 * len(weak))]
    result = linprog(np.r_[np.zeros(count), 1.], A_ub=inequalities, b_ub=np.r_[-weak, weak] / tolerance,
                     bounds=[(None, None)] * count + [(0., None)], method='highs', options=options)
    if not result.success:
        return np.zeros(count)
    correction = result.x[:-1] * tolerance / scale
    if np.max(np.abs(weak + reaction @ correction)) < np.max(np.abs(weak)):
        return correction
    return np.zeros(count)


def verify_weak_reactions(law, coordinates, target, check, scale, require_time):
    """Использует тот же физический допуск и уже рассчитанный отклик текущего поля."""
    if check['weak'] <= check['tolerance']:
        return check
    raw = law.linear @ coordinates - law.load @ target + np.einsum('spci,spc->i', law.weights, law.material.sigma)
    reaction, *_ = np.linalg.lstsq(law.reaction, -raw, rcond=None)
    weak = raw + law.reaction @ reaction
    correction = minimize_weak_reactions(law.reaction, weak, check['tolerance'], scale, require_time)
    maximum = float(np.max(np.abs(raw + law.reaction @ (reaction + correction))))
    if maximum < check['weak']:
        check = dict(check, weak=maximum, least_squares_weak=check['weak'])
    return check


def tangent_direction(law, witness, sample, previous_direction, target, load_direction, load_scale, physical_basis,
                      require_time, soft_tangent_subspace=False):
    """Ищет направление с наименьшим ростом невязки при приведённых единицах поля и нагрузки."""
    law.evaluate(sample, target)
    weak, force = native_tangents(law, witness, require_time)
    field = np.vstack((law.free @ weak, force)) @ physical_basis
    load = np.r_[law.free @ law.load_column, load_direction / law.section.scale] * load_scale
    matrix = np.c_[field, -load]
    _, singular, vectors = np.linalg.svd(matrix, full_matrices=False)
    rank_floor = np.finfo(float).eps * max(matrix.shape) * singular[0]
    nullity = int(np.count_nonzero(singular <= rank_floor))
    coefficients = vectors[-1]
    mode = np.r_[physical_basis @ coefficients[:-1], coefficients[-1]]
    field_norm = law.norm(mode[:-1])
    report = dict(ratio=float(singular[-1] / singular[0]), next_ratio=float(singular[-2] / singular[0]),
                  nullity=nullity)
    if field_norm <= 1.e-12:
        return previous_direction, report
    mode /= field_norm
    alignment = float(previous_direction[:-1] @ law.metric @ mode[:-1])
    mode *= np.copysign(1., alignment)
    report.update(alignment=abs(alignment), lambda_per_permille=float(mode[-1] * load_scale))
    if nullity > 1 or abs(alignment) < .1:
        if soft_tangent_subspace:
            # Ближайшая к секущей проекция в мягком подпространстве. Множитель нагрузки
            # остаётся связан со всеми усилиями, а угол измеряется в метрике деформаций.
            incoming = physical_basis.T @ law.metric @ previous_direction[:-1]
            for count in (2, 3):
                if singular[-count] > 1.e-5 * singular[0]:
                    break
                subspace = vectors[-count:].T
                weights, _, _, _ = np.linalg.lstsq(subspace[:-1], incoming, rcond=1.e-8)
                coefficients = subspace @ weights
                field_norm = np.linalg.norm(coefficients[:-1])
                if field_norm <= 1.e-12:
                    continue
                projected = np.r_[physical_basis @ coefficients[:-1], coefficients[-1]] / field_norm
                alignment = float(previous_direction[:-1] @ law.metric @ projected[:-1])
                if alignment >= .1:
                    report.update(soft_modes=count, soft_alignment=alignment,
                                  soft_lambda_per_permille=float(projected[-1] * load_scale))
                    return projected, report
        return previous_direction, report
    return mode, report


def local_strain_phase(law, current, forward, physical_basis, family):
    """Выбирает локальную деформацию, которая растёт в принятом направлении."""
    concrete_count = law.section.nc
    operators = law.strain
    if family.startswith('steel'):
        axes = law.section.steel['axis']
        gradients = np.einsum('spci,pc->spi', operators[:, concrete_count:], axes)
        values = gradients @ current
        limits = np.where(values >= 0., law.material.et, law.material.ec)
        gradients = gradients / limits[..., None]
        first_point = concrete_count
    else:
        strain = operators[:, :concrete_count] @ current
        xx, yy, zz, xy, xz, yz = np.moveaxis(strain, -1, 0)
        tensors = np.stack((xx, xy / 2., xz / 2., xy / 2., yy, yz / 2., xz / 2., yz / 2., zz), axis=-1)
        principal, vectors = np.linalg.eigh(tensors.reshape(*xx.shape, 3, 3))
        ux, uy, uz = np.moveaxis(vectors[..., 0], -1, 0)
        weights = np.stack((ux**2, uy**2, uz**2, ux*uy, ux*uz, uy*uz), axis=-1)
        gradients = -np.einsum('spc,spci->spi', weights, operators[:, :concrete_count]) / law.material.compression_limit
        gradients[principal[..., 0] >= 0.] = 0.
        first_point = 0
    slope = gradients @ forward
    if family.endswith('-average'):
        area = law.section.points[first_point:first_point + gradients.shape[1], 2]
        weights = area * np.maximum(slope, 0.)
        if not np.any(weights > 0.):
            return None, None
        weights /= weights.sum()
        selected = np.einsum('sp,spi->i', weights, gradients)
        rate = float(selected @ forward)
        alignment = rate / np.linalg.norm(selected @ physical_basis)
        if alignment <= np.sqrt(np.finfo(float).eps):
            return None, None
        return selected / rate, dict(family=family, contributors=int(np.count_nonzero(weights)),
                                     rate=rate, alignment=float(alignment))

    dual_norm = np.linalg.norm(gradients @ physical_basis, axis=-1)
    alignment = np.divide(slope, dual_norm, out=np.zeros_like(slope), where=dual_norm > 0.)
    station, point = np.unravel_index(np.argmax(alignment), alignment.shape)
    if alignment[station, point] <= np.sqrt(np.finfo(float).eps):
        return None, None
    selected = gradients[station, point]
    rate = slope[station, point]
    # Масштаб приращения задаёт прежняя физическая длина шага. Направление точки
    # фиксируется на итерации и не заменяет проверку сжатия ASD.
    return selected / rate, dict(family=family, point=int(first_point + point + 1), station=int(station - 1),
                                 rate=float(rate), alignment=float(alignment[station, point]))


def choose_phase_seed(law, witness, current, secant, seed, phase, width, offset, direction, load_scale,
                      physical_basis, require_time):
    """Сравнивает стартовые невязки на одной плоскости без принятия материальной истории."""
    def residual(trial):
        require_time()
        response = law.evaluate(trial[:-1], offset + trial[-1] * load_scale * direction, verify=True)
        return max(response['weak'], response['force_error']) / response['tolerance']

    scores = {'secant': residual(seed)}
    selected = 'secant'
    if scores[selected] <= 1.:
        return seed, dict(selected=selected, residuals=scores)
    for name, distance in (('anchor_tangent', 0.), ('secant_tangent', .05 * width)):
        sample = current + distance * secant
        tangent, _ = tangent_direction(law, witness, sample[:-1], secant,
                                       offset + sample[-1] * load_scale * direction,
                                       direction, load_scale, physical_basis, require_time)
        projection = float(phase @ tangent[:-1])
        if tangent is secant or projection <= 0. or law.norm(tangent[:-1]) > 2.5 * projection:
            continue
        trial = current + (width / projection) * tangent
        if trial[-1] <= 0.:
            continue
        scores[name] = residual(trial)
        if scores[name] < scores[selected]:
            selected = name
            seed = trial
    return seed, dict(selected=selected, residuals=scores)


def choose_reopened_seed(law, current, vector, seed, phase, width, minimum_fraction, offset, direction,
                         load_scale, reaction_scale, require_time):
    """Сравнивает старт по фактической невязке внутри одного повторно открытого окна."""
    projection = float(phase @ vector[:-1])
    if projection <= 0. or minimum_fraction == 1.:
        return seed
    best, best_score = seed, float('inf')
    candidates = [seed]
    for fraction in (minimum_fraction, .5 * (1. + minimum_fraction), 1.):
        trial = current + (fraction * width / projection) * vector
        if trial[-1] > 0. and law.norm(trial[:-1] - current[:-1]) <= 2.5 * width:
            candidates.append(trial)
    for trial in candidates:
        require_time()
        target = offset + trial[-1] * load_scale * direction
        check = law.evaluate(trial[:-1], target, verify=True)
        if check['force_error'] / check['tolerance'] >= best_score:
            continue
        if reaction_scale is not None:
            check = verify_weak_reactions(law, trial[:-1], target, check, reaction_scale, require_time)
        score = max(check['weak'], check['force_error']) / check['tolerance']
        if score < best_score:
            best, best_score = trial, score
    return best


def solve_phase_linear(objective, rows, bounds, variable_bounds, equality, require_time, origin=None):
    """Включает физический радиус принятия в линейную поправку опорными плоскостями шара."""
    if origin is None:
        return linprog(objective, A_ub=rows, b_ub=bounds, bounds=variable_bounds,
                       **equality, method='highs', options={'time_limit': require_time()})
    for cut in range(9):
        result = linprog(objective, A_ub=rows, b_ub=bounds, bounds=variable_bounds,
                         **equality, method='highs', options={'time_limit': require_time()})
        if not result.success:
            return result
        position = origin + result.x[:len(origin)]
        distance = np.linalg.norm(position)
        if distance <= 2.5:
            return result
        if cut == 8:
            result.success = False
            result.status = 4
            result.message = 'Линейная поправка вышла за физический радиус после восьми отсечений.'
            return result
        normal = position / distance
        rows = np.vstack((rows, np.r_[normal, np.zeros(len(result.x) - len(normal))]))
        bounds = np.r_[bounds, 2.5 * (1. - 1.e-7) - normal @ origin]


def correct_feasible(law, phase, width, reference, seed, offset, direction, load_scale, physical_basis, require_time,
                     timings, resultant_witness, preferred_residual, adaptive_linear_target, damp_correction,
                     scaled_difference, center_load, minimum_phase_fraction, local_linear_margin=False,
                     bounded_phase_radius=False, reorient_phase=False, reaction_scale=None, decouple_load=False):
    """Ищет малую поправку до допустимой невязки на плоскости или в интервале фаз."""
    value = seed.copy()
    size = len(value)
    reaction_count = 0 if reaction_scale is None else len(reaction_scale)
    phase_row = np.r_[phase @ physical_basis, np.zeros(1 + reaction_count)]
    equality = np.r_[phase_row, 0.][None, :]
    phase_window = minimum_phase_fraction < 1.
    phase_rows = np.vstack((equality, -equality)) if phase_window else np.empty((0, size + reaction_count + 1))
    unit = np.eye(size)[:-1] if decouple_load else np.eye(size)
    box_count = 2 * len(unit)
    box = np.c_[np.vstack((unit, -unit)), np.zeros((box_count, reaction_count)), -np.ones(box_count)]
    field_bounds = [(-1., 1.)] * (size - 1)
    failure = {'step': width}
    residual_history = []
    load_corrections = 0
    for iteration in range(4):
        require_time()
        factor = value[-1] * load_scale
        if factor <= 0.:
            break
        target = offset + factor * direction
        started = monotonic()
        check = law.evaluate(value[:-1], target, verify=True)
        timings['response'] += monotonic() - started
        if center_load:
            started = monotonic()
            centered, check = correct_load_coordinate(law, value, seed, width, offset, direction, load_scale, check)
            timings['load_centering'] += monotonic() - started
            if centered is not value:
                load_corrections += 1
                value = centered
                factor = value[-1] * load_scale
                target = offset + factor * direction
            failure['load_corrections'] = load_corrections
        if reaction_scale is not None:
            check = verify_weak_reactions(law, value[:-1], target, check, reaction_scale, require_time)
        # Фазовый радиус ограничивает смещение поля. Поправку силы определяют уравнения,
        # в которых заданный общий множитель входит линейно.
        load_bound = (-value[-1] / width, None) if decouple_load else (-1., 1.)
        physical_bounds = field_bounds + [load_bound] + [(None, None)] * reaction_count
        projection = float(phase @ (value[:-1] - reference[:-1]))
        phase_error = max(0., minimum_phase_fraction * width - projection, projection - width)
        movement = law.norm(value[:-1] - reference[:-1])
        residual_ratio = max(check['weak'], check['force_error']) / check['tolerance']
        residual_history.append(residual_ratio)
        failure.update(residual_ratio=residual_ratio,
                       lambda_trial=factor, iteration=iteration, phase_error=phase_error, movement=movement)
        if (reorient_phase and residual_ratio <= preferred_residual and phase_error <= 1.e-4 * width
                and 2.5 * width < movement <= 12. * width):
            failure['_orientation_candidate'] = value.copy()
        if (residual_ratio <= preferred_residual
                and phase_error <= 1.e-4 * width and movement <= 2.5 * width):
            started = monotonic()
            measures = law.criteria(value[:-1])
            timings['criteria'] += monotonic() - started
            require_time()
            return value, dict(lam=factor, step=width, movement=movement, phase_error=phase_error,
                               material=measures, use=max(measures.values()), corrections=iteration,
                               residual_history=residual_history,
                               **({'phase_projection': projection} if phase_window else {}),
                               **({'load_corrections': load_corrections} if center_load else {}),
                               adaptive_affine='affine_minimum' in failure, **check)
        if iteration == 3:
            break
        if scaled_difference:
            started = monotonic()
            weak, changes = scaled_force_differences(law, value, target, direction, load_scale, physical_basis,
                                                     width, check['tolerance'], require_time)
            timings['tangent'] += monotonic() - started
        else:
            # Реакции связей исключены тем же ортогональным проектором, что и при итоговой проверке.
            started = monotonic()
            weak = law.free @ law.evaluate(value[:-1], target) / check['tolerance']
            timings['response'] += monotonic() - started
            started = monotonic()
            if resultant_witness is None:
                tangent = law.tangent(require_time)
            else:
                tangent, force_tangent = native_tangents(law, resultant_witness, require_time)
            timings['tangent'] += monotonic() - started
            changes = np.c_[tangent @ physical_basis, -law.load_column * load_scale]
            changes = width * (law.free @ changes) / check['tolerance']
            if resultant_witness is not None:
                force_residual = (np.array(check['forces']) - target) / law.section.scale / check['tolerance']
                force_changes = np.c_[force_tangent @ physical_basis, -direction * load_scale / law.section.scale]
                weak = np.r_[weak, force_residual]
                changes = np.vstack((changes, width * force_changes / check['tolerance']))
        if reaction_scale is not None:
            # Реакции входят только в слабые уравнения. Длины и фаза относятся к полю деформаций.
            support = law.reaction / reaction_scale
            support = np.pad(support, ((0, len(weak) - len(support)), (0, 0)))
            changes = np.c_[changes, support]
        # Цель линейной поправки оставляет запас для последующей нелинейной проверки.
        margin = min(.95, .98 * preferred_residual)
        if local_linear_margin:
            # Поблизости от допусковой границы малая поправка снижает риск смены ветви материала.
            excess = max(0., residual_ratio - preferred_residual)
            margin = preferred_residual - min(preferred_residual - margin, max(1.e-8, excess))
        rows = np.c_[np.vstack((changes, -changes)), np.zeros(2 * len(weak))]
        # Поправка меняет поле в масштабе width. Интервал фазы остаётся жёстким ограничением.
        phase_rhs = [1. - projection / width, projection / width - minimum_phase_fraction] if phase_window else []
        exact_phase = {} if phase_window else dict(A_eq=equality, b_eq=[(width - projection) / width])
        origin = physical_basis.T @ law.metric @ (value[:-1] - reference[:-1]) / width if bounded_phase_radius else None
        started = monotonic()
        objective = np.r_[np.zeros(size + reaction_count), 1.]
        correction = solve_phase_linear(objective, np.vstack((rows, box, phase_rows)),
                                        np.r_[margin - weak, margin + weak, np.zeros(box_count), phase_rhs],
                                        physical_bounds + [(0., 1.)], exact_phase, require_time, origin)
        if not correction.success and adaptive_linear_target:
            # Если запас недостижим на этой фазе, минимизируем саму невязку в той же области поправок.
            minimax_rows = np.c_[np.vstack((changes, -changes)), -np.ones(2 * len(weak))]
            candidate = solve_phase_linear(objective, np.vstack((minimax_rows, phase_rows)),
                                           np.r_[-weak, weak, phase_rhs], physical_bounds + [(0., None)],
                                           exact_phase, require_time, origin)
            if candidate.success:
                failure['affine_minimum'] = float(candidate.x[-1])
                if candidate.x[-1] <= preferred_residual:
                    correction = candidate
        timings['linear_program'] += monotonic() - started
        failure['linear_status'] = int(correction.status)
        if not correction.success or np.max(np.abs(correction.x[:size])) <= 1.e-10:
            break
        delta = width * np.r_[physical_basis @ correction.x[:size - 1], correction.x[size - 1]]
        if not damp_correction:
            value += delta
            continue
        for fraction in (1., .5, .25, .125, .0625):
            require_time()
            candidate = value + fraction * delta
            if candidate[-1] <= 0.:
                continue
            candidate_target = offset + candidate[-1] * load_scale * direction
            started = monotonic()
            proof = law.evaluate(candidate[:-1], candidate_target, verify=True)
            if reaction_scale is not None:
                proof = verify_weak_reactions(law, candidate[:-1], candidate_target, proof, reaction_scale, require_time)
            timings['response'] += monotonic() - started
            ratio = max(proof['weak'], proof['force_error']) / proof['tolerance']
            if ratio < failure['residual_ratio']:
                value = candidate
                failure['damping'] = fraction
                break
        else:
            failure['no_descent'] = True
            break
    failure['residual_history'] = residual_history
    return None, failure


def follow_feasible(witness, section, grid, material, limit, rows, loads, offset, direction, anchor, seconds, maximum_step,
                    vectorized_criteria, resultant_constraints, preferred_residual, maximum_trials,
                    adaptive_linear_target, damp_correction, chord_span, scaled_difference, center_load,
                    tangent_mode, tangent_lookahead, strain_family, minimum_phase_fraction, *, envelope_phase=None,
                    outgoing_tangent_reserve=False, soft_tangent_subspace=False, local_linear_margin=False,
                    bounded_phase_radius=False, reorient_phase=False, minimax_reactions=False,
                    prefer_lower_seed_residual=False, decouple_load=False, initial_step=None, reopen_after_contraction=False,
                    overlap_reopened_windows=False, recenter_reopened_seed=False):
    """Продолжает ветвь через проверку секущего прогноза и ограниченную линейную поправку."""
    started = monotonic()

    def require_time():
        remaining = seconds - (monotonic() - started)
        if remaining <= 0.:
            raise TimeoutError('Время независимого продолжения истекло.')
        return remaining

    law = witness['Equilibrium'](section, material, limit, direction)
    reaction_scale = np.max(np.abs(law.reaction), axis=0) if minimax_reactions else None
    if reaction_scale is not None and np.any(reaction_scale <= 0.):
        raise ValueError('Нулевой столбец реакции линейной связи.')
    if vectorized_criteria:
        law.witness = witness['CompressionWitness'](witness['OPS'], section, material, limit)
    if envelope_phase:
        envelope_class = run_path(str(HERE / 'AnnulusEnvelopeDissipation.py'))['EnvelopeDissipation']
        envelope = envelope_class(law.witness, section.points[:section.nc, 2])
        envelope_operators = law.strain[:, :section.nc].reshape(-1, 6, law.basis.shape[1])
        envelope_attempts = envelope_steps = 0
        envelope_time = 0.
    scale = 1. / np.linalg.norm(law.load_column)
    physical_basis = np.linalg.solve(np.linalg.cholesky(law.metric).T, np.eye(law.basis.shape[1]))
    for row, strain in zip(rows[:anchor], grid[-1][:anchor], strict=True):
        require_time()
        law.material.response(strain, accept=True)
        if law.witness is not None:
            law.witness.commit(law.witness.evaluate(row[2:2+section.physical]))
    previous, current = [np.r_[law.coordinates(row[2:]), row[1] / scale] for row in rows[anchor-1:anchor+1]]
    anchor_check = law.evaluate(current[:-1], loads[anchor], verify=True)
    if minimax_reactions:
        anchor_check = verify_weak_reactions(law, current[:-1], loads[anchor], anchor_check, reaction_scale, require_time)
    assert max(anchor_check['weak'], anchor_check['force_error']) <= anchor_check['tolerance'], (anchor + 1, anchor_check)
    law.commit(current[:-1])
    zero_increment = law.evaluate(current[:-1], loads[anchor], verify=True)
    if minimax_reactions:
        zero_increment = verify_weak_reactions(law, current[:-1], loads[anchor], zero_increment, reaction_scale, require_time)
    fields, accepted = [current.copy()], []
    width = min(maximum_step, law.norm(current[:-1] - previous[:-1]))
    if initial_step is not None:
        width = initial_step
    minimum_width = maximum_step / 2**14
    anchor_width, postponed_width = width, None
    anchor_refusals, reopened_probes, reopened_acceptances = 0, 0, 0
    reopened = False
    direction_history = deque((np.r_[law.coordinates(row[2:]), row[1] / scale]
                               for row in rows[max(0, anchor-chord_span):anchor]), maxlen=chord_span+1)
    direction_history.append(current)
    timings = dict(preparation=monotonic() - started, response=0., tangent=0., linear_program=0.,
                   criteria=0., criteria_audit=0., commit=0., cleanup=0., load_centering=0.)
    rejected = 0
    criterion_audit = None
    status = 'step_limit'
    trials = 0
    long_chord_trials = 0
    rejected_tail = []
    forecast = None
    has_tangent = False
    forecast_audit = None
    nullities = set()
    tangent_forecasts = 0
    tangent_recoveries = 0
    outgoing_probes = outgoing_recoveries = 0
    redirected_probes = redirected_recoveries = 0
    strain_steps = 0
    strain_phase = None
    strain_audit = None
    seed_choices = []
    reserve_tangent = tangent_mode in ('after_rejection', 'step_floor')
    try:
        while maximum_trials is None or trials < maximum_trials:
            require_time()
            trials += 1
            movement = current - previous
            previous_width = law.norm(movement[:-1])
            if len(direction_history) > 2:
                chord = current - direction_history[0]
                dot = float(chord[:-1] @ law.metric @ movement[:-1])
                if dot > .5 * law.norm(chord[:-1]) * law.norm(movement[:-1]):
                    movement = chord
                    long_chord_trials += 1
            secant = movement / law.norm(movement[:-1])
            if strain_family and strain_audit is None:
                strain_phase, strain_audit = local_strain_phase(law, current[:-1], secant[:-1], physical_basis,
                                                               strain_family)
            if tangent_mode == 'always':
                predictor_order = (True,)
            elif tangent_mode == 'after_rejection' or (tangent_mode == 'step_floor' and width * .5 < minimum_width):
                predictor_order = (False, True)
            else:
                predictor_order = (False,)
            phases = [(use_tangent, False, None) for use_tangent in predictor_order]
            if envelope_phase in ('primary', 'conditioned'):
                phases.insert(0, (False, True, None))
            elif envelope_phase == 'after_rejection':
                phases.append((False, True, None))
            outgoing_widths = ()
            if outgoing_tangent_reserve and (width >= .95 * min(previous_width, maximum_step)
                                             or width <= 2. * minimum_width):
                outgoing_widths = sorted({min(maximum_step, multiple * previous_width) for multiple in (4., 8., 16.)})
                phases.extend((True, False, sample_width) for sample_width in outgoing_widths)
            for use_tangent, use_energy, sample_width in phases:
                vector = secant
                if use_energy:
                    energy_started = monotonic()
                    energetic_phase, energetic_audit = envelope.phase(
                        envelope_operators, current[:-1], secant[:-1], physical_basis, width)
                    envelope_time += monotonic() - energy_started
                    if energetic_phase is None:
                        continue
                    if envelope_phase == 'conditioned':
                        # Обе нормали имеют единичную проекцию на секущую в физической метрике.
                        # Ограничиваем поперечную часть, сохраняя угол нормали с секущей до 45 градусов.
                        geometric_phase = law.metric @ secant[:-1]
                        lateral = energetic_phase - geometric_phase
                        dual_norm = np.linalg.norm(lateral @ physical_basis)
                        share = 1. / max(1., dual_norm)
                        energetic_phase = geometric_phase + share * lateral
                        energetic_audit['envelope_share'] = share
                if sample_width is not None:
                    # Читаем касательную дальше по секущей, оставляя принятый материал неизменным.
                    sampled = current + sample_width * secant
                    if sampled[-1] <= 0.:
                        continue
                    started_at = monotonic()
                    vector, outgoing_audit = tangent_direction(
                        law, witness, sampled[:-1], secant, offset + sampled[-1] * scale * direction,
                        direction, scale, physical_basis, require_time, soft_tangent_subspace)
                    timings['tangent'] += monotonic() - started_at
                    outgoing_probes += 1
                    if vector is secant:
                        continue
                elif use_tangent:
                    # Отказ меняет только пробу. Касательная относится к последнему принятому полю.
                    if forecast is None:
                        started_at = monotonic()
                        # Читающая проба со стороны движения не меняет принятую историю материала.
                        sample = current[:-1] + tangent_lookahead * (current[:-1] - previous[:-1])
                        forecast, forecast_audit = tangent_direction(
                            law, witness, sample, secant, offset + current[-1] * scale * direction,
                            direction, scale, physical_basis, require_time, soft_tangent_subspace)
                        has_tangent = forecast is not secant
                        timings['tangent'] += monotonic() - started_at
                        tangent_forecasts += 1
                        nullities.add(forecast_audit['nullity'])
                    if reserve_tangent and not has_tangent:
                        if outgoing_widths:
                            continue
                        break
                    vector = forecast
                phase = strain_phase if strain_phase is not None else law.metric @ vector[:-1]
                if use_energy:
                    phase = energetic_phase
                    envelope_attempts += 1
                seed = current + width * vector
                if sample_width is not None:
                    # Возвращаем прогноз на запрошенную плоскость по касательной пробной стороны.
                    projection = float(phase @ vector[:-1])
                    if projection > 1.e-12:
                        candidate = sampled + ((width - phase @ (sampled[:-1] - current[:-1])) / projection) * vector
                        if law.norm(candidate[:-1] - current[:-1]) <= 2.5 * width:
                            seed = candidate
                if prefer_lower_seed_residual and not use_tangent and not use_energy:
                    seed, choice = choose_phase_seed(law, witness, current, secant, seed, phase, width,
                        offset, direction, scale, physical_basis, require_time)
                    seed_choices.append(dict(trial=trials, width=width, **choice))
                if recenter_reopened_seed and postponed_width is not None:
                    seed = choose_reopened_seed(law, current, vector, seed, phase, width, minimum_phase_fraction,
                                                offset, direction, scale, reaction_scale, require_time)
                value, report = correct_feasible(law, phase, width, current, seed,
                                                 offset, direction, scale, physical_basis, require_time, timings,
                                                 witness if resultant_constraints else None, preferred_residual,
                                                 adaptive_linear_target, damp_correction, scaled_difference, center_load,
                                                 minimum_phase_fraction, local_linear_margin, bounded_phase_radius,
                                                 reorient_phase=reorient_phase and not use_energy and strain_phase is None,
                                                 reaction_scale=reaction_scale, decouple_load=decouple_load)
                redirected = report.pop('_orientation_candidate', None)
                if value is None and redirected is not None:
                    # Отдалённое равновесие используется только для направления пробы.
                    # Ширина, принятая история и все условия приёмки остаются у исходной задачи.
                    change = redirected - current
                    distance = law.norm(change[:-1])
                    alignment = float(secant[:-1] @ law.metric @ change[:-1]) / distance
                    if alignment >= .1:
                        change /= distance
                        redirected_probes += 1
                        value, redirected_report = correct_feasible(
                            law, law.metric @ change[:-1], width, current, current + width * change,
                            offset, direction, scale, physical_basis, require_time, timings,
                            witness if resultant_constraints else None, preferred_residual, adaptive_linear_target,
                            damp_correction, scaled_difference, center_load, minimum_phase_fraction,
                            local_linear_margin, bounded_phase_radius, reaction_scale=reaction_scale,
                            decouple_load=decouple_load)
                        if value is not None:
                            report = redirected_report
                            report['phase_redirection'] = dict(source_distance=distance, alignment=alignment)
                if (use_tangent or reserve_tangent or use_energy or strain_audit is not None or reorient_phase
                        or minimum_phase_fraction < 1.) and value is not None:
                    # Новое поле должно сохранять положительную проекцию на предыдущую секущую.
                    report['forward_projection'] = float(secant[:-1] @ law.metric @ (value[:-1] - current[:-1]))
                    if report['forward_projection'] <= 0.:
                        value = None
                if use_energy and value is not None:
                    energy_started = monotonic()
                    increment = envelope.increment(envelope_operators @ value[:-1], audit=envelope_steps == 0)
                    envelope_time += monotonic() - energy_started
                    if increment <= 0.:
                        value = None
                    else:
                        report['envelope_phase'] = dict(increment=increment, **energetic_audit)
                if value is not None:
                    # Решённая точка за пределом материала остаётся основанием для уменьшения шага.
                    if sample_width is not None:
                        report['outgoing_tangent'] = dict(sample_width=sample_width, **outgoing_audit)
                    break
            if value is None or report['use'] > 1.:
                rejected += 1
                rejected_tail = [*rejected_tail[-11:], report]
                anchor_refusals += 1
                width *= np.sqrt(.5) if overlap_reopened_windows and postponed_width is not None else .5
                if reopen_after_contraction:
                    if postponed_width is not None and width <= anchor_width:
                        width, postponed_width = postponed_width, None
                    if not reopened and (anchor_refusals >= 3 or width < minimum_width):
                        larger = min(maximum_step, 8. * previous_width)
                        if larger >= 2. * anchor_width:
                            width, postponed_width = larger, width
                            reopened = True
                            reopened_probes += 1
                if width < minimum_width:
                    status = 'small_step_without_local_equilibrium'
                    break
                continue
            if law.witness is not None and criterion_audit is None:
                checked_at = monotonic()
                full_measures = law.material.criteria()
                np.testing.assert_allclose(full_measures['concrete'], report['material']['concrete'], rtol=0., atol=1.e-10)
                criterion_audit = full_measures['concrete']
                timings['criteria_audit'] += monotonic() - checked_at
            require_time()
            committed_at = monotonic()
            law.commit(value[:-1])
            timings['commit'] += monotonic() - committed_at
            previous, current = current, value
            forecast = None
            if strain_audit is not None:
                report['strain_coordinate'] = strain_audit
                strain_steps += 1
                strain_phase = strain_audit = None
            direction_history.append(current)
            fields.append(current.copy())
            if reserve_tangent:
                report['tangent_recovery'] = use_tangent
                tangent_recoveries += int(use_tangent)
            if soft_tangent_subspace and use_tangent:
                tangent_audit = forecast_audit if sample_width is None else outgoing_audit
                if 'soft_modes' in tangent_audit:
                    report['soft_tangent'] = tangent_audit
            outgoing_recoveries += int('outgoing_tangent' in report)
            redirected_recoveries += int('phase_redirection' in report)
            if envelope_phase:
                envelope_steps += int('envelope_phase' in report)
            if postponed_width is not None:
                report['reopened_window'] = True
                reopened_acceptances += 1
            accepted.append(report)
            rejected_tail.clear()
            if report['use'] >= .99:
                status = 'near_material_limit'
                break
            growth = 1.4 if report['corrections'] == 0 else 1.15
            width = min(maximum_step, growth * report.get('phase_projection', width))
            if minimum_phase_fraction < 1.:
                width = max(minimum_width, width)
            anchor_width, postponed_width = width, None
            anchor_refusals = 0
            reopened = False
    except TimeoutError:
        status = 'time_limit'
    finally:
        cleanup_at = monotonic()
        witness['OPS'].wipe()
        timings['cleanup'] = monotonic() - cleanup_at
    result = dict(status=status, start_history=anchor + 1, start_lambda=float(rows[anchor, 1]), anchor=anchor_check,
                zero_increment=zero_increment,
                tangent_forecasts=tangent_forecasts, last_tangent_forecast=forecast_audit,
                tangent_nullities=sorted(nullities), tangent_recoveries=tangent_recoveries,
                strain_steps=strain_steps,
                accepted=accepted, rejected=rejected, rejected_tail=rejected_tail, trials=trials, long_chord_trials=long_chord_trials,
                seconds=monotonic() - started, evaluations=law.nfev,
                jacobians=law.njev, timings=timings, criterion_audit=criterion_audit,
                criterion_checks=0 if law.witness is None else law.witness.witness_checks,
                criterion_witness_error=0. if law.witness is None else law.witness.max_witness_error,
                maximum_admissible_lambda=max([float(rows[:anchor+1, 1].max()), *(row['lam'] for row in accepted)]))
    if envelope_phase:
        result['envelope_phase'] = dict(mode=envelope_phase, attempts=envelope_attempts,
                                        accepted=envelope_steps, seconds=envelope_time)
    if outgoing_tangent_reserve:
        result['outgoing_tangent_reserve'] = dict(probes=outgoing_probes, accepted=outgoing_recoveries)
    if reorient_phase:
        result['phase_redirection'] = dict(probes=redirected_probes, accepted=redirected_recoveries)
    if prefer_lower_seed_residual:
        result['phase_seed_choices'] = seed_choices
    if reopen_after_contraction:
        result['window_reopening'] = dict(probes=reopened_probes, accepted=reopened_acceptances)
    return result, np.asarray(fields)[:, :-1] @ law.basis.T


def run(folder, seconds, maximum_step, anchor_field, jacobian, feasible_corrector, vectorized_criteria,
        resultant_constraints, preferred_residual, maximum_trials, adaptive_linear_target, damp_correction,
        resume_reports, chord_span, scaled_difference, center_load, tangent_mode, tangent_lookahead, strain_family,
        minimum_phase_fraction, *, isolated=False, masked=False, envelope_phase=None, outgoing_tangent_reserve=False,
        soft_tangent_subspace=False, local_linear_margin=False, bounded_phase_radius=False, reorient_phase=False,
        minimax_reactions=False, prefer_lower_seed_residual=False, decouple_load=False, initial_step=None,
        reopen_after_contraction=False, overlap_reopened_windows=False, recenter_reopened_seed=False):
    witness = OPERATORS['test_operators']()
    if isolated or masked:
        grid, material, limit, section, rows, offset, direction, source_sha = read_native_case(folder, witness, isolated)
    else:
        grid = witness['DATA']['read_grid'](folder / 'TestHollowGrid100.bin')
        material, limit = witness['DATA']['read_material'](folder / 'TestHollowMaterial.bin')
        section = witness['REBALANCE']['Operator'](folder / 'TestHollowEquations.bin', grid)
        rows = np.array(REPLAY['read_states']((folder / 'TestReplayInput.bin').read_bytes()))
        with ZipFile(REFERENCE) as archive:
            reference = json.loads(archive.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
        offset, direction = load_path(reference, grid[1])
        np.testing.assert_allclose(rows[-1, 0] * offset + rows[-1, 1] * direction, grid[2][:, 0], rtol=1.e-12)
        np.testing.assert_allclose(section.b @ rows[:, 2:].T, grid[-1].transpose(1, 2, 3, 0), rtol=1.e-9, atol=1.e-14)
    trace = rows[:, 1]
    design = int(np.flatnonzero(np.all(rows[:, :2] == 1., axis=1))[0])
    loads = rows[:, 0, None] * offset + trace[:, None] * direction
    resumed_fields = 0
    for resume_report in resume_reports or ():
        saved = json.loads(resume_report.read_text(encoding='utf-8'))
        if isolated:
            assert saved['isolated_branch_sha256'] == source_sha
            assert saved['load_direction'] == direction.tolist()
        if masked:
            assert saved['masked_branch_sha256'] == source_sha
            assert saved['fixed_loads'] == offset.tolist() and saved['load_direction'] == direction.tolist()
        fields = np.load(resume_report.with_suffix('.npy'), allow_pickle=False)
        index = saved['start_history'] - 1
        accepted = saved['accepted']
        assert accepted and design < index < len(rows) and fields.shape == (len(accepted) + 1, section.physical)
        if resumed_fields and index != len(rows) - 1:
            raise ValueError('Следующий протокол должен начинаться с последнего поля предыдущего.')
        np.testing.assert_allclose(saved['start_lambda'], rows[index, 1], rtol=1.e-12)
        np.testing.assert_allclose(fields[0], rows[index, 2:2+section.physical], rtol=1.e-9, atol=1.e-14)
        physical = np.pad(fields[1:], ((0, 0), (0, section.n - section.physical)))
        factors = np.array([field['lam'] for field in accepted])
        rows = np.vstack((rows[:index+1], np.c_[np.ones(len(physical)), factors, physical]))
        tensors = np.moveaxis(section.b @ physical.T, -1, 0)
        grid = (*grid[:-1], np.concatenate((grid[-1][:index+1], tensors)))
        resumed_fields += len(accepted)
    if resume_reports:
        trace = rows[:, 1]
        loads = rows[:, 0, None] * offset + trace[:, None] * direction
    # Гибридный стенд принимает внутреннюю точку записи; корректор допустимости также принимает последнее поле.
    anchor = anchor_field - 1 if anchor_field else len(trace) - (1 if resume_reports and feasible_corrector else 2)
    last_anchor = len(trace) - (1 if feasible_corrector else 2)
    if not design < anchor <= last_anchor:
        raise ValueError('Опора должна находиться на принятой ветви после заданного НДС.')
    if feasible_corrector:
        result, fields = follow_feasible(witness, section, grid, material, limit, rows, loads, offset, direction,
                                         anchor, seconds, maximum_step, vectorized_criteria, resultant_constraints,
                                         preferred_residual, maximum_trials, adaptive_linear_target, damp_correction, chord_span,
                                         scaled_difference, center_load, tangent_mode, tangent_lookahead, strain_family,
                                         minimum_phase_fraction, envelope_phase=envelope_phase,
                                         outgoing_tangent_reserve=outgoing_tangent_reserve,
                                         soft_tangent_subspace=soft_tangent_subspace, local_linear_margin=local_linear_margin,
                                         bounded_phase_radius=bounded_phase_radius, reorient_phase=reorient_phase,
                                         minimax_reactions=minimax_reactions,
                                         prefer_lower_seed_residual=prefer_lower_seed_residual, decouple_load=decouple_load,
                                         initial_step=initial_step, reopen_after_contraction=reopen_after_contraction,
                                         overlap_reopened_windows=overlap_reopened_windows,
                                         recenter_reopened_seed=recenter_reopened_seed)
    else:
        args = SimpleNamespace(cold=False, fast_criteria=False, start_after_design=anchor - design,
                               seconds=seconds, maximum_step=maximum_step, jacobian=jacobian,
                               stress_only=False, rotate_phase=True)
        result, fields = witness['continue_branch'](args, section, grid[-1], trace, loads, offset, direction, material, limit, design)
    result['jacobian_method'] = 'native' if feasible_corrector else jacobian
    result['feasible_corrector'] = feasible_corrector
    result['vectorized_criteria'] = vectorized_criteria
    result['resultant_constraints'] = resultant_constraints
    result['preferred_residual'] = preferred_residual
    result['requested_seconds'] = seconds
    result['adaptive_linear_target'] = adaptive_linear_target
    result['damp_correction'] = damp_correction
    result['resumed_fields'] = resumed_fields
    result['chord_span'] = chord_span
    result['scaled_difference'] = scaled_difference
    result['center_load'] = center_load
    result['tangent_predictor'] = tangent_mode == 'always'
    result['tangent_mode'] = tangent_mode
    result['tangent_lookahead'] = tangent_lookahead
    result['strain_family'] = strain_family
    result['minimum_phase_fraction'] = minimum_phase_fraction
    if local_linear_margin:
        result['local_linear_margin'] = True
    if soft_tangent_subspace:
        result['soft_tangent_subspace'] = True
    if bounded_phase_radius:
        result['bounded_phase_radius'] = True
    if minimax_reactions:
        result['minimax_reactions'] = True
    if decouple_load:
        result['decouple_load_correction'] = True
    if initial_step is not None:
        result['initial_step'] = initial_step
    if overlap_reopened_windows:
        result['overlap_reopened_windows'] = True
    if recenter_reopened_seed:
        result['recenter_reopened_seed'] = True
    if isolated:
        result['isolated_branch_sha256'] = source_sha
        result['load_direction'] = direction.tolist()
    if masked:
        result['masked_branch_sha256'] = source_sha
        result['fixed_loads'] = offset.tolist()
        result['load_direction'] = direction.tolist()
    return result, fields


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    parser.add_argument('output', type=Path)
    source = parser.add_mutually_exclusive_group()
    source.add_argument('--isolated', action='store_true', help='Продолжать холодный опыт с одиночным усилием.')
    source.add_argument('--masked', action='store_true', help='Продолжать холодный опыт с измеренной маской усилий.')
    parser.add_argument('--seconds', default=120., type=float)
    parser.add_argument('--maximum-step', default=.25, type=float, help='Наибольший шаг тензорной длины в промилле.')
    parser.add_argument('--initial-step', type=float, help='Начальная ширина независимого продолжения в промилле.')
    parser.add_argument('--reopen-after-contraction', action='store_true',
                        help='После серии отказов один раз пробовать более широкое окно на той же принятой истории.')
    parser.add_argument('--overlap-reopened-windows', action='store_true',
                        help='Делить повторно открытые фазовые окна с перекрытием.')
    parser.add_argument('--recenter-reopened-seed', action='store_true',
                        help='Сравнивать начальные прогнозы внутри повторно открытого фазового окна.')
    parser.add_argument('--anchor-field', type=int, help='Номер опорного поля, начиная с единицы.')
    parser.add_argument('--jacobian', choices=('native', 'reused'), default='reused')
    parser.add_argument('--feasible-corrector', action='store_true', help='Проверять прогноз до поиска минимальной допустимой поправки.')
    parser.add_argument('--vectorized-criteria', action='store_true', help='Вычислять пределы по всем точкам с нативной сверкой определяющей точки.')
    parser.add_argument('--resultant-constraints', action='store_true', help='Включать шесть физических усилий в ограничения поправки.')
    parser.add_argument('--preferred-residual', default=1., type=float, help='Внутренняя цель приёмки в долях штатного допуска равновесия.')
    parser.add_argument('--maximum-trials', type=int, help='Предел числа проб при воспроизведении диагностической серии.')
    parser.add_argument('--adaptive-linear-target', action='store_true', help='При отказе цели искать достижимую невязку в той же фазе.')
    parser.add_argument('--local-linear-margin', action='store_true', help='Уменьшать запас линейной поправки рядом с допуском равновесия.')
    parser.add_argument('--bounded-phase-radius', action='store_true', help='Учитывать допустимую длину поля внутри линейной поправки.')
    parser.add_argument('--reorient-phase', action='store_true', help='Переориентировать фазу по уравновешенной пробе вне допустимого радиуса.')
    parser.add_argument('--minimax-reactions', action='store_true', help='Восстанавливать реакции связей по максимальному слабому остатку.')
    parser.add_argument('--damp-correction', action='store_true', help='Проверять убывание фактической невязки при демпфировании поправки.')
    parser.add_argument('--resume-report', type=Path, action='append',
                        help='Предыдущие истории с полями .npy в порядке записи. Для гибридного поиска выбирается внутренняя опора.')
    parser.add_argument('--chord-span', type=int, default=1, help='Число последних принятых шагов для ориентации фазовой плоскости.')
    parser.add_argument('--scaled-difference', action='store_true', help='Строить разностную производную на масштабе фазового шага.')
    parser.add_argument('--center-load', action='store_true', help='Уменьшать невязку по λ при фиксированном поле и фазе.')
    parser.add_argument('--decouple-load-correction', action='store_true',
                        help='Ограничивать фазовым радиусом только поле, сохраняя уравнения для λ.')
    predictors = parser.add_mutually_exclusive_group()
    predictors.add_argument('--tangent-predictor', dest='tangent_mode', action='store_const', const='always',
                            help='Строить прогноз по наименее жёсткому направлению полной касательной.')
    predictors.add_argument('--tangent-after-rejection', dest='tangent_mode', action='store_const', const='after_rejection',
                            help='Проверять касательную при отказе секущей до уменьшения шага.')
    predictors.add_argument('--tangent-at-step-floor', dest='tangent_mode', action='store_const', const='step_floor',
                            help='Проверять касательную только перед исчерпанием диапазона шагов.')
    parser.set_defaults(tangent_mode='secant')
    parser.add_argument('--tangent-lookahead', default=0., type=float,
                        help='Доля предыдущего приращения для чтения касательной со стороны движения.')
    parser.add_argument('--outgoing-tangent-reserve', action='store_true',
                        help='После отказа проверять касательную на пробных полях дальше по секущей.')
    parser.add_argument('--soft-tangent-subspace', action='store_true',
                        help='При отказе одного направления проецировать секущую на два или три мягких направления.')
    parser.add_argument('--prefer-lower-seed-residual', action='store_true',
                        help='Выбирать секущую или касательный прогноз по невязке на неизменной фазовой плоскости.')
    phase = parser.add_mutually_exclusive_group()
    phase.add_argument('--strain-phase', choices=('concrete', 'steel', 'concrete-average', 'steel-average'),
                       help='Задавать фазу локальной или взвешенной деформацией, растущей на принятом шаге.')
    phase.add_argument('--envelope-phase', action='store_const', dest='envelope_phase', const='primary',
                       help='Первой проверять фазовую плоскость по диссипации одноосных огибающих ASD.')
    phase.add_argument('--envelope-after-rejection', action='store_const', dest='envelope_phase', const='after_rejection',
                       help='После отказа кинематических проб проверять фазу по диссипации огибающих ASD.')
    phase.add_argument('--envelope-conditioned', action='store_const', dest='envelope_phase', const='conditioned',
                       help='Ограничивать отклонение энергетической нормали от секущей в физической метрике.')
    parser.add_argument('--minimum-phase-fraction', default=1., type=float,
                        help='Нижняя доля ширины фазового интервала. Значение 1 задаёт точную фазу.')
    args = parser.parse_args()
    if not 0 < args.seconds <= 240 or not 0 < args.maximum_step <= 1:
        parser.error('Нужны положительный срок до 240 с и шаг до 1 промилле.')
    if args.initial_step is not None and (not args.feasible_corrector or not 0 < args.initial_step <= args.maximum_step):
        parser.error('Начальная ширина корректора допустимости должна быть положительной и не превышать наибольший шаг.')
    if (args.overlap_reopened_windows or args.recenter_reopened_seed) and not args.reopen_after_contraction:
        parser.error('Настройки перекрытия и прогноза требуют повторного открытия широких окон.')
    if not 0 < args.preferred_residual <= 1:
        parser.error('Цель приёмки должна быть положительной и в пределах штатного допуска равновесия.')
    if args.maximum_trials is not None and args.maximum_trials < 1:
        parser.error('Ограничение числа проб должно быть положительным.')
    if args.chord_span < 1:
        parser.error('Для хорды нужен хотя бы один принятый шаг.')
    if not 0 < args.minimum_phase_fraction <= 1.:
        parser.error('Нижняя доля ширины должна быть положительной и не превышать 1.')
    if (args.scaled_difference or args.center_load or args.tangent_mode != 'secant' or args.strain_phase or args.envelope_phase
            or args.minimum_phase_fraction < 1.
            ) and not args.resultant_constraints:
        parser.error('Выбранный способ требует слабых строк и шести усилий.')
    if args.envelope_phase and not args.vectorized_criteria:
        parser.error('Фаза по огибающим требует векторизованной истории ASD.')
    if not 0 <= args.tangent_lookahead <= 1 or (args.tangent_lookahead and args.tangent_mode == 'secant'):
        parser.error('Долю от 0 до 1 можно использовать только для касательного прогноза.')
    if args.outgoing_tangent_reserve and not (args.feasible_corrector and args.resultant_constraints):
        parser.error('Исходящая касательная требует корректора со слабыми строками и шестью усилиями.')
    if args.soft_tangent_subspace and (not args.feasible_corrector or args.tangent_mode == 'secant'):
        parser.error('Мягкое подпространство требует корректора допустимости с касательным прогнозом.')
    if args.minimax_reactions and not (args.feasible_corrector and args.resultant_constraints):
        parser.error('Минимаксная реакция требует корректора со слабыми строками и шестью усилиями.')
    if args.prefer_lower_seed_residual and not (args.feasible_corrector and args.resultant_constraints):
        parser.error('Сравнение прогнозов требует корректора со слабыми строками и шестью усилиями.')
    if args.decouple_load_correction and not (args.feasible_corrector and args.resultant_constraints):
        parser.error('Отдельная поправка λ требует корректора со слабыми строками и шестью усилиями.')
    if (args.vectorized_criteria or args.resultant_constraints or args.preferred_residual != 1.
            or args.maximum_trials is not None or args.adaptive_linear_target or args.damp_correction
            or args.chord_span != 1 or args.local_linear_margin or args.bounded_phase_radius or args.reorient_phase
            or args.reopen_after_contraction
            ) and not args.feasible_corrector:
        parser.error('Дополнительные проверки подключаются к корректору допустимости.')
    result, fields = run(args.folder, args.seconds, args.maximum_step, args.anchor_field, args.jacobian,
                         args.feasible_corrector, args.vectorized_criteria, args.resultant_constraints,
                         args.preferred_residual, args.maximum_trials, args.adaptive_linear_target, args.damp_correction,
                         args.resume_report, args.chord_span, args.scaled_difference, args.center_load,
                         args.tangent_mode, args.tangent_lookahead, args.strain_phase, args.minimum_phase_fraction,
                         isolated=args.isolated, masked=args.masked, envelope_phase=args.envelope_phase,
                         outgoing_tangent_reserve=args.outgoing_tangent_reserve,
                         soft_tangent_subspace=args.soft_tangent_subspace, local_linear_margin=args.local_linear_margin,
                         bounded_phase_radius=args.bounded_phase_radius, reorient_phase=args.reorient_phase,
                         minimax_reactions=args.minimax_reactions,
                         prefer_lower_seed_residual=args.prefer_lower_seed_residual,
                         decouple_load=args.decouple_load_correction, initial_step=args.initial_step,
                         reopen_after_contraction=args.reopen_after_contraction,
                         overlap_reopened_windows=args.overlap_reopened_windows,
                         recenter_reopened_seed=args.recenter_reopened_seed)
    args.output.write_text(json.dumps(result, ensure_ascii=False, allow_nan=False, indent=2) + '\n', encoding='utf-8')
    np.save(args.output.with_suffix('.npy'), fields, allow_pickle=False)
    print(result['status'], len(result['accepted']), result['maximum_admissible_lambda'], result['seconds'])


if __name__ == '__main__':
    main()
