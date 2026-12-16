"""ДЛЯ ТЕСТОВ. Сверяет пробное сжатие для всех глубин полосы в заданных направлениях."""

import argparse
from io import BytesIO
import json
from pathlib import Path
from runpy import run_path
from time import perf_counter
from zipfile import ZipFile

import numpy as np
from numpy.polynomial.legendre import legvander
from scipy.optimize import linprog


BUDGET = run_path(str(Path(__file__).with_name('Test-ContourQuadratureBudget.py')))
FORCE_FLOOR = .005


class ProjectedCompression:
    """Сводит интегрирование линейной сжатой полосы к одномерным проекциям узлов."""

    def __init__(self, nodes, dense_weights, angle):
        self.angle = float(angle)
        p = nodes @ np.array([np.cos(angle), np.sin(angle)])
        self.projection = (p - p.min()) / np.ptp(p)
        self.legs = np.column_stack((np.ones(len(nodes)), nodes))
        self.order = np.argsort(self.projection, kind='stable')
        self.knots = self.projection[self.order]
        self.intervals = np.diff(self.knots)
        self.reference_at_knots = self._integrate(dense_weights[self.order, None]).ravel()
        self.floor_at_knots = FORCE_FLOOR * (1. - self.knots)

        # Между узлами интеграл и порог нормирования линейны. Учитываем их пересечение.
        switches = self.reference_at_knots - self.floor_at_knots
        indices = np.flatnonzero((switches[:-1] * switches[1:]) < 0.)
        self.switch_intervals = indices
        self.switch_fractions = switches[indices] / (switches[indices] - switches[indices + 1])
        extra_knots = self.knots[indices] + self.switch_fractions * self.intervals[indices]
        self.thresholds = np.concatenate((self.knots, extra_knots))
        self.denom = np.concatenate((np.maximum(self.reference_at_knots, self.floor_at_knots),
                                     FORCE_FLOOR * (1. - extra_knots)))
        self.useful = self.denom > 0.

    def _integrate(self, ordered_values):
        """Накапливает интеграл от правого конца без вычитания близких сумм моментов."""
        tails = np.cumsum(ordered_values[:0:-1], axis=0)[::-1]
        increments = self.intervals[:, None] * tails
        end = np.zeros((1, ordered_values.shape[1]))
        return np.concatenate((np.cumsum(increments[::-1], axis=0)[::-1], end), axis=0)

    def errors(self, difference):
        signed = self._integrate((difference[:, None] * self.legs)[self.order])
        indices = self.switch_intervals
        fractions = self.switch_fractions[:, None]
        extras = signed[indices] * (1. - fractions) + signed[indices + 1] * fractions
        errors = np.concatenate((signed, extras), axis=0)[self.useful] / self.denom[self.useful, None]
        return abs(errors)

    def worst(self, difference):
        values = self.errors(difference)
        i, component = np.unravel_index(values.argmax(), values.shape)
        return float(values[i, component]), float(self.thresholds[self.useful][i])

    def rows(self, threshold, weights):
        hinge = np.maximum(0., self.projection - threshold)
        denom = max(hinge @ weights, FORCE_FLOOR * (1. - threshold))
        return (hinge[:, None] * self.legs / denom).T


def test_certificate():
    """Сверяет аналитическую проверку с прямым интегрированием и случаем на двух опорах."""
    nodes = np.array([[-1., -1.], [-1., 1.], [1., -1.], [1., 1.]])
    dense = np.array([.25, .25, .25, .25])
    candidate = np.array([.2, .2, .3, .3])
    check = ProjectedCompression(nodes, dense, 0.)
    assert np.isclose(check.worst(candidate - dense)[0], .2)
    assert check.worst(dense - dense)[0] == 0.

    rng = np.random.default_rng(515)
    for angle in (.04, .63, 1.04):
        nodes = rng.uniform(-1., 1., size=(54, 2))
        dense = rng.dirichlet(np.ones(len(nodes)))
        candidate = rng.dirichlet(np.ones(len(nodes)))
        extreme = np.argmax(nodes @ np.array([np.cos(angle), np.sin(angle)]))
        dense[extreme] = FORCE_FLOOR / 10.
        dense /= dense.sum()
        check = ProjectedCompression(nodes, dense, angle)
        assert check.switch_intervals.size == 1
        probe = np.linspace(0., 1., 16385)[:-1, None]
        probe = np.vstack((probe, check.thresholds[check.useful, None]))
        hinge = np.maximum(0., check.projection - probe)
        denom = np.maximum(hinge @ dense, FORCE_FLOOR * (1. - probe.ravel()))
        expected = np.max(abs(hinge @ ((candidate - dense)[:, None] * check.legs)) / denom[:, None])
        assert np.isclose(check.worst(candidate - dense)[0], expected, rtol=2.e-12)


def test_directions(nodes, weights, count, offset):
    return [ProjectedCompression(nodes, weights, angle)
            for angle in (np.arange(count) + offset) * (2. * np.pi / count)]


def test_metrics(projections, difference):
    maxima = np.max(np.array([entry.errors(difference).max(axis=0) for entry in projections]), axis=0)
    return dict(force=float(maxima[0]), moments=[float(v) for v in maxima[1:]])


def test_disk_hinge(center, radius, axis, cut):
    """Возвращает точные интегралы положительной линейной функции и её моментов по кругу."""
    relative_cut = cut - axis @ center
    if relative_cut >= radius:
        return np.zeros(3)
    if relative_cut <= -radius:
        area, first, second = np.pi * radius ** 2, 0., np.pi * radius ** 4 / 4.
    else:
        c = relative_cut / radius
        s = np.sqrt((1. - c) * (1. + c))
        angle = np.arctan2(s, c)
        area = radius ** 2 * (angle - c * s)
        first = 2. * (radius * s) ** 3 / 3.
        second = radius ** 4 * (angle - c * s * (2. * c ** 2 - 1.)) / 4.
    force = first - relative_cut * area
    return np.r_[force, center * force + axis * (second - relative_cut * first)]


def test_box_hinge(vertices, axis, cut):
    """Отсекает прямоугольник полуплоскостью и точно интегрирует полиномы по треугольникам."""
    polygon = []
    levels = vertices @ axis - cut
    for i, current in enumerate(vertices):
        j = i - 1
        if (levels[i] > 0.) != (levels[j] > 0.):
            ratio = levels[j] / (levels[j] - levels[i])
            polygon.append(vertices[j] + ratio * (current - vertices[j]))
        if levels[i] > 0.:
            polygon.append(current)
    result = np.zeros(3)
    barycentric = (np.eye(3) + np.ones((3, 3)) / 3.) / 2.
    for j in range(1, len(polygon) - 1):
        triangle = np.array([polygon[0], polygon[j], polygon[j + 1]])
        area = np.linalg.det(triangle[1:] - triangle[0]) / 2.
        q = barycentric @ triangle
        force = (q @ axis - cut) * (area / 3.)
        result += np.r_[force.sum(), force @ q]
    return result


def test_geometry_frame(shape):
    if shape == 'Ring':
        openings = [(np.array([17., -11.]), 80.)]
        mass = np.pi * 150. ** 2
        vertices = None
    else:
        assert shape == 'TwoHoles', shape
        openings = [(np.array([-72., 15.]), 50.), (np.array([58., -21.]), 50.)]
        mass = 340. * 270.
        vertices = np.array([[-170., -135.], [170., -135.], [170., 135.], [-170., 135.]])
    total = mass - sum(np.pi * radius ** 2 for _, radius in openings)
    centroid = -sum(c * (np.pi * radius ** 2) for c, radius in openings) / total
    return vertices, openings, centroid, total


def test_geometry_probe_fields(shape, nodes, area, angles, depths):
    """Возвращает точные интегралы и дискретные строки для полей пробного сжатия."""
    vertices, openings, centroid, total = test_geometry_frame(shape)
    lower, upper = nodes.min(axis=0), nodes.max(axis=0)
    scale, mid = (upper - lower) / 2., (upper + lower) / 2.
    legs = np.column_stack((np.ones(len(nodes)), (nodes - mid) / scale))
    assert np.isclose(total, area.sum(), rtol=2.e-8)
    assert np.isclose(test_disk_hinge(np.zeros(2), 2., np.array([1., 0.]), 0.)[0], 16. / 3.)
    box = np.array([[-1., -1.], [1., -1.], [1., 1.], [-1., 1.]])
    np.testing.assert_allclose(test_box_hinge(box, np.array([1., 0.]), 0.), [1., 2. / 3., 0.], atol=1.e-15)
    rows, reference, normalizers = [], [], []
    for angle in angles:
        axis = np.array([np.cos(angle), np.sin(angle)])
        support = 150. if vertices is None else np.max(vertices @ axis)
        local = (nodes + centroid) @ axis
        for depth in depths:
            height = 2. * support * depth
            cut = support - height
            if vertices is None:
                ref = test_disk_hinge(np.zeros(2), 150., axis, cut)
            else:
                ref = test_box_hinge(vertices, axis, cut)
            for center, radius in openings:
                ref -= test_disk_hinge(center, radius, axis, cut)
            ref[1:] = (ref[1:] - (centroid + mid) * ref[0]) / scale
            ref /= total * height
            denom = max(ref[0], FORCE_FLOOR)
            rows.append((np.maximum(0., local - cut)[:, None] * legs).T / (denom * height))
            reference.append(ref / denom)
            normalizers.append(denom)
    return np.array(rows), np.array(reference), np.array(normalizers)


def test_geometry_probes(shape, nodes, area, candidates):
    """Сравнивает правила с интегралами по истинной геометрии, включая очень узкие полосы."""
    depths = (.002, .005, .01, .02, .035, .06, .105, .17, .24, .38, .52, .69, .85, .96)
    angles = (np.arange(117) + .581) * (2. * np.pi / 117)
    sampled, reference, normalizers = test_geometry_probe_fields(shape, nodes, area, angles, depths)
    error = abs(sampled @ np.asarray(candidates).T - reference[:, :, None])
    maxima = np.max(error, axis=0).T
    result = []
    for i, row in enumerate(maxima):
        j = int(np.argmax(error[:, 0, i]))
        result.append(dict(force=float(row[0]), moments=row[1:].tolist(),
                           angle_deg=float(np.degrees(angles[j // len(depths)])),
                           depth=depths[j % len(depths)],
                           reference_force_section_fraction=float(reference[j, 0] * normalizers[j]),
                           max_abs_force_section_fraction=float(np.max(error[:, 0, i] * normalizers))))
    return result


def test_bound_all_depths(moment_rows, weights, projections, choice, budget, tolerance):
    started = perf_counter()
    bounds = np.column_stack((np.zeros(len(weights)), np.maximum(weights, 3.5 / budget)))
    rhs = moment_rows @ weights
    constraints = [projection.rows(threshold, weights) for projection in projections[::4]
                   for threshold in (.15, .55, .88)]
    selected = set()
    for iteration in range(1, 21):
        a = np.vstack(constraints)
        b = a @ weights
        answer = linprog(choice, A_eq=moment_rows, b_eq=rhs, A_ub=np.vstack((a, -a)),
                         b_ub=np.concatenate((b, -b)) + tolerance, bounds=bounds, method='highs-ds')
        if not answer.success:
            raise RuntimeError(answer.message)
        candidate = answer.x
        difference = candidate - weights
        worst = [item.worst(difference) for item in projections]
        error = max(value for value, _ in worst)
        if error <= tolerance + 1.e-7:
            break
        by_error = sorted(range(len(worst)), key=lambda index: -worst[index][0])
        additions = 0
        for index in by_error:
            value, threshold = worst[index]
            key = (index, threshold)
            if value <= tolerance + 1.e-7 or additions == 8:
                break
            if key not in selected:
                constraints.append(projections[index].rows(threshold, weights))
                selected.add(key)
                additions += 1
        if additions == 0:
            break
    summary = dict(tolerance=tolerance, points=int(np.count_nonzero(candidate)), rounds=iteration,
                   training_max=error, all_depths_pass=error <= tolerance + 1.e-7,
                   seconds=perf_counter() - started)
    return candidate, summary


def test_spatial_groups(nodes, weights, count):
    """Делит внутренние узлы по взвешенной медиане, сохраняя площадь каждого участка."""
    groups = [np.arange(len(weights))]
    for _ in range(count - 1):
        i = max(range(len(groups)), key=lambda k: weights[groups[k]].sum() * np.ptp(nodes[groups[k]], axis=0).max())
        indices = groups.pop(i)
        axis = np.argmax(np.ptp(nodes[indices], axis=0))
        ordered = indices[np.argsort(nodes[indices, axis], kind='stable')]
        cumulative = np.cumsum(weights[ordered])
        cut = min(len(ordered) - 1, np.searchsorted(cumulative, cumulative[-1] / 2.) + 1)
        assert 0 < cut < len(ordered)
        groups.extend((ordered[:cut], ordered[cut:]))
    return groups


def test_spatial_rule(nodes, weights, polys, count, degree, target, choice):
    started = perf_counter()
    groups = test_spatial_groups(nodes, weights, count)
    blocks = []
    for indices in groups:
        local = nodes[indices]
        center = np.average(local, weights=weights[indices], axis=0)
        x, y = ((local - center) / max(np.ptp(local, axis=0).max(), 1.e-14)).T
        features = [np.ones(len(indices)), x, y]
        if degree == 2:
            features.extend((x * x, x * y, y * y))
        block = np.zeros((len(features), len(nodes)))
        block[:, indices] = features
        blocks.append(block)
    matrix = np.vstack([polys, *blocks])
    u, s, _ = np.linalg.svd(matrix * np.sqrt(weights), full_matrices=False)
    rank = np.count_nonzero(s > s[0] * 1.e-10)
    moment = (u[:, :rank].T @ matrix) / s[:rank, None]
    bound = np.column_stack((np.zeros(len(weights)), np.maximum(weights, 3.5 / target)))
    answer = linprog(choice, A_eq=moment, b_eq=moment @ weights, bounds=bound, method='highs-ds')
    if not answer.success:
        raise RuntimeError(answer.message)
    candidate = answer.x
    error = float(np.max(abs(matrix @ (candidate - weights))))
    assert error < 1.e-8 and np.min(candidate) >= 0.
    return candidate, dict(groups=count, degree=degree, rank=int(rank), points=int(np.count_nonzero(candidate)),
                           moments_error=error, seconds=perf_counter() - started)


def test_boundary_seeds(shape, nodes):
    """Добавляет внутренние узлы ближе к реальному наружному контуру контрольных сечений."""
    vertices, openings, centroid, _ = test_geometry_frame(shape)
    if vertices is None:
        angle = (np.arange(72) + .359) * (2. * np.pi / 72.)
        edge = 150. * np.column_stack((np.cos(angle), np.sin(angle)))
    else:
        fraction = (np.arange(24) + .391) / 24.
        edge = np.vstack([v + fraction[:, None] * (vertices[(i + 1) % len(vertices)] - v)
                          for i, v in enumerate(vertices)])
        edge = np.vstack((vertices, edge))
    seeds = np.vstack([edge * factor for factor in (.998, .99, .97, .92)])
    for center, radius in openings:
        seeds = seeds[np.linalg.norm(seeds - center, axis=1) > radius]
    return np.vstack((nodes, seeds - centroid))


def test_read_chord_candidates(path, shape):
    """Проверяет кандидатов VBA по внешней и внутренней геометрии и положению соответствующей хорды."""
    data = np.loadtxt(path, delimiter=',', skiprows=1, ndmin=2)
    if data.shape[1] != 5 or len(data) == 0 or not np.isfinite(data).all():
        raise ValueError(f'Некорректные данные хорд {path.name}.')
    vertices, openings, centroid, _ = test_geometry_frame(shape)
    world = data[:, :2] + centroid
    axis = data[:, 2:4]
    np.testing.assert_allclose(np.linalg.norm(axis, axis=1), 1., atol=3.e-15, rtol=0.)
    if vertices is None:
        inside = np.linalg.norm(world, axis=1) < 150.
        upper = np.full(len(data), 150.)
    else:
        inside = ((world > vertices.min(axis=0)) & (world < vertices.max(axis=0))).all(axis=1)
        upper = (axis @ vertices.T).max(axis=1)
    for center, radius in openings:
        inside &= np.linalg.norm(world - center, axis=1) > radius
    if not inside.all():
        raise ValueError(f'В наборе {path.name} есть точки за границей бетона.')
    depth = data[:, 4]
    if not np.all((0. < depth) & (depth < 1.)):
        raise ValueError(f'Глубина хорды {path.name} выходит за допустимые пределы.')
    residual = float(np.max(abs(np.einsum('ij,ij->i', world, axis) - upper * (1. - 2. * depth))))
    if residual > 1.e-5:
        raise ValueError(f'Положение хорды {path.name} расходится с фактическим габаритом.')
    nodes, index = np.unique(data[:, :2], axis=0, return_index=True)
    return data[np.sort(index), :2], dict(records=len(data), unique_points=len(nodes), plane_error_mm=residual)


def test_exact_fit(shape, raw_nodes, area, target, tolerances, absolute_limit, seeds=None, output_path=None,
                   training_directions=48):
    nodes = test_boundary_seeds(shape, raw_nodes) if seeds is None else np.vstack((raw_nodes, seeds))
    weights = np.pad(area / area.sum(), (0, len(nodes) - len(raw_nodes)))
    scaled = BUDGET['test_normalized_nodes'](nodes)
    px, py = (legvander(axis, 6) for axis in scaled.T)
    polys = (px[:, :, None] * py[:, None, :]).reshape(len(nodes), -1).T
    u, s, _ = np.linalg.svd(polys * np.sqrt(weights), full_matrices=False)
    rank = np.count_nonzero(s > s[0] * 1.e-10)
    moments = (u[:, :rank].T @ polys) / s[:rank, None]
    rhs = moments @ weights
    angles = np.arange(training_directions) * (2. * np.pi / training_directions)
    depths = (.004, .008, .016, .025, .04, .075, .13, .22, .4, .58, .77, .92)
    rows, reference, normalizers = test_geometry_probe_fields(shape, nodes, area, angles, depths)
    reference = reference.reshape(-1)
    bundle_count = len(rows)
    matrix = rows.reshape(-1, len(nodes))
    bounds = np.column_stack((np.zeros(len(weights)), np.maximum(weights, 3.5 / target)))
    choice = np.random.default_rng(515).uniform(size=len(nodes))
    checks, candidates = [], []
    for tolerance in tolerances:
        begin = perf_counter()
        selected = np.zeros(bundle_count, dtype=bool)
        selected[::len(depths)] = True
        limits = np.full(bundle_count, tolerance)
        if absolute_limit is not None:
            limits = np.minimum(limits, absolute_limit / normalizers)
        for iteration in range(1, 21):
            ids = np.repeat(selected, 3)
            a, b = matrix[ids], reference[ids]
            margin = np.repeat(limits[selected], 3)
            answer = linprog(choice, A_eq=moments, b_eq=rhs, A_ub=np.vstack((a, -a)),
                             b_ub=np.r_[b + margin, -b + margin], bounds=bounds, method='highs-ds')
            if not answer.success:
                break
            candidate = answer.x
            absolute_errors = abs(matrix @ candidate - reference).reshape(bundle_count, 3)
            errors = absolute_errors.max(axis=1)
            add = np.flatnonzero((errors > limits + 1.e-7) & ~selected)
            if not len(add) or iteration == 20:
                break
            priority = np.argsort(-errors[add] / limits[add], kind='stable')
            selected[add[priority[:12]]] = True
        if not answer.success:
            checks.append(dict(tolerance=tolerance, status=answer.message, rounds=iteration))
            continue
        error = float(np.max(abs(polys @ (candidate - weights))))
        assert error < 1.e-8 and np.min(candidate) >= 0.
        checks.append(dict(tolerance=tolerance, points=int(np.count_nonzero(candidate)), rounds=iteration,
                           training_max=float(errors.max()), absolute_limit=absolute_limit,
                           training_bounds_met=bool(np.all(errors <= limits + 1.e-7)),
                           training_abs_force_section_fraction=float(np.max(absolute_errors[:, 0] * normalizers)),
                           polynomial_error=error,
                           seconds=perf_counter() - begin))
        candidates.append(candidate)
    if candidates:
        metrics = iter(test_geometry_probes(shape, nodes, area, candidates))
        viable = []
        index = 0
        for check in checks:
            if 'points' in check:
                check['against_exact_region'] = next(metrics)
                if check['training_bounds_met'] and .8 * target <= check['points'] <= 1.2 * target:
                    viable.append((check, candidates[index]))
                index += 1
        if viable and output_path is not None:
            check, rule = min(viable, key=lambda item: item[0]['tolerance'])
            active = rule > 0.
            with output_path.open('xb') as output:
                np.column_stack((nodes[active], rule[active] * area.sum())).astype('<f8').tofile(output)
            check['exported_for_vba_experiment'] = True
    return len(nodes), checks


def test_refit_fixed_support(shape, dense, plan, target, direction_count, tolerance, absolute_limit):
    """Минимизирует худшую ошибку на фиксированных координатах с сохранением моментов."""
    nodes = np.vstack((dense[:, :2], plan[:, :2]))
    area = dense[:, 2].sum()
    weights, prior = dense[:, 2] / area, plan[:, 2] / area
    px, py = (legvander(axis, 6) for axis in BUDGET['test_normalized_nodes'](nodes).T)
    polynomials = (px[:, :, None] * py[:, None, :]).reshape(len(nodes), -1).T
    original, fixed = np.split(polynomials, [len(dense)], axis=1)
    rhs = original @ weights
    u, s, _ = np.linalg.svd(original * np.sqrt(weights), full_matrices=False)
    rank = np.count_nonzero(s > s[0] * 1.e-10)
    transform = u[:, :rank].T / s[:rank, None]
    equality = np.column_stack((transform @ fixed, np.zeros(rank)))

    angles = (np.arange(direction_count) + .131) * (2. * np.pi / direction_count)
    depths = (.004, .008, .016, .025, .04, .075, .13, .22, .4, .58, .77, .92)
    rows, reference, normalizers = test_geometry_probe_fields(shape, plan[:, :2], dense[:, 2], angles, depths)
    limits = np.repeat(np.minimum(tolerance, absolute_limit / normalizers), 3)
    rows = rows.reshape(-1, len(plan)) / limits[:, None]
    reference = reference.reshape(-1) / limits
    inequalities = np.column_stack((np.vstack((rows, -rows)), np.full(2 * len(rows), -1.)))
    upper = np.r_[np.maximum(prior, 3.5 / target), np.inf]
    started = perf_counter()
    answer = linprog(np.r_[np.zeros(len(prior)), 1.], A_eq=equality, b_eq=transform @ rhs,
                     A_ub=inequalities, b_ub=np.r_[reference, -reference],
                     bounds=np.column_stack((np.zeros(len(upper)), upper)), method='highs-ds')
    if not answer.success:
        raise RuntimeError(answer.message)
    elapsed = perf_counter() - started
    fitted = answer.x[:-1]
    polynomial_error = float(np.max(abs(fixed @ fitted - rhs)))
    assert polynomial_error < 1.e-8 and np.min(fitted) >= 0.
    before, after = test_geometry_probes(shape, plan[:, :2], dense[:, 2], [prior, fitted])
    summary = dict(points_before=len(prior), points_after=int(np.count_nonzero(fitted)),
                   bound_before=float(np.max(abs(rows @ prior - reference))), bound_after=float(answer.x[-1]),
                   holdout_before=before, holdout_after=after, polynomial_error=polynomial_error,
                   refit_seconds=elapsed)
    active = fitted > 0.
    return summary, np.column_stack((plan[active, :2], fitted[active] * area))


def test_case(shape, raw_nodes, area, current, target, tolerances):
    nodes = BUDGET['test_normalized_nodes'](raw_nodes)
    weights = area / area.sum()
    px, py = (legvander(axis, 6) for axis in nodes.T)
    polys = (px[:, :, None] * py[:, None, :]).reshape(len(nodes), -1).T
    u, s, _ = np.linalg.svd(polys * np.sqrt(weights), full_matrices=False)
    rank = np.count_nonzero(s > s[0] * 1.e-10)
    moment_rows = (u[:, :rank].T @ polys) / s[:rank, None]

    train = test_directions(nodes, weights, 40, 0.)
    holdout = test_directions(nodes, weights, 109, .379)
    reference = dict(points=int(np.count_nonzero(current)),
                     train=test_metrics(train, current - weights),
                     holdout=test_metrics(holdout, current - weights))
    choice = np.random.default_rng(515).uniform(size=len(nodes))
    candidates, rules = [], []
    for tolerance in tolerances:
        candidate, summary = test_bound_all_depths(moment_rows, weights, train, choice, target, tolerance)
        difference = candidate - weights
        poly_error = np.max(abs(polys @ difference))
        assert poly_error < 1.e-8 and np.min(candidate) >= 0.
        summary.update(poly_error=float(poly_error), holdout=test_metrics(holdout, difference))
        candidates.append(summary)
        rules.append(candidate)
    spatial = []
    for groups, degree in ((8, 2), (12, 2), (16, 1), (23, 1)):
        candidate, metrics = test_spatial_rule(nodes, weights, polys, groups, degree, target, choice)
        metrics['holdout'] = test_metrics(holdout, candidate - weights)
        spatial.append(metrics)
        rules.append(candidate)
    in_budget = [entry for entry in candidates if .8 * target <= entry['points'] <= 1.2 * target
                 and entry['all_depths_pass']]
    preferred = min(in_budget, key=lambda entry: entry['tolerance'], default=None)
    analytic = test_geometry_probes(shape, raw_nodes, area, [weights, current, *rules])
    reference['against_exact_region'] = analytic[1]
    for candidate, metrics in zip([*candidates, *spatial], analytic[2:], strict=True):
        candidate['against_exact_region'] = metrics
    return dict(dense_points=len(weights), rank=int(rank), reference=reference, preferred=preferred,
                dense_against_exact_region=analytic[0],
                candidates=candidates, local_moments=spatial)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--target', type=int, default=100)
    parser.add_argument('--tolerances', type=float, nargs='+')
    parser.add_argument('--exact-fit', action='store_true')
    parser.add_argument('--absolute-limit', type=float)
    parser.add_argument('--chord-folder', type=Path)
    parser.add_argument('--candidate-output', type=Path)
    parser.add_argument('--training-directions', type=int, default=48)
    parser.add_argument('--refit-folder', type=Path)
    parser.add_argument('--report', type=Path)
    args = parser.parse_args()
    tolerances = args.tolerances or ((.06, .09, .12, .17) if args.exact_fit else (.04, .06, .09, .12))
    if args.target <= 0 or any(not 0. < d < 1. for d in tolerances):
        parser.error('Требуются положительное число точек и допуски между 0 и 1.')
    if args.absolute_limit is not None and (not args.exact_fit or not 0. < args.absolute_limit < 1.):
        parser.error('Абсолютная граница между 0 и 1 применяется с --exact-fit.')
    if args.chord_folder and not args.exact_fit:
        parser.error('Хорды из VBA применяются с --exact-fit.')
    if args.training_directions < 4:
        parser.error('Нужно задать не менее четырёх обучающих направлений.')
    if args.refit_folder and (not args.exact_fit or args.chord_folder or args.absolute_limit is None or len(tolerances) != 1):
        parser.error('Повторный подбор весов требует --exact-fit, один допуск и абсолютную границу, без каталога хорд.')
    if args.candidate_output and (not (args.chord_folder or args.refit_folder) or not args.candidate_output.is_dir()):
        parser.error('Для выдачи весов задайте исходный набор и существующий каталог записи.')
    test_certificate()
    base = Path(__file__).resolve().parents[2] / 'tests' / 'fixtures' / 'CoupledContourBudget_20261217.zip'
    checks = {}
    with ZipFile(base) as archive:
        for shape in ('Ring', 'TwoHoles'):
            data = np.loadtxt(BytesIO(archive.read(f'{shape}/DensePlan.csv')), delimiter=',', skiprows=1)
            prior = np.frombuffer(archive.read(f'{shape}/Weights.bin'), dtype='<f8').reshape(-1, 2)
            np.testing.assert_array_equal(prior[:, 0], data[:, 2])
            if args.refit_folder:
                path = args.refit_folder / f'{shape}-CandidatePlan.bin'
                plan = np.fromfile(path, dtype='<f8').reshape(-1, 3)
                if len(plan) < 1 or not np.isfinite(plan).all() or np.any(plan[:, 2] <= 0.):
                    raise ValueError(f'Некорректный набор координат и весов {path.name}.')
                summary, refit = test_refit_fixed_support(shape, data, plan, args.target, args.training_directions,
                                                         tolerances[0], args.absolute_limit)
                if args.candidate_output:
                    with (args.candidate_output / path.name).open('xb') as output:
                        refit.astype('<f8').tofile(output)
                checks[shape] = summary
                print(shape, summary, flush=True)
                continue
            if args.exact_fit:
                seeds, chord_proof, output_path = None, None, None
                if args.chord_folder:
                    seeds, chord_proof = test_read_chord_candidates(args.chord_folder / f'{shape}-ASDCandidates.csv', shape)
                if args.candidate_output:
                    output_path = args.candidate_output / f'{shape}-CandidatePlan.bin'
                n, fits = test_exact_fit(shape, data[:, :2], data[:, 2], args.target, tolerances,
                                         args.absolute_limit, seeds, output_path, args.training_directions)
                checks[shape] = dict(seed_count=n, training_directions=args.training_directions, candidates=fits)
                if chord_proof:
                    checks[shape]['chords'] = chord_proof
                print(shape, [(v['tolerance'], v.get('rounds'), v.get('points'),
                               v.get('against_exact_region', {}).get('force')) for v in fits], flush=True)
                continue
            summary = test_case(shape, data[:, :2], data[:, 2], prior[:, 1] / data[:, 2].sum(), args.target,
                                tolerances)
            checks[shape] = summary
            print(shape, [(v['points'], round(v['training_max'], 4), round(v['holdout']['force'], 4))
                          for v in summary['candidates']], flush=True)
            print(shape, 'local', [(v['points'], round(v['against_exact_region']['force'], 4))
                                   for v in summary['local_moments']], flush=True)
    if args.report:
        args.report.write_text(json.dumps(checks, indent=2) + '\n', 'utf-8')


if __name__ == '__main__':
    main()
