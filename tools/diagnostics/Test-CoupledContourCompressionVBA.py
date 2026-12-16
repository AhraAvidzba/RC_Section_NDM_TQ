"""ДЛЯ ТЕСТОВ. Сверяет пробные усилия сохранённой книги с независимыми интегралами."""

from argparse import ArgumentParser
import json
from pathlib import Path
from runpy import run_path

import numpy as np


ORACLE = run_path(str(Path(__file__).with_name('Test-ContourHingeQuadrature.py')))


def test_box(x0, x1, y0, y1, angle=0.):
    """Возвращает вершины, площадь и центр одной прямоугольной части."""
    c, s = np.cos(angle), np.sin(angle)
    rotation = np.array([[c, s], [-s, c]])
    vertices = np.array([[x0, y0], [x1, y0], [x1, y1], [x0, y1]]) @ rotation
    return vertices, (x1 - x0) * (y1 - y0), vertices.mean(axis=0)


def test_fixtures():
    """Описывает сечения как суммы и разности прямоугольников и кругов."""
    outer = test_box(-150., 150., -250., 250.)
    return {
        'Rectangle100': ([(outer, 1)], []),
        'Angle': ([(test_box(0., 300., 0., 50.), 1), (test_box(0., 40., 50., 500.), 1)], []),
        'RotatedAngle': ([(test_box(0., 300., 0., 50., np.pi / 7.), 1),
                          (test_box(0., 40., 50., 500., np.pi / 7.), 1)], []),
        'ThinBox': ([(outer, 1), (test_box(-149., 149., -249., 249.), -1)], []),
        'Circle': ([], [(0., 0., 100., 1)]),
        'EccentricRing': ([], [(0., 0., 100., 1), (7., 2., 89., -1)]),
        'TwoHoles': ([(test_box(-140., 140., -85., 85.), 1)], [(-50., 18., 40., -1), (62., -22., 40., -1)]),
        'DisjointGeometry': ([(test_box(-70., 0., 50., 110.), 1)], [(40., -50., 30., 1)]),
    }


def test_limits(axis, boxes, disks):
    """Находит точные пределы проекции по наружным прямоугольникам и окружностям."""
    lower, upper = [], []
    for (vertices, _, _), sign in boxes:
        if sign > 0:
            p = vertices @ axis
            lower.append(p.min())
            upper.append(p.max())
    for x, y, radius, sign in disks:
        if sign > 0:
            p = axis @ [x, y]
            lower.append(p - radius)
            upper.append(p + radius)
    return min(lower), max(upper)


def test_candidate_geometry(path, boxes, disks):
    """Сверяет внутренние точки и положение хорд независимо от геометрии VBA."""
    data = np.loadtxt(path, delimiter=',', skiprows=1, ndmin=2)
    assert data.shape[1] == 5 and len(data) > 0 and np.isfinite(data).all(), path.name
    points, axes, depths = data[:, :2], data[:, 2:4], data[:, 4]
    np.testing.assert_allclose(np.linalg.norm(axes, axis=1), 1., atol=3.e-15, rtol=0.)
    assert set(depths) == {.001, .004, .012, .032, .075}, path.name
    inside = np.zeros(len(data), dtype=bool)
    for (vertices, _, _), sign in sorted(boxes, key=lambda item: -item[1]):
        v = np.roll(vertices, -1, axis=0) - vertices
        r = points[:, None] - vertices
        cross = v[:, 0] * r[:, :, 1] - v[:, 1] * r[:, :, 0]
        contains = (cross >= -1.e-10).all(axis=1)
        if sign > 0:
            inside |= contains
        else:
            inside &= ~contains
    for x, y, radius, sign in sorted(disks, key=lambda item: -item[3]):
        contains = np.linalg.norm(points - [x, y], axis=1) < radius
        if sign > 0:
            inside |= contains
        else:
            inside &= ~contains
    assert inside.all(), (path.name, np.count_nonzero(~inside))
    error = 0.
    for point, axis, depth in zip(points, axes, depths, strict=True):
        lower, upper = test_limits(axis, boxes, disks)
        error = max(error, abs(point @ axis - (upper - depth * (upper - lower))))
    assert error <= 1.e-9, (path.name, error)
    return dict(records=len(data), unique_points=len(np.unique(points, axis=0)), plane_error_mm=float(error))


def test_verify(folder):
    """Проверяет экспорт точных и дискретных усилий в одних физических единицах."""
    proof = {}
    for name, (boxes, disks) in test_fixtures().items():
        nodes = np.loadtxt(folder / f'{name}.csv', delimiter=',', skiprows=1)
        probes = np.loadtxt(folder / f'{name}-Probes.csv', delimiter=',', skiprows=1)
        assert nodes.shape[1] == 3 and np.isfinite(nodes).all() and np.all(nodes[:, 2] > 0.), name
        assert probes.shape == (168, 9) and np.isfinite(probes).all(), name
        area = sum(sign * mass for (_, mass, _), sign in boxes)
        moment = sum((sign * mass * center for (_, mass, center), sign in boxes), start=np.zeros(2))
        for x, y, radius, sign in disks:
            mass = sign * np.pi * radius ** 2
            area += mass
            moment += mass * np.array([x, y])
        center = moment / area
        width, height = (np.ptp(test_limits(axis, boxes, disks)) for axis in np.eye(2))
        weights = nodes[:, 2, None] * np.column_stack((np.ones(len(nodes)),
                                                       (nodes[:, 1] - center[1]) / height,
                                                       (nodes[:, 0] - center[0]) / width))
        exact_error, discrete_error = 0., 0.
        max_normalized_force_error = 0.
        max_absolute_force_error = 0.
        for nx, ny, depth, *returned in probes:
            axis = np.array([nx, ny])
            axis /= np.linalg.norm(axis)
            minimum, maximum = test_limits(axis, boxes, disks)
            strip = depth * (maximum - minimum)
            cut = maximum - strip
            exact = sum((sign * ORACLE['test_box_hinge'](vertices, axis, cut)
                         for (vertices, _, _), sign in boxes), start=np.zeros(3))
            for x, y, radius, sign in disks:
                exact += sign * ORACLE['test_disk_hinge'](np.array([x, y]), radius, axis, cut)
            exact[1:] = (exact[1:] - center * exact[0]) / [width, height]
            exact = exact[[0, 2, 1]] / (area * strip)
            discrete = np.maximum(0., nodes[:, :2] @ axis - cut) @ weights / (area * strip)
            exact_error = max(exact_error, np.max(abs(exact - returned[:3])))
            discrete_error = max(discrete_error, np.max(abs(discrete - returned[3:])))
            absolute_error = abs(exact[0] - discrete[0])
            max_absolute_force_error = max(max_absolute_force_error, absolute_error)
            max_normalized_force_error = max(max_normalized_force_error, absolute_error / max(exact[0], .005))
        assert exact_error < 2.e-8 and discrete_error < 2.e-8, (name, exact_error, discrete_error)
        proof[name] = dict(probes=len(probes), nodes=len(nodes), exact_error=float(exact_error),
                           discrete_error=float(discrete_error),
                           max_absolute_force_error=float(max_absolute_force_error),
                           max_normalized_force_error=float(max_normalized_force_error))
    return proof


if __name__ == '__main__':
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    parser.add_argument('--report', type=Path)
    parser.add_argument('--chord-files', action='store_true')
    args = parser.parse_args()
    result = test_verify(args.folder)
    if args.chord_files:
        for name, (boxes, disks) in test_fixtures().items():
            path = args.folder / f'{name}-Candidates.csv'
            result[name]['candidates'] = test_candidate_geometry(path, boxes, disks)
    if args.report:
        args.report.write_text(json.dumps(result, indent=2) + '\n', 'utf-8')
    print(json.dumps(result, indent=2))
