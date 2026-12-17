"""ДЛЯ ТЕСТОВ. Две независимые оценки J Сен-Венана для полого сечения."""

import argparse
import csv
import json
from pathlib import Path

import numpy as np
from scipy.sparse import coo_matrix
from scipy.sparse.linalg import spsolve


def boundary(width, height, radius, directions):
    """Строит вписанный многоугольник и масштаб его описанной копии."""
    corner = np.array([width / 2 - radius, height / 2 - radius])
    inward = np.zeros(len(directions))
    outward = np.full(len(directions), np.hypot(width, height) / 2)
    for _ in range(54):
        middle = (inward + outward) / 2
        offset = np.maximum(abs(directions) * middle[:, None] - corner, 0.)
        inside = np.sum(offset * offset, axis=1) <= radius ** 2
        inward = np.where(inside, middle, inward)
        outward = np.where(inside, outward, middle)
    points = directions * inward[:, None]
    edges = np.roll(points, -1, axis=0) - points
    normals = edges[:, [1, 0]] * [1., -1.]
    polygon_support = np.einsum('ij,ij->i', normals, points)
    exact_support = abs(normals) @ corner + radius * np.linalg.norm(normals, axis=1)
    scale = np.max(exact_support / polygon_support) * (1. + 32 * np.finfo(float).eps)
    return points, points * scale


def annular_mesh(inner, outer, layers):
    count = len(inner)
    positions = np.linspace(0., 1., layers + 1)[:, None, None]
    vertices = (inner + positions * (outer - inner)).reshape(-1, 2)
    grid = np.arange(len(vertices)).reshape(layers + 1, count)
    inner_left = grid[:-1].ravel()
    inner_right = np.roll(grid[:-1], -1, axis=1).ravel()
    outer_left = grid[1:].ravel()
    outer_right = np.roll(grid[1:], -1, axis=1).ravel()
    triangles = np.concatenate((np.column_stack((inner_left, outer_left, outer_right)),
                                np.column_stack((inner_left, outer_right, inner_right))))
    return vertices, triangles


def stiffness(vertices, triangles):
    """Собирает градиенты P1 и матрицу Дирихле на прямых треугольниках."""
    corners = vertices[triangles]
    first = corners[:, 1] - corners[:, 0]
    second = corners[:, 2] - corners[:, 0]
    doubled_area = first[:, 0] * second[:, 1] - first[:, 1] * second[:, 0]
    assert np.min(doubled_area) > 0.
    edges = np.roll(corners, -2, axis=1) - np.roll(corners, -1, axis=1)
    gradients = edges[..., [1, 0]] * [-1., 1.] / doubled_area[:, None, None]
    area = doubled_area / 2
    blocks = area[:, None, None] * np.einsum('tik,tjk->tij', gradients, gradients)
    rows = np.repeat(triangles, 3, axis=1).ravel()
    columns = np.tile(triangles, (1, 3)).ravel()
    matrix = coo_matrix((blocks.ravel(), (rows, columns)), shape=(len(vertices), len(vertices))).tocsr()
    return matrix, area, gradients


def solve_stress_function(inner, outer, layers):
    """Нижняя вариационная оценка с одной неизвестной константой на отверстии."""
    vertices, triangles = annular_mesh(inner, outer, layers)
    matrix, areas, _ = stiffness(vertices, triangles)
    count = len(inner)
    left = inner[:, 0] * np.roll(inner[:, 1], -1) - inner[:, 1] * np.roll(inner[:, 0], -1)
    hole_area = np.sum(left) / 2
    retained = len(vertices) - count
    mapping = np.r_[np.zeros(count, dtype=int), np.arange(1, retained - count + 1)]
    basis = coo_matrix((np.ones(retained), (np.arange(retained), mapping)),
                       shape=(len(vertices), retained - count + 1)).tocsr()
    loads = np.bincount(triangles.ravel(), np.repeat(2 * areas / 3, 3), minlength=len(vertices))
    reduced_load = basis.T @ loads
    reduced_load[0] += 2 * hole_area
    reduced = (basis.T @ matrix @ basis).tocsr()
    field = spsolve(reduced, reduced_load)
    energy = float(2 * field @ reduced_load - field @ (reduced @ field))
    flux = float((reduced @ field)[0] - (basis.T @ loads)[0])
    return energy, hole_area, flux


def solve_warping(inner, outer, layers):
    """Верхняя оценка энергии при свободной депланации и единичном закручивании."""
    vertices, triangles = annular_mesh(inner, outer, layers)
    matrix, areas, gradients = stiffness(vertices, triangles)
    corners = vertices[triangles]
    centroids = np.mean(corners, axis=1)
    rotation = centroids[:, [1, 0]] * [-1., 1.]
    local_loads = -areas[:, None] * np.einsum('tij,tj->ti', gradients, rotation)
    loads = np.bincount(triangles.ravel(), local_loads.ravel(), minlength=len(vertices))
    warp = np.r_[0., spsolve(matrix[1:, 1:], loads[1:])]
    warp_gradient = np.einsum('ti,tij->tj', warp[triangles], gradients)
    # Трёхточечная квадратура интегрирует здесь квадрат линейной функции точно.
    samples = .5 * (corners + centroids[:, None, :])
    shear = samples[..., [1, 0]] * [-1., 1.] + warp_gradient[:, None, :]
    return float(areas @ np.mean(np.sum(shear * shear, axis=2), axis=1))


def enclose(shape, rays, layers):
    length = max(shape[0][:2]) / 2
    angles = 2 * np.pi * np.arange(rays) / rays
    unit = np.column_stack((np.cos(angles), np.sin(angles)))
    outer_inside, outer_outside = boundary(*(np.array(shape[0]) / length), unit)
    inner_inside, inner_outside = boundary(*(np.array(shape[1]) / length), unit)
    lower, hole_area, flux = solve_stress_function(inner_outside, outer_inside, layers)
    upper = solve_warping(inner_inside, outer_outside, layers)
    assert lower < upper and abs(flux - 2 * hole_area) <= 5.e-9
    factor = length ** 4
    return dict(rays=rays, layers=layers, lower=lower * factor, upper=upper * factor,
                gap_percent=100 * (upper - lower) / lower,
                hole_flux_relative_error=abs(flux / (2 * hole_area) - 1.))


def compare_workbook(path, hollow, bounds):
    """Сверяет выгрузку Excel с независимым диапазоном и сменой осей."""
    (width, height, radius), (hole_width, hole_height, hole_radius) = hollow
    area = width * height - hole_width * hole_height - (4. - np.pi) * (radius ** 2 - hole_radius ** 2)
    midpoint = (bounds['lower'] + bounds['upper']) / 2
    cases = {(1, 100), (1, 225), (1, 400), *((spans, 0) for spans in (1, 2, 3, 4, 6, 8))}
    rows = {}
    with path.open(encoding='ascii', newline='') as stream:
        for line in csv.DictReader(stream, delimiter='\t'):
            key = line['Case'], int(line['Spans']), int(line['Target'])
            assert key not in rows
            row = {name: float(text.replace(',', '.')) for name, text in line.items() if name != 'Case'}
            assert all(np.isfinite(value) for value in row.values())
            assert abs(row['Area'] / area - 1.) < 1.e-7
            assert row['J'] > 0. and row['Actual'] > 0
            if row['Target']:
                assert .8 * row['Target'] <= row['Actual'] <= 1.2 * row['Target']
            rows[key] = row
    assert set(rows) == {(rotation, *case) for rotation in ('Hollow', 'Turned') for case in cases}

    comparison = []
    for spans, target in sorted(cases):
        first = rows['Hollow', spans, target]
        turned = rows['Turned', spans, target]
        expected = [first['J'], first['AxialStrain'], first['KappaY'], -first['KappaX'], first['Twist']]
        actual = [turned['J'], turned['AxialStrain'], turned['KappaX'], turned['KappaY'], turned['Twist']]
        rotation_error = float(np.max(np.abs(np.asarray(actual) / expected - 1.)))
        assert rotation_error < 1.e-4
        stiffness_error = first['J'] / midpoint - 1.
        assert abs(stiffness_error) < .02, (spans, target, stiffness_error)
        if spans == 8:
            assert abs(stiffness_error) < .005, stiffness_error
        comparison.append(dict(spans=spans, target=target, actual=int(first['Actual']), area=first['Area'],
                               stiffness=first['J'], stiffness_turned=turned['J'],
                               midpoint_error_percent=100. * stiffness_error,
                               rotation_error_percent=100. * rotation_error))
    return comparison


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('output', type=Path)
    parser.add_argument('--native', type=Path)
    args = parser.parse_args()
    annulus = ((800., 800., 400.), (440., 440., 220.))
    exact_annulus = np.pi / 2 * (400. ** 4 - 220. ** 4)
    ring = enclose(annulus, 192, 24)
    assert ring['lower'] < exact_annulus < ring['upper'] and ring['gap_percent'] < .25

    hollow = ((500., 800., 60.), (200., 500., 30.))
    resolutions = ((96, 12), (192, 24), (384, 48), (768, 96), (1536, 192))
    levels = [enclose(hollow, edges, strips) for edges, strips in resolutions]
    for coarse, fine in zip(levels, levels[1:]):
        assert coarse['lower'] < fine['lower'] < fine['upper'] < coarse['upper']
    turned = tuple((height, width, radius) for width, height, radius in hollow)
    turned_result = enclose(turned, 384, 48)
    for endpoint in ('lower', 'upper'):
        assert np.isclose(turned_result[endpoint], levels[2][endpoint], rtol=2.e-10, atol=0.)
    assert levels[-1]['gap_percent'] < .05
    result = dict(units='mm^4', ring_analytical=exact_annulus, ring_mesh=ring,
                  hollow_dimensions=hollow, refinement=levels, rotation_control=turned_result)
    if args.native:
        result['workbook'] = compare_workbook(args.native, hollow, levels[-1])
    args.output.write_text(json.dumps(result, indent=2, ensure_ascii=False) + '\n', encoding='utf-8')
    print(json.dumps(result, indent=2, ensure_ascii=False))


if __name__ == '__main__':
    main()
