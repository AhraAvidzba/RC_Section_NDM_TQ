"""ДЛЯ ТЕСТОВ. Сверяет узлы VBA с аналитической геометрией без использования VBA-свойств."""

from argparse import ArgumentParser
from math import cos, pi, sin
from pathlib import Path
from runpy import run_path
import json

import numpy as np


def test_verify(folder, target=None):
    """Проверяет восемь фактически выгруженных планов с независимыми формулами и областями."""
    fixtures = run_path(str(Path(__file__).with_name('Test-ContourStripQuadrature.py')))
    rectangle, disk = fixtures['test_rectangle'], fixtures['test_disk']

    def test_in_box(x, y, a, b, c, d):
        return (a < x) & (x < b) & (c < y) & (y < d)

    def test_in_circle(x, y, cx, cy, radius):
        return (x - cx) ** 2 + (y - cy) ** 2 < radius ** 2

    def test_in_angle(x, y):
        return test_in_box(x, y, 0., 300., 0., 50.) | test_in_box(x, y, 0., 40., 0., 500.)

    angle = pi / 7.
    exact_box = rectangle(-150., 150., -250., 250.)
    exact_angle = rectangle(0., 300., 0., 50.) + rectangle(0., 40., 50., 500.)
    scenarios = {
        'Rectangle100': (exact_box, lambda x, y: test_in_box(x, y, -150., 150., -250., 250.), 100),
        'Angle': (exact_angle, test_in_angle, 50),
        'RotatedAngle': (exact_angle, test_in_angle, 0),
        'ThinBox': (exact_box - rectangle(-149., 149., -249., 249.),
                    lambda x, y: test_in_box(x, y, -150., 150., -250., 250.)
                    & ~test_in_box(x, y, -149., 149., -249., 249.), 100),
        'Circle': (disk(0., 0., 100.), lambda x, y: test_in_circle(x, y, 0., 0., 100.), 0),
        'EccentricRing': (disk(0., 0., 100.) - disk(7., 2., 89.),
                          lambda x, y: test_in_circle(x, y, 0., 0., 100.)
                          & ~test_in_circle(x, y, 7., 2., 89.), 0),
        'TwoHoles': (rectangle(-140., 140., -85., 85.) - disk(-50., 18., 40.) - disk(62., -22., 40.),
                     lambda x, y: test_in_box(x, y, -140., 140., -85., 85.)
                     & ~test_in_circle(x, y, -50., 18., 40.) & ~test_in_circle(x, y, 62., -22., 40.), 0),
        'DisjointGeometry': (rectangle(-70., 0., 50., 110.) + disk(40., -50., 30.),
                             lambda x, y: test_in_box(x, y, -70., 0., 50., 110.)
                             | test_in_circle(x, y, 40., -50., 30.), 0),
    }
    proof = {}
    for name, (exact, inside, expected_count) in scenarios.items():
        x, y, weights = np.loadtxt(folder / (name + '.csv'), delimiter=',', skiprows=1, ndmin=2).T
        assert np.isfinite([x, y, weights]).all() and (weights > 0.).all(), name
        if target is None:
            assert expected_count == 0 or len(x) == expected_count, name
        else:
            assert .8 * target <= len(x) <= 1.2 * target, (name, len(x), target)
        if name in ('Rectangle100', 'Circle', 'ThinBox') and target in (95, 99, 100, 225):
            # В контрольных симметричных планах отражается также вес, включая точки на самих осях.
            for sx, sy in ((-1, 1), (1, -1)):
                for px, py, weight in zip(x, y, weights, strict=True):
                    same = (np.abs(x - sx * px) < 1.e-6) & (np.abs(y - sy * py) < 1.e-6)
                    assert same.sum() == 1 and np.isclose(weights[same][0], weight, rtol=1.e-9, atol=1.e-10), name
        if name == 'Rectangle100' and target == 99:
            assert len(x) == 100, 'Ради одной точки нарушена исходная квадратура прямоугольника.'
        if name == 'RotatedAngle':
            x, y = x * cos(angle) + y * sin(angle), -x * sin(angle) + y * cos(angle)
        assert inside(x, y).all(), (name, np.count_nonzero(~inside(x, y)))
        area, sx, sy, ix2, iy2, ixy = exact
        cx, cy = sx / area, sy / area
        actual = np.array([weights.sum(), weights @ (x - cx), weights @ (y - cy),
                           weights @ (x - cx) ** 2, weights @ (y - cy) ** 2, weights @ ((x - cx) * (y - cy))])
        expected = np.array([area, 0., 0., ix2 - area * cx ** 2, iy2 - area * cy ** 2, ixy - area * cx * cy])
        width, height = np.ptp(x), np.ptp(y)
        scale = area * np.array([1., width, height, width ** 2, height ** 2, width * height])
        error = float(np.max(np.abs(actual - expected) / scale))
        assert error <= 1.e-8, (name, error, actual, expected)
        proof[name] = dict(points=len(weights), error=error, min_weight=float(np.min(weights)),
                           exact_area=float(area), actual_area=float(weights.sum()))
    return proof


if __name__ == '__main__':
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    parser.add_argument('--report', type=Path)
    parser.add_argument('--target', type=int)
    args = parser.parse_args()
    proof = test_verify(args.folder, args.target)
    output = json.dumps(proof, ensure_ascii=False, indent=2)
    if args.report:
        args.report.write_text(output + '\n', 'utf-8')
    print(output)
