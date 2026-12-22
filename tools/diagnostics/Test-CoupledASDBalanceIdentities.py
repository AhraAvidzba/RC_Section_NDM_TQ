"""ДЛЯ ТЕСТОВ. Сверяет интегральные усилия с комбинациями слабых уравнений ASD."""

import argparse
import json
from pathlib import Path
from runpy import run_path
from zipfile import Path as Entry, ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
FIXTURES = HERE.parents[1] / 'tests' / 'fixtures'
SHAPES = {
    'Rectangle': ('CoupledStandardReboundFollowup20261218.zip', 'Reference/Rectangle'),
    'CompositeRectangles': ('CoupledStandardReboundStepLength20261218.zip', 'Reference/CompositeFull22'),
    'Circle': ('CoupledStandardReboundFollowup20261218.zip', 'Reference/Circle'),
    'PointedSection': ('CoupledStandardPointedPostPeakSteps20261218.zip', 'Operators/PointedSection'),
    'HollowRectangle': ('CoupledStandardHollowMask21Output20261218.zip', 'Reference'),
    'Annulus': ('CoupledAnnulusQyEarlySecant20261220.zip', 'MaterialReplay'),
}
EFFORTS = ('N', 'Mx', 'My', 'T', 'Qx', 'Qy')


def test_resultants_identity(section):
    """ДЛЯ ТЕСТОВ. Проверяет коэффициенты для произвольных напряжений, градиентов, реакций и нагрузок."""
    count = section.physical
    central = section.w[..., :count].reshape(-1, count)
    axial = section.v[..., :count].reshape(-1, count)
    gauge = section.g[:count, count:].T
    equations = np.concatenate((central, axial, gauge))
    estimates = {}
    for axis, operator in enumerate(section.integrate / section.scale[:, None, None]):
        demand = np.r_[operator.ravel(), np.zeros(len(axial) + len(gauge))]
        coefficients, *_ = np.linalg.lstsq(equations, demand, rcond=None)
        components = [central @ coefficients - operator.ravel(), axial @ coefficients, gauge @ coefficients]
        errors = [float(np.linalg.norm(part)/np.linalg.norm(demand)) for part in components]
        external = coefficients @ section.l[:count]
        unit = np.eye(6)[axis] / section.scale[axis]
        errors.append(float(np.linalg.norm((external-unit)*section.scale)))
        errors.append(float(np.linalg.norm(coefficients @ section.g[:count, :count])))
        assert max(errors) < 1.e-9, (EFFORTS[axis], errors)
        estimates[EFFORTS[axis]] = dict(coefficient_l1=float(np.linalg.norm(coefficients, 1)),
                                         error_components=errors, coefficients=coefficients.tolist())
    return estimates


def test_saved_operators():
    """ДЛЯ ТЕСТОВ. Проверяет шесть геометрий из архивов контрольной квадратуры проекта."""
    witness = run_path(str(HERE / 'Test-CoupledCompositeMyQx.py'))['test_operators']()
    output = {}
    for shape, (fixture, directory) in SHAPES.items():
        with ZipFile(FIXTURES / fixture) as archive:
            reference = Entry(archive) / (directory + '/')
            grid = witness['DATA']['read_grid'](reference / 'TestHollowGrid100.bin')
            section = witness['REBALANCE']['Operator'](reference / 'TestHollowEquations.bin', grid)
            output[shape] = test_resultants_identity(section)
    return output


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--output', type=Path)
    args = parser.parse_args()
    results = test_saved_operators()
    if args.output:
        args.output.write_text(json.dumps(results, ensure_ascii=False, indent=2, allow_nan=False), encoding='utf-8')
    for name, efforts in results.items():
        worst = max(max(item['error_components']) for item in efforts.values())
        print(f'{name} {len(efforts)} {worst:.3g}')
