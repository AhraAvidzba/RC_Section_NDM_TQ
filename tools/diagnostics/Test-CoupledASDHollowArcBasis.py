"""ДЛЯ ТЕСТОВ. Сверяет семь линейных задач корректора ASD с независимым минимумом."""

import csv
from hashlib import sha256
import io
import json
from pathlib import Path
from struct import unpack_from
from zipfile import ZipFile

import numpy as np
from scipy.optimize import linprog


FIXTURE = Path(__file__).resolve().parents[2] / 'tests/fixtures/CoupledStandardHollowArcBasis20261219.zip'


def read_problems(raw):
    """Читает размеры, масштабы и ограничения в исходных координатах поправки VBA."""
    offset = 0
    while offset < len(raw):
        variables, rows, limits, defect = unpack_from('<iiid', raw, offset)
        assert (variables, rows) == (52, 71) and 2 <= limits <= 4
        offset += 20
        widths = np.frombuffer(raw, '<f8', variables, offset)
        offset += 8 * variables
        data = np.frombuffer(raw, '<f8', (rows + limits) * (variables + 1), offset)
        offset += data.nbytes
        table = data.reshape(-1, variables + 1)
        assert np.isfinite(table).all() and (widths > 0).all()
        yield 1. - defect, widths, table[:rows, 0], table[:rows, 1:], table[rows:, 0], table[rows:, 1:]
    assert offset == len(raw)


def solve_problem(widths, residual, jacobian, limits, planes):
    """Минимизирует наибольший модуль невязки при исходных плоскостях и ширинах."""
    inequalities = np.vstack((
        np.column_stack((np.vstack((jacobian, -jacobian)), -np.ones(2 * len(residual)))),
        np.column_stack((planes, np.zeros(len(planes)))),
    ))
    result = linprog(
        np.r_[np.zeros(len(widths)), 1.],
        A_ub=inequalities,
        b_ub=np.r_[-residual, residual, limits],
        bounds=[(-width, width) for width in widths] + [(0., None)],
        method='highs',
        options={'dual_feasibility_tolerance': 1.e-9, 'primal_feasibility_tolerance': 1.e-9},
    )
    assert result.success, result.message
    correction = result.x[:-1]
    measured = max(abs(jacobian @ correction + residual))
    assert max(np.abs(correction) - widths) <= 1.e-8
    assert max(planes @ correction - limits) <= 1.e-8
    np.testing.assert_allclose(measured, result.fun, atol=1.e-8, rtol=0.)
    return measured


def verify():
    with ZipFile(FIXTURE) as archive:
        contents = {name: archive.read(name) for name in archive.namelist()}
    hashes = json.loads(contents.pop('SHA256.json'))
    assert hashes == {name: sha256(value).hexdigest() for name, value in contents.items()}
    problems = list(read_problems(contents['TestFailedArcLinearizations.bin']))
    expected_status = {
        'Current': [False] * 7,
        'Harris': [False] * 3 + [True] * 4,
        'Rebuild': [True] * 7,
    }
    results = {}
    for label, status in expected_status.items():
        reader = csv.reader(io.StringIO(contents[f'Results-{label}.csv'].decode('utf-8-sig')))
        records = [row for row in reader if row]
        assert len(records) == len(problems) == 7
        for index, row in enumerate(records):
            number, stage, passed, norm, pivots, _ = row
            assert int(number) == index + 1 and float(stage) == problems[index][0]
            assert passed.strip().lower() == str(status[index]).lower() and int(pivots) > 0
        results[label] = [float(row[3]) for row in records]
    for index, (_, *problem) in enumerate(problems):
        expected = solve_problem(*problem)
        np.testing.assert_allclose(results['Rebuild'][index], expected, atol=5.e-8, rtol=0.)
        print(f'{index + 1}: Excel {results["Rebuild"][index]:.10g}, HiGHS {expected:.10g}')
    for label, direction_count, expected in (('WarmHalf', 3, 1.57394630652739), ('WarmQuarter', 1, 1.38919961875461)):
        rows = np.loadtxt(io.BytesIO(contents[f'{label}/TestPhaseDirections.csv']), delimiter=',', ndmin=2)
        assert len(rows) == direction_count and rows[0, 1] == rows[0, 5] == 0.
        if label == 'WarmHalf':
            assert rows[1, 5] == 1. and rows[1, 6] < 113.673808
        stages = np.loadtxt(io.BytesIO(contents[f'{label}/TestDefectStages.csv']), delimiter=',', ndmin=2)
        final = next(row for row in stages if row[1] == 1.)
        assert final[7] == 0. and final[4] < final[3]
        np.testing.assert_allclose(final[4], expected, atol=1.e-10, rtol=0.)
    independent = json.loads(contents['IndependentWindowSlab.json'])
    assert len(independent) == 8
    for row in independent:
        assert row['accepted'] and row['actualAccepted'] and row['factor'] > 113.673808
        assert max(row['equilibrium'].values()) <= 1.
        assert row['minimum'] <= row['phase'] <= row['maximum']
        assert row['length'] <= 2. * row['phase'] + 1.e-9


if __name__ == '__main__':
    verify()
