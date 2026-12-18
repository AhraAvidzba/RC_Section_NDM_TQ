"""ДЛЯ ТЕСТОВ. Чувствительность множителя на соседних состояниях без изменения принятой истории."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
import argparse
import json

import numpy as np
from scipy.optimize import linprog


DATA = run_path(str(Path(__file__).with_name('Test-CoupledASDAdjointEnd.py')))
ARCHIVES = ('PostTargetRetry', 'MaterialEvent', 'IncomingLimit', 'BandCorrection', 'MaterialOrder',
            'FieldTurn', 'ConeSearch', 'NativeCone', 'AdjointEnd')
CASE = 'PointedWeightedColdB20261218/Cases/full-59-1'


def load(root):
    """Восстанавливает проверенные операторы, нагрузки и полные поля из независимого комплекта."""
    for name in ARCHIVES:
        DATA['BAND']['EVENT']['load_evidence'](root, f'CoupledStandard{name}20261218.zip')
    return run_path(str(root / 'Checks/Test-ASDConeAdjoint20261218.py'))


def sensitivity(m, x, axis=None):
    """Использует заданную фазу и все четыре реакции. Выделяет вклад каждой строки."""
    if axis is None:
        axis = m.b.axis
    control = np.zeros(m.size)
    control[:m.n] = axis * m.dense.kernel.E * m.b.last_length / m.b.tol
    r = m.evaluate(x)[4]
    jac = m.mechanical_jacobian(x)
    matrix = np.vstack([jac[:m.s.physical], control])
    weights = np.linalg.solve(matrix.T, np.eye(m.size)[m.n])
    rhs = np.r_[r[:m.s.physical], 0.]
    terms = np.abs(weights) * np.maximum(np.abs(rhs), .0001 / m.b.tol)
    return matrix, jac, r, weights, terms, -weights * rhs


def refine(m, api, seed, width, weighted, guarded, count):
    """Проверяет уменьшение максимума невязок или взвешенной суммы при фиксированном продвижении."""
    n, size, ne = m.n, m.size, m.s.physical
    x = seed.copy()
    radius = .045
    control = np.r_[m.b.axis, np.zeros(size - n)]
    previous_use = float(np.max(m.dense.state[2][1, :, :m.s.nc]) / m.dense.limit)
    trace = []

    def quality(point):
        _, factor, target, _, r, use = m.evaluate(point)
        _, _, _, _, terms, _ = sensitivity(m, point)
        cap = api['A']['OPS']['tolerance'](target, m.s) / m.b.tol
        return float(np.max(abs(r)) / cap), float(sum(terms) / factor), float(factor), float(np.max(use)), cap

    score = quality(x)
    for iteration in range(count):
        _, jac, r, weights, _, _ = sensitivity(m, x)
        if not weighted:
            cost = np.r_[np.zeros(size), 1.]
            constraints = np.c_[np.vstack([jac, -jac]), -np.ones(len(r)*2)]
            rhs = np.r_[-r, r]
            tail = [(0., None)]
        else:
            cost = np.r_[np.zeros(size), abs(weights[:ne])]
            constraints = np.c_[np.vstack([jac, -jac]), np.zeros((len(r)*2, ne))]
            rhs = .99 * score[-1] + np.r_[-r, r]
            absolute = np.c_[np.vstack([jac[:ne], -jac[:ne]]), -np.tile(np.eye(ne), (2, 1))]
            constraints = np.vstack((constraints, absolute))
            rhs = np.r_[rhs, -r[:ne], r[:ne]]
            tail = [(.0001/m.b.tol, None)] * ne
        if guarded:
            planes, margins = api['G']['spectral_guards'](m, m.evaluate(x)[3], radius)
            constraints = np.vstack([constraints, np.pad(planes, ((0, 0), (0, len(cost)-n)))])
            rhs = np.r_[rhs, margins]
        bounds = [(-radius, radius)]*n + [(-12*radius, 12*radius)] + [(None, None)]*(size-n-1) + tail
        lp = linprog(cost, A_ub=constraints, b_ub=rhs, A_eq=np.r_[control, np.zeros(len(tail))][None, :],
                     b_eq=[control @ (seed-x)], bounds=bounds, method='highs', options={'time_limit': 1.})
        improved = False
        if lp.success:
            for part in (1., .5, .25, .125):
                y = x + part * lp.x[:size]
                length = np.linalg.norm(y[:n])
                projection = m.b.axis @ y[:n]
                if length > 2*width or projection < .5*max(length, width):
                    continue
                values = quality(y)
                if max(values[0], values[3]) > 1. or values[2] <= 0. or values[3] <= previous_use + 1.e-7:
                    continue
                pick = 1 if weighted else 0
                if values[pick] < score[pick] - 1.e-10:
                    x, score, improved = y.copy(), values, True
                    break
        trace.append([iteration+1, radius, improved, *score[:4]])
        radius *= 1.35 if improved else .40
        if radius < 1.e-8 or score[0] < 1.e-6:
            break
    assert abs(control @ (x-seed)) < 1.e-8
    return x, trace


def measure(root, engine):
    """Идёт только по исходным полям. Исправленные пробы в основную историю не записываются."""
    api = engine['A']
    case, ref = root / CASE, root / 'Singles/PointedSection/full/Tplus'
    states = DATA['ORDER']['fields'](case)
    steps = np.loadtxt(case / 'TestNativeCone.tsv', delimiter='\t', encoding='cp1251', usecols=(0, 2, 8))
    widths = {int(i)+1: width for i, width, ok in steps if ok}
    assert int(np.argmax(states[:, 1])) + 1 == 44
    inputs = api['make'](case, ref, 36)
    records = []
    for index in range(37, 53):
        m = engine['T']['model'](inputs)
        row = dict(field=states[index-1, 2:], factor=states[index-1, 1], accepted=True)
        seed = m.coordinates(row['field'], row['factor'])
        matrix, _, r, w, contributions, signed = sensitivity(m, seed)
        effect = float(sum(contributions))
        existing = engine['C']['assess'](inputs, row, 'previous')
        assert abs(effect - existing['error']) < 2.e-5 * max(1., effect)
        delta = np.linalg.solve(matrix, -np.r_[r[:m.s.physical], 0.])
        assert abs(sum(signed) - delta[m.n]) < 1.e-7
        out = dict(index=index, factor=float(row['factor']), absolute=effect, signed=float(sum(signed)),
                   floor=float(sum(abs(w))*.0001/m.b.tol), row_terms=contributions.tolist(),
                   before=float(max(abs(r))), linear_step=float(np.linalg.norm(delta[:m.n])),
                   after_linear=float(max(abs(m.evaluate(seed+delta)[4]))),
                   length=float(np.linalg.norm(seed[:m.n])), probes=[])
        if index in (43, 44, 45, 46, 49):
            width = widths[index]
            for weighted, guarded in [(False, False), (False, True), (True, False), (True, True)]:
                if index != 44 and (guarded or weighted):
                    continue
                x, log = refine(m, engine, seed, width, weighted, guarded, 36 if index == 44 else 12)
                trial = api['inspect'](m, x)
                assert max(trial['equilibrium'].values()) <= 1. and trial['gap'] < 1.e-6
                assert max(trial[k] for k in ('longitudinal', 'hoop', 'concrete')) < 1.
                assert trial['length'] <= 2.*width and trial['length'] * trial['cosine'] >= .5*max(width, trial['length'])
                assert trial['concrete'] > float(np.max(m.dense.state[2][1, :, :m.s.nc]) / m.dense.limit)
                trial.update(guarded=guarded, weighted=weighted, iterations=log, width=width)
                out['probes'].append(trial)
        # Для следующего шага используем только принятую точку книги со всеми её реакциями.
        inputs = api['commit'](inputs, row)
        records.append(out)
        if out['probes']:
            print(index, out['factor'], 'исходная оценка', effect/row['factor'],
                  [(p['factor'], p['iterations'][-1][3], p['iterations'][-1][4]) for p in out['probes']], flush=True)
    return records


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    with TemporaryDirectory() as temp:
        path = Path(temp)
        result = measure(path, load(path))
        args.output.write_text(json.dumps(result, indent=2, allow_nan=False) + '\n', encoding='utf-8')
