"""ДЛЯ ТЕСТОВ. Сравнение ограничений на шаг вблизи предельного сжатия на одной истории ASD."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
import argparse
import json

import numpy as np
from scipy.optimize import linprog


DATA = run_path(str(Path(__file__).with_name('Test-CoupledASDPeakSensitivity.py')))
CASE = 'PointedDualC20261218/Cases/full-59-1'
REFERENCE = 'Singles/PointedSection/full/Tplus'


def setup(root, engine):
    """Фиксирует историю до предпоследнего состояния. Последнее поле служит стартом, без его принятия."""
    states = DATA['DATA']['ORDER']['fields'](root / CASE)
    api = engine['A']
    m = engine['T']['model'](api['make'](root / CASE, root / REFERENCE, len(states)-1))
    seed = m.coordinates(states[-1, 2:], states[-1, 1])
    info = api['inspect'](m, seed)
    return m, seed, info


def proposal(engine, m, x, idx, aim, radius, mode, guarded):
    """Минимизирует взвешенную сумму остатков при фиксированном сжатии и ограниченной норме шага."""
    _, _, target, strain, residual, _ = m.evaluate(x)
    weights, _, use = engine['adjoint'](m, x, idx)
    j = m.mechanical_jacobian(x)
    count = m.s.physical
    cap = .98 * engine['A']['OPS']['tolerance'](target, m.s) / m.b.tol
    # Вариант common переносит на все строки запас текущей пробы, как в тесте VBA.
    # Вариант row оставляет его только в тех строках, где без него недопустима нулевая поправка.
    if mode == 'common':
        cap = max(cap, float(max(abs(residual))))
    ceiling = np.full(len(residual), cap)
    if mode == 'row':
        ceiling = np.maximum(ceiling, abs(residual))
    floor = .0001 / m.b.tol
    matrix = np.c_[np.vstack([j, -j]), np.zeros((2*len(residual), count))]
    absolute = np.c_[np.vstack([j[:count], -j[:count]]), -np.tile(np.eye(count), (2, 1))]
    matrix = np.vstack([matrix, absolute])
    rhs = np.r_[ceiling-residual, ceiling+residual, -residual[:count], residual[:count]]
    control = np.r_[m.material_jacobian(x, idx), np.zeros(count)].reshape(1, -1)
    if guarded:
        planes, margins = engine['G']['spectral_guards'](m, strain, radius)
        matrix = np.vstack([matrix, np.pad(planes, ((0, 0), (0, m.size-m.n+count)))])
        rhs = np.r_[rhs, margins]
    bounds = [(-radius, radius)]*m.n + [(-12.*radius, 12.*radius)]
    bounds += [(None, None)]*(m.size-m.n-1) + [(floor, top) for top in ceiling[:count]]
    cost = np.r_[np.zeros(m.size), abs(weights[:count])*m.b.tol]
    lp = linprog(cost, A_ub=matrix, b_ub=rhs, A_eq=control, b_eq=[aim-use], bounds=bounds, method='highs')
    if not lp.success and lp.status != 2:
        raise RuntimeError(lp.message)
    return lp.x[:m.size] if lp.success else None


def refine(engine, m, seed, info, mode, guarded):
    """После каждого предложения заново проверяет нелинейное равновесие, материал и изменение множителя."""
    api = engine['A']
    idx, aim, width = info['point']-1, info['concrete'], info['length']
    x = seed.copy()
    radius = width*.02
    score = engine['assess'](m, x, idx, aim)
    history = []
    for step in range(1, 21):
        update = proposal(engine, m, x, idx, aim, radius, mode, guarded)
        accepted = False
        if update is not None:
            for fraction in (1., .5, .25, .125):
                y = x + fraction*update
                length = np.linalg.norm(y[:m.n])
                if length > 2.*width or m.b.axis @ y[:m.n] < .5*max(width, length):
                    continue
                _, factor, target, _, r, use = m.evaluate(y)
                if factor <= 0. or max(abs(r)) > api['OPS']['tolerance'](target, m.s)/m.b.tol:
                    continue
                # Номер точки сквозной по трём станциям и локальным точкам сечения.
                use = use.ravel()
                if use.argmax() != idx or not .99 <= use[idx] <= 1.:
                    continue
                if abs(use[idx]-aim)*m.dense.kernel.E*m.dense.limit > .0001:
                    continue
                trial = engine['assess'](m, y, idx, aim)
                if trial['total'] < score['total']:
                    x, score, accepted = y, trial, True
                    break
        history.append(dict(step=step, radius=radius, proposed=update is not None,
                            improved=accepted, ratio=score['ratio']))
        if score['ratio'] <= .02:
            break
        radius *= 1.35 if accepted else .45
    result = api['inspect'](m, x)
    result.update(mode=mode, guarded=guarded, score=score, history=history)
    return result


def verify(engine, m, seed, info, rows):
    """Проверяет записанные поправки отдельным восстановлением полного отклика из одной исходной точки."""
    idx, aim, width = info['point']-1, info['concrete'], info['length']
    initial = engine['assess'](m, seed, idx, aim)
    assert .061 < initial['ratio'] < .062 and initial['prior'] < aim
    assert [(r['mode'], r['guarded']) for r in rows] == [
        ('fixed', True), ('row', True), ('common', False), ('common', True)]
    for row in rows:
        x = m.coordinates(np.array(row['field']), row['factor'])
        info2 = engine['A']['inspect'](m, x)
        assert info2['point'] == idx+1 and info2['gap'] < 1.e-6
        assert .99 <= info2['concrete'] <= 1. and max(info2['longitudinal'], info2['hoop']) < 1.
        assert max(info2['equilibrium'].values()) <= 1.
        assert info2['length'] <= 2.*width and info2['length']*info2['cosine'] >= .5*max(width, info2['length'])
        score = engine['assess'](m, x, idx, aim)
        assert abs(score['use']-aim)*m.dense.kernel.E*m.dense.limit <= .0001
        for key in ('error', 'remainder', 'ratio', 'prior', 'use'):
            np.testing.assert_allclose(score[key], row['score'][key], rtol=2.e-6, atol=1.e-8)
        ratios = [v['ratio'] for v in row['history']]
        assert len(ratios) <= 20 and all(q > .02 for q in ratios[:-1])
        assert abs(ratios[-1]-score['ratio']) < 1.e-7
        assert (score['ratio'] <= .02) == (row['mode'] == 'common' and row['guarded'])
        print(row['mode'], row['guarded'], len(ratios), info2['factor'], score['ratio'], info2['equilibrium'])


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    with TemporaryDirectory() as temp:
        root = Path(temp)
        engine = DATA['load'](root)
        DATA['DATA']['BAND']['EVENT']['load_evidence'](root, 'CoupledStandardExtendedPlanes20261218.zip')
        m, seed, info = setup(root, engine)
        rows = [refine(engine, m, seed, info, mode, guard) for mode, guard in
                [('fixed', True), ('row', True), ('common', False), ('common', True)]]
        verify(engine, m, seed, info, rows)
        args.output.write_text(json.dumps(rows, indent=2, allow_nan=False)+'\n', encoding='utf-8')
