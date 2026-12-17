"""ДЛЯ ТЕСТОВ. Проверяет, насколько положительные веса на кольце обобщаются на новые поля ASD."""
import argparse
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from time import perf_counter
from zipfile import ZipFile

import numpy as np
from scipy.optimize import linprog


ROOT = Path(__file__).resolve().parents[2]
HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE / 'Test-CoupledRingFixedField.py'))
READ_HISTORY = run_path(str(HERE / 'Test-CoupledFieldContinuationTrace.py'))['test_history']


def TestSnapshotIntegrals(model, fields, material, tolerance):
    """Записывает столбец шести силовых вкладов каждой точки и плотный эталон в тех же единицах."""
    valid = model['points'][:model['concrete'], 2] > 0.
    points = model['points'][:model['concrete']][valid]
    samples = np.empty((len(fields), len(points), 6))
    forces, steel, concrete = REPLAY['TestReplay'](model, fields, material, concrete_stresses=samples)
    x, y = ((points[:, :2] - model['center']) / model['length']).T
    zz, xz, yz = (samples[:, :, i] for i in (2, 4, 5))
    rows = np.stack((zz, zz*y, zz*x, yz*x-xz*y, xz, yz), axis=1)
    rows /= tolerance[:, None, None]
    weights = points[:, 2] / model['area']
    scales = model['area'] * np.array([1., model['length'], model['length'], model['length'], 1., 1.])
    target = concrete / scales / tolerance[:, None]
    np.testing.assert_allclose(rows @ weights, target, atol=1.e-9, rtol=0.)
    np.testing.assert_allclose(np.sum([steel, concrete], axis=0), forces, atol=1.e-8, rtol=0.)
    return points[:, :2], weights, rows, target


def TestLoads(trace, model, path):
    """Возвращает нагрузки в численном начале и их масштабы для независимого контроля."""
    if path == 'Qy':
        offset = np.array([-50000., 3400000., -2450000., 330000., 2500., 0.])
        direction = np.array([0., 0., 0., -28500., 0., -1900.])
    elif path == 'Qx':
        offset = np.array([-50000., 3400000., -2450000., 251500., 0., -1900.])
        direction = np.array([0., 0., 0., 50000., 2500., 0.])
    elif path == 'All6':
        offset = np.zeros(6)
        direction = np.array([-50000., 3400000., -2450000., 301500., 2500., -1900.])
    else:
        raise ValueError(f'Траектория {path} не подготовлена.')
    actual = trace[:, :1]*offset + trace[:, 1:]*direction
    length = model['length']
    scales = model['area'] * np.array([1., length, length, length, 1., 1.])
    tolerance = .0001 + .001*np.max(abs(actual/scales), axis=1)
    return actual, scales, tolerance


def TestLegendreMoments(points, degree):
    """Подготавливает тензорные моменты в нормированных координатах кольца."""
    x, y = (points / 150.).T
    return np.polynomial.legendre.legvander2d(x, y, [degree, degree]).T


def TestMomentConstraints(points, prior, degree, target=None):
    """Сохраняет геометрические моменты с независимой проверкой ранга исходного правила."""
    values = TestLegendreMoments(points, degree)
    moments = values @ prior if target is None else target
    u, s, _ = np.linalg.svd(values, full_matrices=False)
    assert s[-1] > 1.e-10*s[0]
    scaled = u.T / s[:, None]
    return values, moments, scaled @ values, scaled @ moments


def TestBestWeights(rows, target, moments, training):
    """Минимизирует худшую ошибку и проверяет двойственную нижнюю оценку на том же наборе координат."""
    geometry, required, equality, rhs = moments
    fit = rows[training].reshape(-1, rows.shape[2])
    wanted = target[training].reshape(-1)
    objective = np.r_[np.zeros(rows.shape[2]), 1.]
    inequality = np.column_stack((np.vstack((fit, -fit)), -np.ones(2*len(fit))))
    bounds = np.r_[wanted, -wanted]
    equalities = np.column_stack((equality, np.zeros(len(equality))))
    started = perf_counter()
    answer = linprog(objective, A_eq=equalities, b_eq=rhs, A_ub=inequality, b_ub=bounds,
                     bounds=(0., None), method='highs-ds', options=dict(primal_feasibility_tolerance=1.e-10))
    if not answer.success:
        raise ValueError(answer.message)
    elapsed = perf_counter() - started
    weights = answer.x[:-1]
    certificate = inequality.T @ answer.ineqlin.marginals + equalities.T @ answer.eqlin.marginals
    assert np.max(certificate-objective) < 1.e-5
    dual_value = bounds @ answer.ineqlin.marginals + rhs @ answer.eqlin.marginals
    assert abs(answer.fun-dual_value) < 1.e-6
    moment_error = np.max(abs(geometry @ weights-required))
    assert weights.min() >= 0. and moment_error < 1.e-8, (float(weights.min()), float(moment_error))
    residuals = np.max(abs(rows @ weights-target), axis=1)
    assert abs(np.max(residuals[training])-answer.fun) < 1.e-6
    # Сумма весов известна из постоянного момента. Она ограничивает поправку на округление двойственной задачи.
    excess = max(0., float(np.max(certificate[:-1])))
    lower_bound = (dual_value-excess*required[0])/max(1., certificate[-1])
    dual = (answer.ineqlin.marginals[:len(fit)]-answer.ineqlin.marginals[len(fit):],
            answer.eqlin.marginals)
    return weights, dict(fit=float(answer.fun), dual=float(lower_bound),
                         nodes=int(np.count_nonzero(weights)), seconds=elapsed,
                         maximum_weight=float(np.max(weights))), dual


def TestScores(rows, target, weights, validation):
    """Даёт ошибку на отложенных полях и номер определяющего состояния."""
    error = np.max(abs(rows @ weights-target), axis=1)
    if len(validation):
        trial = int(validation[np.argmax(error[validation])])
        return dict(error=float(error[trial]), state=trial+1, count=len(validation))
    return None


def TestExchangeNodes(points, prior, rows, target, training, maximum_points=120, maximum_exchanges=100):
    """По двойственной оценке вводит узел, который может уменьшить ошибку на фиксированных полях."""
    geometry, required, equality, rhs = TestMomentConstraints(points, prior, 6)
    training_rows = rows[training].reshape(-1, len(points))
    selected = np.flatnonzero(prior)
    fitted = []
    best = None
    seen = set()
    for _ in range(maximum_exchanges+1):
        fixed_moments = geometry[:, selected], required, equality[:, selected], rhs
        weights, evidence, dual = TestBestWeights(rows[:, :, selected], target, fixed_moments, training)
        fitted.append(evidence)
        active = weights > 0.
        if evidence['nodes'] <= maximum_points and (best is None or evidence['fit'] < best[1]['fit']):
            fitted_weights = np.zeros(len(points))
            fitted_weights[selected] = weights
            best = (fitted_weights, evidence.copy())
        if evidence['fit'] < .35 or int(np.sum(active)) > maximum_points:
            break
        # Нулевой вес освобождает место для новой точки. Все оставшиеся веса решаются совместно.
        score = dual[0] @ training_rows + dual[1] @ equality
        score[selected] = -np.inf
        node = int(np.argmax(score))
        if score[node] <= 1.e-8:
            break
        selected = np.sort(np.r_[selected[active], node])
        position = tuple(selected)
        if position in seen:
            break
        seen.add(position)
    assert best is not None
    return best[0], best[1], fitted


def TestWeightExperiment(work, holdout, output):
    """Различает невозможность подбора на исходных местах и переносимость на другую траекторию."""
    operators = work / 'Operators'
    base = REPLAY['TestReadOperators'](operators / 'Candidate.bin')
    auxiliary = REPLAY['TestReadOperators'](operators / 'Contour4.bin')
    coefficients, cubic_error = REPLAY['TestFitOperators'](auxiliary, [base])
    reference = REPLAY['TestAnalyticRing'](base, coefficients, 64)
    lower_reference = REPLAY['TestAnalyticRing'](base, coefficients, 32)
    material = REPLAY['TestReadMaterial'](operators / 'Material.bin')
    histories = dict(Qy=work / 'History', All6=holdout)
    archive = {}
    for path, folder in histories.items():
        fields, trace = READ_HISTORY(folder)
        _, _, tolerance = TestLoads(trace, base, path)
        points, weights, rows, summed = TestSnapshotIntegrals(base, fields, material, tolerance)
        _, _, _, target = TestSnapshotIntegrals(reference, fields, material, tolerance)
        _, _, _, lower = TestSnapshotIntegrals(lower_reference, fields, material, tolerance)
        archive[path] = dict(points=points, weights=weights, rows=rows, target=target,
                             uncertainty=float(np.max(abs(target-lower))), trace=trace, summed=summed)
        print(path, len(trace), 'reference 32/64 difference', archive[path]['uncertainty'], flush=True)
    qy, all6 = archive['Qy'], archive['All6']
    indices = np.arange(len(qy['trace']))
    all6_indices = np.arange(len(all6['trace']))
    assert len(indices) == 69 and np.array_equal(qy['points'], all6['points'])
    moments = TestMomentConstraints(qy['points'], qy['weights'], 6)
    sparse = dict(Qy=TestScores(qy['rows'], qy['target'], qy['weights'], indices),
                  All6=TestScores(all6['rows'], all6['target'], all6['weights'], all6_indices))
    results = {}
    weight_archive = dict(points=qy['points'], original=qy['weights'])
    for key, train in (('early', indices[:54]), ('interleaved', indices[::2]), ('all', indices)):
        weights, evidence, _ = TestBestWeights(qy['rows'], qy['target'], moments, train)
        evidence.update(holdout=TestScores(qy['rows'], qy['target'], weights, np.setdiff1d(indices, train)),
                        All6=TestScores(all6['rows'], all6['target'], weights, all6_indices))
        weight_archive[key] = weights
        results[key] = evidence
        print(key, evidence, flush=True)
    relaxed = TestMomentConstraints(qy['points'], qy['weights'], 2)
    weights, evidence, _ = TestBestWeights(qy['rows'], qy['target'], relaxed, indices)
    evidence['All6'] = TestScores(all6['rows'], all6['target'], weights, all6_indices)
    results['moments_degree2'] = evidence
    weight_archive['moments_degree2'] = weights
    print('moments_degree2', evidence, flush=True)

    pool, pool_prior, pool_rows = {}, {}, {}
    for path, folder in histories.items():
        fields, trace = READ_HISTORY(folder)
        _, _, tolerance = TestLoads(trace, base, path)
        points, weights, rows, _ = TestSnapshotIntegrals(auxiliary, fields, material, tolerance)
        original = archive[path]
        pool[path] = np.vstack((original['points'], points))
        pool_prior[path] = np.r_[original['weights'], np.zeros(len(weights))]
        pool_rows[path] = np.concatenate((original['rows'], rows), axis=2)
    assert np.array_equal(pool['Qy'], pool['All6']) and np.array_equal(pool_prior['Qy'], pool_prior['All6'])
    assert len(np.unique(pool['Qy'], axis=0)) == len(pool['Qy'])
    exchanges = {}
    for key, train in (('exchange_early', indices[:54]), ('exchange_all', indices)):
        weights, evidence, log = TestExchangeNodes(pool['Qy'], pool_prior['Qy'], pool_rows['Qy'], qy['target'], train)
        evidence.update(holdout=TestScores(pool_rows['Qy'], qy['target'], weights, np.setdiff1d(indices, train)),
                        All6=TestScores(pool_rows['All6'], all6['target'], weights, all6_indices),
                        distinct_trial_nodes=len(pool['Qy']), passes=len(log))
        results[key] = evidence
        exchanges[key] = log
        weight_archive[key] = weights
        print(key, evidence, flush=True)
        active = weights > 0.
        plan = np.column_stack((pool['Qy'][active]-base['center'], base['area']*weights[active]))
        plan.astype('<f8').tofile(output / (key+'.bin'))
    weight_archive['pool_points'] = pool['Qy']
    (output / 'Weights.json').write_text(json.dumps(dict(sparse=sparse, fits=results,
        exchanges=exchanges,
        operator_error=cubic_error, reference_difference={key: item['uncertainty'] for key, item in archive.items()}),
        ensure_ascii=False, indent=2)+'\n', 'utf-8')
    for path, data in archive.items():
        for key in ('rows', 'target', 'trace'):
            weight_archive[path+'_'+key] = data[key]
    np.savez_compressed(output/'Weights.npz', **weight_archive)


def TestColdReplay(work, histories, output):
    """Сверяет уже решённые холодные поля с независимо сгущённой квадратурой."""
    operators = work/'Operators'
    base = REPLAY['TestReadOperators'](operators/'Candidate.bin')
    auxiliary = REPLAY['TestReadOperators'](operators/'Contour4.bin')
    coefficients, cubic_error = REPLAY['TestFitOperators'](auxiliary, [base])
    reference = REPLAY['TestAnalyticRing'](base, coefficients, 64)
    material = REPLAY['TestReadMaterial'](operators/'Material.bin')
    plan = np.fromfile(output/'exchange_all.bin', dtype='<f8').reshape(-1, 3)
    count = len(plan)
    concrete = np.column_stack((plan[:, :2]+base['center'], plan[:, 2], np.zeros((count, 6))))
    steel = base['points'][base['concrete']:]
    point_operators = (REPLAY['TestCubicBasis'](concrete)@coefficients).reshape(count, 6, 60)
    model = dict(base, concrete=count, points=np.vstack((concrete, steel)),
                 operators=np.concatenate((point_operators, base['operators'][base['concrete']:])))
    result = {}
    for path, folder in histories.items():
        np.testing.assert_array_equal(np.fromfile(folder/'CandidatePlan.bin', dtype='<f8').reshape(-1, 3), plan)
        fields, trace = READ_HISTORY(folder)
        applied, scales, tolerance = TestLoads(trace, model, path)
        actual, steel, _ = REPLAY['TestReplay'](model, fields, material)
        dense, _, _ = REPLAY['TestReplay'](reference, fields, material, extra_steel=steel)
        error = np.max(abs(actual-applied)/scales, axis=1)/tolerance
        refined = np.max(abs(dense-applied)/scales, axis=1)/tolerance
        assert error.max() <= 1.+1.e-7
        peak = int(np.argmax(trace[:, 1]))
        low = peak + int(np.argmin(trace[peak:, 1]))
        unbalanced = np.flatnonzero(refined > 1.)
        result[path] = dict(nodes=count, states=len(fields), peak=float(trace[peak,1]), peak_state=peak+1,
                            low=float(trace[low,1]), low_state=low+1, last=float(trace[-1,1]), maximum_ratio=float(error.max()),
                            refined_maximum_ratio=float(refined.max()), refined_at_peak=float(refined[peak]),
                            refined_at_low=float(refined[low]), refined_at_last=float(refined[-1]),
                            first_refined_imbalance=int(unbalanced[0]+1) if len(unbalanced) else None)
        np.savez_compressed(output/(path+'-Cold.npz'), actual=actual, dense=dense, trace=trace, tolerance=tolerance, applied=applied)
        print(path, result[path], flush=True)
    (output/'Cold.json').write_text(json.dumps(dict(histories=result, cubic_error=cubic_error),
                                              ensure_ascii=False, indent=2)+'\n', 'utf-8')


def TestPackagedInputs(fixture, holdout, output, cold=None):
    """Читает только двоичные входы из предыдущего контрольного архива."""
    names = ('Operators/Candidate.bin', 'Operators/Contour4.bin', 'Operators/Material.bin',
             'History/LoadTrace.bin', 'History/History.bin')
    with TemporaryDirectory(dir=output) as temp, ZipFile(fixture) as archive:
        root = Path(temp)
        for name in names:
            path = root/name
            path.parent.mkdir(exist_ok=True)
            path.write_bytes(archive.read(name))
        if cold is None:
            TestWeightExperiment(root, holdout, output)
        else:
            TestColdReplay(root, cold, output)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--fixture', type=Path, default=ROOT/'tests/fixtures/CoupledRingFixedField_20261217.zip')
    parser.add_argument('--all6', type=Path)
    parser.add_argument('--output', type=Path, required=True)
    parser.add_argument('--cold', nargs=2, type=Path, metavar=('QY', 'ALL6'))
    args = parser.parse_args()
    if args.cold is None and args.all6 is None:
        parser.error('Для подбора укажите путь --all6 к отложенной траектории.')
    args.output.mkdir(parents=True, exist_ok=True)
    cold = dict(zip(('Qy', 'All6'), args.cold, strict=True)) if args.cold is not None else None
    TestPackagedInputs(args.fixture, args.all6, args.output, cold)
