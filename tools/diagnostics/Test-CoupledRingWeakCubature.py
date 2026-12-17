"""ДЛЯ ТЕСТОВ. Сокращает плотную квадратуру по полным слабым уравнениям и проверяет переносимость."""

import argparse
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from time import perf_counter
from zipfile import ZipFile

import numpy as np
from scipy.linalg import eigh
from scipy.optimize import linprog


ROOT = Path(__file__).resolve().parents[2]
HERE = Path(__file__).resolve().parent
WEIGHTS = run_path(str(HERE/'Test-CoupledRingWeakWeights.py'))
WEAK, REPLAY, FIT = (WEIGHTS[name] for name in ('WEAK', 'REPLAY', 'FIT'))
TRACE = run_path(str(HERE/'Test-CoupledFieldContinuationTrace.py'))
FIXTURES = ROOT/'tests/fixtures'


def TestInputModels(folder, screen_orders=()):
    """Восстанавливает геометрию, материальные таблицы и операторы исходной книги."""
    with ZipFile(FIXTURES/'CoupledRingFixedField_20261217.zip') as archive:
        for name in ('Candidate.bin', 'Contour4.bin', 'Material.bin'):
            (folder/name).write_bytes(archive.read('Operators/'+name))
    base = REPLAY['TestReadOperators'](folder/'Candidate.bin')
    auxiliary = REPLAY['TestReadOperators'](folder/'Contour4.bin')
    raw, _ = REPLAY['TestFitOperators'](dict(auxiliary, operators=auxiliary['raw_operators']),
                                       [dict(base, operators=base['raw_operators'])])
    center, _ = REPLAY['TestFitOperators'](auxiliary, [base])
    reference = REPLAY['TestAnalyticRing'](base, center, 64)
    dense = WEAK['TestModel'](base, raw, reference['points'][:, :3])
    screens = []
    for order in screen_orders:
        candidate = TestScreenRule(reference['points'][:, :3], order)
        screens.append((f'check{len(candidate)}', WEAK['TestModel'](base, raw, candidate)))
    return base, raw, dense, REPLAY['TestReadMaterial'](folder/'Material.bin'), screens


def TestScreenRule(reference, order):
    """Восстанавливает геометрические моменты дешёвого правила с минимальной взвешенной поправкой площадей."""
    data = REPLAY['TestAnalyticRingNodes'](order)
    normalization = reference[:, 2].sum()
    desired = FIT['TestLegendreMoments'](reference[:, :2], 6)@(reference[:, 2]/normalization)
    moments = FIT['TestLegendreMoments'](data[:, :2], 6)
    original = data[:, 2]/normalization
    metric = np.sqrt(original)
    correction, _, rank, _ = np.linalg.lstsq(moments*metric, desired-moments@original, rcond=1.e-12)
    assert rank == len(desired)
    candidate = original+metric*correction
    assert np.all(candidate > 0.)
    np.testing.assert_allclose(moments@candidate, desired, atol=1.e-12, rtol=0.)
    data[:, 2] = normalization*candidate
    return data


def TestMomentsOnMaterialRows(rows, training, geometry, prior, ranks):
    """Выбирает независимые моды отклика после отделения точно сохраняемых геометрических моментов."""
    root_weight = np.sqrt(prior)
    _, _, geometric_basis = np.linalg.svd(geometry[0]*root_weight, full_matrices=False)
    measured = rows[training].reshape(-1, len(prior))*root_weight
    measured -= (measured@geometric_basis.T)@geometric_basis
    maximum = max(ranks)
    squares, left = eigh(measured@measured.T, subset_by_index=(len(measured)-maximum, len(measured)-1))
    assert squares[0] > 0.
    modes = ((left[:, ::-1].T@measured)/np.sqrt(squares[::-1])[:, None])/root_weight
    np.testing.assert_allclose((modes*prior)@modes.T, np.eye(maximum), atol=1.e-7, rtol=0.)
    return modes


def TestSubdivideNodes(constraints, weights):
    """Сохраняет моменты при последовательном разбиении групп до отдельных положительных узлов."""
    required = constraints@weights
    target_size = len(required)
    groups = [(0, len(weights), weights.sum())]
    solves = 0
    while any(end-start > 1 for start, end, _ in groups):
        divided = []
        for start, end, group_weight in groups:
            if end-start == 1:
                divided.append((start, end, group_weight))
                continue
            middle = (start+end)//2
            left = weights[start:middle].sum()/weights[start:end].sum()
            divided.extend(((start, middle, left*group_weight), (middle, end, (1.-left)*group_weight)))
        if len(divided) <= target_size:
            groups = divided
            continue
        moments = np.column_stack([constraints[:, start:end]@weights[start:end]/weights[start:end].sum()
                                    for start, end, _ in divided])
        initial = np.array([value for _, _, value in divided])
        np.testing.assert_allclose(moments@initial, required, atol=1.e-8, rtol=0.)
        # Несколько последовательных решённых групп не должны накапливать ошибку равенств.
        compressed = TestPositiveSeed(moments, required, feasibility_tolerance=1.e-10)
        groups = [(start, end, mass) for (start, end, _), mass in zip(divided, compressed, strict=True) if mass > 0.]
        assert len(groups) <= target_size
        solves += 1
    selected = np.zeros(len(weights))
    for start, _, group_weight in groups:
        selected[start] = group_weight
    return selected, solves


def TestPositiveSeed(constraints, moments, feasibility_tolerance=1.e-7):
    """Возвращает базисное решение задачи положительных моментов."""
    fit = linprog(np.zeros(constraints.shape[1]), A_eq=constraints, b_eq=moments, bounds=(0., None),
                  method='highs-ds', options=dict(primal_feasibility_tolerance=feasibility_tolerance))
    if not fit.success:
        raise RuntimeError(fit.message)
    return fit.x


def TestPositiveRule(points, weights, rows, train, ranks, subdivide=False):
    """Строит положительные правила по ортогональным моментам и оценивает все строки в исходном масштабе."""
    geometry = FIT['TestMomentConstraints'](points, weights, 6)
    modes = TestMomentsOnMaterialRows(rows, train, geometry, weights, ranks)
    target = rows@weights
    checked = np.setdiff1d(np.arange(len(rows)), train)
    trial = {}
    for rank in ranks:
        constraints = np.vstack((geometry[2], modes[:rank]))
        moments = constraints@weights
        started = perf_counter()
        if subdivide:
            seed, solves = TestSubdivideNodes(constraints, weights)
        else:
            seed, solves = TestPositiveSeed(constraints, moments), 1
        seed_seconds = perf_counter()-started
        active = np.flatnonzero(seed > 0.)
        assert len(active) <= len(moments) <= 120
        error = float(np.max(abs(constraints@seed-moments)))
        assert error < 1.e-8 and seed.min() >= 0.
        fitted, result, steps = FIT['TestExchangeNodes'](points, seed, rows, target, train, maximum_exchanges=15)
        assert np.max(abs(geometry[0]@fitted-geometry[1])) < 1.e-8
        result.update(modes=rank, initial_points=len(active), initial_moment_error=error, exchanges=len(steps)-1,
                      seed_seconds=seed_seconds, seed_linear_solves=solves,
                      seconds_total=perf_counter()-started, training=FIT['TestScores'](rows, target, fitted, train),
                      held_out=FIT['TestScores'](rows, target, fitted, checked))
        trial[rank] = fitted, result
        print('Modes', rank, result, flush=True)
    selected = min(trial, key=lambda mode: trial[mode][1]['fit'])
    return selected, trial


def TestCompareModels(models, fields, trace, material, path):
    """Сверяет полные уравнения и отдельно изменение при замене весов на неизменном поле."""
    reference = models[0][1]
    applied, scales, tolerance = FIT['TestLoads'](trace, reference, path)
    expected = None
    result = {}
    for name, model in models:
        residual, force, _, _ = WEAK['TestWeakHistory'](model, fields, applied, material)
        normalized = np.column_stack((residual, (force-applied)/scales))/tolerance[:, None]
        if expected is None:
            expected = normalized
        difference = normalized-expected
        row, column = np.unravel_index(np.argmax(abs(difference)), difference.shape)
        result[name] = dict(equilibrium=WEAK['TestStatistics'](residual, force, applied, scales, tolerance),
                            integration_error=float(abs(difference[row, column])), state=int(row+1), column=int(column+1))
    return result


def TestHistoryTrainingRows(model, fields, trace, material, path, indices):
    """Вычисляет выбранные вклады с корректной материальной историей всех исходных состояний."""
    applied, scales, tolerance = FIT['TestLoads'](trace, model, path)
    recorded = {}
    residual, force, _, _ = WEAK['TestWeakHistory'](model, fields, applied, material, concrete_response=recorded)
    statistics = WEAK['TestStatistics'](residual, force, applied, scales, tolerance)
    rows, weights = WEIGHTS['TestConcreteWeakRows'](model, {side: stress[indices] for side, stress in recorded.items()}, tolerance[indices])
    return rows, weights, statistics


def TestMixedSelection(output):
    """Отбирает один положительный набор по Qy и All6 и сохраняет контроль остальных полей."""
    with TemporaryDirectory(dir=output) as temp:
        base, coefficients, dense, material, _ = TestInputModels(Path(temp))
        with ZipFile(FIXTURES/'CoupledRingDenseContinuation_20261217.zip') as archive:
            qy = WEAK['TestArchivedHistory'](archive, 'Order64')
        with ZipFile(FIXTURES/'CoupledRingHistoryWeights_20261217.zip') as archive:
            all6 = WEAK['TestArchivedHistory'](archive, 'ColdAll6')
            old = np.frombuffer(archive.read('Results/exchange_all.bin'), '<f8').reshape(-1, 3).copy()
        old[:, :2] += base['center']
        fields = {'Qy': qy, 'All6': all6}
        # Предпиковый префикс выбирается равномерно, в нелинейной части сохраняются все материальные переходы.
        samples = {'Qy': np.r_[np.arange(0, 33, 4), np.arange(33, 42)],
                   'All6': np.r_[np.arange(0, 20, 4), np.arange(20, 30)]}
        parts = []
        for path, (history, trace) in fields.items():
            rows, weights, statistics = TestHistoryTrainingRows(dense, history, trace, material, path, samples[path])
            if path == 'Qy':
                assert statistics['all']['first'] is None
            parts.append(rows)
        matrix = np.concatenate(parts)
        del parts, rows
        points = dense['points'][:dense['concrete'], :2]
        mode, rules = TestPositiveRule(points, weights, matrix, np.arange(len(matrix)), (71,), subdivide=True)
        fitted, result = rules[mode]
        row_errors = np.max(abs(matrix@fitted-matrix@weights), axis=1)
        error = {}
        start = 0
        for path, indices in samples.items():
            individual = row_errors[start:start+len(indices)]
            error[path] = dict(states=(indices+1).tolist(), maximum=float(individual.max()),
                               state=int(indices[np.argmax(individual)]+1), values=individual.tolist())
            start += len(indices)
        del matrix
        active = fitted > 0.
        global_plan = np.column_stack((points[active], dense['area']*fitted[active]))
        local_plan = global_plan.copy()
        local_plan[:, :2] -= base['center']
        local_plan.astype('<f8').tofile(output/'MixedWeakPlan.bin')
        models = [('dense', dense), ('old120', WEAK['TestModel'](base, coefficients, old)),
                  ('selected', WEAK['TestModel'](base, coefficients, global_plan))]
        checks = {path: TestCompareModels(models, history, trace, material, path) for path, (history, trace) in fields.items()}
        report = dict(selection=result, training=error, audit=checks)
        (output/'MixedWeakCubature.json').write_text(json.dumps(report, ensure_ascii=False, indent=2)+'\n', 'utf-8')
        print('Shared rule', result['nodes'], 'Qy', checks['Qy']['selected']['integration_error'], 'All6',
              checks['All6']['selected']['integration_error'], flush=True)


def TestSelection(output, include_all_nonlinear, subdivide):
    """Подбирает правило по Qy и проверяет его на отдельной траектории All6."""
    with TemporaryDirectory(dir=output) as temp:
        folder = Path(temp)
        base, coefficients, dense, material, _ = TestInputModels(folder)
        with ZipFile(FIXTURES/'CoupledRingDenseContinuation_20261217.zip') as path:
            fields, trace = WEAK['TestArchivedHistory'](path, 'Order64')
        applied, scales, tolerance = FIT['TestLoads'](trace, dense, 'Qy')
        stresses = {}
        residual, force, _, _ = WEAK['TestWeakHistory'](dense, fields, applied, material, concrete_response=stresses)
        reference = WEAK['TestStatistics'](residual, force, applied, scales, tolerance)
        assert reference['all']['first'] is None
        rows, weights = WEIGHTS['TestConcreteWeakRows'](dense, stresses, tolerance)
        points = dense['points'][:dense['concrete'], :2]
        assert len(points) == len(weights) == 16384
        # Чередование на нелинейном участке сохраняет независимую проверку между плоскостями подбора.
        nonlinear = np.arange(33, 42) if include_all_nonlinear else [33, 34, 36, 38, 40]
        train = np.r_[np.arange(0, 33, 4), nonlinear]
        ranks = (71,) if include_all_nonlinear or subdivide else (41, 58, 71)
        selected, rules = TestPositiveRule(points, weights, rows, train, ranks, subdivide)
        del rows, stresses
        best, evidence = rules[selected]
        plan = np.column_stack((points[best > 0.], dense['area']*best[best > 0.]))
        local = plan.copy()
        local[:, :2] -= base['center']
        local.astype('<f8').tofile(output/'WeakCubaturePlan.bin')
        sparse = WEAK['TestModel'](base, coefficients, plan)
        with ZipFile(FIXTURES/'CoupledRingHistoryWeights_20261217.zip') as archive:
            old = np.frombuffer(archive.read('Results/exchange_all.bin'), '<f8').reshape(-1, 3).copy()
            old[:, :2] += base['center']
            restrained, path = WEAK['TestArchivedHistory'](archive, 'ColdAll6')
        baseline = WEAK['TestModel'](base, coefficients, old)
        models = [('dense', dense), ('old120', baseline), ('selected', sparse)]
        qy = TestCompareModels(models, fields, trace, material, 'Qy')
        all6 = TestCompareModels(models, restrained, path, material, 'All6')
        report = dict(selected=selected, subdivision=subdivide, training_states=(train+1).tolist(), rules={key: item[1] for key, item in rules.items()},
                      Qy=qy, All6=all6)
        (output/'WeakCubature.json').write_text(json.dumps(report, ensure_ascii=False, indent=2)+'\n', 'utf-8')
        print('Selected', selected, evidence['nodes'], 'Qy', qy['selected']['integration_error'], 'All6',
              all6['selected']['integration_error'], flush=True)


def TestScreen(reference, candidate):
    """Сопоставляет допуск на контрольной квадратуре с результатом плотной проверки каждого поля."""
    fine = np.asarray(reference['equilibrium']['all']['values'])
    check = np.asarray(candidate['equilibrium']['all']['values'])
    assert check.shape == fine.shape
    false_accept = (check <= 1.) & (fine > 1.)
    false_reject = (check > 1.) & (fine <= 1.)
    return dict(missed=(np.flatnonzero(false_accept)+1).tolist(), unnecessary=(np.flatnonzero(false_reject)+1).tolist())


def TestCold(output, cases, screen=False):
    """Проверяет холодные ветви на исходной и плотной геометрической квадратуре."""
    with TemporaryDirectory(dir=output) as temp:
        orders = (8, 12, 16) if screen else ()
        base, coefficients, dense, material, screens = TestInputModels(Path(temp), orders)
        verified = {}
        for folder in cases:
            fields, load_trace = TRACE['test_history'](folder)
            points = np.fromfile(folder/'CandidatePlan.bin', '<f8').reshape(-1, 3)
            points[:, :2] += base['center']
            plan = WEAK['TestModel'](base, coefficients, points)
            output_values = dict(line.split('=', 1) for line in (folder/'Trace.txt').read_text('utf-8-sig').splitlines() if '=' in line)
            assert output_values['Path'] in ('LambdaQx', 'LambdaQy', 'LambdaAll6')
            path = output_values['Path'][6:]
            supplied = [float(output_values[f'DirectTarget{component}']) for component in range(1, 7)]
            expected, _, _ = FIT['TestLoads'](np.ones((1, 2)), dense, path)
            np.testing.assert_allclose(supplied, expected[0], atol=1.e-5, rtol=0.)
            models = [('dense', dense), ('original', plan), *screens]
            check = TestCompareModels(models, fields, load_trace, material, path)
            assert check['original']['equilibrium']['all']['maximum'] <= 1.+1.e-5
            verified[folder.name] = dict(points=len(points), states=len(fields), status=output_values['Capacity'],
                                         elapsed=float(output_values['ElapsedSeconds']), peak=float(load_trace[:, 1].max()),
                                         attainment=float(load_trace[-1, 1]), models=check)
            if screens:
                verified[folder.name]['screen'] = {name: TestScreen(check['dense'], check[name]) for name, _ in screens}
            print(folder.name, verified[folder.name]['status'], len(fields),
                  check['dense']['equilibrium']['all']['maximum'], flush=True)
        (output/'ColdWeakCubature.json').write_text(json.dumps(verified, ensure_ascii=False, indent=2)+'\n', 'utf-8')


def TestScreenReferences(output, cases):
    """Проверяет, не отклоняют ли малые контрольные правила подтверждённые плотные решения."""
    with TemporaryDirectory(dir=output) as temp:
        _, _, dense, material, screens = TestInputModels(Path(temp), (8, 12, 16))
        models = [('dense', dense), *screens]
        result = {}
        for folder in cases:
            fields, trace = TRACE['test_history'](folder)
            contract = json.loads((folder/'Continuation.json').read_bytes())
            path = contract.get('load_path', 'Qy')
            assert contract['verify_order'] == 64 and contract['native']['all']['first'] is None
            data = TestCompareModels(models, fields, trace, material, path)
            assert data['dense']['equilibrium']['all']['first'] is None
            report = {name: TestScreen(data['dense'], data[name]) for name, _ in screens}
            result[folder.name] = dict(path=path, states=len(fields), models=data, screen=report)
            print(folder.name, report, flush=True)
        (output/'DenseReferenceScreens.json').write_text(json.dumps(result, ensure_ascii=False, indent=2)+'\n', 'utf-8')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--output', type=Path, required=True)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--cold', type=Path, nargs='+')
    mode.add_argument('--mixed', action='store_true', help='Подбирать один набор по сохранённым полям Qy и All6')
    mode.add_argument('--screen-reference', type=Path, nargs='+', help='Сверить контрольные правила на решениях плотной квадратуры')
    parser.add_argument('--all-nonlinear', action='store_true', help='Включить в подбор все новые поля до и после пика Qy')
    parser.add_argument('--subdivide', action='store_true', help='Искать начальные положительные узлы последовательным разбиением групп')
    parser.add_argument('--screen', action='store_true', help='При холодной проверке сравнить 256, 576 и 1024 контрольных узла')
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=True)
    if args.cold:
        TestCold(args.output, args.cold, args.screen)
    elif args.screen_reference:
        TestScreenReferences(args.output, args.screen_reference)
    elif args.mixed:
        TestMixedSelection(args.output)
    else:
        TestSelection(args.output, args.all_nonlinear, args.subdivide)
