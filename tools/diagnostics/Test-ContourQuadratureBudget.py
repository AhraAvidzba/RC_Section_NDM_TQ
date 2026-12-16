"""ДЛЯ ТЕСТОВ. Сокращает положительную квадратуру по полиномиальным моментам и пробным полям сжатия."""

import argparse
from io import BytesIO
import json
from pathlib import Path
from time import perf_counter
from zipfile import ZipFile

import numpy as np
from numpy.polynomial.legendre import legvander
from scipy.optimize import linprog


def test_normalized_nodes(nodes):
    low = nodes.min(axis=0)
    high = nodes.max(axis=0)
    if np.any(high <= low):
        raise ValueError('Квадратура требует положительных размеров в обеих координатах.')
    return 2. * (nodes - low) / (high - low) - 1.


def test_ramp_rows(nodes, angles, depths, lever=False):
    """Формирует наклонную сжатую полосу. Узкие полосы проверяются отдельно от обучения."""
    output = []
    for angle in angles:
        axis = np.array([np.cos(angle), np.sin(angle)])
        p = nodes @ axis
        p = (p - p.min()) / (p.max() - p.min())
        for depth in depths:
            s = np.maximum(0., (p - (1. - depth)) / depth)
            output.append(s)
            if lever:
                output.append(s * s)
    return np.array(output)


def test_compress(nodes, area, requested, shape_fields):
    """Решает ограниченную положительную систему моментов для уже проверенных внутренних узлов."""
    n = len(area)
    w = area / area.sum()
    normalized = test_normalized_nodes(nodes)
    vx = legvander(normalized[:, 0], 6)
    vy = legvander(normalized[:, 1], 6)
    polys = (vx[:, :, None] * vy[:, None, :]).reshape(n, -1).T
    if shape_fields:
        included = test_ramp_rows(normalized, np.arange(8) * (np.pi / 4.), [.15, .45, .8], lever=True)
        a = np.vstack([polys, included])
    else:
        a = polys
    v, rank, b = test_fit(a, w, requested)
    test_rows = test_ramp_rows(normalized, (np.arange(48)+.37)*2*np.pi / 48, [.04,.08,.19,.3,.57,.72,.93])
    baseline = test_rows @ w
    relative = np.abs(test_rows @ v - baseline) / np.maximum(baseline, 1.e-15)
    maximal = np.abs(test_rows @ v - baseline)
    return v, dict(points=int(np.count_nonzero(v)), reference_points=n, rank=int(rank),
                   max_relative_error_wide=float(relative.reshape(48, 7)[:, 2:].max()),
                   max_relative_error_thin=float(relative.reshape(48, 7)[:, :2].max()),
                   max_area_scaled_error=float(maximal.max()),
                   exact_rows_error=float(np.max(np.abs(a @ v - b))))


def test_fit(a, w, requested):
    """Сохраняет выбранные ограничения с положительными весами на узлах исходной области."""
    b = a @ w
    weighted = a * np.sqrt(w)
    u, s, _ = np.linalg.svd(weighted, full_matrices=False)
    rank = np.count_nonzero(s > s[0] * 1.e-10)
    whitened = (u[:, :rank].T @ a) / s[:rank, None]
    maximum = np.maximum(w, 4. / requested)
    cost = np.random.default_rng(515).uniform(size=len(w))
    answer = linprog(cost, A_eq=whitened, b_eq=whitened @ w, bounds=np.column_stack([np.zeros(len(w)), maximum]),
                     method='highs-ds')
    assert answer.success, answer.message
    v = answer.x
    assert np.min(v) >= 0. and np.max(np.abs(a @ v - b)) < 1.e-8
    return v, rank, b


def test_adaptive(nodes, area, requested):
    """Добавляет только худшие пробные полосы, не используя проверочные углы и глубины."""
    normalized = test_normalized_nodes(nodes)
    w = area / area.sum()
    vx = legvander(normalized[:, 0], 6)
    vy = legvander(normalized[:, 1], 6)
    polys = (vx[:, :, None] * vy[:, None, :]).reshape(len(area), -1).T
    training = test_ramp_rows(normalized, np.arange(32)*2*np.pi / 32, [.035,.075,.16,.29,.52,.7,.9])
    holdout = test_ramp_rows(normalized, (np.arange(48)+.37)*2*np.pi/48, [.04,.08,.19,.3,.57,.72,.93])
    ref_training = training @ w
    ref_holdout = holdout @ w
    floor = .01
    selected = []
    limit = min(int(requested*1.8), len(w))
    snapshots = []
    for _ in range(50):
        constraints = np.vstack([polys, training[selected]]) if selected else polys
        v, rank, _b = test_fit(constraints, w, requested)
        count = np.count_nonzero(v)
        error = abs(training @ v - ref_training) / np.maximum(ref_training, floor)
        fresh = abs(holdout @ v - ref_holdout) / np.maximum(ref_holdout, floor)
        absolute = max(abs(holdout @ v - ref_holdout))
        probe = ('3% training target reached' if max(error) <= .03 else 'training target open')
        snapshots.append(dict(points=int(count), rank=int(rank), iterations=len(snapshots)+1,
                              training_max=float(max(error)), test_max=float(max(fresh)),
                              test_max_absolute=float(absolute), training_status=probe))
        if count >= limit or (count >= int(.8*requested) and max(error) <= .03):
            break
        by_error = np.argsort(-error, kind='stable')
        addition = [int(i) for i in by_error if i not in selected][:3]
        if not addition:
            break
        selected.extend(addition)
    acceptable = [x for x in snapshots if int(.8*requested) <= x['points'] <= int(1.2*requested)]
    return dict(preferred=min(acceptable,key=lambda x:x['training_max'],default=None), final=snapshots[-1],
                snapshots=snapshots, error_floor=floor)


def test_prepare_wrenches(nodes, angles, depths, w):
    rows = test_ramp_rows(nodes, angles, depths)
    lever = np.stack((np.ones(len(nodes)), nodes[:,0], nodes[:,1]), axis=0)
    scale = np.maximum(rows @ w, .005)
    return (rows[:,None,:] * lever[None,:,:] / scale[:,None,None]).reshape(-1,len(nodes))


def test_bounded_lp(nodes, reference, target, weights_path=None):
    """Строит разреженное правило с допусками на пробные силы и моменты, сохраняя геометрию точно."""
    n = len(reference)
    w = reference / reference.sum()
    nodes = test_normalized_nodes(nodes)
    vx = legvander(nodes[:,0], 6)
    vy = legvander(nodes[:,1], 6)
    a = (vx[:, :, None] * vy[:, None, :]).reshape(n,-1).T
    u, s, _ = np.linalg.svd(a * np.sqrt(w), full_matrices=False)
    rank = np.count_nonzero(s > s[0]*1.e-10)
    moment = (u[:,:rank].T @ a) / s[:rank,None]
    fields = test_prepare_wrenches(nodes,np.arange(24)*2*np.pi/24,[.035,.075,.16,.29,.52,.7,.9],w)
    probes = test_prepare_wrenches(nodes,(np.arange(48)+.37)*2*np.pi/48,[.04,.08,.19,.3,.57,.72,.93],w)
    target_fields, target_probes = fields @ w, probes @ w
    polarity = np.vstack([fields,-fields])
    rhs = np.r_[target_fields,-target_fields]
    maximum = np.maximum(w,3.5/target)
    bounds = np.column_stack([np.zeros(n),maximum])
    cost = np.random.default_rng(515).uniform(size=n)
    candidates, candidate_weights = [], []
    for eps in (.018,.027,.04,.055,.075,.105):
        start = perf_counter()
        answer = linprog(cost,A_eq=moment,b_eq=moment @ w,A_ub=polarity,b_ub=rhs+eps,bounds=bounds,method='highs-ds')
        assert answer.success, answer.message
        v = answer.x
        candidate_weights.append(v)
        nshow = int(np.count_nonzero(v))
        err = np.abs(fields @ v-target_fields)
        verify = np.abs(probes @ v-target_probes)
        moment_error = float(np.max(np.abs(a @ (v-w))))
        assert moment_error < 1.e-8 and np.min(v) >= 0. and np.max(err) <= eps+1.e-7
        candidates.append(dict(points=nshow, train_bound=eps,test_force_error=float(verify[::3].max()),
                              test_bending_error=float(verify.reshape(-1,3)[:,1:].max()),
                              moment_error=moment_error, seconds=perf_counter()-start))
    acceptable = [x for x in candidates if int(.8*target) <= x['points'] <= int(1.2*target)]
    preferred = min(acceptable,key=lambda x:x['train_bound'],default=None)
    if weights_path is not None:
        if preferred is None:
            raise ValueError(f'Нет положительного правила в диапазоне около {target} узлов')
        choice = candidate_weights[candidates.index(preferred)] * reference.sum()
        np.column_stack([reference, choice]).astype('<f8').tofile(weights_path)
    return dict(preferred=preferred, candidates=candidates, experimental_only=True)

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--target', type=int, default=100)
    parser.add_argument('--report', type=Path)
    parser.add_argument('--adaptive', action='store_true')
    parser.add_argument('--bounded-lp', action='store_true')
    parser.add_argument('--input', type=Path)
    parser.add_argument('--weights', type=Path)
    args = parser.parse_args()
    if args.target < 1:
        parser.error('Целевое число точек должно быть положительным.')
    if args.weights and not args.input:
        parser.error('Для записи весов нужен исходный набор узлов.')
    if args.input:
        data = np.loadtxt(args.input, delimiter=',', skiprows=1, ndmin=2)
        if data.shape[1] != 3 or len(data) < 3 or not np.isfinite(data).all() or np.any(data[:,2] <= 0.):
            parser.error('Входной набор должен содержать конечные координаты X, Y и положительные веса.')
        result = test_bounded_lp(data[:, :2], data[:, 2], args.target, args.weights)
        output = json.dumps(result, indent=2)
        if args.report:
            args.report.write_text(output + '\n', 'utf-8')
        print(result['preferred'], flush=True)
        return
    base = Path(__file__).resolve().parents[2] / 'tests' / 'fixtures' / 'CoupledContourQuadratureVBA_20261217.zip'
    result = {}
    with ZipFile(base) as archive:
        for shape in ('Circle','EccentricRing','TwoHoles','RotatedAngle','DisjointGeometry'):
            data = np.loadtxt(BytesIO(archive.read(f'LocalMap/{shape}.csv')), delimiter=',', skiprows=1)
            if args.bounded_lp:
                if len(data) <= int(1.2*args.target):
                    result[shape + '-BoundedLP'] = dict(retained=len(data))
                    print(shape, 'retained', len(data), flush=True)
                else:
                    candidate = test_bounded_lp(data[:, :2], data[:, 2], args.target)
                    result[shape + '-BoundedLP'] = candidate
                    print(shape, candidate['preferred'], [c['points'] for c in candidate['candidates']], flush=True)
                continue
            if args.adaptive and len(data) > int(1.2*args.target):
                candidate = test_adaptive(data[:, :2], data[:, 2], args.target)
                result[shape + '-Adaptive'] = candidate
                print(shape, candidate['preferred'], candidate['final'], flush=True)
                continue
            for extra in (False, True):
                started = perf_counter()
                _, summary = test_compress(data[:, :2], data[:, 2], args.target, extra)
                summary['seconds'] = perf_counter() - started
                name = shape + ('-Fields' if extra else '-Polynomials')
                result[name] = summary
                print(name,summary,flush=True)
    if args.report:
        args.report.write_text(json.dumps(result, indent=2)+'\n', 'utf-8')


if __name__ == '__main__':
    main()
