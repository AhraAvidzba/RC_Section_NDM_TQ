"""Сравнивает окрестность пика в фактических полях двух разбиений по тензорной метрике сечения."""

import argparse
import json
from pathlib import Path
from runpy import run_path

import numpy as np


READ_PREFIX = run_path(str(Path(__file__).with_name('Test-CoupledColdTensionHandover.py')))['read_prefix']


def read_path(case, name):
    """Возвращает последовательность полей, долей постоянной нагрузки и множителей из книги."""
    branch = case / name
    _, prefix = READ_PREFIX(case, branch)
    width = prefix.shape[1] - 2
    following = np.fromfile(branch/'MeanTensionPath.bin', '<f8').reshape(-1, width + 4)
    trace = np.column_stack((np.ones(len(following)), following[:, 0]))
    return np.vstack((prefix[:, 2:], following[:, 4:])), np.vstack((prefix[:, :2], trace)), len(prefix)


def compare(case, metric):
    coarse, ct, _ = read_path(case, 'Coarse')
    fine, ft, count = read_path(case, 'Fine')
    return compare_fields(coarse, ct, fine, ft, count, metric)


def compare_fields(coarse, ct, fine, ft, count, metric, indices=None):
    """Проверяет вершины и совпадение полей на общей части двух принятых историй."""
    if not np.array_equal(coarse[:count], fine[:count]) or not np.array_equal(ct[:count], ft[:count]):
        raise ValueError('У разбиений различаются равновесные состояния или нагрузки общего начального участка.')
    if metric.shape != (coarse.shape[1], coarse.shape[1]) or not np.isfinite(metric).all():
        raise ValueError('Матрица метрики не соответствует записанным полям сечения.')
    if not all(np.isfinite(a).all() for a in (coarse, fine, ct, ft)):
        raise ValueError('В полях или нагрузках сохранено неконечное число.')

    def peak(trace):
        indices = np.flatnonzero(trace[:, 0] == 1.)
        return int(indices[np.argmax(trace[indices, 1])])

    actual_c, actual_f = peak(ct), peak(ft)
    ci, fi = indices if indices is not None else (actual_c, actual_f)
    result = dict(common_states=count, coarse_peak_index=actual_c+1, fine_peak_index=actual_f+1,
                  coarse_lambda=float(ct[actual_c, 1]), fine_lambda=float(ft[actual_f, 1]), verified=False)
    if indices is not None:
        if not (0 <= ci < len(coarse) and 0 <= fi < len(fine)):
            raise ValueError('Номер сравниваемого состояния выходит за границы истории.')
        result.update(coarse_witness_index=ci+1, fine_witness_index=fi+1,
                      coarse_witness_lambda=float(ct[ci, 1]), fine_witness_lambda=float(ft[fi, 1]))
    if min(ci, fi) < count or ci+1 >= len(coarse) or fi+1 >= len(fine) or count < 2:
        return dict(result, reason='Нет двух плеч вершины после общего начального участка.')

    def norm(field):
        return float(np.sqrt(max(0., field @ metric @ field)))

    def arc(fields):
        lengths = [norm(delta) for delta in np.diff(fields, axis=0)]
        if min(lengths) <= 0.:
            raise ValueError('Между записанными узлами нулевое механическое расстояние.')
        return np.r_[0., np.cumsum(lengths)]

    # В штатной проверке начало отсчёта длины находится за один шаг до последнего общего состояния.
    start = count-2
    a = coarse[start:actual_c+2] if indices is None else coarse[start:]
    b = fine[start:actual_f+2] if indices is None else fine[start:]
    ci -= start
    fi -= start
    s, t = arc(a), arc(b)
    actual_c -= start
    actual_f -= start
    eps = 32.*np.finfo(float).eps*(max(actual_c, actual_f)+2)*max(s[actual_c+1], t[actual_f+1])
    overlap = min(s[ci+1], t[fi+1]) - max(s[ci-1], t[fi-1])
    direct = s[ci-1]+eps < t[fi] < s[ci+1]-eps and t[fi-1]+eps < s[ci] < t[fi+1]-eps
    distinct = bool(np.any(np.abs(s[ci-1:ci+2]-t[fi-1:fi+2]) > eps))
    spacing = min(s[ci]-s[ci-1], s[ci+1]-s[ci], t[fi]-t[fi-1], t[fi+1]-t[fi])
    peak_gap = norm(a[ci]-b[fi])
    result.update(brackets_overlap=bool(overlap > eps), both_peaks_inside=bool(direct),
                  distinct_steps=distinct, peak_field_gap_over_spacing=peak_gap/spacing)
    i = j = 1
    max_ratio, min_cosine = 0., 1.
    corridor = orientation = True
    end = min(s[actual_c+1], t[actual_f+1])
    if indices is not None:
        end = max(end, s[actual_c], t[actual_f])
    if min(s[-1], t[-1]) < end:
        return dict(result, reason='Общая траектория заканчивается до более позднего максимума.')
    while max(s[i], t[j]) < end:
        end_s, end_t = s[i+1], t[j+1]
        lo, hi = max(s[i], t[j]), min(end_s, end_t, end)
        ds, dt = end_s - s[i], end_t - t[j]
        if hi > lo+eps:
            limit = .5*min(ds, dt)
            if limit <= eps:
                return dict(result, reason='Шаг по длине не отделён от машинного округления.')
            u, v = (a[i+1]-a[i])/ds, (b[j+1]-b[j])/dt
            cosine = 1.-.5*norm(u-v)**2
            min_cosine = min(min_cosine, cosine)
            orientation &= cosine > eps/limit
            for point in (lo, hi):
                gap = norm(a[i]+(point-s[i])*u - b[j]-(point-t[j])*v)
                max_ratio = max(max_ratio, gap/limit)
                corridor &= gap+eps < limit
        if end_s <= end_t:
            i += 1
        if end_t <= end_s:
            j += 1
    result.update(max_field_gap_over_corridor=max_ratio, minimum_tangent_cosine=min_cosine)
    checks = [(overlap > eps, 'Плечи не перекрываются.'), (direct, 'Вершина вне плеч другого разбиения.'),
              (distinct, 'Разбиения неразличимы.'), (peak_gap+eps < spacing, 'Различаются поля вершин.'),
              (orientation, 'Различаются направления касательных.'), (corridor, 'Поля вышли за разрешение шагов.')]
    result['verified'] = all(bool(ok) for ok, _ in checks)
    result['reason'] = next((message for ok, message in checks if not ok), 'Окрестность пика воспроизведена.')
    return result


def oriented_peak_corridor(coarse, ct, fine, ft, count, metric):
    """ДЛЯ ТЕСТОВ. Сверяет фазу поворота, сохраняя проверку полей и скобок вершины."""
    guide = compare_fields(coarse, ct, fine, ft, count, metric)
    if not guide['verified'] and guide['reason'] != 'Различаются направления касательных.':
        return dict(guide, matched_through_peaks=False, matched_right_neighbors=False)
    if guide['max_field_gap_over_corridor'] >= 1.:
        return dict(guide, matched_through_peaks=False, matched_right_neighbors=False)
    first = coarse[count-1:guide['coarse_peak_index']+1]
    second = fine[count-1:guide['fine_peak_index']+1]
    return dict(guide, **match_oriented_segments(first, second, metric))


def match_oriented_segments(first, second, metric):
    """ДЛЯ ТЕСТОВ. Ищет монотонный проход в коридоре с согласованным направлением."""
    first_steps, second_steps = np.diff(first, axis=0), np.diff(second, axis=0)
    first_lengths = np.einsum('ic,cd,id->i', first_steps, metric, first_steps)
    second_lengths = np.einsum('ic,cd,id->i', second_steps, metric, second_steps)
    if min(first_lengths.min(), second_lengths.min()) <= 0.:
        raise ValueError('Окрестность вершины содержит неразличимые поля.')
    tolerance = 32. * np.finfo(float).eps

    def edge_interval(origin, start, step, squared_length, width):
        delta = start - origin
        linear = float(delta @ metric @ step)
        constant = float(delta @ metric @ delta) - width * width
        discriminant = linear * linear - squared_length * constant
        if discriminant <= 0.:
            return None
        radius = np.sqrt(discriminant)
        lower = max(0., (-linear - radius) / squared_length)
        upper = min(1., (-linear + radius) / squared_length)
        return (lower, upper) if lower <= upper else None

    def intersect(one, two):
        if one is None or two is None:
            return None
        lower, upper = max(one[0], two[0]), min(one[1], two[1])
        return (lower, upper) if lower <= upper else None

    def enter(admissible, reached, vertex):
        overlap = intersect(admissible, reached)
        if admissible is not None and admissible[0] <= tolerance and vertex:
            return (0., overlap[1] if overlap is not None else 0.)
        return overlap

    last = (len(first_steps)-1, len(second_steps)-1)
    right, top = {}, {}
    vertices = {(0, 0)}
    for i, step in enumerate(first_steps):
        for j, other_step in enumerate(second_steps):
            vertex = (i, j) in vertices
            from_left, from_bottom = right.get((i-1, j)), top.get((i, j-1))
            if not vertex and from_left is None and from_bottom is None:
                continue
            length, other_length = first_lengths[i], second_lengths[j]
            dot = float(step @ metric @ other_step)
            if dot <= tolerance * np.sqrt(length * other_length):
                continue
            width = .5 * np.sqrt(min(length, other_length))
            left = enter(edge_interval(first[i], second[j], other_step, other_length, width), from_left, vertex)
            bottom = enter(edge_interval(second[j], first[i], step, length, width), from_bottom, vertex)
            if left is None and bottom is None:
                continue
            # В ячейке разность полей аффинна. Вершина шага достижима из пересечённой грани
            # по монотонному отрезку внутри выпуклой области с допустимым расстоянием.
            if bottom is not None:
                lowest_right = 0.
            else:
                lowest_right = left[0]
            if left is not None:
                lowest_top = 0.
            else:
                lowest_top = bottom[0]
            out_right = intersect(edge_interval(first[i+1], second[j], other_step, other_length, width),
                                  (lowest_right, 1.))
            out_top = intersect(edge_interval(second[j+1], first[i], step, length, width), (lowest_top, 1.))
            if out_right is not None:
                right[i, j] = out_right
                if out_right[0] <= tolerance:
                    vertices.add((i+1, j))
                if out_right[1] >= 1. - tolerance:
                    vertices.add((i+1, j+1))
            if out_top is not None:
                top[i, j] = out_top
                if out_top[0] <= tolerance:
                    vertices.add((i, j+1))
                if out_top[1] >= 1. - tolerance:
                    vertices.add((i+1, j+1))
    # Требуется положительное продвижение по обоим полям после их вершин.
    matched = any(edges.get(last, (0., 0.))[1] > tolerance for edges in (right, top))
    right_neighbors = (last[0]+1, last[1]+1) in vertices
    return dict(matched_through_peaks=matched, matched_right_neighbors=right_neighbors)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case', required=True, type=Path)
    parser.add_argument('--scope', required=True, type=Path, help='Scope.npz того же сечения и квадратуры.')
    args = parser.parse_args()
    with np.load(args.scope, allow_pickle=False) as scope:
        print(json.dumps(compare(args.case, scope['metric']), ensure_ascii=False, indent=2))
