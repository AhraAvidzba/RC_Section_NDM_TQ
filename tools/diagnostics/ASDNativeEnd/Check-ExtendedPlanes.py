"""ДЛЯ ТЕСТОВ. Сверка минимума после добавления плоскостей с независимым решением HiGHS."""

from pathlib import Path
import argparse
import json
import struct

import numpy as np
from scipy.optimize import linprog


def blocks(blob):
    """Читает последовательные вызовы VBA в порядке столбцов, включая запас размера массива плоскостей."""
    offset = 0
    while offset < len(blob):
        start = offset
        n, m, count, allocated = struct.unpack_from('<4i', blob, offset)
        assert 1 <= n < 4096 and 1 <= m < 4096 and 4 < count <= allocated < 100000
        offset += 16

        def take(size):
            nonlocal offset
            row = np.frombuffer(blob, offset=offset, count=size, dtype='<f8')
            offset += size * 8
            assert np.isfinite(row).all()
            return row

        a = take(n * m).reshape(m, n)
        residual, widths = take(m), take(n)
        c = take(allocated * n).reshape(allocated, n)[:count]
        bounds = take(allocated)[:count]
        delta, predicted = take(n), float(take(1)[0])
        yield (a, residual, widths, c, bounds, delta, predicted), blob[start:offset]
    assert offset == len(blob)


def compare(block):
    """Проверяет исходные плоскости и ширины. Внешний минимум ищется с нуля, без базиса и ответа VBA."""
    a, r, widths, c, b, delta, norm = block
    n = len(widths)
    scale = np.max(np.abs(a), axis=0)
    scale[scale == 0.] = 1.
    origin = np.max(np.abs(r))
    assert origin > 0. and np.min(b) >= 0.
    scaled = a / scale
    planes = c * (origin / scale)
    plane_scale = np.maximum(b, np.max(abs(planes), axis=1))
    plane_scale[plane_scale == 0.] = 1.
    box = [(None, None) if width < 0. else (-width * k / origin, width * k / origin)
           for width, k in zip(widths, scale, strict=True)] + [(0., None)]
    constraints = np.vstack([np.c_[scaled, -np.ones(len(r))], np.c_[-scaled, -np.ones(len(r))],
                             np.c_[planes / plane_scale[:, None], np.zeros(len(b))]])
    rhs = np.r_[-r / origin, r / origin, b / plane_scale]
    solution = linprog(np.r_[np.zeros(n), 1.], A_ub=constraints, b_ub=rhs, bounds=box, method='highs-ds',
                       options={'primal_feasibility_tolerance': 1.e-9, 'dual_feasibility_tolerance': 1.e-9})
    if not solution.success:
        raise AssertionError(solution.message)
    assert np.all((widths < 0.) | (np.abs(delta) <= widths + 1.e-12))
    assert abs(np.max(np.abs(r + a @ delta)) - norm) <= 1.e-10 * origin
    gap = abs(solution.fun - norm / origin)
    violation = max(0., float(np.max((c @ delta - b) / plane_scale)))
    assert max(gap, violation) <= 2.e-8, (gap, violation)
    return dict(count=len(b), objective=norm, external=float(solution.fun * origin),
                gap=float(gap), violation=violation)


def verify(case, sample=None, paired_runs=()):
    """Сопоставляет вычисленный минимум с журналом. Для архива оставляет равномерную выборку и крайние случаи."""
    header = np.loadtxt(case / 'TestDual.tsv', ndmin=2)
    solved = header[header[:, 8] == -1.]
    data = (case / 'TestDual.bin').read_bytes()
    if sample is not None:
        # Отказы одного способа при успехе другого обязательно оставляем для разбора.
        exceptional = set()
        for path in paired_runs:
            pairs = np.loadtxt(path, ndmin=2)
            assert pairs.shape == (len(solved), 15)
            np.testing.assert_array_equal(pairs[:, 1], solved[:, 4])
            assert np.isin(pairs[:, 13:], (-1., 0.)).all()
            exceptional.update(np.flatnonzero(np.any(pairs[:, 13:] == 0., axis=1)).tolist())
        selected = np.unique(np.linspace(0, len(solved)-1, min(len(solved), 12), dtype=int).tolist() +
                             [int(np.argmax(solved[:, k])) for k in (4, 6, 10)] + [int(np.argmax(solved[:, 5]))] +
                             sorted(exceptional))
        keep = bytearray()
    results = []
    for i, (details, raw) in enumerate(blocks(data)):
        result = compare(details)
        assert result['count'] == solved[i, 4]
        assert abs(result['objective'] - solved[i, 9]) <= 1.e-11 * max(1., result['objective'])
        results.append(result)
        if sample is not None and i in selected:
            keep.extend(raw)
    assert len(solved) == len(results) > 0
    if sample is not None:
        sample.mkdir(exist_ok=True, parents=True)
        (sample / 'TestDual.bin').write_bytes(keep)
        np.savetxt(sample / 'TestDual.tsv', solved[selected], fmt='%.17g', delimiter='\t')
        (sample / 'AllChecked.json').write_text(json.dumps(dict(selected=selected.tolist(), results=results),
                                                          allow_nan=False, indent=2) + '\n', encoding='utf-8')
    print('Проверено', len(solved), 'всего вызовов', len(header), 'с продолжением', sum(header[:, 5] == -1.),
          'максимум разрыва', max(row['gap'] for row in results),
          'нарушение плоскостей', max(row['violation'] for row in results))


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('case', type=Path)
    parser.add_argument('--sample', type=Path)
    parser.add_argument('--pairs', type=Path, action='append', default=[])
    args = parser.parse_args()
    if args.pairs and args.sample is None:
        parser.error('Для включения особых случаев в архив требуется --sample.')
    verify(args.case, args.sample, args.pairs)
