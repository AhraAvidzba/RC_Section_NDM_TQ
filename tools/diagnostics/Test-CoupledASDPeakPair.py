"""ДЛЯ ТЕСТОВ. Сверяет два записанных прохода у первого пика по усилиям, материалам и истории деформаций."""

import argparse
import hashlib
import json
import struct
from pathlib import Path
from runpy import run_path

import numpy as np


HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE/'Test-CoupledColdTensionHandover.py'))
COMPARE = run_path(str(HERE/'Test-CoupledASDPeakNeighborhood.py'))['compare_fields']
HEADER = struct.Struct('<4i3d')


def read_pass(path):
    """Читает параметры прохода и фактически принятые состояния Excel."""
    data = path.read_bytes()
    width, common, peak, n, nominal, peak_error, tail_error = HEADER.unpack_from(data)
    if not (width > 0 and 2 <= common < peak < n and nominal > 0 and min(peak_error, tail_error) >= 0):
        raise ValueError(f'Некорректный заголовок прохода {path}.')
    states = np.frombuffer(data, '<f8', offset=HEADER.size).reshape(n, width+2)
    if not np.isfinite(states).all() or states[peak-1, 0] != 1. or (states[common:, 0] != 1.).any():
        raise ValueError(f'Недопустимые поля или доли постоянной нагрузки в {path}.')
    if states[peak-1, 1] != states[states[:, 0] == 1., 1].max():
        raise ValueError(f'Сохранённый индекс вершины расходится с усилиями в {path}.')
    return states, common, peak-1, dict(nominal=nominal, peak_error=peak_error, tail_error=tail_error,
                                       sha256=hashlib.sha256(data).hexdigest())


def replay(case, fixture, out, states, common):
    """Независимо проходит всю историю и сравнивает внутренние и внешние усилия на каждой ступени."""
    fields, trace = states[:, 2:], states[:, :2]
    limit = struct.unpack('<3d', (case/'Limits.bin').read_bytes())[2]
    model = REPLAY['REFERENCE']['TestFrozenASDReference'](fixture, history=(fields, trace), compression_limit=limit)
    REPLAY['READER']['TestApplyInputPath'](model, case)
    REPLAY['READER']['TestApplySteelReadback'](model, case)
    model.TestReset(0)
    native = REPLAY['REFERENCE']['TestCreateNativeContext'](model, 0, out)
    offset = model.offset.copy()
    weights = model.coords[:model.nc, 2]
    weights = weights/weights.sum()
    zero = np.zeros(fields.shape[1])
    records = []
    try:
        for i, (field, (fraction, factor)) in enumerate(zip(fields, trace, strict=True)):
            model.offset = offset*fraction
            _, external, _, _ = native.EvaluateTest(field, factor, model.offset, model.direction, zero, 0., 0.)
            _, residual, tolerance, concrete, steel, state = model.TestEvaluate(field, factor)
            mean = float(weights @ state[2][0, 1, :model.nc])
            error = float(np.max(np.r_[residual, external]))
            allowed = float(tolerance)*(.1 if i >= common else 1.)
            if not np.isfinite([error, allowed, concrete, steel, mean]).all() or error > allowed or max(concrete, steel) > 1.:
                raise ValueError(f'Нарушена проверка равновесия или материала на шаге {i+1}.')
            if i >= common and mean <= records[-1]['mean_tension']:
                raise ValueError(f'Управляющая деформация не увеличилась на шаге {i+1}.')
            records.append(dict(step=i+1, factor=factor, mean_tension=mean, residual_MPa=error, allowed_MPa=allowed,
                                concrete=concrete, steel=steel))
            model.TestResponse(field, True)
            native.ResponseTest(field, True)
    finally:
        native.CloseTest()
    return records


def verify(case, prefix, fixture, out):
    """Сравнивает истинные дискретные максимумы и соседние принятые состояния на восходящем плече."""
    with np.load(fixture/'Scope.npz', allow_pickle=False) as scope:
        metric = scope['metric']
    states, starts, indices = [], [], []
    result = {}
    for kind in ('Coarse', 'Fine'):
        values, count, index, info = read_pass(case/f'{prefix}-{kind}.bin')
        info['records'] = replay(case, fixture, out/kind, values, count)
        info['peak'] = float(values[index, 1])
        info['drop_percent'] = 100.*(1.-values[-1, 1]/info['peak'])
        states.append(values)
        starts.append(count)
        indices.append(index)
        result[kind] = info
    c, f = states
    ci, fi = indices
    if starts[0] != starts[1] or not np.array_equal(c[:starts[0]], f[:starts[0]]):
        raise ValueError('Истории до разветвления не совпали.')
    result['common_states'] = starts[0]
    args = (c[:, 2:], c[:, :2], f[:, 2:], f[:, :2], starts[0], metric)
    result['actual_peaks'] = COMPARE(*args)
    for label, (i, j) in [('coarse_leading', (ci-1, fi)), ('fine_leading', (ci, fi-1))]:
        r = COMPARE(*args, indices=(i, j))
        loads = (c[ci, 1], f[fi, 1], c[i, 1], f[j, 1])
        r['load_span'] = float(max(loads)-min(loads))
        result[label] = r
    (out/'Result.json').write_text(json.dumps(result, indent=2, ensure_ascii=False, allow_nan=False), encoding='utf-8')
    return result


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for arg in ('case', 'fixture', 'out'):
        parser.add_argument('--'+arg, required=True, type=Path)
    parser.add_argument('--prefix', default='Pair1')
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=False)
    result = verify(args.case, args.prefix, args.fixture, args.out)
    print(result['Coarse']['peak'], result['Fine']['peak'], result['actual_peaks']['reason'])
