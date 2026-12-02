"""Повторяет участок первого заданного спада на вложенных разбиениях по сохранённой траектории VBA."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct
from time import monotonic
from zipfile import ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent


def read_history(case):
    raw = (case / 'History.bin').read_bytes()
    width, = struct.unpack_from('<i', raw)
    if width != 60:
        raise ValueError('Независимые операторы относятся к контрольному прямоугольнику с 60 координатами поля.')
    fields = np.frombuffer(raw, '<f8', offset=4).reshape(-1, width)
    raw = (case / 'LoadTrace.bin').read_bytes()
    trace = np.frombuffer(raw, '<f8', offset=4).reshape(-1, 2)
    if len(fields) != len(trace) or not np.isfinite(fields).all() or not np.isfinite(trace).all():
        raise ValueError('История полей и множителей повреждена.')
    inputs = struct.unpack('<6dii5d', (case / 'Input.bin').read_bytes())
    drop = inputs[10] / 100.
    if not 0. < drop < 1. or inputs[7] != 5:
        raise ValueError('Требуется исходная серия с 25 силовыми точками и включённым критерием спада.')
    return fields, trace, drop


def drop_interval(trace, drop):
    loads = trace[:, 1]
    envelope = np.maximum.accumulate(loads)
    hits = np.flatnonzero((trace[:, 0] == 1) & (envelope > 0) & (loads <= (1 - drop) * envelope))
    if not len(hits):
        raise ValueError('Сохранённая траектория не достигла указанного спада.')
    end = int(hits[0])
    peak = int(loads[:end].argmax())
    anchors = np.flatnonzero((trace[:peak, 0] == 1) & (loads[:peak] < (1 - drop) * loads[peak]))
    if not len(anchors):
        raise ValueError('Нет восходящего левого плеча при полной постоянной нагрузке.')
    return int(anchors[-1]), peak, end


def common_projection(metric, fields):
    """Ищет одну координату, возрастающую на всех исходных приращениях в тензорной метрике."""
    from scipy.optimize import minimize
    increments = np.diff(fields, axis=0) @ metric.T
    lengths = np.linalg.norm(increments, axis=1)
    if np.any(lengths == 0):
        raise ValueError('Между соседними полями нет физического приращения.')
    directions = increments / lengths[:, None]
    gram = directions @ directions.T
    count = len(lengths)
    # Проекция нуля на выпуклую оболочку единичных секущих. Знак проверяется по каждой секущей.
    fit = minimize(lambda weights: .5 * weights @ gram @ weights, np.full(count, 1/count),
                   jac=lambda weights: gram @ weights, method='SLSQP', bounds=[(0., 1.)]*count,
                   constraints=[dict(type='eq', fun=lambda w: w.sum()-1., jac=lambda w: np.ones(count))],
                   options=dict(ftol=1.e-12, maxiter=300))
    vector = fit.x @ directions
    length = np.linalg.norm(vector)
    if not fit.success or length <= np.sqrt(np.finfo(float).eps):
        raise ValueError('Не найдена общая разрешимая ориентация выбранного участка.')
    unit = vector / length
    minimum = float(min(directions @ unit))
    if minimum <= np.sqrt(np.finfo(float).eps):
        raise ValueError('Координата меняет направление на исходном участке.')
    return unit @ metric, minimum


def refine(case, fixture, out, divisions, fields, trace, drop, anchor, end, control_mode='segment'):
    reference = run_path(str(HERE / 'Test-CoupledASDStrainControl.py'))
    reader = run_path(str(HERE / 'Test-CoupledVBARawCompression.py'))
    solve = run_path(str(HERE / 'Test-CoupledShearReturn.py'))['TestSolve']
    metric_fn = run_path(str(HERE / 'Test-CoupledSteelCorner.py'))['TestMetric']
    model = reference['TestFrozenASDReference'](fixture, history=(fields, trace))
    reader['TestApplyInputPath'](model, case)
    reader['TestApplySteelReadback'](model, case)
    model.TestReset(anchor + 1)
    native = reference['TestCreateNativeContext'](model, anchor + 1, out)
    metric = metric_fn(model)
    previous = fields[anchor].copy()
    gram = metric.T @ metric
    normal = None
    minimum_cosine = None
    if control_mode == 'common':
        normal, minimum_cosine = common_projection(metric, fields[anchor:end+1])
        np.save(out / 'CommonControl.npy', normal)
    states, samples, failure = [], [], None
    start = monotonic()
    try:
        for index in range(anchor + 1, end + 1):
            movement = fields[index] - fields[index-1]
            length = float(np.linalg.norm(metric @ movement))
            if length <= 0:
                raise ValueError('Неразличимые поля на исходном участке.')
            if control_mode == 'segment':
                normal = gram @ movement / length
            projected_step = float(normal @ movement)
            for substep in range(1, divisions+1):
                fraction = substep / divisions
                plane = normal @ (fields[index-1] + fraction * movement)
                guess = trace[index-1, 1] + fraction * (trace[index, 1] - trace[index-1, 1])
                seed = previous + (plane - normal @ previous) * movement / projected_step
                field, factor, calls = solve(model, seed, guess, normal, plane)
                _, errors, tolerance, concrete, steel, _ = model.TestEvaluate(field, factor)
                _, other, _, _ = native.EvaluateTest(field, factor, model.offset, model.direction, np.zeros(60), 0., 0.)
                residual = float(max(max(errors), max(other)) / tolerance)
                requested = projected_step / divisions
                advance = float(normal @ (field - previous))
                spacing = float(np.linalg.norm(metric @ (field - previous)))
                control = float(abs(normal @ field - plane) / requested)
                sample = dict(index=index+1, fraction=fraction, factor=float(factor), residual_ratio=residual,
                              control_ratio=control, cosine=advance/spacing if spacing else 0.,
                              concrete_use=float(concrete), steel_use=float(steel), iterations=calls)
                if not all(np.isfinite(v) for v in sample.values()) or residual > 1 or control > .001 or max(concrete, steel) > 1 or advance <= 0:
                    failure = dict(reason='Нарушена проверка равновесия, кинематики или материала.', trial=sample)
                    break
                states.append(sample)
                samples.append(field.copy())
                model.TestResponse(field, True)
                native.ResponseTest(field, True)
                previous = field
            if failure:
                break
    except (TimeoutError, ValueError, np.linalg.LinAlgError) as error:
        failure = dict(reason=type(error).__name__, detail=str(error), index=index+1)
    finally:
        native.CloseTest()
    result = dict(divisions=divisions, anchor=anchor+1, end=end+1, control_mode=control_mode,
                  minimum_guide_cosine=minimum_cosine, complete=failure is None, failure=failure,
                  seconds=monotonic()-start, states=states)
    if len(states) >= 2:
        loads = [float(trace[anchor, 1]), *(s['factor'] for s in states)]
        peak = int(np.argmax(loads))
        factor = loads[peak]
        result.update(peak=factor, peak_is_interior=0 < peak < len(loads)-1, peak_state=peak,
                      actual_drop_percent=100*(1-states[-1]['factor']/factor), requested_drop_percent=100*drop)
    np.save(out / 'Fields.npy', np.array(samples))
    (out / 'Refinement.json').write_text(json.dumps(result, indent=2, ensure_ascii=False), encoding='utf-8')
    return result


def compare_fields(out, fixture, fields, trace):
    rows = [json.loads((out / str(n) / 'Refinement.json').read_bytes()) for n in (2, 4)]
    if not all(row['complete'] and row.get('peak_is_interior') for row in rows):
        return None
    reference = run_path(str(HERE / 'Test-CoupledASDStrainControl.py'))
    model = reference['TestFrozenASDReference'](fixture, history=(fields, trace))
    metric = run_path(str(HERE / 'Test-CoupledSteelCorner.py'))['TestMetric'](model)
    anchor = fields[rows[0]['anchor']-1]
    coarse, fine = [np.vstack((anchor, np.load(out / str(n) / 'Fields.npy'))) @ metric.T for n in (2, 4)]
    if len(fine) != 2 * len(coarse) - 1:
        raise ValueError('Несогласованные разбиения.')
    matched = list(zip(rows[0]['states'], rows[1]['states'][1::2], strict=True))
    if any((a['index'], a['fraction']) != (b['index'], b['fraction']) for a, b in matched):
        raise ValueError('Сравниваемые поля лежат в разных контрольных плоскостях.')
    gaps = np.linalg.norm(coarse - fine[::2], axis=1)
    lengths = np.linalg.norm(np.diff(fine, axis=0), axis=1)
    if np.any(lengths <= 0):
        raise ValueError('Нулевой шаг в независимой траектории.')
    # Нормируем расстояние полей ближайшим предшествующим шагом на более мелком разбиении.
    peak_coarse, peak_fine = (r['peak_state'] for r in rows)
    return dict(peak_lambda_change_percent=100 * (rows[1]['peak'] / rows[0]['peak'] - 1),
                peak_distance_tensor_rms=float(np.linalg.norm(coarse[peak_coarse] - fine[peak_fine])),
                fine_steps_between_peak_planes=abs(2*peak_coarse - peak_fine),
                maximum_field_distance_same_plane=float(max(gaps)),
                maximum_distance_over_fine_step=float(max(gaps[1:] / lengths[1::2])),
                maximum_lambda_change_same_plane=float(max(abs(a['factor']-b['factor']) for a,b in matched)),
                minimum_forward_cosine=min(s['cosine'] for r in rows for s in r['states']),
                maximum_equilibrium_ratio=max(s['residual_ratio'] for r in rows for s in r['states']))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case', required=True, type=Path)
    parser.add_argument('--fixture', required=True, type=Path)
    parser.add_argument('--out', required=True, type=Path)
    parser.add_argument('--control', choices=('segment','common'), default='segment')
    args = parser.parse_args()
    fields, trace, drop = read_history(args.case)
    with ZipFile(HERE.parents[1] / 'tests/fixtures/CoupledASDRawCompressionMx_20261202.zip') as archive:
        if (args.case / 'Limits.bin').read_bytes() != archive.read('Warm58/Limits.bin'):
            raise ValueError('Предельные деформации отличаются от значений контрольного материала.')
        prefix = 'Full/Fixture/'
        for name in archive.namelist():
            if name.startswith(prefix) and not name.endswith('/'):
                if (args.fixture / name[len(prefix):]).read_bytes() != archive.read(name):
                    raise ValueError(f'Отличаются контрольные данные {name}.')
    anchor, peak, end = drop_interval(trace, drop)
    args.out.mkdir(parents=True, exist_ok=False)
    report = dict(source=str(args.case), source_peak=float(trace[peak, 1]), peak_sample=peak+1,
                  input_sha256={n: hashlib.sha256((args.case/n).read_bytes()).hexdigest() for n in
                                ('Input.bin', 'Limits.bin', 'ReferenceSteel.bin', 'ReadBack.bin', 'History.bin', 'LoadTrace.bin')},
                  runs=[])
    for parts in (2, 4):
        out = args.out / str(parts)
        out.mkdir()
        row = refine(args.case, args.fixture, out, parts, fields, trace, drop, anchor, end, args.control)
        report['runs'].append({k: v for k, v in row.items() if k != 'states'})
        (args.out / 'Comparison.json').write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding='utf-8')
        print(parts, row['complete'], row.get('peak'), row.get('actual_drop_percent'), row['failure'], flush=True)
    report['field_comparison'] = compare_fields(args.out, args.fixture, fields, trace)
    (args.out / 'Comparison.json').write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding='utf-8')


if __name__ == '__main__':
    main()
