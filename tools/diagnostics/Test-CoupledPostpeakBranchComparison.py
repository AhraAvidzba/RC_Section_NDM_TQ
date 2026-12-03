"""ДЛЯ ТЕСТОВ. Сравнивает равновесия при разном прогнозе и дроблении шага из одной материальной истории."""
import argparse
import hashlib
import json
import struct
from pathlib import Path
from runpy import run_path

import numpy as np


HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE/'Test-CoupledColdTensionHandover.py'))
CONTROL = run_path(str(HERE/'Test-CoupledASDMeanTensionPath.py'))


def TestComparePostpeak(case, guide, fixture, start_step, target, divisions, output):
    """Другая ветвь предоставляет только начальные приближения. Каждый решённый шаг проверяется нативным материалом."""
    for name in ('Input.bin', 'ReadBack.bin', 'Limits.bin', 'ReferenceSteel.bin', 'ColdPrefix.bin'):
        if (case/name).read_bytes() != (guide/name).read_bytes():
            raise ValueError(f'У сравниваемых ветвей различаются исходные данные или история {name}.')
    prefix_packet, prefix = REPLAY['read_prefix'](case, case/'Coarse')
    width = prefix.shape[1]-2
    states = np.fromfile(case/'Coarse/MeanTensionPath.bin', '<f8').reshape(-1, width+4)
    alternate = np.fromfile(guide/'Coarse/MeanTensionPath.bin', '<f8').reshape(-1, width+4)
    if not 2 <= start_step <= len(states):
        raise ValueError('Номер исходного шага выходит за границы сохранённого продолжения.')
    history = states[:start_step]
    fields = np.vstack((prefix[:, 2:], history[:, 4:]))
    trace = np.vstack((prefix[:, :2], np.column_stack((np.ones(start_step), history[:, 0]))))
    start = history[-1, 1]
    if not alternate[0, 1] <= start < target <= alternate[-1, 1] or np.any(np.diff(alternate[:, 1]) <= 0.):
        raise ValueError('Интервал сравнения выходит за монотонный участок второй ветви.')
    limit = struct.unpack('<3d', (case/'Limits.bin').read_bytes())[2]
    model = REPLAY['REFERENCE']['TestFrozenASDReference'](fixture, history=(fields, trace), compression_limit=limit)
    REPLAY['READER']['TestApplyInputPath'](model, case)
    REPLAY['READER']['TestApplySteelReadback'](model, case)
    weights = model.coords[:model.nc, 2]
    weights = weights/weights.sum()
    metric = CONTROL['METRIC'](model)

    def guide_at(level):
        return CONTROL['interpolate_guide'](level, alternate[:, 1], alternate[:, 4:], alternate[:, 0])

    records, accepted_endpoints = [], []
    for count in divisions:
        for predictor in ('secant', 'guide_increment', 'guide_field'):
            model.TestReset(len(fields))
            native = REPLAY['REFERENCE']['TestCreateNativeContext'](model, len(fields), output/f'{predictor}-{count}')
            previous, current = fields[-2:]
            previous_factor, factor = history[-2:, 0]
            old_value, value = history[-2:, 1]
            steps = []
            try:
                for level in np.linspace(start, target, count+1)[1:]:
                    increment = level-value
                    if predictor == 'secant':
                        ratio = increment/(value-old_value)
                        seed = current+ratio*(current-previous)
                        estimated = factor+ratio*(factor-previous_factor)
                    else:
                        seed, estimated = guide_at(level)
                        if predictor == 'guide_increment':
                            origin, baseline = guide_at(value)
                            seed = current+(seed-origin)
                            estimated = factor+(estimated-baseline)
                    field, trial = CONTROL['correct'](model, weights, seed, estimated, level, increment)
                    _, errors, tolerance, concrete, steel, state = model.TestEvaluate(field, trial)
                    _, external, _, _ = native.EvaluateTest(field, trial, model.offset, model.direction, np.zeros(width), 0., 0.)
                    attained = CONTROL['mean_tension'](model, weights, state)
                    incoming, outgoing = metric@(current-previous), metric@(field-current)
                    denominator = np.linalg.norm(incoming)*np.linalg.norm(outgoing)
                    cosine = float(incoming@outgoing/denominator) if denominator else 0.
                    error = float(max(*errors, *external))
                    passed = (np.isfinite([trial, concrete, steel, error, attained]).all() and trial >= 0.
                              and error <= .1*tolerance and max(concrete, steel) <= 1. and cosine > 0.
                              and abs(attained-level) <= .001*increment and attained > value)
                    steps.append(dict(lambda_value=trial, attained=attained, residual_MPa=error, allowed_MPa=.1*tolerance,
                                      cosine=cosine, concrete=concrete, steel=steel, passed=bool(passed)))
                    if not passed:
                        break
                    model.TestResponse(field, True)
                    native.ResponseTest(field, True)
                    previous, current = current, field
                    previous_factor, factor = factor, trial
                    old_value, value = value, attained
            finally:
                native.CloseTest()
            reached = len(steps)==count and all(s['passed'] for s in steps)
            record = dict(divisions=count, predictor=predictor, reached=bool(reached), steps=steps)
            if reached:
                record['field_index'] = len(accepted_endpoints)
                accepted_endpoints.append(current.copy())
            records.append(record)
    np.save(output/'Endpoints.npy', np.asarray(accepted_endpoints).reshape(-1, width))
    result = dict(start_step=start_step, prefix_states=len(fields), start=start, target=target,
                  prefix_sha256=hashlib.sha256(prefix_packet+history.tobytes()).hexdigest(), records=records)
    (output/'Result.json').write_text(json.dumps(result, indent=2, allow_nan=False), encoding='utf-8')
    return result


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for key in ('case','guide','fixture','out'):
        parser.add_argument('--'+key, type=Path, required=True)
    parser.add_argument('--start-step', type=int, required=True)
    parser.add_argument('--target', type=float, required=True)
    parser.add_argument('--divisions', type=int, nargs='+', default=[1, 2, 4])
    args = parser.parse_args()
    if any(n <= 0 for n in args.divisions):
        parser.error('Число шагов должно быть положительным.')
    args.out.mkdir(parents=True, exist_ok=False)
    proof = TestComparePostpeak(args.case, args.guide, args.fixture, args.start_step, args.target, args.divisions, args.out)
    print(json.dumps([(r['divisions'], r['predictor'], r['reached'], r['steps'][-1]['lambda_value']) for r in proof['records']]))
