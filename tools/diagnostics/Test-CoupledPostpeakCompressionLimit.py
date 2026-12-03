"""ДЛЯ ТЕСТОВ. Доводит постпиковую ветвь Excel до заданной близости к ограничению сжатия бетона."""
import argparse
import hashlib
import json
import struct
from pathlib import Path
from runpy import run_path

import numpy as np
from scipy.optimize import root


HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE/'Test-CoupledColdTensionHandover.py'))
METRIC = run_path(str(HERE/'Test-CoupledSteelCorner.py'))['TestMetric']


def TestCompressionLimit(case, fixture, output):
    """Два исходных состояния и оба уточнения должны сохранять одну определяющую точку материала."""
    branch = case/'Coarse'
    prefix_packet, prefix = REPLAY['read_prefix'](case, branch)
    suffix_packet = (branch/'MeanTensionPath.bin').read_bytes()
    suffix = np.frombuffer(suffix_packet, '<f8').reshape(-1, prefix.shape[1]+2)
    fields = np.vstack((prefix[:, 2:], suffix[:, 4:]))
    trace = np.vstack((prefix[:, :2], np.column_stack((np.ones(len(suffix)), suffix[:, 0]))))
    limit = struct.unpack('<3d', (case/'Limits.bin').read_bytes())[2]
    model = REPLAY['REFERENCE']['TestFrozenASDReference'](fixture, history=(fields, trace), compression_limit=limit)
    REPLAY['READER']['TestApplyInputPath'](model, case)
    REPLAY['READER']['TestApplySteelReadback'](model, case)
    model.TestReset(len(fields)-2)
    incoming = []
    for field in fields[-2:]:
        _, state, _ = model.TestResponse(field, True)
        coordinates = state[2][1, :, :model.nc]
        incoming.append((np.unravel_index(coordinates.argmax(), coordinates.shape), coordinates.max()/limit))
    (previous_point, prior_use), (point, usage) = incoming
    if point != previous_point or not .99 <= usage < 1. or prior_use >= usage:
        raise ValueError('Конечные состояния не локализуют нарастающее сжатие в одной точке.')
    previous, current = fields[-2:]
    prior_factor, factor = trace[-2:, 1]
    native = REPLAY['REFERENCE']['TestCreateNativeContext'](model, len(fields), output)
    metric = METRIC(model)
    results, solutions = [], []
    follows_incoming = True
    try:
        for requested in (.9999, .999999):
            if requested <= usage:
                continue
            gain = (requested-usage)/(usage-prior_use)
            seed = current+gain*(current-previous)
            prediction = factor+gain*(factor-prior_factor)

            def equations(q):
                """Исходные уравнения с заменой параметра продолжения на текущую деформацию сжатия."""
                field = seed+model.scale[:60]*q[:60]
                residual = model.TestEvaluate(field, prediction+q[-1])[0]
                return np.r_[residual, model.kernel.E*(model.TestRawCompression(field)[point]-requested*limit)]

            solved = root(equations, np.zeros(61), method='hybr', options={'xtol': 1.e-10, 'maxfev': 800})
            field = seed+model.scale[:60]*solved.x[:60]
            trial = float(prediction+solved.x[-1])
            _, errors, tolerance, concrete, steel, state = model.TestEvaluate(field, trial)
            _, independent, _, _ = native.EvaluateTest(field, trial, model.offset, model.direction, np.zeros(60), 0., 0.)
            coordinates = state[2][1, :, :model.nc]
            maximum = float(max(*errors, *independent))
            advance = metric@(field-current)
            incoming_direction = metric@(current-previous)
            denominator = np.linalg.norm(advance)*np.linalg.norm(incoming_direction)
            cosine = float(advance@incoming_direction/denominator) if denominator else 0.
            predicted_length = gain*np.linalg.norm(incoming_direction)
            follows_incoming = follows_incoming and cosine > 0.
            passed = (np.unravel_index(coordinates.argmax(), coordinates.shape)==point
                      and 0. <= trial and usage < concrete <= 1. and steel <= 1.
                      and abs(concrete-requested) <= 1.e-7 and maximum <= .1*tolerance)
            results.append(dict(requested=requested, actual=concrete, steel=steel, lambda_value=trial,
                                residual_MPa=maximum, allowed_MPa=.1*tolerance, evaluations=solved.nfev,
                                tensor_cosine=cosine, tensor_advance=float(np.linalg.norm(advance)),
                                predicted_tensor_advance=float(predicted_length), equilibrium_passed=bool(passed),
                                same_incoming_direction=bool(follows_incoming)))
            if not passed:
                break
            model.TestResponse(field, True)
            native.ResponseTest(field, True)
            solutions.append(np.r_[trial, field])
            previous, current = current, field
            prior_factor, factor = factor, trial
            prior_use, usage = usage, concrete
    finally:
        native.CloseTest()
    np.save(output/'Accepted.npy', np.asarray(solutions).reshape(-1, 61))
    result = dict(states=len(fields), concrete_limit=limit, station=int(point[0])+1, point=int(point[1])+1,
                  coordinate_mm=model.coords[point[1], :2].tolist(), initial_lambda=float(trace[-1, 1]),
                  initial_usage=float(incoming[-1][1]), prefix_sha256=hashlib.sha256(prefix_packet).hexdigest(),
                  suffix_sha256=hashlib.sha256(suffix_packet).hexdigest(), records=results)
    (output/'Result.json').write_text(json.dumps(result, indent=2, allow_nan=False), encoding='utf-8')
    return result


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for key in ('case','fixture','out'):
        parser.add_argument('--'+key, type=Path, required=True)
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=False)
    proof = TestCompressionLimit(args.case, args.fixture, args.out)
    print(json.dumps(proof, allow_nan=False), flush=True)
    raise SystemExit(0 if proof['records'] and proof['records'][-1]['equilibrium_passed'] else 1)
