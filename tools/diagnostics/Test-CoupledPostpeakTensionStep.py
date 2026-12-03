"""ДЛЯ ТЕСТОВ. Сверяет один постпиковый шаг из одного состояния Excel при разных шагах управляющей деформации."""
import argparse
import hashlib
import json
import os
import struct
from pathlib import Path
from runpy import run_path

import numpy as np


HERE = Path(__file__).resolve().parent
HANDOVER = run_path(str(HERE/'Test-CoupledColdTensionHandover.py'))
CONTROL = run_path(str(HERE/'Test-CoupledASDMeanTensionPath.py'))


def TestNativeMean(model, native, weights):
    """Читает внутреннюю координату центральной станции непосредственно из нативного материала."""
    saved = os.dup(2)
    try:
        with open(os.devnull, 'wb') as log:
            os.dup2(log.fileno(), 2)
            values = [native.ops.NDTest('GetResponse', len(model.coords)+i+1, 'equivalentTotalStrain')[0]
                      for i in range(model.nc)]
    finally:
        os.dup2(saved, 2)
        os.close(saved)
    return float(weights@values)


def TestPostpeakStep(case, fixture, output, ratios, guide_ratio=None):
    """Каждая проба видит одну и ту же принятую историю. Новые поля проверяются без продвижения материала."""
    branch = case/'Coarse'
    prefix_packet, prefix = HANDOVER['read_prefix'](case, branch)
    suffix_packet = (branch/'MeanTensionPath.bin').read_bytes()
    suffix = np.frombuffer(suffix_packet, '<f8').reshape(-1, prefix.shape[1]+2)
    fields = np.vstack((prefix[:, 2:], suffix[:, 4:]))
    trace = np.vstack((prefix[:, :2], np.column_stack((np.ones(len(suffix)), suffix[:, 0]))))
    limits = struct.unpack('<3d', (case/'Limits.bin').read_bytes())
    model = HANDOVER['REFERENCE']['TestFrozenASDReference'](fixture, history=(fields, trace), compression_limit=limits[2])
    HANDOVER['READER']['TestApplyInputPath'](model, case)
    HANDOVER['READER']['TestApplySteelReadback'](model, case)
    model.TestReset(len(fields))
    anchor, incoming = fields[-1], fields[-1]-fields[-2]
    weights = model.coords[:model.nc, 2]
    weights = weights/weights.sum()
    measure = CONTROL['mean_tension'](model, weights, model.state)
    prior_step = suffix[-1, 1]-suffix[-2, 1]
    if prior_step <= 0. or abs(measure-suffix[-1, 1]) > 1.e-10:
        raise ValueError('Конец воспроизведённой траектории расходится с записанной растягивающей координатой.')
    metric = CONTROL['METRIC'](model)
    direction = metric@incoming
    native = HANDOVER['REFERENCE']['TestCreateNativeContext'](model, len(fields)-1, output)
    records, accepted, equilibria = [], [], []
    guide = None
    try:
        factor = float(trace[-1, 1])
        zeros = np.zeros(60)
        _, before, _, _ = native.EvaluateTest(anchor, factor, model.offset, model.direction, zeros, 0., 0.)
        accepted_mean = TestNativeMean(model, native, weights)
        native.ResponseTest(anchor, True)
        _, after, _, _ = native.EvaluateTest(anchor, factor, model.offset, model.direction, zeros, 0., 0.)
        repeated_mean = TestNativeMean(model, native, weights)
        _, repeated_errors, tolerance, _, _, repeated_state = model.TestEvaluate(anchor, factor)
        if (abs(accepted_mean-measure) > 1.e-10 or
                abs(repeated_mean-CONTROL['mean_tension'](model, weights, repeated_state)) > 1.e-10):
            raise ValueError('Нативная и независимая реализации расходятся при чтении растягивающей координаты.')
        zero_trial = dict(accepted_mean=accepted_mean, repeated_mean=repeated_mean,
                          original_residual_MPa=float(max(before)), repeated_residual_MPa=float(max(after)),
                          reference_repeated_residual_MPa=float(max(repeated_errors)), allowed_MPa=.1*tolerance)
        trials = [(ratio, False) for ratio in ratios]
        if guide_ratio is not None:
            trials.extend((ratio, True) for ratio in ratios if ratio < guide_ratio)
        for ratio, use_guide in trials:
            if use_guide and guide is None:
                continue
            target = measure+prior_step*ratio
            factor = trace[-1, 1]+ratio*(trace[-1, 1]-trace[-2, 1])
            seed = anchor+ratio*incoming
            if use_guide:
                share = ratio/guide_ratio
                seed = anchor+share*(guide[0]-anchor)
                factor = trace[-1, 1]+share*(guide[1]-trace[-1, 1])
            field, trial = CONTROL['correct'](model, weights, seed, factor, target, ratio*prior_step)
            _, errors, tolerance, concrete, steel, state = model.TestEvaluate(field, trial)
            _, independent, _, _ = native.EvaluateTest(field, trial, model.offset, model.direction, np.zeros(60), 0., 0.)
            attained = CONTROL['mean_tension'](model, weights, state)
            relative_error = abs(attained-target)/(prior_step*ratio)
            tangent = metric@(field-anchor)
            norm = np.linalg.norm(tangent)*np.linalg.norm(direction)
            cosine = float(tangent@direction/norm) if norm else 0.
            maximum = float(max(*errors, *independent))
            allowed = float(.1*tolerance)
            equilibrium = (np.isfinite([trial, maximum, concrete, steel, attained, relative_error]).all()
                           and trial >= 0. and maximum <= allowed and attained > measure and relative_error <= .001)
            within_limits = max(concrete, steel) <= 1.
            admissible = equilibrium and within_limits and cosine > 0.
            coordinates = state[2][1, :, :model.nc]
            station, point = np.unravel_index(coordinates.argmax(), coordinates.shape)
            records.append(dict(step_ratio=ratio, predictor='guide' if use_guide else 'secant',
                                target=target, actual=attained, lambda_value=trial,
                                residual_MPa=maximum, allowed_MPa=allowed, relative_control_error=relative_error,
                                concrete_use=concrete, steel_use=steel, tensor_cosine=cosine,
                                concrete_station=int(station)+1, concrete_point=int(point)+1,
                                equilibrium_passed=bool(equilibrium), within_limits=bool(within_limits),
                                equilibrium_index=len(equilibria) if equilibrium else None, passed=bool(admissible)))
            if equilibrium:
                equilibria.append(np.r_[ratio, trial, field])
            if admissible:
                accepted.append(np.r_[ratio, trial, field])
                if not use_guide and ratio == guide_ratio:
                    guide = (field.copy(), trial)
    finally:
        native.CloseTest()
    np.save(output/'Accepted.npy', np.asarray(accepted).reshape(-1, len(anchor)+2))
    np.save(output/'Equilibria.npy', np.asarray(equilibria).reshape(-1, len(anchor)+2))
    result = dict(states=len(fields), starting_lambda=trace[-1, 1], starting_mean=measure,
                  previous_increment=prior_step, prefix_sha256=hashlib.sha256(prefix_packet).hexdigest(),
                  suffix_sha256=hashlib.sha256(suffix_packet).hexdigest(), zero_increment=zero_trial, records=records)
    (output/'Result.json').write_text(json.dumps(result, indent=2, allow_nan=False), encoding='utf-8')
    return result


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for key in ('case', 'fixture', 'out'):
        parser.add_argument('--'+key, type=Path, required=True)
    parser.add_argument('--ratios', type=float, nargs='+', default=[.0625, 1., 2., 4.])
    parser.add_argument('--guide-ratio', type=float,
                        help='Повторить меньшие пробы из интерполяции к допустимому увеличенному шагу без продвижения истории.')
    args = parser.parse_args()
    if any(not np.isfinite(r) or r <= 0. for r in args.ratios):
        parser.error('Множитель шага должен быть конечным и положительным.')
    if args.guide_ratio is not None and args.guide_ratio not in args.ratios:
        parser.error('Опорный множитель должен входить в число независимо проверяемых шагов.')
    args.out.mkdir(parents=True, exist_ok=False)
    print(json.dumps(TestPostpeakStep(args.case, args.fixture, args.out, args.ratios, args.guide_ratio), allow_nan=False), flush=True)
