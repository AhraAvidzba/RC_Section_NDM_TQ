"""ДЛЯ ТЕСТОВ. Уточнение локального сжатия ASD на сохранённой истории контрольного прямоугольника."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct
from time import monotonic

import numpy as np
from scipy.optimize import linprog


TOOLS = Path(__file__).parent
REFERENCE = run_path(str(TOOLS/'Test-CoupledASDStrainControl.py'))
READER = run_path(str(TOOLS/'Test-CoupledVBARawCompression.py'))
MINIMAX = run_path(str(TOOLS/'Test-CoupledMyMinimaxCompression.py'))


def principal_constraints(model, field, chart, scale):
    """Сохраняет знак линейного прогноза главных эффективных напряжений в силовых точках."""
    active = np.flatnonzero(model.coords[:model.nc, 2] > 0.)
    previous, effective, _ = model.state
    change = (model.op @ field - previous)[:, active]
    stress = effective[:, active] + np.einsum('ij,...j->...i', model.kernel.D, change)
    tensor = np.empty((*stress.shape[:-1], 3, 3))
    for k, (i, j) in enumerate(model.kernel.components):
        tensor[..., i, j] = tensor[..., j, i] = stress[..., k]
    value, vector = np.linalg.eigh(tensor)
    # В записи напряжений симметричный внедиагональный компонент входит дважды.
    derivative = np.stack([(1 if i == j else 2) * vector[..., i, :] * vector[..., j, :]
                           for i, j in model.kernel.components], axis=-1)
    gradient = derivative @ model.kernel.D @ model.op[:, active] @ chart
    value = value.ravel()
    sign = np.where(value >= 0., 1., -1.)
    gradients = -sign[:, None] * gradient.reshape(-1, chart.shape[1]) / scale[:-1]
    return np.column_stack((gradients, np.zeros((len(value), 2)))), abs(value)


def minimize(solver, seed, factor, preserve, deadline):
    field = seed.copy()
    radius = 1.
    records = []
    for _ in range(80):
        residual, _ = solver.TestEvaluate(field, factor)
        norm = np.max(abs(residual))
        if norm < .1 or monotonic() >= deadline:
            break
        matrix = solver.TestJacobian(field)
        scale = np.maximum(1., np.max(abs(matrix), axis=0))
        matrix /= scale
        constraints = np.column_stack((np.vstack((matrix, -matrix)), -np.ones(2 * len(residual))))
        rhs = np.r_[-residual, residual]
        if preserve:
            extra, limits = principal_constraints(solver.model, field, solver.chart, scale)
            constraints = np.vstack((constraints, extra))
            rhs = np.r_[rhs, limits]
        # Формат карты TestMinimax: 52 направления поля, 4 реакции и множитель нагрузки.
        bounds = [(-radius*s, radius*s) for s in scale[:52]] + [(None, None)]*5 + [(0., None)]
        result = linprog(np.r_[np.zeros(len(scale)), 1.], A_ub=constraints, b_ub=rhs,
                         bounds=bounds, method='highs')
        if not result.success:
            break
        step = result.x[:-1] / scale
        direction = solver.chart @ step[:-1]
        for fraction in (1., .5, .25, .125, .0625, .03125, .015625):
            trial = field + fraction * direction
            load = factor + fraction * step[-1]
            residual, info = solver.TestEvaluate(trial, load)
            actual = np.max(abs(residual))
            if load > 0. and max(info['concrete'], info['steel']) <= 1. and actual < norm - 1.e-7 * max(1., norm):
                field, factor = trial, load
                gain = (norm - actual) / max(norm - result.x[-1], 1.e-14)
                radius = min(8., radius * (1.55 if fraction == 1. and gain > .6 else .85))
                break
        else:
            fraction = 0.
            radius *= .35
        records.append(dict(residual=norm, predicted=result.x[-1], fraction=fraction, radius=radius))
        if radius < 1.e-5:
            break
    return field, factor, records


def verify_segment(model, metric, prefix, corrected, corrected_factor, point, target, accuracy, out):
    field, original_factor = model.fields[prefix], model.trace[prefix, 1]
    anchor, anchor_factor = model.fields[prefix-1], model.trace[prefix-1, 1]
    incoming = metric @ (field - anchor)
    length = np.linalg.norm(incoming)
    if length == 0.:
        return [], None
    prior_use = model.state[2][1, :, :model.nc].max() / model.compression_limit
    prior = dict(factor=anchor_factor, compression_use=prior_use)
    samples = []
    # Двоичное деление всего отрезка, включая исходную и конечную точки.
    for fraction in (0., 1., .5, .25, .75, .125, .375, .625, .875):
        trial = field + fraction * (corrected - field)
        load = original_factor + fraction * (corrected_factor - original_factor)
        movement = metric @ (trial - field)
        ratio = np.linalg.norm(movement) / length
        forward = (incoming @ (incoming + movement)) / length**2
        _, errors, tolerance, use, steel, history = model.TestEvaluate(trial, load)
        stored = history[2][1, :, :model.nc]
        actual_point = np.unravel_index(stored.argmax(), stored.shape)
        raw = model.TestRawCompression(trial)[point]
        control = 0. if target is None else abs(raw-target) * 30000.
        sample = dict(fraction=fraction, factor=load, concrete_use=use, steel_use=steel,
                      error_MPa=max(errors), tolerance_MPa=tolerance, control_error_MPa=control,
                      correction_ratio=ratio, forward=forward)
        samples.append(sample)
        if (ratio > 1. or forward <= 0. or actual_point != point or use <= prior_use
                or not .99 <= use <= 1. or steel > 1. or max(errors) > tolerance or control > .0001):
            continue
        sensitivity = MINIMAX['TestTerminalSensitivity'](model, trial, load, use, prior, accuracy)
        sample['accuracy'] = sensitivity
        if sensitivity['local_accuracy_passed']:
            native = REFERENCE['TestVerifyNative'](model, prefix, trial, load, *point, out)
            sample['native'] = native['passed']
            if native['passed']:
                np.save(out/'Candidate.npy', np.r_[trial, load])
                return samples, sample
    return samples, None


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case', type=Path, required=True)
    parser.add_argument('--fixture', type=Path, required=True)
    parser.add_argument('--prefix', type=int, required=True, help='Число ранее принятых состояний.')
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--method', choices=('interior', 'spectral', 'free'), default='interior',
                        help='Проверить поля внутри принятого шага или сравнить минимакс-поправки с сохранением знаков и без него.')
    args = parser.parse_args()
    source = args.case
    history = (source/'History.bin').read_bytes()
    if struct.unpack_from('<i', history)[0] != 60:
        parser.error('Для этого контрольного сечения ожидаются 60 координат.')
    fields = np.frombuffer(history, '<f8', offset=4).reshape(-1, 60)
    trace = np.fromfile(source/'LoadTrace.bin', '<f8', offset=4).reshape(-1, 2)
    prefix = args.prefix
    if not 1 <= prefix < len(trace) or not np.all(trace[prefix-1:prefix+1, 0] == 1.):
        parser.error('Нужны два последовательных состояния при полной постоянной нагрузке.')
    limit = struct.unpack('<3d', (source/'Limits.bin').read_bytes())[2]
    accuracy, = struct.unpack('<d', (source/'LambdaAccuracy.bin').read_bytes())
    model = REFERENCE['TestFrozenASDReference'](args.fixture, compression_limit=limit, history=(fields, trace))
    READER['TestApplyInputPath'](model, source)
    READER['TestApplySteelReadback'](model, source)
    model.TestReset(prefix)
    seed, anchor = fields[prefix], fields[prefix-1]
    raw = model.TestRawCompression(seed)[:, :model.nc]
    point = np.unravel_index(raw.argmax(), raw.shape)
    target = raw[point]
    increment = target - model.TestRawCompression(anchor)[point]
    if increment <= 0. or not 0. < accuracy < 1.:
        parser.error('Ожидаются растущее сжатие и относительный допуск между нулём и единицей.')
    metric = MINIMAX['CORNER']['TestMetric'](model)
    args.out.mkdir(parents=True, exist_ok=False)
    started = monotonic()
    if args.method == 'interior':
        field, load, steps, target = anchor, trace[prefix-1, 1], [], None
    else:
        basis = MINIMAX['CORNER']['TestEquilibriumTangent'](model, metric).basis
        solver = MINIMAX['TestMinimax'](model, basis, anchor, trace[prefix-1, 1], target, increment, point)
        field, load, steps = minimize(solver, seed, trace[prefix, 1], args.method == 'spectral', started+45.)
    samples, accepted = verify_segment(model, metric, prefix, field, load, point, target, accuracy, args.out)
    inputs = {name: hashlib.sha256((source/name).read_bytes()).hexdigest() for name in
              ('History.bin', 'LoadTrace.bin', 'Input.bin', 'Limits.bin', 'LambdaAccuracy.bin', 'ReadBack.bin')}
    proof = dict(prefix=prefix, method=args.method, seconds=monotonic()-started, certified_cold=False,
                 accepted=accepted, inputs=inputs, steps=steps, samples=samples)
    (args.out/'Proof.json').write_text(json.dumps(proof, indent=2, allow_nan=False), encoding='utf-8')
    print(json.dumps(accepted, ensure_ascii=False))
    return 0 if accepted is not None else 1


if __name__ == '__main__':
    raise SystemExit(main())
