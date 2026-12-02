"""ДЛЯ ТЕСТОВ. Измеряет отклик ASD при повторе принятого поля от двух последовательных материальных историй."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct

import numpy as np


TOOLS = Path(__file__).parent
REFERENCE = run_path(str(TOOLS/'Test-CoupledASDStrainControl.py'))
READER = run_path(str(TOOLS/'Test-CoupledVBARawCompression.py'))
SHEAR = run_path(str(TOOLS/'Test-CoupledShearReturn.py'))
METRIC = run_path(str(TOOLS/'Test-CoupledSteelCorner.py'))['TestMetric']


def check(source, fixture, index, out):
    """Уточняет начальное равновесие, фиксирует историю один раз и повторяет то же поле."""
    history = (source/'History.bin').read_bytes()
    if struct.unpack_from('<i', history)[0] != 60:
        raise ValueError('Геометрические операторы рассчитаны на 60 координат контрольного сечения.')
    fields = np.frombuffer(history, '<f8', offset=4).reshape(-1, 60)
    trace = np.fromfile(source/'LoadTrace.bin', '<f8', offset=4).reshape(-1, 2)
    if not 1 <= index < len(trace) or not np.all(trace[index-1:index+1, 0] == 1.):
        raise ValueError('Нужны два последовательных равновесия при полной постоянной нагрузке.')
    limit = struct.unpack('<3d', (source/'Limits.bin').read_bytes())[2]
    model = REFERENCE['TestFrozenASDReference'](fixture, compression_limit=limit, history=(fields, trace))
    READER['TestApplyInputPath'](model, source)
    READER['TestApplySteelReadback'](model, source)
    model.TestReset(index)
    metric = METRIC(model)
    seed, factor = fields[index], trace[index, 1]
    incoming = seed - fields[index-1]
    length = np.linalg.norm(metric@incoming)
    if length <= 0.:
        raise ValueError('Для задания контрольной плоскости требуется ненулевое приращение.')
    normal = metric.T@(metric@incoming)/length
    target = normal@seed
    field, load, calls = SHEAR['TestSolve'](model, seed, factor, normal, target)
    before, initial_errors, tolerance, concrete, steel, state = model.TestEvaluate(field, load)
    stress_before = model.TestResponse(field)[0]
    native = REFERENCE['TestCreateNativeContext'](model, index, out)
    try:
        zero = np.zeros(60)
        _, errors_before, forces_before, _ = native.EvaluateTest(field, load, model.offset, model.direction, zero, 0., 0.)
        native.ResponseTest(field, True)
        model.TestResponse(field, True)
        _, errors_after, forces_after, _ = native.EvaluateTest(field, load, model.offset, model.direction, zero, 0., 0.)
        after, final_errors, _, _, _, next_state = model.TestEvaluate(field, load)
        delta = model.TestResponse(field)[0] - stress_before
    finally:
        native.CloseTest()
    if not np.all(np.isfinite([*errors_before, *errors_after, concrete, steel, tolerance])):
        raise ValueError('Нативная проверка вернула нечисловое значение.')
    if max(errors_before) > tolerance or max(concrete, steel) > 1.:
        raise ValueError('Исходное уточнённое поле не прошло контроль равновесия и материалов.')
    # Четвёртый нативный остаток относится к дополнительной контрольной плоскости с нулевой строкой.
    np.testing.assert_allclose(errors_before, np.r_[initial_errors, 0.], rtol=0., atol=1.e-7)
    np.testing.assert_allclose(errors_after, np.r_[final_errors, 0.], rtol=0., atol=1.e-7)
    # Первые 56 строк: обобщённые уравнения; последние четыре являются калибровочными связями.
    contributions = (np.einsum('pci,pc->pi', model.w, delta[1]) +
                     np.einsum('pci,pc->pi', model.v, (delta[2]-delta[0])/.002))
    residual_change = after[:56]-before[:56]
    np.testing.assert_allclose(contributions.sum(axis=0)[:56], residual_change, rtol=2.e-8, atol=1.e-10)
    equation = int(np.argmax(abs(residual_change)))
    point = int(np.argmax(abs(contributions[:, equation])))
    proof = dict(state=index+1, source_factor=factor, corrected_factor=load, calls=calls,
                 control_relative_error=abs(normal@field-target)/length,
                 field_correction_over_incoming=np.linalg.norm(metric@(field-seed))/length,
                 concrete_use=concrete, steel_use=steel, tolerance_MPa=tolerance,
                 native_before_MPa=errors_before.tolist(), native_after_MPa=errors_after.tolist(),
                 native_force_change_N_Nmm=(forces_after-forces_before).tolist(),
                 max_internal_coordinate_change=float(abs(next_state[2]-state[2]).max()),
                 worst_weak_equation=equation+1, weak_equation_change_MPa=float(residual_change[equation]),
                 largest_contributor=point+1, largest_contribution_MPa=float(contributions[point, equation]),
                 concrete_contribution_MPa=float(contributions[:model.nc, equation].sum()),
                 steel_region_contribution_MPa=float(contributions[model.nc:, equation].sum()),
                 input_sha256={k: hashlib.sha256((source/k).read_bytes()).hexdigest() for k in
                               ('History.bin','LoadTrace.bin','Input.bin','Limits.bin','ReadBack.bin')})
    np.save(out/'StrictAnchor.npy', np.r_[field, load])
    (out/'Repeat.json').write_text(json.dumps(proof, indent=2, allow_nan=False), encoding='utf-8')
    return proof


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case', type=Path, required=True)
    parser.add_argument('--fixture', type=Path, required=True)
    parser.add_argument('--state', type=int, required=True, help='Номер принятого поля, начиная с 1.')
    parser.add_argument('--out', type=Path, required=True)
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=False)
    print(json.dumps(check(args.case, args.fixture, args.state-1, args.out), ensure_ascii=False))
