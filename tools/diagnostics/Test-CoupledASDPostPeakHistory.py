"""Независимо проверяет материальное окончание после максимума на пути с неизменной предысторией ASD."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct

import numpy as np


HERE = Path(__file__).resolve().parent
API = run_path(str(HERE/"Test-CoupledASDStepIntegration.py"))
SENSITIVITY = run_path(str(HERE/"Test-CoupledMyMinimaxCompression.py"))["TestTerminalSensitivity"]


class EquilibriumVerificationError(ValueError):
    """Хранит измеренные причины отказа проверки одного принятого состояния."""

    def __init__(self, index, details):
        super().__init__(f"В состоянии {index} не подтверждены равновесие или допустимость материала.")
        self.details = dict(index=index, **details)


def verify(case, geometry, prefix, following, output, excel_case=None):
    """Повторяет исходные и новые поля по порядку, возвращает первую проверенную границу сжатия и предшествующий максимум."""
    model, base_fields, base_trace = API["model_from_case"](case, geometry)
    if excel_case is not None:
        for name in ("Input.bin", "Limits.bin", "ReferenceSteel.bin", "LambdaAccuracy.bin"):
            if (case/name).read_bytes() != (excel_case/name).read_bytes():
                raise ValueError(f"Исходные данные двух запусков различаются в {name}.")
        read_matrix = API["REPLAY"]["read_matrix"]
        fields = read_matrix(excel_case/"History.bin", 60, True)
        trace = read_matrix(excel_case/"LoadTrace.bin", 2, False)
        if (len(fields) != len(trace) or not np.array_equal(fields[:prefix], base_fields[:prefix])
                or not np.array_equal(trace[:prefix], base_trace[:prefix]) or not np.all(trace[prefix:, 0] == 1.)):
            raise ValueError("Исходная история Excel либо постоянная часть нагрузки различаются.")
        following = np.column_stack((trace[prefix:, 1], fields[prefix:]))
    if not 3 <= prefix <= len(base_fields) or following.ndim != 2 or following.shape[1] != 61:
        raise ValueError("Для контрольного сечения требуется принятый префикс и массив приращённых состояний с λ и 60 координатами поля.")
    if not np.all(base_trace[prefix-3:prefix, 0] == 1.) or not np.isfinite(following).all() or len(following) == 0:
        raise ValueError("Для продолжения требуется полностью приложенная постоянная нагрузка и хотя бы одно конечное равновесие.")
    relative_accuracy, = struct.unpack("<d", (case/"LambdaAccuracy.bin").read_bytes())
    return verify_sequence(model, np.vstack((base_fields[:prefix], following[:, 1:])),
                           np.vstack((base_trace[:prefix], np.c_[np.ones(len(following)), following[:, 0]])),
                           relative_accuracy, prefix, output)


def commit_native_trial(native, field):
    """ДЛЯ ТЕСТОВ. Принимает тензоры сразу после проверки и обновляет независимую сталь."""
    count = len(native.long)
    operators = native.op[:, -count:]
    strain = np.einsum("spcd,d->spc", operators, field)
    axial = np.einsum("spc,pc->sp", strain, native.axis[-count:])
    trial = native.E*(axial-native.plastic)-native.back
    increment = np.where(trial > native.fy_t, (trial-native.fy_t)/(native.E+native.H),
                         np.where(trial < -native.fy_c, (trial+native.fy_c)/(native.E+native.H), 0.))
    for tag in range(1, native.op.shape[0]*native.op.shape[1]+1):
        native.ops.NDTest("CommitState", tag)
    native.plastic = native.plastic+increment
    native.back = native.back+native.H*increment


def verify_sequence(model, fields, trace, relative_accuracy, prefix, output, *, reuse_native_trial=False, componentwise_terminal=False):
    """Проверяет каждое принятое поле с нуля, включая этап приложения постоянной части нагрузки."""
    if fields.ndim != 2 or not len(fields) or trace.shape != (len(fields), 2):
        raise ValueError("Размеры полей и записей нагрузки не согласованы.")
    if not np.isfinite(fields).all() or not np.isfinite(trace).all() or not 0 <= prefix < len(fields):
        raise ValueError("Непригодная история или индекс начала проверки материального окончания.")
    model.fields, model.trace = fields, trace
    model.TestReset(0)
    offset = model.offset.copy()
    native = API["REPLAY"]["CONTROL"]["TestCreateNativeContext"](model, 0, output)
    terminal = None
    terminal_peak = 0.
    superseded = []
    states = []
    try:
        for index, (field, (fraction, factor)) in enumerate(zip(model.fields, model.trace, strict=True), 1):
            model.offset = fraction*offset
            _, weak, tol, concrete, steel, _, signed = model.TestEvaluate(field, factor, signed_forces=True)
            _, external, forces, _ = native.EvaluateTest(field, factor, model.offset, model.direction, np.zeros(60), 0., 0.)
            actual_error = (forces - model.offset - factor*model.direction)/model.force_scales
            internal_ratio = float(max(np.max(weak), np.max(abs(signed))) / tol)
            native_ratio = float(max(np.max(external), np.max(abs(actual_error))) / tol)
            residual = max(internal_ratio, native_ratio)
            force_difference = float(np.max(abs(actual_error - signed)))
            if residual > 1.+1.e-7 or max(concrete, steel) > 1. or force_difference > 1.e-7:
                details = dict(internal_ratio=internal_ratio, native_ratio=native_ratio, force_difference=force_difference,
                               material_concrete=float(concrete), material_steel=float(steel), tolerance=float(tol))
                raise EquilibriumVerificationError(index, details)
            if terminal is not None and fraction == 1. and factor > terminal_peak + terminal["sensitivity"]["required_lambda_accuracy"]:
                # Позднее допустимое равновесие опровергает раннюю численную остановку, если превышает уже известный пик с допуском.
                superseded.append(dict(index=terminal["index"], factor=terminal["factor"], prior_peak=terminal_peak,
                                       allowed_increase=terminal["sensitivity"]["required_lambda_accuracy"],
                                       later_index=index, later_factor=factor))
                terminal = None
            if states and fraction == 1. and index > prefix and terminal is None and .99 <= concrete <= 1. and concrete > states[-1]["concrete"]:
                prior = dict(factor=states[-1]["lambda"], compression_use=states[-1]["concrete"])
                result = SENSITIVITY(model, field, factor, concrete, prior, relative_accuracy, componentwise=componentwise_terminal)
                tag = (result["station"]+1)*len(model.coords) + result["point"]
                result["native_x"] = float(native.ops.NDTest("GetResponse", tag, "equivalentTotalStrain")[1])
                if abs(result["native_x"] - result["stored"]) > 1.e-10:
                    raise ValueError(f"В состоянии {index} расходится определяющая деформация сжатия двух реализаций.")
                if result["local_accuracy_passed"]:
                    terminal = dict(index=index, factor=factor, utilization=concrete, sensitivity=result)
                    terminal_peak = max(factor, max((point["lambda"] for point in states if point["fraction"] == 1.), default=factor))
            states.append(dict(index=index, fraction=fraction, **{"lambda":factor},
                               concrete=concrete, steel=steel, residual_ratio=residual))
            model.TestResponse(field, True)
            if reuse_native_trial:
                commit_native_trial(native, field)
            else:
                native.ResponseTest(field, True)
    finally:
        native.CloseTest()
    eligible = states if terminal is None else states[:terminal["index"]]
    peak = max((point for point in eligible if point["fraction"] == 1.), key=lambda point: point["lambda"])
    return dict(prefix=prefix, verified_states=len(states), peak=peak, terminal=terminal,
                superseded_terminal_candidates=superseded,
                maximum_verified_history=max((point for point in states if point["fraction"] == 1.), key=lambda point: point["lambda"]),
                maximum_residual_ratio=max(point["residual_ratio"] for point in states))


if __name__ == "__main__":
    arguments = argparse.ArgumentParser(description=__doc__)
    arguments.add_argument("--case", type=Path, required=True, help="Данные исходного расчёта Excel с History.bin и LoadTrace.bin.")
    arguments.add_argument("--fixture", type=Path, required=True, help="Каталог Fixture операторов и нативного материала контрольного сечения.")
    arguments.add_argument("--prefix", type=int, required=True)
    source = arguments.add_mutually_exclusive_group(required=True)
    source.add_argument("--states", type=Path, help="NPY, одна строка на состояние после префикса, λ и 60 координат.")
    source.add_argument("--excel-case", type=Path, help="Поля и история нагрузки, записанные испытательным макросом Excel.")
    arguments.add_argument("--out", type=Path, required=True)
    args = arguments.parse_args()
    args.out.mkdir(exist_ok=False)
    following = np.load(args.states, allow_pickle=False) if args.states is not None else None
    proof = verify(args.case, args.fixture, args.prefix, following, args.out, args.excel_case)
    (args.out/"PostPeak.json").write_text(json.dumps(proof, indent=2, allow_nan=False)+"\n", encoding="utf-8")
    print(json.dumps(proof, ensure_ascii=False), flush=True)
