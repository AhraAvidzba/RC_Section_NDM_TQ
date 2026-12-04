"""Проверяет равновесие, чувствительность касательной и отклик нулевого приращения на трудном участке T+Qx+Qy."""
import argparse
import json
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE/"Test-CoupledMixedCompressionTail.py"))
STEPS = REPLAY["API"]["REPLAY"]["API"]
TANGENT = run_path(str(HERE/"Test-CoupledShearReturn.py"))["TestTangent"]


def audit(source, work):
    source = source.resolve(strict=True)
    work = work.resolve()
    work.mkdir(parents=True, exist_ok=False)
    with ZipFile(REPLAY["API"]["FIXTURES"]/"CoupledASDMixedResultants_20261204.zip") as archive:
        REPLAY["API"]["extract"](archive, work)
    case = source/"full-56"
    model, base_fields, base_trace = STEPS["model_from_case"](case, source/"Fixture")
    initial_tail = np.load(source/"Branches/Load/Accepted.npy", allow_pickle=False)
    previous = initial_tail
    tails = {}
    for mode in ("Load", "Arc"):
        proof = json.loads((work/mode/"Proof.json").read_bytes())
        extra = np.load(work/mode/"Accepted.npy", allow_pickle=False)
        if proof["accepted"] != len(extra) or proof["baseline"] != previous[-1, -1]:
            raise ValueError(f"Исходная история и сохранённые результаты различаются для {mode}.")
        previous = np.vstack((previous, extra))
        tails[mode] = previous
    control = work/"Cold"
    control.mkdir()
    full = REPLAY["verify"](case, source/"Fixture", previous, control)
    fields = np.vstack((base_fields, previous[:, :-1]))
    trace = np.vstack((base_trace, np.column_stack((np.ones(len(previous)), previous[:, -1]))))
    # measure восстанавливает предысторию из model.fields перед каждым опытом.
    model.fields, model.trace = fields, trace
    drift = []
    for n in (len(base_fields), len(base_fields)+4, len(fields)):
        for divisions in (1, 2, 4):
            drift.append(STEPS["measure"](model, fields, trace, n, divisions, work/f"State{n}-Substeps{divisions}"))
    n = len(fields)-1
    model.TestReset(n)
    field, factor = fields[n], trace[n, 1]
    tangents = {h:TANGENT(model, field, strain_step=h, all_resultants=True)
                for h in (2.e-8, 2.e-9, 2.e-10, 2.e-11)}
    checks = []
    for direction in (fields[n]-fields[n-1], fields[n-1]-fields[n-2]):
        rate = abs(model.op @ direction).max()
        if rate <= 0.:
            raise ValueError("Нулевое направление для проверки касательной.")
        for strain_step in (2.e-8, 2.e-9, 2.e-10):
            h = strain_step/rate
            vectors = []
            for sign in (-1., 1.):
                result = model.TestEvaluate(field+sign*h*direction, factor, signed_forces=True)
                vectors.append(np.r_[result[0], result[-1]])
            difference = (vectors[1]-vectors[0])/(2.*h)
            center = model.TestEvaluate(field, factor, signed_forces=True)
            center_residual = np.r_[center[0], center[-1]]
            tolerance = center[2]
            opposite_slopes = (vectors[1] - 2*center_residual + vectors[0]) / h
            for material_step, matrix in tangents.items():
                error = difference - matrix @ direction
                groups = [slice(0, 56), slice(56, 60), slice(60, 66)]
                checks.append(dict(strain_step=strain_step, material_step=material_step,
                                   actual_step_strain=rate, max_error_over_tolerance=[
                                       float(max(abs(error[g]))/tolerance) for g in groups],
                                   max_directional_derivative_over_tolerance=[
                                       float(max(abs(difference[g]))/tolerance) for g in groups],
                                   slope_jump_over_tolerance=[
                                       float(max(abs(opposite_slopes[g]))/tolerance) for g in groups]))
    with ZipFile(REPLAY["API"]["FIXTURES"]/"CoupledASDMixedStepSensitivity_20261204.zip") as archive:
        REPLAY["API"]["extract"](archive, work)
    alternatives = {}
    verify = REPLAY["API"]["REPLAY"]["verify_sequence"]
    tolerance, = np.fromfile(case/"LambdaAccuracy.bin", dtype="<f8")
    for mode in ("SmallerForce","SmallerArc","FromPeak","FromPeakHalf"):
        independent, original_fields, original_trace = STEPS["model_from_case"](case, source/"Fixture")
        proof = json.loads((work/mode/"Proof.json").read_bytes())
        extra = np.load(work/mode/"Accepted.npy", allow_pickle=False)
        if mode.startswith("FromPeak"):
            prefix = proof["prefix"]
            original_fields, original_trace = original_fields[:prefix], original_trace[:prefix]
            merged = extra
        else:
            prefix = len(original_fields)
            merged = np.vstack((initial_tail if mode == "SmallerForce" else tails["Load"], extra))
        following = len(merged)-len(extra)
        origin = merged[following-1,-1] if following else original_trace[-1,1]
        if proof["accepted"] != len(extra) or proof["baseline"] != origin:
            raise ValueError(f"Исходное состояние не совпало в опыте {mode}.")
        directory = work/("Check-"+mode)
        directory.mkdir()
        confirmation = verify(independent, np.vstack((original_fields,merged[:,:-1])),
                              np.vstack((original_trace,np.column_stack((np.ones(len(merged)),merged[:,-1])))),
                              tolerance, prefix, directory)
        if abs(confirmation["peak"]["lambda"]-proof["maximum"]) > 1.e-9:
            raise ValueError(f"Восстановленная нагрузка отличается в опыте {mode}.")
        alternatives[mode] = confirmation
    endpoint = json.loads((work/"TerminalDrive/Proof.json").read_bytes())
    model.TestReset(len(fields))
    native = STEPS["REPLAY"]["CONTROL"]["TestCreateNativeContext"](model, len(fields), work/"TerminalNative")
    endpoint_ratios = []
    try:
        for i, record in enumerate(endpoint["results"]):
            trial = np.load(work/"TerminalDrive"/f"Candidate{i}.npy", allow_pickle=False)
            field, factor = trial[:-1], trial[-1]
            _, errors, forces, _ = native.EvaluateTest(field, factor, model.offset, model.direction, np.zeros(60), 0., 0.)
            _, _, local_tolerance, _, _, _ = model.TestEvaluate(field, factor)
            ratio = float(max(*errors,*abs((forces-model.offset-factor*model.direction)/model.force_scales))/local_tolerance)
            if not np.isfinite(ratio) or not np.isclose(ratio, record["native_ratio"], rtol=1.e-7) or ratio <= 1.:
                raise ValueError(f"Не воспроизвелась причина отклонения конечного состояния {i+1}.")
            endpoint_ratios.append(ratio)
    finally:
        native.CloseTest()
    report = dict(cold=full, zero_increment=drift, tangent=checks, alternatives=alternatives,
                  endpoint_residual_ratios=endpoint_ratios)
    (work/"Proof.json").write_text(json.dumps(report, indent=2, allow_nan=False), "utf-8")
    print(json.dumps(dict(cold=full, zero_ratios=[r["next_zero_ratio"] for r in drift],
                          tangent_comparisons=len(checks)), allow_nan=False))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True, help="Распакованный контроль Test-CoupledMixedCompressionTail.")
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    audit(args.source, args.out)
