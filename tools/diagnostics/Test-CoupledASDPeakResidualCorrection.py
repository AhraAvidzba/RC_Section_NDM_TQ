"""Проверяет ньютоновскую поправку к равновесию вершины от неизменной предыстории ASD."""
import argparse
import json
from pathlib import Path
from runpy import run_path

import numpy as np


HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE/"Test-CoupledASDPostPeakHistory.py"))
API = REPLAY["API"]


def correct(case, fixture, recorded, output, *, endpoint=False):
    output.mkdir(exist_ok=False)
    model, _, _ = API["model_from_case"](case, fixture)
    read = API["REPLAY"]["read_matrix"]
    fields = read(recorded/"History.bin", 60, True).copy()
    trace = read(recorded/"LoadTrace.bin", 2, False).copy()
    if any((case/name).read_bytes() != (recorded/name).read_bytes()
           for name in ("Input.bin", "Limits.bin", "LambdaAccuracy.bin", "ReferenceSteel.bin")):
        raise ValueError("Разные входные данные двух записей.")
    loaded = np.flatnonzero(trace[:, 0] == 1.)
    index = len(trace) - 1 if endpoint else int(loaded[np.argmax(trace[loaded, 1])])
    if len(fields) != len(trace) or index < 1:
        raise ValueError("Длина сохранённой истории недостаточна для поправки.")
    if endpoint and trace[index, 0] != 1.:
        raise ValueError("Конечная точка должна находиться на выбранной траектории.")
    if not endpoint and index == len(trace) - 1:
        raise ValueError("Требуется исходная история с двумя плечами вершины.")
    model.fields, model.trace = fields, trace
    model.TestReset(index)
    origin, factor = fields[index].copy(), trace[index, 1]
    coord = model.TestResponse(origin)[1][2][1, :, :model.nc]
    station, point = np.unravel_index(coord.argmax(), coord.shape)
    target = model.TestRawCompression(origin)[station, point]
    if not np.isclose(target, coord[station, point], rtol=0., atol=1.e-10):
        raise ValueError("Определяющая координата сжатия не активна.")
    scale = np.r_[model.scale[:60], 1.]
    field_metric = model.scope["metric"]
    def length(field):
        return float(np.sqrt(max(0., field@field_metric@field)))
    radius = length(origin-fields[index-1])
    if not endpoint:
        radius = min(radius, length(fields[index+1]-origin))
    if not radius > 0.:
        raise ValueError("Соседние состояния совпадают в метрике деформаций.")
    def response(x):
        weak, errors, tolerance, concrete, steel, _, forces = model.TestEvaluate(x[:-1], x[-1], signed_forces=True)
        control = model.kernel.E*(model.TestRawCompression(x[:-1])[station, point]-target)
        return np.r_[weak, control], forces, float(tolerance), max(concrete, steel)
    def linearization(x, h):
        delta = np.diag(scale*h)
        jacobian = np.column_stack([(response(x+d)[0]-response(x-d)[0])/(2*h) for d in delta])
        rhs = np.zeros(len(x))
        rhs[-1] = scale[-1]
        adjoint = np.linalg.solve(jacobian.T, rhs)
        return jacobian, float(np.sum(abs(adjoint)))
    x = np.r_[origin, factor]
    steps = []
    for iteration in range(6):
        residual, force, tolerance, material = response(x)
        jacobian, weight = linearization(x, 5.e-7)
        norm = float(max(abs(residual)))
        error = max(.0001, norm)*weight
        steps.append(dict(iteration=iteration, factor=float(x[-1]), residual_MPa=norm,
                          resultant_MPa=float(max(abs(force))), tolerance_MPa=tolerance, material_use=material,
                          estimate=error, relative_field_change=length(x[:-1]-origin)/radius))
        if norm <= .0001 or iteration == 5:
            break
        update = scale*np.linalg.solve(jacobian, -residual)
        for half in range(10):
            trial = x+update/(2**half)
            moved, forces, bound, use = response(trial)
            stays_on_branch = trial[-1] > 0. if endpoint else trial[-1] > max(trace[index-1, 1], trace[index+1, 1])
            if (max(abs(moved)) < norm and max(abs(forces)) <= bound and use <= 1.
                    and length(trial[:-1]-origin) < radius and stays_on_branch):
                x = trial
                break
        else:
            break
    _, finer_weight = linearization(x, 1.e-6)
    steps[-1]["second_estimate"] = max(.0001, steps[-1]["residual_MPa"])*finer_weight
    fields[index], trace[index, 1] = x[:-1], x[-1]
    np.savez_compressed(output/("Endpoint.npz" if endpoint else "Peak.npz"), field=x[:-1], factor=x[-1], original=origin,
                        target=target, station=station, point=point, index=index)
    index_key = "endpoint_index" if endpoint else "peak_index"
    result = {index_key: index+1, "original_factor": float(factor), "samples": steps}
    if len(steps) > 1:
        try:
            proof = REPLAY["verify_sequence"](model, fields, trace, .02, 0, output)
            result.update(verified_states=proof["verified_states"], verified_peak=proof["peak"],
                          terminal=proof["terminal"], maximum_residual_ratio=proof["maximum_residual_ratio"])
        except ValueError as error:
            result["replay_failure"] = str(error)
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("case", "fixture", "recorded", "out"):
        parser.add_argument("--"+name, type=Path, required=True)
    parser.add_argument("--endpoint", action="store_true", help="Уточнить последнее состояние по его текущей мере сжатия.")
    args = parser.parse_args()
    result = correct(args.case, args.fixture, args.recorded, args.out, endpoint=args.endpoint)
    (args.out/"Result.json").write_text(json.dumps(result, indent=2, allow_nan=False)+"\n", encoding="utf-8")
    print(json.dumps({key:value for key,value in result.items() if key != "terminal"}, indent=2))
