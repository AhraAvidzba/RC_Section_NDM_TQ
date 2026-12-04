"""Проверяет из нулевой материальной истории продолжение полного пути T+Qx+Qy после TimeOut Excel."""
import argparse
import json
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
API = run_path(str(HERE / "Test-CoupledASDMxTColdTurn.py"))


def verify(case, fixture, states, output):
    source = API["REPLAY"]
    model, base_fields, base_trace = source["API"]["model_from_case"](case, fixture)
    if not np.all(np.isfinite(states)) or states.ndim != 2 or states.shape[1] != 61 or not len(states):
        raise ValueError("Для повтора нужны 60 координат и множитель каждого нового равновесия.")
    if base_trace[-1, 0] != 1. or len(base_trace) != 79:
        raise ValueError("Исходная история не соответствует опыту полного нагружения T+Qx+Qy.")
    fields = np.vstack((base_fields, states[:, :-1]))
    trace = np.vstack((base_trace, np.column_stack((np.ones(len(states)), states[:, -1]))))
    tolerance, = np.fromfile(case / "LambdaAccuracy.bin", dtype="<f8")
    proof = source["verify_sequence"](model, fields, trace, tolerance, len(base_trace), output)
    if proof["verified_states"] != len(trace) or proof["peak"]["lambda"] <= max(base_trace[:, 1]):
        raise ValueError("Не подтверждено продвижение за достигнутую Excel нагрузку.")
    (output / "Verified.json").write_text(json.dumps(proof, indent=2, allow_nan=False), "utf-8")
    return dict(states=len(trace), additional=len(states), previous=float(max(base_trace[:, 1])),
                maximum=proof["peak"]["lambda"], terminal=proof["terminal"],
                maximum_residual_ratio=proof["maximum_residual_ratio"])


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    output = args.out.resolve()
    output.mkdir(parents=True, exist_ok=False)
    for package, prefix in (("CoupledASDMxTPostPeakExcel_20261203.zip", "Fixture/"),
                            ("CoupledASDMixedCompressionTail_20261204.zip", "")):
        with ZipFile(API["FIXTURES"] / package) as archive:
            API["extract"](archive, output, prefix)
    result = {}
    for branch in sorted((output / "Branches").iterdir()):
        record = json.loads((branch / "Proof.json").read_bytes())
        states = np.load(branch / "Accepted.npy", allow_pickle=False)
        if "accepted_count" in record:
            if record["accepted_count"] != len(states) or not record["terminal_native_material_passed"]:
                raise ValueError("Архив не содержит подтверждения конечного состояния материала.")
        else:
            prefix_states = np.load(output / "Branches" / "MaterialMinimax" / "Accepted.npy", allow_pickle=False)
            if record["new"] != len(states) - len(prefix_states) or not np.array_equal(states[:len(prefix_states)], prefix_states):
                raise ValueError("Изменились исходные состояния при смене управления.")
        directory = output / ("Check-" + branch.name)
        directory.mkdir()
        result[branch.name] = verify(output / "full-56", output / "Fixture", states, directory)
    print(json.dumps(result, indent=2, allow_nan=False))
