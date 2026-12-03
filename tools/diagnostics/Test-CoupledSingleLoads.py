"""Холодный полный поиск по одной ненулевой компоненте в собранной книге Excel."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import shutil
import struct


HERE = Path(__file__).resolve().parent
SUITE = run_path(str(HERE/"Run-CoupledComponentPaths.py"))
REG = SUITE["REGRESSION"]


def single_cases():
    catalog = json.loads(REG["CATALOG"].read_bytes())
    cases = {key: catalog["cases"][key] for key in
             ("N", "ConfigSteelTension", "MyPlus", "MyMinus", "PureQx225", "PureQy225")}
    # Поворот симметричного контрольного сечения на 180° меняет знак обеих поперечных сил.
    for axis in ("x", "y"):
        positive = cases[f"PureQ{axis}225"]
        negative = dict(positive, loads=[-value for value in positive["loads"]])
        negative.pop("full_seconds", None)
        cases[f"PureQ{axis}Negative225"] = negative
    profile = json.loads((HERE/"CoupledMainSectionTestProfile.json").read_bytes())["cases"]
    previous = json.loads((HERE.parents[1]/"docs/reports/Coupled6DASDSingleLoads_2026-12-04.json").read_bytes())
    for key in ("Mx_positive", "T_positive", "Mx_negative", "T_negative"):
        ref = profile[key]
        loads = ref["actual_load_N_Nmm"]
        axis, = [i for i, force in enumerate(loads) if force]
        flag = 1 << axis
        cases[key] = dict(loads=loads, path=64+flag, component_mask=flag,
                          order=ref["points_per_span"], spacing_mm=37.5, reference_mm=[0., 0.],
                          baseline=previous["Previous/"+key]["load_factor"], peak=(axis == 1))
        if axis == 3:
            cases[key]["material"] = 2
    for key, case in cases.items():
        if sum(bool(f) for f in case["loads"]) != 1 or any(case.get("reference_mm", ())):
            raise ValueError(f"{key}: требуется одна нагрузка в центре сечения.")
    return cases, catalog["relative_capacity_tolerance"]


def run(book, work, keys, cases, tolerance):
    work.mkdir(parents=True, exist_ok=False)
    source_sha = REG["digest"](book)
    (work/"Temp").mkdir()
    shutil.copytree(HERE.parent/"build_workbook", work/"tools/build_workbook",
                    ignore=shutil.ignore_patterns("__pycache__", "*.xlsm"))
    summary = dict(source_sha256=source_sha, tested_sha256=source_sha, cases={})
    for key in dict.fromkeys(keys):
        case = cases[key]
        try:
            row = REG["run_case"](work, book, key, case, tolerance)
            if key in ("Mx_positive", "Mx_negative") and row["has_ultimate"]:
                if row["terminal_kind"] != 1 or not .99 <= row["longitudinal_use"] <= 1. or row["hoop_use"] >= .99:
                    row["failures"].append("В конце изгибной ветви не подтверждён предел продольной арматуры.")
        except (OSError, ValueError, RuntimeError, struct.error) as error:
            row = dict(status="HarnessError", failures=[str(error)])
        summary["cases"][key] = dict(inputs=case, result=row)
        print(key, row["status"], row.get("lambda"), row["failures"], flush=True)
        SUITE["save"](work/"Results.json", summary)
    if source_sha != REG["digest"](book):
        raise RuntimeError("Исходная книга изменилась в ходе регрессии.")
    return all(not record["result"]["failures"] for record in summary["cases"].values())


if __name__ == "__main__":
    cases, tolerance = single_cases()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--book", required=True, type=Path)
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--case", nargs="+", choices=cases, default=list(cases))
    args = parser.parse_args()
    raise SystemExit(0 if run(args.book.resolve(strict=True), args.out.resolve(), args.case, cases, tolerance) else 1)
