"""Сравнивает равновесные истории Mx+T при делении шагов нагрузки около вершины на две и четыре части."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
COLD = run_path(str(HERE/"Test-CoupledASDMxTColdTurn.py"))
FIXTURES = COLD["FIXTURES"]
VARIANTS = ("Two", "Four")


def verify_case(work, case, reference, label, session):
    states, found, point, top, end, seconds = struct.unpack("<iii3d", (case/"WarmResult.bin").read_bytes())
    prefix, switched_at = struct.unpack("<id", (case/"ColdTransition.bin").read_bytes())
    closure = json.loads((session/"Probe.txt.ProcessClosure.json").read_bytes())
    if not closure["Passed"] or not closure["ChildHasExited"] or not 0 < switched_at < seconds <= 240:
        raise ValueError(f"{label}. Не подтверждены временной бюджет и завершение Excel.")
    audit = work/("Audit-"+label)
    audit.mkdir()
    geometry = reference/"Fixture"
    original = reference/"Original"
    proof = COLD["REPLAY"]["verify"](original, geometry, prefix, None, audit, case)
    peak = COLD["PEAK"]["audit"](original, geometry, case)
    if states != proof["verified_states"] or not top == proof["peak"]["lambda"] == peak["peak_lambda"]:
        raise ValueError(f"{label}. Число состояний или максимум расходятся с полями Excel.")
    if not (peak["left"] < top > peak["right"] and peak["compression_coordinate"]["advancing_at_peak"]):
        raise ValueError(f"{label}. Не подтверждены оба плеча максимума и активная координата сжатия.")
    terminal = proof["terminal"]
    if bool(found) != bool(terminal) or (found and (point != terminal["sensitivity"]["point"] or abs(end-terminal["factor"]) > 1.e-9)):
        raise ValueError(f"{label}. Материальный критерий Excel расходится с независимым расчётом.")
    _, local_error, cause = (case/"PeakCheck.txt").read_text("utf-16").strip().split("\t", 2)
    native_error = float(local_error.replace(",", "."))
    independent_error = max(row["systems"]["weak"]["lambda_error_bound_at_residual_norm"]
                            for row in peak["controls"]["compression"])
    if native_error <= 0 or independent_error <= 0:
        raise ValueError(f"{label}. Отсутствует оценка погрешности максимума.")
    (audit/"Verified.json").write_text(json.dumps(dict(path=proof, peak=peak), indent=2, allow_nan=False)+"\n", "utf-8")
    return dict(states=states, seconds=seconds, peak=top, excel_peak_error=native_error, independent_peak_error=independent_error,
                terminal_lambda=end if found else None, material_use=terminal["utilization"] if terminal else None, comment=cause)


def run(output, excel=None, completed=None, corrected=False):
    work = output.resolve()
    work.mkdir(exist_ok=False)
    reference = work/"Reference"
    with ZipFile(FIXTURES/"CoupledASDMxTPostPeakExcel_20261203.zip") as package:
        for prefix in ("Fixture/", "Original/"):
            COLD["extract"](package, reference, prefix)
    evidence = work/"Evidence"
    with ZipFile(FIXTURES/"CoupledASDMxTColdTurn_20261203.zip") as package:
        COLD["extract"](package, evidence, "TestComponents/")
    with ZipFile(FIXTURES/"CoupledASDMxTPeakRefinement_20261203.zip") as package:
        COLD["extract"](package, evidence)
    if corrected:
        corrected_data = work/"Corrected"
        with ZipFile(FIXTURES/"CoupledASDMxTResidualPeak_20261204.zip") as package:
            COLD["extract"](package, corrected_data)
    results = {}
    if completed:
        session = completed.resolve(strict=True)
        cases = (session/"Coarse", session)
    elif excel:
        if corrected:
            for file in (corrected_data/"Components").iterdir():
                (evidence/"TestComponents"/file.name).write_bytes(file.read_bytes())
            (evidence/"Four"/"TestModule.bas").write_bytes((corrected_data/"Components/modTestConcreteCapacityPaths.bas").read_bytes())
        else:
            component = "CCoupledASDGuidedContinuation.cls"
            (evidence/"TestComponents"/component).write_bytes((evidence/"Four"/component).read_bytes())
        session = COLD["run_excel"](work, excel.resolve(strict=True), evidence, reference, "Four")
        cases = (session/"Coarse", session)
    elif corrected:
        session = corrected_data/"Cold"
        cases = (session/"Coarse", session)
    else:
        session = evidence/"Four"
        cases = (evidence/"Two", session)
    for label, case in zip(VARIANTS, cases, strict=True):
        results[label] = verify_case(work, case, reference, label, session)
    accuracy, = struct.unpack("<d", (reference/"Original/LambdaAccuracy.bin").read_bytes())
    coarse, fine = (results[name] for name in VARIANTS)
    difference = abs(coarse["peak"]-fine["peak"])
    tolerance = accuracy*min(coarse["peak"], fine["peak"])
    estimates = {source: difference+coarse[source]+fine[source] for source in ("excel_peak_error", "independent_peak_error")}
    passed = all(row["terminal_lambda"] is not None for row in results.values()) and max(estimates.values()) <= tolerance
    result = dict(variants=results, difference=difference, tolerance=tolerance, estimates=estimates, passed=passed)
    (work/"Comparison.json").write_text(json.dumps(result, indent=2, allow_nan=False)+"\n", "utf-8")
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True, help="Новый каталог результатов.")
    source = parser.add_mutually_exclusive_group()
    source.add_argument("--excel", type=Path, help="Книга для дополнительного повтора от ненагруженного сечения в Excel.")
    source.add_argument("--completed", type=Path, help="Каталог завершённого опыта Excel с обеими историями.")
    parser.add_argument("--corrected", action="store_true", help="Проверить опыт с уменьшением невязки в вершине.")
    args = parser.parse_args()
    report = run(args.out, args.excel, args.completed, args.corrected)
    print(json.dumps(report, indent=2, ensure_ascii=False), flush=True)
    raise SystemExit(0 if report["passed"] else 1)
