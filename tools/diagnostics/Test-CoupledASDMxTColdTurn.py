"""Воспроизводит холодный исследовательский расчёт Mx+T в Excel и проверяет сохранённые ветви в OpenSees."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[2]
FIXTURES = ROOT/"tests/fixtures"
REG = run_path(str(ROOT/"tools/diagnostics/Run-CoupledCapacityRegression.py"))
REPLAY = run_path(str(ROOT/"tools/diagnostics/Test-CoupledASDPostPeakHistory.py"))
PEAK = run_path(str(ROOT/"tools/diagnostics/Test-CoupledASDPeakEquations.py"))


def extract(package, work, prefix=""):
    checksums = json.loads(package.read("Checksums.json"))
    for name, checksum in checksums.items():
        if not name.startswith(prefix):
            continue
        data = package.read(name)
        destination = (work/name).resolve()
        if not destination.is_relative_to(work) or hashlib.sha256(data).hexdigest() != checksum:
            raise ValueError(f"Повреждён файл контрольного опыта {name}.")
        destination.parent.mkdir(exist_ok=True, parents=True)
        destination.write_bytes(data)


def run_excel(work, book, evidence, reference, resolution, mask=10):
    private = work/"Components"
    private.mkdir()
    components = {}
    with ZipFile(FIXTURES/"CoupledASDGuidedCapacityResults_20261203.zip") as package:
        receipt = json.loads(package.read("Package.json"))
        digest = REG["digest"](book)
        if digest == receipt["base_sha256"]:
            for name, checksum in receipt["source_sha256"].items():
                data = package.read("Components/"+name+".cls")
                if hashlib.sha256(data).hexdigest() != checksum:
                    raise ValueError(f"Контрольная сумма класса {name} не совпала.")
                path = private/(name+".cls")
                path.write_bytes(data)
                components[name] = path
        elif digest != receipt["candidate_sha256"]:
            raise ValueError("Для точного повтора требуется сборка, указанная в протоколе, или её исходная книга.")
    for file in sorted((evidence/"TestComponents").iterdir()):
        destination = private/file.name
        destination.write_bytes(file.read_bytes())
        if destination.name not in REG["MODULES"]:
            components[destination.stem] = destination
    (private/"modTestConcreteCapacityPaths.bas").write_bytes((evidence/resolution/"TestModule.bas").read_bytes())
    compiled = REG["prepare"](work,book,test_modules_dir=private,extra_components=tuple(components.values()))
    case = work/f"full-{mask:02d}"
    case.mkdir()
    for name in ("Input.bin","Limits.bin","LambdaAccuracy.bin","ReferenceSteel.bin"):
        (case/name).write_bytes((reference/"Original"/name).read_bytes())
    (case/"TestColdTurn.flag").touch()
    REG["run_ps"](work/"tools/build_workbook/Run-Audit03Watchdog.ps1",
                  ["-SourceWorkbook",compiled,"-ReportPath",case.name+"/Probe.txt",
                   "-Macro","modTestComponentLoadPaths.TestRunComponentCapacityPath","-MacroArgument1",case,"-TimeoutSeconds",285],
                  work,case/"Run.log")
    closure = json.loads((case/"Probe.txt.ProcessClosure.json").read_bytes())
    if not closure["Passed"] or not closure["ChildHasExited"]:
        raise ValueError("Выход испытательной книги не подтверждён.")
    return case


def audit(work, case, reference, resolution):
    original,fixture = reference/"Original",reference/"Fixture"
    if resolution == "Refined":
        prefix = 67
    else:
        prefix, switch_seconds = struct.unpack("<id",(case/"ColdTransition.bin").read_bytes())
        states, found, point, top, end, seconds = struct.unpack("<iii3d",(case/"WarmResult.bin").read_bytes())
        if prefix != 67 or not 0 < switch_seconds < seconds <= 240 or found != -1 or point <= 0:
            raise ValueError("Автоматический переход или достижение материального ограничения не подтверждены.")
    output = work/("Audit-"+resolution)
    output.mkdir()
    proof = REPLAY["verify"](original,fixture,prefix,None,output,case)
    peak = PEAK["audit"](original,fixture,case)
    if proof["terminal"] is None or peak["peak_lambda"] != proof["peak"]["lambda"]:
        raise ValueError("Вершина и материальное окончание не согласованы с полной историей.")
    if resolution != "Refined" and (states != proof["verified_states"] or abs(top-peak["peak_lambda"]) > 1.e-9
                                    or abs(end-proof["terminal"]["factor"]) > 1.e-9):
        raise ValueError("Записанные итоги Excel не воспроизвелись по его полям.")
    if not peak["compression_coordinate"]["advancing_at_peak"]:
        raise ValueError("В вершине выбранная материальная координата перестала развиваться.")
    summary = dict(verified_states=proof["verified_states"], factor=peak["peak_lambda"],
                   terminal_factor=proof["terminal"]["factor"], compression_use=proof["terminal"]["utilization"],
                   point_error=max(row["systems"]["weak"]["lambda_error_bound_at_residual_norm"]
                                   for row in peak["controls"]["compression"]))
    (output/"Replay.json").write_text(json.dumps(dict(path=proof,peak=peak,summary=summary),indent=2,allow_nan=False)+"\n","utf-8")
    return summary


if __name__ == "__main__":
    args = argparse.ArgumentParser(description=__doc__)
    args.add_argument("--out",type=Path,required=True,help="Новый каталог контрольного запуска.")
    args.add_argument("--excel",type=Path,help="Точная книга-кандидат или ревизия, из которой она собрана.")
    args.add_argument("--step",choices=("Whole","Half","Quarter"),default="Whole",help="Начальный размер шага для нового запуска Excel.")
    params = args.parse_args()
    work = params.out.resolve()
    work.mkdir(exist_ok=False)
    reference = work/"Reference"
    with ZipFile(FIXTURES/"CoupledASDMxTPostPeakExcel_20261203.zip") as package:
        for prefix in ("Fixture/","Original/"):
            extract(package,reference,prefix)
    evidence = work/"Evidence"
    with ZipFile(FIXTURES/"CoupledASDMxTColdTurn_20261203.zip") as package:
        extract(package,evidence)
    actual = {}
    for variant in ("Whole","Half","Quarter","Refined"):
        case = evidence/variant
        if params.excel and variant == params.step:
            case = run_excel(work,params.excel.resolve(strict=True),evidence,reference,variant)
        actual[variant] = audit(work,case,reference,variant)
    refined = actual["Refined"]
    checks = {}
    for variant in ("Whole","Half","Quarter"):
        baseline = actual[variant]
        checks[variant] = (abs(baseline["factor"]-refined["factor"])+baseline["point_error"]+refined["point_error"])
    accuracy, = struct.unpack("<d",(reference/"Original/LambdaAccuracy.bin").read_bytes())
    allowed = accuracy*min(row["factor"] for row in actual.values())
    within = {name:bool(value <= allowed) for name,value in checks.items()}
    report = dict(results=actual,paired_estimates=checks,allowed=allowed,within_tolerance=within,
                  all_peak_comparisons_passed=all(within.values()))
    (work/"Comparison.json").write_text(json.dumps(report,indent=2,allow_nan=False)+"\n","utf-8")
    print(json.dumps(report,indent=2,allow_nan=False),flush=True)
