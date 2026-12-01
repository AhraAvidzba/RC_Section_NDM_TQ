"""Подготавливает изолированные повторения трёх архивных контрольных путей на сохранённой книге Gate1941."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import shutil


ROOT = Path(__file__).resolve().parents[2]
BASE = Path("D:/CodexScratch/RC_Section_NDM_TQ")
SOURCE = BASE / "Gate1941ASDSpatialPeakCold_20261201"
LAB = BASE / "Check1941ASDSpatialPeakControlCases_20261201"
BOOK = Path("docs/regression/Diagnostic.xlsm")
BOOK_SHA = "C3035BF083DA9ADBA547770D782D5D23ACEBEA3E4754209B462B751BC66B835F"
CASES = {
    "Qx225FirstPeak": "Probe1698ASDFixedFirstPeak_20261129",
    "QyFirstPeak225": "Gate1900ASDBoundedPeakCompletion_20261130",
    "TPositive": "Gate1930ASDNativeSafeMerge_20261130",
}


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def write(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2)+"\n", encoding="utf-8-sig")


def cases():
    assert digest(SOURCE / BOOK) == BOOK_SHA
    for folder, archive in CASES.items():
        archived = BASE / archive
        plan = json.loads((archived / "Plan.json").read_bytes())
        case, = [c for c in plan["cases"] if c["folder"] == folder]
        pins = {f.name: digest(f) for f in (archived / folder / "Input").iterdir() if f.is_file()}
        assert all(pins[k] == v for k,v in case["inputs"].items())
        yield dict(case, inputs=pins, maximum_seconds=120 if folder == "TPositive" else 145), archived


def stage(baseline=False):
    settings = [(case,archive) for case,archive in cases() if not baseline or case["folder"]!="TPositive"]
    lab = BASE / "Check1932ASDSpatialPeakControlCases_20261201" if baseline else LAB
    workbook = BASE / "Gate1932ASDPeakLinearization_20261130" / BOOK if baseline else SOURCE / BOOK
    expected = "0BBDE87751F6D3ED7F2362874BAF93BDC707D0FD23A46DDB117948B36572BD2D" if baseline else BOOK_SHA
    assert digest(workbook)==expected
    lab.mkdir(exist_ok=False)
    for directory in ("docs/regression", "Temp"):
        (lab / directory).mkdir(parents=True)
    shutil.copyfile(workbook, lab / BOOK)
    for name in ("Run-TestASDCleanParityCases.ps1", "Guard-IsolatedOffice.ps1"):
        shutil.copyfile(SOURCE / name, lab / name)
    shutil.copytree(SOURCE / "tools", lab / "tools", ignore=shutil.ignore_patterns("__pycache__"))
    for case, archived in settings:
        root = lab / case["folder"]
        (root / "Native").mkdir(parents=True)
        shutil.copytree(archived / case["folder"] / "Input", root / "Input")
    write(lab / "Plan.json", dict(source_book_sha256=expected, cases=[c for c,_ in settings]))


def report():
    result = json.loads((LAB / "ProcessClosure.json").read_bytes())
    assert result["AllOwnExcelAbsent"] and result["Stage"] == "TERMINAL"
    parse = run_path(str(ROOT / "tmp/material-consistency/Finish-TestASDFullQ225Anchor.py"))["TestCapacity"]
    cases_by_name = {r["Case"]:r for r in result["Completed"]}
    table = {}
    for case, archived in cases():
        folder = case["folder"]
        if folder not in cases_by_name:
            continue
        a = parse(archived, folder)
        finished = (LAB / folder / "Native/MainCapacity.bin").is_file()
        b = parse(LAB, folder) if finished else None
        table[folder] = dict(archive=archived.name, macro=case["macro"], inputs=case["inputs"],
            whole_search_first_peak=(folder!="TPositive"), watchdog_s=case["maximum_seconds"],
            closure=cases_by_name[folder], historical=a, now=b,
            relative_lambda_change=(b["lambda_capacity"]/a["lambda_capacity"]-1 if b and b["has_ultimate"] else None))
        baseline=BASE/"Check1932ASDSpatialPeakControlCases_20261201"
        if (baseline/"ProcessClosure.json").is_file() and (baseline/folder/"Native/MainCapacity.bin").is_file():
            groups=json.loads((baseline/"ProcessClosure.json").read_bytes())
            assert groups["AllOwnExcelAbsent"] and groups["Stage"]=="TERMINAL"
            direct=parse(baseline,folder)
            table[folder]["parent_1932"]=direct
            table[folder]["parent_closure"]=next(c for c in groups["Completed"] if c["Case"]==folder)
    write(ROOT / "docs/reports/Coupled6DSpatialPeakControlCases_2026-12-01.json",
          dict(workbook_sha256=BOOK_SHA, cases=table))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("phase", choices=["stage","baseline","report","inspect"])
    args = parser.parse_args()
    if args.phase in ("stage","baseline"):
        stage(args.phase=="baseline")
    elif args.phase == "report":
        report()
    else:
        print([(c["folder"],c["macro"],len(c["inputs"])) for c,_ in cases()])
