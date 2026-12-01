"""Archive closed Gate1946 base directions. Run from the repository root."""
from pathlib import Path
import argparse
import inspect
import json
from runpy import run_path
import shutil
import sys
import zlib

REPO=Path.cwd()
HERE=REPO/"tmp/material-consistency"
OLD=run_path(str(HERE/"Archive-TestASDSpatialPeakCold.py"))
BASE,E=OLD["BASE"],OLD["EVIDENCE"]
NAME="BaseDirections1946"
DEST=OLD["DEST"].parent/NAME
ROOT=BASE/"Check1946ASDBaseDirections_20261201"
REF=BASE/"Probe1922ASDFusedDirections_20261130"
VERIFY=BASE/"Verify1923ASDFusedDirections_20261130"
PINS={"ValidatedPeakAndDispatch":"3551D7B625183D0C1656A535EAC833020B32E011E0243B385766CAF7FC5367E0",
      "FusedDirections":"B5670BCD5FCF28AEE68FF2BC8770A917ECC0C25A78954636E92EE23EC2EAD5F9"}
FIRST=next(iter(PINS))
EXPECTED="F27B95A31113A7E2DAC6E2B68AD3AD4E787445FD7CE276069F3CD588AD6961B2"
dig,read=OLD["digest"],OLD["load"]
def inventory():
    files=set();closures=[]
    report=ROOT/"BaseDirections1946.json"
    assert dig(report)==EXPECTED
    details=read(report)
    assert details["all_primary_inputs_selected_histories_and_operators_byte_equal"] and details["all_reference_statuses_and_limits_match"]
    assert details["book_sha256"]==dig(ROOT/OLD["FULL_BOOK"])
    closure=read(ROOT/"ProcessClosure.json")
    assert len(closure["Completed"])==9 and closure["AllOwnExcelAbsent"] and closure["Stage"]=="TERMINAL"
    for r in (ROOT,VERIFY):
        for p in r.rglob("*"):
            if p.is_file() and not {"Temp","__pycache__"}.intersection(p.relative_to(r).parts):files.add(p)
    for name,value in details["cases"].items():
        folder=ROOT/name;pri=BASE/value["previous_primary"]
        assert dig(folder/value["selected_history_relative"])==value["selected_history_sha256"]==dig(pri/"Native/MainCapacityHistory.bin")
        p=pri/"Native/ColdHistoryVerification.json"
        assert dig(p)==value["independent_proof_sha256"]
        files.update([p,pri/"ProcessClosure.json",pri/"Native/MainCapacityHistory.bin",pri/"Native/SourceOperators.csv"])
        files.update((pri/"Input").glob("*"))
        assert value["accepted_snapshots"]==len(list((folder/"Native").glob("MainCapacityHistory.bin.Accepted.*.bin")))
        closures.append(OLD["case_closure"](folder/"Native"))
    files.update([REF/"ProcessClosure.json",REF/"Plan.json",BASE/"FusedASDDirectionsResults_20261130.json",
        REPO/"docs/reports/Coupled6DBaseDirections1946_2026-12-01.json",HERE/"Test1946BaseDirections.py",
        HERE/"Archive-TestASDSpatialPeakCold.py",HERE/"Finish-TestASDFullQ225Anchor.py",HERE/"Select-TestASDReturnedBranch.py",
        HERE/"Select-TestASDBranchSnapshot.py"])
    assert len(closures)==9 and all(f.is_file() for f in files)
    return files,[ROOT.name,VERIFY.name,*[v["previous_primary"] for v in details["cases"].values()]],closures

def metrics():
    v=read(ROOT/"BaseDirections1946.json")
    return dict(cases=list(v["cases"]),total_accepted_field_snapshots=sum(x["accepted_snapshots"] for x in v["cases"].values()),
        selected_field_snapshots_and_primary_history_sha256_match=True,results_sha256=EXPECTED,
        primary_material_and_six_force_proofs=9,book_sha256=v["book_sha256"],batch_seconds=v["elapsed_batch_seconds"])

def main(phase):
    s=OLD.copy()
    s.update(DEST=DEST,FOLDER=NAME,PARENTS=PINS,evidence=inventory,check_cold=metrics)
    validate=inspect.getsource(OLD["validate"]).replace("    for name, entries in grouped.items():",
        '        assert f"{zlib.crc32(path.read_bytes()):08X}"==item["crc32"]\n    for name, entries in grouped.items():')
    exec(validate,s)
    code=inspect.getsource(OLD["main"]).replace('"FrozenGuideAndPeakSubdivision/Files.json"',repr(FIRST+"/Files.json"))
    code=code.replace('PARENTS["FrozenGuideAndPeakSubdivision"]',"PARENTS["+repr(FIRST)+"]")
    code=code.replace("cold_first_peak=result","base_directions=result")
    code=code.replace('    save(staging/"Verification.json",proof)',
        '    shutil.copyfile(builder_path,staging/"Reproduce.py")\n    proof["builder_sha256"]=digest(staging/"Reproduce.py")\n    save(staging/"Verification.json",proof)')
    code=code.replace('        test=validate(DEST,manifest)','        assert digest(DEST/"Reproduce.py")==load(DEST/"Verification.json")["builder_sha256"]\n        test=validate(DEST,manifest)')
    s.update(shutil=shutil,builder_path=Path(__file__).resolve())
    exec(code,s);s["main"](phase)

if __name__=="__main__":main(sys.argv[1])

