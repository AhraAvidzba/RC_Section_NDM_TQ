"""Подготавливает и проверяет отдельную Gate1944 с выбором координаты по действующим группам усилий."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import re
import shutil
from zipfile import ZipFile


ROOT=Path(__file__).resolve().parents[2]
HERE=Path(__file__).resolve().parent
COMMON=run_path(str(HERE/"Check-CoupledSpatialPeakControlCases.py"))
BASE,PARENT,BOOK,PARENT_SHA=[COMMON[k] for k in ("BASE","SOURCE","BOOK","BOOK_SHA")]
LAB=BASE/"Gate1944ASDPeakDispatch_20261201"
MODULE=Path("src/CCoupledDeformationContinuation.cls")
PIN="EEDFC40C2DDC9EECC67470210117FA44FCD6F5DBA4C1346ABA26AA1F0401A386"
digest,write=COMMON["digest"],COMMON["write"]


def source():
    assert digest(PARENT/BOOK)==PARENT_SHA and digest(PARENT/MODULE)==PIN
    text=(PARENT/MODULE).read_text("utf-8-sig")
    def replace_once(old,new):
        nonlocal text
        assert text.count(old)==1,old
        text=text.replace(old,new)
    replace_once("        mSpatialPeakAttempted = True\n", """        If UsesCombinedSpatialLoads() Then
            Dim installed As Boolean
            mSpatialPeakAttempted = True
""")
    replace_once("""        mPeakVerificationDetails = mPeakVerificationDetails & " | spatial anchor=" & CStr(left.historyIndex)
        VerifyPeak = VerifySpatialFirstPeak(history, left)
        Exit Function
""","""            mPeakVerificationDetails = mPeakVerificationDetails & " | spatial anchor=" & CStr(left.historyIndex)
            If VerifySpatialFirstPeak(history, left, installed) Then VerifyPeak = True: Exit Function
            If installed Or mSolver.WallTimeExpired Or mProbeCount + 4 > mProbeBudget Then Exit Function
            mSolver.DiscardStep
            If Not mSolver.ReplayAcceptedFields(history, middle.historyIndex) Then Exit Function
            mSpatialPeakAttempted = False
            mPeakVerificationDetails = mPeakVerificationDetails & " | Восстановлена исходная ветвь перед скалярной проверкой."
        End If
        mPeakVerificationDetails = mPeakVerificationDetails & " | Скалярная проверка исходных плеч."
""")
    replace_once("Private Function VerifySpatialFirstPeak(ByVal history As Collection, ByRef anchor As TBranchPoint) As Boolean",
        """Private Function UsesCombinedSpatialLoads() As Boolean
    Dim normalAction As Boolean, transverseAction As Boolean, i As Long
    For i = 1 To 3
        If mOffset(i) <> 0# Or mDirection(i) <> 0# Then normalAction = True
        If mOffset(i + 3) <> 0# Or mDirection(i + 3) <> 0# Then transverseAction = True
    Next i
    UsesCombinedSpatialLoads = normalAction And transverseAction
End Function

Private Function VerifySpatialFirstPeak(ByVal history As Collection, ByRef anchor As TBranchPoint, ByRef installed As Boolean) As Boolean""")
    replace_once("    Set mLimitTrace = trace\n    RetainVerifiedPeak anchor.historyIndex", """    installed = True
    Set mLimitTrace = trace
    RetainVerifiedPeak anchor.historyIndex""")
    return text


def cases():
    for case,archive in COMMON["cases"]():
        if case["folder"]!="TPositive":
            yield case,archive
    old=json.loads((PARENT/"Plan.json").read_bytes())["cases"]
    nmtq,=[c for c in old if c["folder"]=="NMTQFirstPeak"]
    yield nmtq,PARENT


def stage():
    text=source()
    text.encode("cp1251")
    LAB.mkdir(exist_ok=False)
    for folder in ("src","tests","Temp","Before","Native","docs/regression","workbook/output"):
        (LAB/folder).mkdir(parents=True)
    for path in (BOOK,"Before/RC_Section_NDM.xlsm","workbook/output/RC_Section_NDM.xlsm"):
        shutil.copyfile(PARENT/BOOK,LAB/path)
    shutil.copyfile(PARENT/MODULE,LAB/"Before"/MODULE.name)
    (LAB/MODULE).write_text(text,encoding="utf-8-sig",newline="\r\n")
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), LAB / 'Guard-IsolatedOffice.ps1')
    shutil.copyfile(PARENT / "Run-TestASDCleanParityCases.ps1", LAB / "Run-TestASDCleanParityCases.ps1")
    shutil.copytree(PARENT/"tools",LAB/"tools",ignore=shutil.ignore_patterns("__pycache__"))
    name="Compile-TestASDAutoRuntime.ps1"
    compiler=(PARENT/name).read_text("utf-8-sig")
    old="-ModuleNames @('CCoupledDeformationContinuation','CCoupledNewtonSolver')"
    assert compiler.count(old)==1
    (LAB/name).write_text(compiler.replace(old,"-ModuleNames @('CCoupledDeformationContinuation')"),encoding="utf-8-sig",newline="\r\n")
    for case,archive in cases():
        root=LAB/case["folder"]
        (root/"Native").mkdir(parents=True)
        shutil.copytree(archive/case["folder"]/"Input",root/"Input")
        for key,pin in case["inputs"].items():
            assert digest(root/"Input"/key)==pin
    write(LAB/"ParentCodeUpdate.json",{"WorkbookSHA256":PARENT_SHA})
    write(LAB/"Preparation.json",dict(parent_sha=PARENT_SHA,inputs={str(p.relative_to(LAB)):digest(p)
        for p in LAB.rglob("*") if p.is_file()}))


def verify():
    expected=source()
    proof=json.loads((LAB/"docs/regression/CodeUpdate.json").read_bytes())
    assert proof["Compiled"] and digest(LAB/BOOK)==proof["WorkbookSHA256"]
    assert json.loads((LAB/"CompileVariableOrderClosure.json").read_bytes())["State"]=="Absent"
    work=ROOT/"tmp/material-consistency"
    api,body,extract=run_path(str(work/"Inspect-TestResolutionVBA.py"))["TestHelpers"](ROOT)
    canonical=run_path(str(work/"Inspect-TestASDSourceMerge.py"))["TestCanonicalVBANumbers"]
    def modules(path):
        with ZipFile(path) as book:
            return extract(api["TestContainer"](book.read("xl/vbaProject.bin")))[1]
    parent,compiled=modules(PARENT/BOOK),modules(LAB/BOOK)
    assert set(parent)==set(compiled) and len(compiled)==282
    for name,value in compiled.items():
        if name==MODULE.stem:
            assert canonical(body(value,name)[0])==canonical(body(expected,name)[0])
        elif value!=parent[name]:
            assert value.lower()==parent[name].lower()
            assert re.findall(r'"(?:""|[^"])*"',value)==re.findall(r'"(?:""|[^"])*"',parent[name])
    write(LAB/"SourceProof.json",dict(parent_sha=PARENT_SHA,module=MODULE.stem,workbook_sha256=digest(LAB/BOOK),modules=len(compiled)))
    write(LAB/"Plan.json",dict(source_book_sha256=digest(LAB/BOOK),cases=[c for c,_ in cases()]))


def report():
    proof=json.loads((LAB/"SourceProof.json").read_bytes())
    closure=json.loads((LAB/"ProcessClosure.json").read_bytes())
    assert closure["Stage"]=="TERMINAL" and closure["AllOwnExcelAbsent"]
    parse=run_path(str(ROOT/"tmp/material-consistency/Finish-TestASDFullQ225Anchor.py"))["TestCapacity"]
    records={}
    for case,_ in cases():
        name=case["folder"]
        reference=PARENT if name=="NMTQFirstPeak" else BASE/"Check1932ASDSpatialPeakControlCases_20261201"
        data=parse(LAB,name)
        prior=parse(reference,name)
        output=(LAB/name/"Native/MainCapacity.txt").read_text("utf-8-sig")
        state=LAB/name/"Native/MainCapacityHistory.bin"
        refstate=reference/name/"Native/MainCapacityHistory.bin"
        vectors=LAB/name/"Native/MaterialLimit.bin"
        records[name]=dict(capacity=data,reference_root=reference.name,reference=prior,
            numeric_equal=data["values_except_elapsed"]==prior["values_except_elapsed"],
            reported_history_and_fields_bit_equal=digest(state)==digest(refstate),
            six_reported_loads_bit_equal=digest(vectors)==digest(reference/name/"Native/MaterialLimit.bin"),
            scalar="Скалярная проверка исходных плеч" in output,spatial="spatial anchor=" in output,
            fell_back="Восстановлена исходная ветвь перед скалярной проверкой" in output)
    write(ROOT/"docs/reports/Coupled6DPeakDispatch_2026-12-01.json",dict(proof=proof,closure=closure["Completed"],cases=records))


def secondary(run_report):
    """Повторяет архивный смешанный путь, где скалярная проверка не дала физического предела."""
    lab=BASE/"Check1944ASDPeakDispatchMixed100_20261201"
    archive=BASE/"Probe1927ASDFusedNMTQ100_20261130"
    case,=[c for c in json.loads((archive/"Plan.json").read_bytes())["cases"] if c["folder"]=="NMTQFirstPeak"]
    pinned=json.loads((LAB/"SourceProof.json").read_bytes())["workbook_sha256"]
    assert digest(LAB/BOOK)==pinned
    folder=case["folder"]
    if run_report:
        closure=json.loads((lab/"ProcessClosure.json").read_bytes())
        assert closure["Stage"]=="TERMINAL" and closure["AllOwnExcelAbsent"]
        parse=run_path(str(ROOT/"tmp/material-consistency/Finish-TestASDFullQ225Anchor.py"))["TestCapacity"]
        raw=(lab/folder/"Native/MainCapacity.txt").read_text("utf-8-sig")
        searched=dict(spatial="spatial anchor=" in raw,scalar="Скалярная проверка исходных плеч" in raw,
                      restored_before_scalar="Восстановлена исходная ветвь перед скалярной проверкой" in raw)
        write(ROOT/"docs/reports/Coupled6DPeakDispatchMixed100_2026-12-01.json",
              dict(compiled=pinned,original=archive.name,inputs=case["inputs"],original_result=parse(archive,folder),
                   result=parse(lab,folder),closure=closure["Completed"],observed=searched))
        return
    lab.mkdir(exist_ok=False)
    for sub in ("docs/regression","Temp",folder+"/Native"):
        (lab/sub).mkdir(parents=True)
    shutil.copyfile(LAB/BOOK,lab/BOOK)
    shutil.copytree(archive/folder/"Input",lab/folder/"Input")
    for name,pin in case["inputs"].items():
        assert digest(lab/folder/"Input"/name)==pin
    for name in ("Run-TestASDCleanParityCases.ps1","Guard-IsolatedOffice.ps1"):
        shutil.copyfile(LAB/name,lab/name)
    shutil.copytree(LAB/"tools",lab/"tools",ignore=shutil.ignore_patterns("__pycache__"))
    write(lab/"Plan.json",dict(source_book_sha256=pinned,cases=[case]))


if __name__=="__main__":
    arg=argparse.ArgumentParser(description=__doc__)
    arg.add_argument("phase",choices=["inspect","stage","verify","report","secondary","report-secondary"])
    args=arg.parse_args()
    if args.phase=="inspect":
        print(len(source().splitlines()),[c["folder"] for c,_ in cases()])
    elif args.phase in ("secondary","report-secondary"):
        secondary(args.phase=="report-secondary")
    else:
        {"stage":stage,"verify":verify,"report":report}[args.phase]()
