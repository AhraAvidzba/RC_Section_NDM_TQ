"""Подготавливает и проверяет отдельный холодный опыт пространственной проверки первого пика ASD."""
import argparse
import hashlib
import json
from pathlib import Path
import re
import shutil
import sys
from runpy import run_path
from zipfile import ZipFile


HERE=Path(__file__).resolve().parent
REPO=HERE.parents[1]
SCRATCH=Path("D:/CodexScratch/RC_Section_NDM_TQ")
PARENT=SCRATCH/"Gate1932ASDPeakLinearization_20261130"
LAB=SCRATCH/"Gate1941ASDSpatialPeakCold_20261201"
BOOK="docs/regression/Diagnostic.xlsm"
PINS={BOOK:"0BBDE87751F6D3ED7F2362874BAF93BDC707D0FD23A46DDB117948B36572BD2D",
      "src/CCoupledDeformationContinuation.cls":"971281833B0F2D528B7F2C010EFE6FB5AB7F0A6D6552786985CF83D28F5D6796",
      "src/CCoupledNewtonSolver.cls":"D55BA2C32030CF25C644B6433E91EA3EB333A3ECBDCC2252C2032C2536B26B82"}


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def dump(path,value):
    path.write_text(json.dumps(value,ensure_ascii=False,indent=2)+"\n",encoding="utf-8-sig")


def sources():
    assert all(digest(PARENT/k)==v for k,v in PINS.items())
    def once(text,a,b):
        assert text.count(a)==1,a
        return text.replace(a,b)
    name="src/CCoupledDeformationContinuation.cls"
    text=(PARENT/name).read_text("utf-8-sig")
    text=once(text,"Private mTestCapturePeak As Boolean,","Private mSpatialPeakAttempted As Boolean\nPrivate mTestCapturePeak As Boolean,")
    reset="    mHasPeak = False: mMaterialPoint = 0: mProbeCount = 0"
    text=once(text,reset,reset+": mSpatialPeakAttempted = False")
    selector="    If Not SelectPeakAnchor(history, left, middle) Then Exit Function"
    text=once(text,selector,selector+"""
    If keepRight And mSearchAccuracy.StopAfterFirstPeak And mSolver.HasPrincipalBoundaries And Not mUsesEnvelopeControl Then
        mSpatialPeakAttempted = True
        mPeakVerificationDetails = mPeakVerificationDetails & " | spatial anchor=" & CStr(left.historyIndex)
        VerifyPeak = VerifySpatialFirstPeak(history, left)
        Exit Function
    End If""")
    trigger="            If VerifyPeak(history, left, current, trial, reinforced) Then"
    text=once(text,trigger,trigger+"\n                If mFirstPeakDropReached Then Exit Sub")
    fail="                If Not mSolver.ReplayAcceptedFields(history, current.historyIndex) Then"
    text=once(text,fail,"""                If mSpatialPeakAttempted Then
                    StopSearch "Не подтверждены две пространственные проверки первого пика и спада."
                    Exit Sub
                End If
"""+fail)
    following="    followingUncertainty = GeomMax(current.uncertainty, LoadResolution(current.Lambda))"
    text=once(text,following,following+"""
    If mSpatialPeakAttempted And current.uncertainty > 0# Then followingUncertainty = current.uncertainty""")
    text=text.rstrip()+"\n\n"+(HERE/"SpatialPeakColdContinuation.cls.txt").read_text("utf-8-sig")
    solver="src/CCoupledNewtonSolver.cls"
    other=(PARENT/solver).read_text("utf-8-sig").rstrip()+"""

' ДЛЯ ТЕСТОВ. Единая проверка четырёх групп уравнений и всех трёх материальных станций.
Friend Function SpatialPeakStrictState(ByRef baseLoad() As Double, ByRef direction() As Double, ByVal factor As Double, _
        ByRef row() As Double, ByVal target As Double) As Boolean
    RequireCandidate
    Dim load(1 To 6) As Double, i As Long, value As Double, material As Double, steel As Double, critical As Long, kind As Long
    For i = 1 To 6: load(i) = baseLoad(i) + factor * direction(i): Next i
    For i = 1 To mGaugeStart - 1: value = value + row(i) * mCandidate(i): Next i
    TestSpatialMaterialUtilization material, steel, critical, kind
    SpatialPeakStrictState = EquilibriumNorm(load, mCandidate) <= 0.000001 And GaugesVerified(0.000001) And _
        Abs(value - target) * mReferenceModulus <= 0.000001 And material <= 1# And steel <= 1#
End Function
"""
    return {name:text,solver:other}


def stage(write):
    changed=sources()
    for text in changed.values():
        text.encode("cp1251")
    assert json.loads((PARENT/"ProcessClosure.json").read_bytes())["AllOwnExcelAbsent"]
    if not write:
        print({name:len(text.splitlines()) for name,text in changed.items()})
        return
    LAB.mkdir(exist_ok=False)
    for sub in ["src","tests","Temp","Before","Native","docs/regression","workbook/output"]:
        (LAB/sub).mkdir(parents=True)
    for name in [BOOK,"Before/RC_Section_NDM.xlsm","workbook/output/RC_Section_NDM.xlsm"]:
        shutil.copyfile(PARENT/BOOK,LAB/name)
    for name,text in changed.items():
        shutil.copyfile(PARENT/name,LAB/"Before"/Path(name).name)
        (LAB/name).write_text(text,encoding="utf-8-sig",newline="\r\n")
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), LAB / 'Guard-IsolatedOffice.ps1')
    shutil.copyfile(PARENT / "Run-TestASDCleanParityCases.ps1", LAB / "Run-TestASDCleanParityCases.ps1")
    shutil.copytree(PARENT/"tools",LAB/"tools",ignore=shutil.ignore_patterns("__pycache__"))
    plan=json.loads((PARENT/"Plan.json").read_bytes())
    records={c["folder"]:c for c in plan["cases"]}
    plan["cases"]=[records["NMTQFirstPeak"],records["NMTFull"]]
    plan["source_book_sha256"]=None
    for case in plan["cases"]:
        entry=case["folder"]
        (LAB/entry/"Native").mkdir(parents=True)
        shutil.copytree(PARENT/entry/"Input",LAB/entry/"Input")
        for name,value in case["inputs"].items():
            assert digest(LAB/entry/"Input"/name)==value
    dump(LAB/"PlanTemplate.json",plan)
    compiler=(PARENT/"Compile-TestASDAutoRuntime.ps1").read_text("utf-8-sig")
    compiler,n=re.subn(r"-ModuleNames @\([^\n]*?\)","-ModuleNames @('CCoupledDeformationContinuation','CCoupledNewtonSolver')",compiler)
    assert n==1
    (LAB/"Compile-TestASDAutoRuntime.ps1").write_text(compiler,encoding="utf-8-sig",newline="\r\n")
    dump(LAB/"ParentCodeUpdate.json",{"WorkbookSHA256":PINS[BOOK]})
    for file in [Path(__file__),HERE/"SpatialPeakColdContinuation.cls.txt"]:
        shutil.copyfile(file,LAB/"Before"/file.name)
    dump(LAB/"Preparation.json",dict(parent=PINS,inputs={p.relative_to(LAB).as_posix():digest(p)
         for p in LAB.rglob("*") if p.is_file()},full_solver_seconds=240,first_peak_solver_seconds=120,
         external_seeds=False,configuration_unchanged=True,active_case="linear ASD FirstPeak"))


def verify():
    proof=json.loads((LAB/"docs/regression/CodeUpdate.json").read_bytes())
    assert proof["Compiled"] and digest(LAB/BOOK)==proof["WorkbookSHA256"]
    assert json.loads((LAB/"CompileVariableOrderClosure.json").read_bytes())["State"]=="Absent"
    assert all(digest(PARENT/k)==v for k,v in PINS.items())
    helpers=REPO/"tmp/material-consistency"
    api,body,extract=run_path(str(helpers/"Inspect-TestResolutionVBA.py"))["TestHelpers"](REPO)
    canonical=run_path(str(helpers/"Inspect-TestASDSourceMerge.py"))["TestCanonicalVBANumbers"]
    def modules(path):
        with ZipFile(path) as book:
            return extract(api["TestContainer"](book.read("xl/vbaProject.bin")))[1]
    original,compiled=modules(PARENT/BOOK),modules(LAB/BOOK)
    assert set(original)==set(compiled) and len(compiled)==282
    expected={Path(k).stem:v for k,v in sources().items()}
    for name,value in compiled.items():
        if name in expected:
            assert canonical(body(value,name)[0])==canonical(body(expected[name],name)[0]),name
        elif original[name]!=value:
            assert original[name].lower()==value.lower(),name
            assert re.findall(r'"(?:""|[^"])*"',original[name])==re.findall(r'"(?:""|[^"])*"',value),name
    dump(LAB/"SourceProof.json",dict(saved_book_sha256=proof["WorkbookSHA256"],actual_components=len(compiled),
         changed_components=sorted(expected),original_parent_sha256=digest(PARENT/BOOK)))
    plan=json.loads((LAB/"PlanTemplate.json").read_bytes())
    plan["source_book_sha256"]=proof["WorkbookSHA256"]
    dump(LAB/"Plan.json",plan)
    print(proof["WorkbookSHA256"])


def report():
    closure=json.loads((LAB/"ProcessClosure.json").read_bytes())
    assert closure["AllOwnExcelAbsent"] and closure["Stage"]=="TERMINAL"
    parse=run_path(str(REPO/"tmp/material-consistency/Finish-TestASDFullQ225Anchor.py"))["TestCapacity"]
    data={}
    for name in ["NMTQFirstPeak","NMTFull"]:
        root=LAB/name/"Native"
        s=(root/"MainCapacity.txt").read_text("utf-8-sig")
        details=next(line for line in s.splitlines() if line.startswith("Details="))
        captured=parse(LAB,name)
        base=parse(PARENT,name)
        data[name]=dict(outcome=s.splitlines()[0],comment=s.splitlines()[1],capacity=captured,
              numerical_parity_with_1932=(captured["values_except_elapsed"]==base["values_except_elapsed"]),
              spatial_trace=details.split(" | spatial anchor=",1)[-1] if " | spatial anchor=" in details else None,
              frozen_capture_sha=digest(root/"MainCapacityHistory.bin") if (root/"MainCapacityHistory.bin").exists() else None)
    dump(REPO/"docs/reports/Coupled6DSpatialPeakCold_2026-12-01.json",dict(
          code=digest(LAB/BOOK),closure=closure["Completed"],cases=data,dense_boundary_verified=False))
    print({k:v["outcome"] for k,v in data.items()})


def extract_spatial():
    sys.path.insert(0,str(SCRATCH/"CoupledEvidencePython"))
    import numpy as np
    work=REPO/"tmp/material-consistency"
    read=run_path(str(work/"TestFixedProjectionVBA.py"))["TestReadPacket"]
    directory=LAB/"NMTQFirstPeak/Native"
    raw=read(directory/"ArcControllerCapture.bin",b"NDMARCCTRL000001")
    assert len(raw)==1+7*int(raw[0][0])
    blob,passes={}, {0:[],1:[],2:[]}
    for pos in range(1,len(raw),7):
        packet,row,field,matrix,residual,info,prefix=raw[pos:pos+7]
        if int(packet[1])!=51:
            continue
        axis=int(packet[2])
        prefix=prefix.reshape(-1,60)
        name=f"r{axis}_p{int(packet[3]):03d}"
        norm=residual.copy()
        norm[56:60]*=30000.
        matrix=matrix.reshape(61,61,order="F")
        matrix[56:60]*=30000.
        unit=np.zeros(61)
        unit[-1]=1.
        adjoint=np.linalg.solve(matrix.T,unit)
        radius=float(abs(adjoint).sum()*max(1.e-6,max(abs(norm)))+2.e-12*(1+abs(packet[4])))
        assert np.isclose(radius,packet[5],rtol=1.e-6,atol=1.e-12)
        blob.update({name+"_field":field,name+"_prefix":prefix,name+"_resultants":packet[9:15],
                     name+"_projection":row,name+"_info":info,name+"_scaled_residual":norm})
        passes[axis].append(dict(name=name,prefix_count=len(prefix),lambda_value=float(packet[4]),
             load_uncertainty=radius,tensor_distance=float(packet[6]),tensor_advance=float(packet[7]),
             strict_augmented_residual_MPa=float(max(abs(norm))),ds_requested=float(packet[8])))
    summaries=[]
    for axis in (1,2):
        states=passes[0]+passes[axis]
        positions=np.cumsum([v["tensor_distance"] for v in states])
        for i,s in enumerate(states):
            s["arc_length_from_anchor"]=float(positions[i])
        summary=dict(resolution=axis,accepted_states=len(states),peak=None)
        for i in range(1,len(states)-1):
            left,peak,right=states[i-1:i+2]
            low=peak["lambda_value"]-peak["load_uncertainty"]
            if low <= max(s["lambda_value"]+s["load_uncertainty"] for s in (left,right)):
                continue
            end=states[-1]
            summary["peak"]=dict(index=i,lambda_value=peak["lambda_value"],coordinate=positions[i],
                uncertainty=peak["load_uncertainty"],archived_name=peak["name"],
                arc_bracket=list(positions[[i-1,i+1]]),end_lambda=end["lambda_value"],
                conservative_drop=1.-(end["lambda_value"]+end["load_uncertainty"])/low)
            break
        summaries.append(summary)
    overlap=None
    if all(s["peak"] for s in summaries):
        ranges=[s["peak"]["arc_bracket"] for s in summaries]
        overlap=min(t[1] for t in ranges)-max(t[0] for t in ranges)
    path=REPO/"docs/reports/Coupled6DSpatialPeakColdFields_2026-12-01.json"
    dump(path,dict(summary=summaries,arc_bracket_signed_overlap=overlap,records=passes,
          matched_current_control_uncertainty=True,source_capture_sha=digest(directory/"ArcControllerCapture.bin")))
    np.savez_compressed(path.with_suffix(".npz"),**blob)
    print(summaries)


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("phase",choices=["inspect","stage","verify","report","fields"])
    args=parser.parse_args()
    if args.phase in ("inspect","stage"):
        stage(args.phase=="stage")
    else:
        {"verify":verify,"report":report,"fields":extract_spatial}[args.phase]()
