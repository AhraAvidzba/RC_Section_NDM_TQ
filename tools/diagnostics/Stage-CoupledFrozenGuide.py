"""ДЛЯ ТЕСТОВ. Формирует отдельную книгу с направляющими и исходными полями 12+2."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import struct
import subprocess
import sys
import time
from runpy import run_path


HERE = Path(__file__).resolve().parent
REPO = HERE.parents[1]
SCRATCH = Path("D:/CodexScratch/RC_Section_NDM_TQ")
PARENT = SCRATCH/"Gate1932ASDPeakLinearization_20261130"
LAB = SCRATCH/"Gate1939ASDFrozenGuide_20261201"
BOOK = "docs/regression/Diagnostic.xlsm"
PINS = {BOOK:"0BBDE87751F6D3ED7F2362874BAF93BDC707D0FD23A46DDB117948B36572BD2D",
        "src/CCoupledNewtonSolver.cls":"D55BA2C32030CF25C644B6433E91EA3EB333A3ECBDCC2252C2032C2536B26B82",
        "tests/modTestSelectableMaterialCore.bas":"BC6BFB4E85810D01DA793C001BFDA1B933E10669347C34D5787C78D770DE32D6"}


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def dump(path, values):
    path.write_text(json.dumps(values, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")


def replacement():
    test = (PARENT/"tests/modTestSelectableMaterialCore.bas").read_text("utf-8-sig")
    begin = test.index("    solved = solver.TryDeformationStep(offset, direction, projection, task(1)")
    end = test.index("    elapsed = TestElapsedSeconds(started)",begin)
    test = test[:begin] + """    Dim frozenBudget As New CCoupledWallBudget, frozenCalls As Long, frozenTrace As String
    frozenBudget.Initialize 110#
    solver.SetWallBudget frozenBudget
    solved = solver.TryFrozenHistoryGuide(offset, direction, projection, task(1), previous, factors(count - 1), _
        factors(count), 100#, header(7), header(8), CLng(task(4)), 30, frozenCalls, factor, frozenTrace)
    TestSaveFrozenText folder & "\\Native\\FrozenGuideTrace.txt", "calls=" & CStr(frozenCalls) & "; " & frozenTrace
""" + test[end:]
    generic = "valid = valid And actualAdvance > 0# And distance <= 3# * actualAdvance And materialUse <= 1#"
    assert test.count(generic) == 1
    test = test.replace(generic, "valid = valid And actualAdvance > 0# And coordinateError * 30000# <= 0.000001 And materialUse <= 1#")
    solver = (PARENT/"src/CCoupledNewtonSolver.cls").read_text("utf-8-sig")
    extra = (HERE/"FrozenGuideSolver.cls.txt").read_text("utf-8-sig")
    assert "AcceptStep" not in extra and "FrozenGuideSolver" not in solver
    return {"src/CCoupledNewtonSolver.cls":solver.rstrip()+"\n\n"+extra,
            "tests/modTestSelectableMaterialCore.bas":test}


def stage(write):
    sys.path.insert(0,str(SCRATCH/"CoupledEvidencePython"))
    import numpy as np
    assert all(digest(PARENT/k)==v for k,v in PINS.items())
    assert json.loads((PARENT/"ProcessClosure.json").read_bytes())["AllOwnExcelAbsent"]
    tool = run_path(str(REPO/"tmp/material-consistency/TestFixedProjectionVBA.py"))
    read, pack = tool["TestReadPacket"], tool["TestPack"]
    native = PARENT/"NMTQFirstPeak/Native"
    packet = read(native/"MainCapacityHistory.bin", b"NDMMAINHIST00003")
    source = SCRATCH/"Solve1934ASDStrictPeakNative_20261130/Native"
    with np.load(source/"PeakSnapshots.npz", allow_pickle=False) as data:
        np.testing.assert_array_equal(np.array(packet[5:28:2]),data["case01_prefix"].reshape(-1,60))
        projection, goal = data["case03_projection"], float(data["case03_info"][8])
        assert data["case03_info"][7]==0.
    history = list(packet[:3])+[[14]]+list(packet[4:28])
    with np.load(source/"Solutions.npz", allow_pickle=False) as data:
        for i in [1,2]:
            history.extend([[1,float(data[f"point{i:02d}_lambda"][0])],data[f"point{i:02d}_field"]])
    previous, current = history[-3],history[-1]
    coord, old_coord = [sum(map(float,projection*s)) for s in [current,previous]]
    task = [goal,history[-2][1],1.,30.,coord,old_coord,goal-coord,3.]
    selected = pack(b"NDMMAINHIST00003",history)
    assert hashlib.sha256(selected).hexdigest()=="17663fd8e4c5b252f12b6103d63dc4b2b698780d0569355f2838df15d6cacdbd"
    data = {"SelectedHistory.bin":selected, "ExactArcTask.bin":pack(b"NDMEXACTTASK0001",
                                                                      [task,projection,current,current,previous])}
    components = replacement()
    proof = dict(parent=PINS, history_sha256=hashlib.sha256(selected).hexdigest(),
                 no_future_field_or_lambda=True, expected_strict_MPa=1.e-6, frozen_prefix=14,
                 guide_budget=30, solver_time_limit_s=110, harness_limit_s=125,
                 reference_archive={p.name:digest(p) for p in (REPO/"docs/reports").glob("Coupled6DFrozenContinuationPart4_2026-12-01.*")})
    if not write:
        print(json.dumps(proof))
        return
    LAB.mkdir(exist_ok=False)
    for sub in ["src","tests","Temp","Before","Native","docs/regression","workbook/output","Exact/Native"]:
        (LAB/sub).mkdir(parents=True)
    dump(LAB/"Before/Manifest.json",proof)
    for rel in PINS:
        dest=LAB/"Before"/Path(rel).name
        shutil.copyfile(PARENT/rel,dest)
    for rel in [BOOK,"workbook/output/RC_Section_NDM.xlsm"]:
        shutil.copyfile(PARENT/BOOK,LAB/rel)
    shutil.copytree(PARENT/"tools",LAB/"tools",ignore=shutil.ignore_patterns("__pycache__"))
    shutil.copytree(PARENT/"NMTQFirstPeak/Input",LAB/"Exact/Input")
    for name,payload in data.items():
        (LAB/"Exact/Input"/name).write_bytes(payload)
    for rel,value in components.items():
        value.encode("cp1251")
        (LAB/rel).write_text(value,encoding="utf-8-sig",newline="\r\n")
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), LAB / 'Guard-IsolatedOffice.ps1')
    shutil.copyfile(PARENT / "Run-TestASDCleanParityCases.ps1", LAB / "Run-TestASDCleanParityCases.ps1")
    compiler=(PARENT/"Compile-TestASDAutoRuntime.ps1").read_text("utf-8-sig")
    compiler,n=re.subn(r"-ModuleNames @\([^\n]*?\)","-ModuleNames @('CCoupledNewtonSolver','modTestSelectableMaterialCore')",compiler)
    assert n==1
    (LAB/"Compile-TestASDAutoRuntime.ps1").write_text(compiler,encoding="utf-8-sig",newline="\r\n")
    dump(LAB/"ParentCodeUpdate.json",{"WorkbookSHA256":PINS[BOOK]})
    for path in [Path(__file__),HERE/"FrozenGuideSolver.cls.txt"]:
        shutil.copyfile(path,LAB/"Before"/path.name)
    dump(LAB/"Preparation.json",dict(inputs={p.relative_to(LAB).as_posix():digest(p)
                                              for p in LAB.rglob("*") if p.is_file()},**proof))
    print(LAB)


def cold_stage():
    cold=LAB/"ColdExperiment"
    assert "solved=True; valid=True" in (LAB/"Exact/Native/ExactArcResult.txt").read_text("utf-8-sig")
    assert json.loads((LAB/"ProcessClosure.json").read_bytes())["AllOwnExcelAbsent"]
    compiled=json.loads((LAB/"docs/regression/CodeUpdate.json").read_bytes())
    assert compiled["Compiled"] and digest(LAB/BOOK)==compiled["WorkbookSHA256"]
    rel="src/CCoupledDeformationContinuation.cls"
    assert digest(PARENT/rel)=="971281833B0F2D528B7F2C010EFE6FB5AB7F0A6D6552786985CF83D28F5D6796"
    text=(PARENT/rel).read_text("utf-8-sig")
    def once(a,b):
        nonlocal text
        assert text.count(a)==1, a
        text=text.replace(a,b)
    once("Private mTestCapturePeak As Boolean,", "Private mFrozenShoulderTrace As String\nPrivate mTestCapturePeak As Boolean,")
    anchor="    samples(0) = left: previousLambda = left.Lambda"
    once(anchor,anchor+"""
    Dim guidePrevious() As Double, guidePreviousLambda As Double, guideFrom As CCoupledLoadTrace
    Dim guideAvailable As Boolean, guideFraction As Double, guideCalls As Long, guideTrace As String, guideCap As Long
    Dim guideEnabled As Boolean: guideEnabled = keepRight And Not mUsesEnvelopeControl And mSolver.HasPrincipalBoundaries
    If guideEnabled Then
        probeToleranceScale = GeomMin(probeToleranceScale, GeomMin(0.0000001 / mAbsTol, 0.00000001 / mRelTol))
        Set guideFrom = sourceTrace
        If guideFrom Is Nothing Then Set guideFrom = mTrace
        If left.historyIndex > 1 And Not guideFrom Is Nothing Then
            guidePrevious = history.Item(left.historyIndex - 1)
            guideFrom.ReadPoint left.historyIndex - 1, guideFraction, guidePreviousLambda
            guideAvailable = True
        End If
        mFrozenShoulderTrace = mFrozenShoulderTrace & " | strict replay prefix " & CStr(left.historyIndex)
    End If""")
    anchor="            If Not ProbeShoulderWithPrediction(history, left, middle, right, point, previousLambda, keepRight, probeToleranceScale) Then Exit Function"
    once(anchor,"""            If Not ProbeShoulderWithPrediction(history, left, middle, right, point, previousLambda, keepRight, probeToleranceScale) Then
                If Not guideEnabled Or Not guideAvailable Then Exit Function
                guideCap = CLng(GeomMin(30, mProbeBudget - mProbeCount))
                If guideCap < 3 Or mSolver.WallTimeExpired Then Exit Function
                guideCalls = 0: guideTrace = vbNullString: point.coordinate = start + (finish - start) * i / divisions
                mSolver.DiscardStep
                Dim guideSolved As Boolean
                guideSolved = mSolver.TryFrozenHistoryGuide(mOffset, mDirection, mProjection, point.coordinate, _
                    guidePrevious, guidePreviousLambda, previousLambda, mMaximumLambda, mAbsTol, mRelTol, mMaxIterations, _
                    guideCap, guideCalls, point.Lambda, guideTrace)
                mProbeCount = mProbeCount + guideCalls: mShoulderProbes = mShoulderProbes + guideCalls
                mFrozenShoulderTrace = mFrozenShoulderTrace & " | fallback " & CStr(guideSolved) & " " & guideTrace
                If Not guideSolved Then Exit Function
            End If""")
    anchor="            mSolver.AcceptStep\n            index = index + 1"
    once(anchor,"""            If guideEnabled Then
                mSolver.CopyAccepted guidePrevious
                guidePreviousLambda = previousLambda: guideAvailable = True
                mFrozenShoulderTrace = mFrozenShoulderTrace & " | accepted goal " & CStr(point.coordinate) & " lambda " & CStr(point.Lambda)
            End If
"""+anchor)
    anchor="    If Len(mPeakVerificationDetails) > 0 Then details = details"
    once(anchor,'    If Len(mFrozenShoulderTrace) > 0 Then details = details & " | Frozen guide:" & mFrozenShoulderTrace\n'+anchor)
    text.encode("cp1251")
    cold.mkdir(exist_ok=False)
    for sub in ["src","tests","Temp","Before","Native","docs/regression","workbook/output","NMTQFirstPeak/Native"]:
        (cold/sub).mkdir(parents=True)
    for path in [BOOK,"Before/RC_Section_NDM.xlsm","workbook/output/RC_Section_NDM.xlsm"]:
        shutil.copyfile(LAB/BOOK,cold/path)
    shutil.copyfile(PARENT/rel,cold/"Before/CCoupledDeformationContinuation.cls")
    shutil.copytree(LAB/"tools",cold/"tools")
    shutil.copytree(PARENT/"NMTQFirstPeak/Input",cold/"NMTQFirstPeak/Input")
    for name in ["Guard-IsolatedOffice.ps1","Run-TestASDCleanParityCases.ps1"]:
        shutil.copyfile(LAB/name,cold/name)
    (cold/rel).write_text(text,encoding="utf-8-sig",newline="\r\n")
    compiler=(LAB/"Compile-TestASDAutoRuntime.ps1").read_text("utf-8-sig")
    compiler,n=re.subn(r"-ModuleNames @\([^\n]*?\)","-ModuleNames @('CCoupledDeformationContinuation')",compiler)
    assert n==1
    (cold/"Compile-TestASDAutoRuntime.ps1").write_text(compiler,encoding="utf-8-sig",newline="\r\n")
    dump(cold/"ParentCodeUpdate.json",{"WorkbookSHA256":compiled["WorkbookSHA256"]})
    dump(cold/"Preparation.json",dict(inputs={p.relative_to(cold).as_posix():digest(p)
                                              for p in cold.rglob("*") if p.is_file()},
         first_peak_limit_s=120,only_private_cold_case=True,force_tolerance_cap=True))


def verify(root):
    compiled=json.loads((root/"docs/regression/CodeUpdate.json").read_text("utf-8-sig"))
    assert compiled["Compiled"] and digest(root/BOOK)==compiled["WorkbookSHA256"]
    assert json.loads((root/"CompileVariableOrderClosure.json").read_bytes())["State"]=="Absent"
    assert all(digest(PARENT/k)==v for k,v in PINS.items())
    case,macro,seconds=("Exact","TestRunExactArcTask",125) if root==LAB else ("NMTQFirstPeak","TestRunWorkbookConfiguredCapacity",145)
    plan=dict(source_book_sha256=compiled["WorkbookSHA256"],cases=[dict(folder=case,
         macro="modTestSelectableMaterialCore."+macro,kind="StrictFrozenGuide",maximum_seconds=seconds,
         inputs={p.name:digest(p) for p in (root/case/"Input").iterdir() if p.is_file()})])
    dump(root/"Plan.json",plan)
    print(compiled["WorkbookSHA256"])


def exact_evidence():
    sys.path.insert(0,str(SCRATCH/"CoupledEvidencePython"))
    import numpy as np
    work=REPO/"tmp/material-consistency"
    read=run_path(str(work/"TestFixedProjectionVBA.py"))["TestReadPacket"]
    make=run_path(str(work/"Frozen-TestASDVariablePointContext.py"))["TestVariablePointContext"]
    source=SCRATCH/"Solve1934ASDStrictPeakNative_20261130"
    folder=LAB/"Exact"
    packet=read(folder/"Native/ExactArcProbe.bin", b"NDMARCEXACT00001")
    meta,row,seed,trial,actual,offset,direction,header,task=packet
    raw=read(folder/"Input/SelectedHistory.bin",b"NDMMAINHIST00003")
    assert raw[3][0]==14 and np.array_equal(seed,raw[-1])
    assert meta[0]==meta[1]==1 and meta[6]==meta[7]
    context=make(source,289,source/"Native/SourceOperators.csv")
    context.ops.logFile(os.devnull,"-noEcho")
    try:
        for field in raw[5::2]:
            context.ResponseTest(field,True)
        residual,errors,native,_=context.EvaluateTest(trial,meta[2],offset,direction,row,task[0],0.)
        strain=np.einsum("spcd,d->spc",context.op,trial)
        eps=np.einsum("spc,pc->sp",strain[:,289:],context.axis[289:])
        steel=float((abs(eps)/np.where(context.long[None,:],np.where(eps>=0.,.025,.018),.02)).max())
        compression=max(context.ops.NDTest("GetResponse",side*309+point+1,"equivalentTotalStrain")[1]
                        for side in range(3) for point in range(289))/.0035
        assert max(max(errors),max(abs(residual)))<=1.e-6 and max(steel,compression)<=1.
        trace=(folder/"Native/FrozenGuideTrace.txt").read_text("utf-8-sig")
        proof=dict(status="strict_equilibrium_on_original_12_plus_2_in_VBA_and_OpenSees",
              workbook_sha256=digest(LAB/BOOK), port_source_sha256=digest(LAB/"src/CCoupledNewtonSolver.cls"),
              frozen_history_sha256=digest(folder/"Input/SelectedHistory.bin"), input_control_sha256=digest(folder/"Input/ExactArcTask.bin"),
              frozen_revision_before_after=meta[6:8].tolist(), guide_commits=0, iterations_final=int(meta[14]),
              calls=int(re.search(r"calls=(\d+)",trace)[1]), failed_calls=trace.count("ok=False"), solver_seconds=float(meta[5]),
              elapsed_harness=json.loads((LAB/"ProcessClosure.json").read_bytes())["Completed"][0],
              lambda_value=float(meta[2]), target_coordinate=float(meta[8]), error_coordinate=float(meta[12]),
              incoming_advance=float(meta[11]), tensor_distance=float(meta[10]),
              actual_VBA_resultants=actual.tolist(),actual_OpenSees_resultants=native.tolist(),
              target_resultants=(offset+direction*meta[2]).tolist(), openSees_errors_MPa=errors.tolist(),
              independent_material_utilization=dict(steel=steel,compression=compression),
              trace=trace, dense_boundary_verified=False, capacity_confirmed=False)
        path=REPO/"docs/reports/Coupled6DFrozenGuideVBA_2026-12-01.json"
        dump(path,proof)
        np.savez_compressed(path.with_suffix(".npz"),state=np.r_[trial,meta[2]],resultants=actual,
                            independent_resultants=native,independent_augmented_residual=residual)
        print(meta[2],errors,steel,compression)
    finally:
        context.CloseTest()


def evidence_worker():
    common=run_path(str(HERE/"Test-CoupledSpatialContinuation.py"))
    assert common["has_reserve"](common["memory"]())
    env=dict(os.environ,OPENBLAS_NUM_THREADS="1",OMP_NUM_THREADS="1",PYTHONDONTWRITEBYTECODE="1")
    started=time.monotonic()
    p=subprocess.Popen([sys.executable,"-B",__file__,"evidence-worker"],env=env,
                       creationflags=subprocess.CREATE_NO_WINDOW,stderr=subprocess.DEVNULL,stdout=subprocess.DEVNULL)
    while p.poll() is None:
        if time.monotonic()-started>40. or not common["has_reserve"](common["memory"]()):
            p.kill()
            break
        time.sleep(.15)
    assert p.wait()==0


def cold_evidence():
    sys.path.insert(0,str(SCRATCH/"CoupledEvidencePython"))
    import numpy as np
    cold=LAB/"ColdExperiment"
    closure=json.loads((cold/"ProcessClosure.json").read_bytes())
    assert closure["Stage"]=="TERMINAL" and closure["AllOwnExcelAbsent"]
    directory=cold/"NMTQFirstPeak/Native"
    body=(directory/"MainCapacity.txt").read_text("utf-8-sig")
    read=run_path(str(REPO/"tmp/material-consistency/Analyze-TestPeakLinearization.py"))["TestReadCapture"]
    captures=read(directory/"ArcControllerCapture.bin")
    records=[]
    arrays={}
    for i, (packet,projection,field,matrix,residual,info,prefix) in enumerate(captures,1):
        prefix=prefix.reshape(-1,60)
        report=dict(replay=int(packet[2]),shoulder=int(packet[4]),position=int(packet[5]),
                    target=float(info[8]),lambda_value=float(info[3]),prefix_length=len(prefix),
                    uncertainty=float(packet[8]),maximum_augmented_residual_MPa=float(max(abs(residual))))
        records.append(report)
        key=f"case{i:02d}"
        arrays.update({key+"_field":field,key+"_projection":projection,key+"_info":info,key+"_prefix":prefix})
    phase=next(line for line in body.splitlines() if line.startswith("Details="))
    diagnostic=phase.split("Frozen guide:",1)[1].split(" | Проверка максимума:",1)[0].strip() if "Frozen guide:" in phase else ""
    out=dict(terminal=body.splitlines()[0],comment=body.splitlines()[1],harness=closure["Completed"][0],
        capture_records=records,guide_diagnostic=diagnostic, first_peak_search_limit_s=120,
        workbook_sha256=digest(cold/BOOK), port_source_sha256=digest(cold/"src/CCoupledDeformationContinuation.cls"),
        input_config_unchanged=all(digest(p)==digest(PARENT/"NMTQFirstPeak/Input"/p.name)
                                  for p in (cold/"NMTQFirstPeak/Input").iterdir() if p.is_file()),
        capacity_confirmed=False, dense_boundary_verified=False)
    path=REPO/"docs/reports/Coupled6DFrozenGuideCold_2026-12-01.json"
    np.savez_compressed(path.with_suffix(".npz"),**arrays)
    dump(path,out)
    print(out["terminal"],len(records))


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("phase",choices=["inspect","stage","verify","cold-stage","cold-verify","evidence","evidence-worker","cold-evidence"])
    args=parser.parse_args()
    if args.phase in ("verify","cold-verify"):
        verify(LAB if args.phase=="verify" else LAB/"ColdExperiment")
    elif args.phase=="cold-stage":
        cold_stage()
    elif args.phase=="evidence":
        evidence_worker()
    elif args.phase=="evidence-worker":
        exact_evidence()
    elif args.phase=="cold-evidence":
        cold_evidence()
    else:
        stage(args.phase=="stage")
