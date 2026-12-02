"""Подготавливает изолированные повторения трёх архивных контрольных путей на сохранённой книге Gate1941."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import re
from runpy import run_path
import shutil
import subprocess
import sys
import time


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
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), lab / 'Guard-IsolatedOffice.ps1')
    shutil.copyfile(SOURCE / "Run-TestASDCleanParityCases.ps1", lab / "Run-TestASDCleanParityCases.ps1")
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


def sparse_point(folder, case_root=None, out_path=None):
    """Из исходной истории возвращённого пика проверяет его собственную силовую точку в OpenSeesPy."""
    import numpy as np
    work=ROOT/"tmp/material-consistency"
    case=(BASE/"Gate1944ASDPeakDispatch_20261201" if case_root is None else case_root)/folder
    packet=run_path(str(work/"TestFixedProjectionVBA.py"))["TestReadPacket"]
    create=run_path(str(work/"Frozen-TestASDVariablePointContext.py"))["TestVariablePointContext"]
    hist=packet(case/"Native/MainCapacityHistory.bin",b"NDMMAINHIST00003")
    offset,direction=hist[1:3]
    fields,factors=np.array(hist[5::2]),np.array(hist[4::2])[:,1]
    assert len(fields)==len(factors) and len(fields)>1
    ops=case/"Native/MainCapacity.Operators.csv"
    points=sum(line.startswith("P;") for line in ops.read_text("utf-8-sig").splitlines())-20
    ctx=create(case,points,ops)
    if not (case/"Input/SteelContract.json").exists():
        # TestCreateMainFixture sets the actual primary grade Et=200000*0.0005, hoop Et=100.
        ctx.H=100./(1.-100./ctx.E)
    ctx.ops.logFile(os.devnull,"-noEcho")
    try:
        for field in fields[:-1]:
            ctx.ResponseTest(field,True)
        lam=factors[-1]
        residual,errors,actual,_=ctx.EvaluateTest(fields[-1],lam,offset,direction,np.zeros(60),0.,0.)
        strain=np.einsum("spcd,d->spc",ctx.op,fields[-1])
        eps=np.einsum("spc,pc->sp",strain[:,points:],ctx.axis[points:])
        steel=float((abs(eps)/np.where(ctx.long[None,:],np.where(eps>=0.,.025,.018),.02)).max())
        comp=max(ctx.ops.NDTest("GetResponse",side*(points+20)+p+1,"equivalentTotalStrain")[1]
                 for side in range(3) for p in range(points))/.0035
        load=offset+lam*direction
        external_scale=float(abs(ctx.L@load)[:56].max())
        tolerance=1.e-4+1.e-3*external_scale
        details=(case/"Native/MainCapacity.txt").read_text("utf-8-sig")
        before,after=details.split("Определяющий максимум lambda:",1)
        stages=before.split("Восстановление левого префикса:")[1:]
        first_coordinate=float(re.search(r"исходные плечи: ([^,]+)",stages[-1])[1])
        def probes(log):
            return [(float(u),float(v),float(s)) for u,v,s in re.findall(
                r"Проба цели ([^:]+): принято lambda=([^;]+); неопределённость=([^; |]+)",log)]
        points_report=probes(stages[-1])
        selected=int(re.search(r"Выбранный внутренний индекс максимума: (\d+)",stages[-1])[1])-1
        center=points_report[selected]
        if selected:
            left=points_report[selected-1]
        else:
            left=next(q for stage in reversed(stages[:-1]) for q in probes(stage) if q[0]==first_coordinate)
        right=points_report[selected+1]
        assert abs(center[1]-lam)<1.e-12
        drops=re.search(r"погрешность равновесия пика: ([^;]+); погрешность следующего равновесия: ([^;]+); конечный допустимый lambda: ([^;]+)",after)
        peak_error,end_error,end=map(float,drops.groups())
        drop=1.-(end+end_error)/(lam-peak_error)
        accuracy=float(re.search(r"оценка погрешности: ([^;]+)",after)[1])
        allowed_lambda=0.02*lam
        localscale=float(re.findall(r"масштаб допуска=([^; |]+)",before)[-1])
        separations=[lam-peak_error-n[1]-n[2] for n in (left,right)]
        assert min(separations)>0 and drop>=.05 and accuracy<=allowed_lambda
        delta=actual-load
        out=ROOT/"docs/reports/Coupled6DPeakDispatchSparse_2026-12-01.json" if out_path is None else out_path
        data=json.loads(out.read_bytes()) if out.exists() else {}
        data[folder]=dict(lambda_value=lam,depth=len(fields)-1,concrete_points_per_station=points,
            steel_points_per_station=20,steel_tangent_MPa=100,errors_MPa=errors.tolist(),
            resultants=actual.tolist(),target=(offset+lam*direction).tolist(),compression=comp,steel=steel,
            within_1e_6_MPa=bool(max(errors)<=1.e-6),material_admissible=bool(max(steel,comp)<=1.),
            signed_resultant_residual_N_Nmm=delta.tolist(),signed_resultant_residual_MPa=(delta/ctx.force_scales).tolist(),
            resultant_scales_mm2_mm3=ctx.force_scales.tolist(),external_equation_scale_MPa=external_scale,
            absolute_MPa=.0001,relative_factor=.001,base_tolerance_MPa=tolerance,
            last_logged_scalar_refinement_factor=localscale,last_scalar_refinement_tolerance_MPa=tolerance*localscale,
            residual_within_scalar_refinement=bool(max(errors)<=tolerance*localscale),
            reference_modulus_MPa=30000.,bracket_coordinate_lambda_uncertainty=[left,center,right],
            neighbor_load_separations=separations,postpeak_lambda=end,postpeak_load_uncertainty=end_error,
            conservative_drop=drop,accuracy_lambda=accuracy,allowed_lambda_accuracy=allowed_lambda)
        write(out,data)
    finally:
        ctx.CloseTest()


def sparse():
    memory=run_path(str(ROOT/"tools/diagnostics/Test-CoupledSpatialContinuation.py"))
    env=dict(os.environ,PYTHONDONTWRITEBYTECODE="1",OPENBLAS_NUM_THREADS="1",OMP_NUM_THREADS="1")
    for folder in ("Qx225FirstPeak","QyFirstPeak225"):
        assert memory["has_reserve"](memory["memory"]())
        begin=time.monotonic()
        proc=subprocess.Popen([sys.executable,"-B",__file__,"point","--case",folder],env=env,
            stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,creationflags=subprocess.CREATE_NO_WINDOW)
        while proc.poll() is None:
            if time.monotonic()-begin>40 or not memory["has_reserve"](memory["memory"]()):
                proc.kill()
                break
            time.sleep(.2)
        assert proc.wait()==0,folder


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("phase", choices=["stage","baseline","report","inspect","sparse","point"])
    parser.add_argument("--case",choices=["Qx225FirstPeak","QyFirstPeak225"])
    args = parser.parse_args()
    if args.phase in ("stage","baseline"):
        stage(args.phase=="baseline")
    elif args.phase == "report":
        report()
    elif args.phase == "sparse":
        sparse()
    elif args.phase == "point":
        sparse_point(args.case)
    else:
        print([(c["folder"],c["macro"],len(c["inputs"])) for c,_ in cases()])
