"""Независимый повтор записанных равновесий двух пространственных проходов в OpenSeesPy."""
import argparse
import json
import os
from pathlib import Path
from runpy import run_path
import subprocess
import sys
import time


ROOT=Path(__file__).resolve().parents[2]
REPORTS=ROOT/"docs/reports"
BASE=Path("D:/CodexScratch/RC_Section_NDM_TQ")
CASE=BASE/"Gate1941ASDSpatialPeakCold_20261201/NMTQFirstPeak"
INPUT=REPORTS/"Coupled6DSpatialPeakColdFields_2026-12-01.json"
OUTPUT=REPORTS/"Coupled6DSpatialPeakColdIndependent_2026-12-01.json"
COMMON=run_path(str(ROOT/"tools/diagnostics/Test-CoupledSpatialContinuation.py"))


def one(key):
    import numpy as np
    work=ROOT/"tmp/material-consistency"
    read=run_path(str(work/"TestFixedProjectionVBA.py"))["TestReadPacket"]
    create=run_path(str(work/"Frozen-TestASDVariablePointContext.py"))["TestVariablePointContext"]
    jacobian=run_path(str(work/"Native-TestASDForceContext.py"))["TestNativeJacobian"]
    raw=read(CASE/"Native/MainCapacityHistory.bin",b"NDMMAINHIST00003")
    header,offset,direction=raw[:3]
    with np.load(INPUT.with_suffix(".npz"),allow_pickle=False) as pack:
        prefix,field=[pack[key+"_"+s] for s in ["prefix","field"]]
        info,projection,recorded=[pack[key+"_"+s] for s in ["info","projection","resultants"]]
    context=create(CASE,289,CASE/"Native/MainCapacity.Operators.csv")
    context.TestForcePointCount=289
    context.ops.logFile(os.devnull,"-noEcho")
    try:
        for state in prefix:
            context.ResponseTest(state,True)
        lam=info[3]
        residual,errors,actual,_=context.EvaluateTest(field,lam,offset,direction,projection,info[8],info[7])
        matrix=np.zeros((61,61))
        matrix[:60,:60]=jacobian(context,field)
        matrix[:60,-1]=-(context.L@direction)*np.r_[np.ones(56),np.full(4,30000.)]
        matrix[-1,:56]=30000*projection[:56]
        unit=np.zeros(61)
        unit[-1]=1.
        z=np.linalg.solve(matrix.T,unit)
        rad=float(abs(z).sum()*max(1.e-6,max(abs(residual)))+2.e-12*(1+abs(lam)))
        strain=np.einsum("spcd,d->spc",context.op,field)
        eps=np.einsum("spc,pc->sp",strain[:,289:],context.axis[289:])
        steel=float((abs(eps)/np.where(context.long[None,:],np.where(eps>=0.,.025,.018),.02)).max())
        comp=max(context.ops.NDTest("GetResponse",side*309+point+1,"equivalentTotalStrain")[1]
                 for side in range(3) for point in range(289))/.0035
        assert max(max(errors),max(abs(residual)))<=1.e-6 and max(steel,comp)<=1.
        relative_force_error=float(max(abs(actual-recorded)/context.force_scales))
        assert relative_force_error<=1.e-6
        data=json.loads(OUTPUT.read_bytes())
        data["states"][key]=dict(lambda_value=lam,depth=len(prefix),errors_MPa=errors.tolist(),
             resultants_N_Nmm=actual.tolist(),target=(offset+lam*direction).tolist(),adjoint_uncertainty=rad,
             VBA_native_resultant_difference_MPa=relative_force_error,material=dict(steel=steel,compression=comp))
        COMMON["write_json"](OUTPUT,data)
    finally:
        context.CloseTest()


def design_point():
    """Решает шесть заданных нагрузок при lambda=1 от префикса, содержащего левый конец пересечения."""
    import numpy as np
    work=ROOT/"tmp/material-consistency"
    read=run_path(str(work/"TestFixedProjectionVBA.py"))["TestReadPacket"]
    create=run_path(str(work/"Frozen-TestASDVariablePointContext.py"))["TestVariablePointContext"]
    jacobian=run_path(str(work/"Native-TestASDForceContext.py"))["TestNativeJacobian"]
    history=read(CASE/"Native/MainCapacityHistory.bin",b"NDMMAINHIST00003")
    offset,direction=history[1:3]
    fields, factors=np.array(history[5::2]),np.array(history[4::2])[:,1]
    crossings=np.where((factors[:-1]<1.)&(factors[1:]>1.))[0]
    i=int(crossings[0])
    left,right=fields[i:i+2]
    secant=right-left
    field=left+secant*((1.-factors[i])/(factors[i+1]-factors[i]))
    context=create(CASE,289,CASE/"Native/MainCapacity.Operators.csv")
    context.TestForcePointCount=289
    context.ops.logFile(os.devnull,"-noEcho")
    try:
        for state in fields[:i+1]:
            context.ResponseTest(state,True)
        for iteration in range(12):
            residual,errors,actual,_=context.EvaluateTest(field,1.,offset,direction,np.zeros(60),0.,0.)
            if max(errors)<=1.e-6:
                break
            field-=np.linalg.solve(jacobian(context,field),residual[:60])
        assert max(errors)<=1.e-6
        strain=np.einsum("spcd,d->spc",context.op,field)
        eps=np.einsum("spc,pc->sp",strain[:,289:],context.axis[289:])
        steel=float((abs(eps)/np.where(context.long[None,:],np.where(eps>=0.,.025,.018),.02)).max())
        comp=max(context.ops.NDTest("GetResponse",side*309+point+1,"equivalentTotalStrain")[1]
                 for side in range(3) for point in range(289))/.0035
        assert max(comp,steel)<=1.
        factors_metric=np.sqrt(context.weights[:,None]*np.array([1.,1.,1.,.5,.5,.5])/(3.*context.weights.sum()))
        metric=(context.op[:,:,:,:56]*factors_metric[None,:,:,None]).reshape(-1,56)
        tangent=metric@secant[:56]
        move=metric@(field-left)[:56]
        ratio=float(np.dot(tangent,move)/np.dot(tangent,tangent))
        assert 0.<ratio<1.
        record=dict(lambda_value=1.,left_lambda=factors[i],right_lambda=factors[i+1],accepted_prefix_count=i+1,
                errors_MPa=errors.tolist(),newton_updates=iteration,six_N_Nmm=actual.tolist(),target=(offset+direction).tolist(),
                material=dict(steel=steel,compression=comp),projected_fraction_on_spatial_secant=ratio,
                distance_from_projected_secant=float(np.linalg.norm(move-ratio*tangent)),endpoint_distance=float(np.linalg.norm(tangent)))
        with np.load(INPUT.with_suffix(".npz"),allow_pickle=False) as pack:
            p=json.loads(INPUT.read_bytes())["summary"]
            values=[pack[s["peak"]["archived_name"]+"_field"] for s in p]
            record["distance_between_spatial_peaks"]=float(np.linalg.norm(metric@(values[0]-values[1])[:56]))
        data=json.loads(OUTPUT.read_bytes())
        data["design_point"]=record
        COMMON["write_json"](OUTPUT,data)
        np.savez_compressed(REPORTS/"Coupled6DSpatialPeakDesignLoad_2026-12-01.npz",prefix=fields[:i+1],field=field,resultants=actual)
    finally:
        context.CloseTest()


def verify():
    import numpy as np
    table=json.loads(INPUT.read_bytes())
    states={item["name"]:item for group in table["records"].values() for item in group}
    if OUTPUT.exists():
        existing=json.loads(OUTPUT.read_bytes())
        assert existing["source_capture_sha"]==table["source_capture_sha"]
    else:
        COMMON["write_json"](OUTPUT,dict(states={},source_capture_sha=table["source_capture_sha"]))
    env=dict(os.environ,PYTHONDONTWRITEBYTECODE="1",OPENBLAS_NUM_THREADS="1",OMP_NUM_THREADS="1")
    for key in [*states,"design_point"]:
        saved=json.loads(OUTPUT.read_bytes())
        if key in saved["states"] or key=="design_point" and key in saved:
            continue
        assert COMMON["has_reserve"](COMMON["memory"]())
        t=time.monotonic()
        child=subprocess.Popen([sys.executable,"-B",__file__,"--key",key],env=env,
             stderr=subprocess.DEVNULL,stdout=subprocess.DEVNULL,creationflags=subprocess.CREATE_NO_WINDOW)
        while child.poll() is None:
            if time.monotonic()-t>40. or not COMMON["has_reserve"](COMMON["memory"]()):
                child.kill()
                break
            time.sleep(.15)
        assert child.wait()==0,key
    data=json.loads(OUTPUT.read_bytes())
    summaries=[]
    for res,summary in zip(("1","2"),table["summary"]):
        order=[data["states"][r["name"]] for r in table["records"]["0"]+table["records"][res]]
        i=summary["peak"]["index"]
        left,peak,right=order[i-1:i+2]
        low=peak["lambda_value"]-peak["adjoint_uncertainty"]
        end=order[-1]
        margins=[low-r["lambda_value"]-r["adjoint_uncertainty"] for r in (left,right)]
        drop=1.-(end["lambda_value"]+end["adjoint_uncertainty"])/low
        assert min(margins)>0. and drop>=.05
        summaries.append(dict(resolution=res,peak_lambda=peak["lambda_value"],neighbor_separation=margins,conservative_drop=drop))
    read=run_path(str(ROOT/"tmp/material-consistency/TestFixedProjectionVBA.py"))["TestReadPacket"]
    history=read(CASE/"Native/MainCapacityHistory.bin",b"NDMMAINHIST00003")
    cap=read(CASE/"Native/MainCapacity.bin",b"NDMMAINCAP000001")
    peak=table["summary"][1]["peak"]["archived_name"]
    with np.load(INPUT.with_suffix(".npz"),allow_pickle=False) as pack:
        assert np.array_equal(pack[peak+"_prefix"],np.array(history[5:-2:2]))
        assert np.array_equal(pack[peak+"_field"],history[-1])
        expected=pack[peak+"_resultants"]
    summary=np.frombuffer((CASE/"Native/MaterialLimit.bin").read_bytes(),dtype="<f8",offset=4)[2:]
    assert history[-2][1]==cap[0][2]==summaries[-1]["peak_lambda"]
    assert np.array_equal(summary,history[1]+history[-2][1]*history[2])
    assert np.array_equal(cap[2:],history[4::2])
    data.pop("last_worker_error",None)
    data.update(summaries=summaries,reported_prefix_equal=True,reported_peak_field_equal=True,
                reported_trace_equal=True,user_six_resultants=summary.tolist(),integrated_VBA_six_resultants=expected.tolist(),
                peak_target_minus_integrals=(summary-expected).tolist(),final_state_prefix=len(history[4::2]),
                dense_boundary_checked=False)
    COMMON["write_json"](OUTPUT,data)
    print(summaries)


if __name__=="__main__":
    arg=argparse.ArgumentParser(description=__doc__)
    arg.add_argument("--key")
    opt=arg.parse_args()
    if opt.key:
        try:
            if opt.key=="design_point":
                design_point()
            else:
                one(opt.key)
        except Exception as exc:
            import traceback
            data=json.loads(OUTPUT.read_bytes())
            data["last_worker_error"]=dict(key=opt.key,error=repr(exc),diagnostic=traceback.format_exc())
            COMMON["write_json"](OUTPUT,data)
            raise
    else:
        verify()
