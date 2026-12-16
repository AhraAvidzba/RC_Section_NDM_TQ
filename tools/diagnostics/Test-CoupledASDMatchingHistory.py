"""ДЛЯ ТЕСТОВ. Повтор принятой истории VBA с независимой коррекцией в той же плоскости."""
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from io import BytesIO
import numpy as np
from scipy.optimize import root
import json

api=run_path(str(Path(__file__).with_name('Test-CoupledASDMirrorContinuation.py')))
base=api['DIRECTORY']
bridge=api['BRIDGE']
audit=api['AUDIT']

def TestTrial(model, metric, x, y, axis, dload, h):
    nrm=np.linalg.norm(metric@axis)
    row=(metric@axis)@metric/nrm
    def fun(v):
        q=x+v[:60]*model.scale[:60]
        r=model.TestEvaluate(q,y+v[-1])[0]
        return np.r_[r,30000.*(row@(q-x)-h)]
    seed=np.r_[h*axis/nrm/model.scale[:60],dload*h/nrm]
    result=root(fun,seed,method='hybr',options={'xtol':1.e-7,'maxfev':300,'diag':np.ones(61)})
    trial=x+result.x[:60]*model.scale[:60]
    factor=y+result.x[-1]
    _,error,tol,concrete,steel,state=model.TestEvaluate(trial,factor)
    gap=abs(row@(trial-x)/h-1.)
    changed=(state[2]>model.state[2])[:,:,model.coords[:,2]>0.]
    dist=np.linalg.norm(metric@(trial-x))
    ratio=max(error)/tol
    return dict(ok=bool(ratio<=1 and gap<.001 and max(concrete,steel)<1 and factor>0 and changed.any()),
        load=float(factor),distance_over_step=float(dist/h),projection_error=float(gap),residual_ratio=float(ratio),
        material_use=float(max(concrete,steel)),active=int(changed.sum()),calls=result.nfev),trial

def TestCompare(name,branch,start,archive,old,share,indices,folder):
    with ZipFile(bridge['SOURCE']) as ref:
        model,metric,_,_=bridge['TestFixture'](ref,folder)
    with ZipFile(base/f'CoupledASD{archive}_20261216.zip') as ar:
        orig,ol=audit['TestRead'](ar,old,2)
    with ZipFile(base/'CoupledASDFastStablePair_20261216.zip') as z:
        f,t=audit['TestRead'](z,name,branch)
        entries=[r.split() for r in z.read(name+'/TestSteps.tsv').decode('ascii').splitlines() if float(r.split()[1])==share and r.startswith('T')]
        par=np.frombuffer(z.read(name+'/Independent/Inputs/Parameters.bin'),'<f8')
    assert np.array_equal(f[:start],orig[:start]) and np.array_equal(t[:start],ol[:start])
    model.offset=par[-12:-6].copy()
    model.direction=par[-6:].copy()
    axis=orig[start-1]-orig[start]
    dy=ol[start-1,1]-ol[start,1]
    for k in indices:
        model.fields,model.trace=f[:k],t[:k]
        model.TestReset(k)
        steps=[a for a in entries if int(a[2])==k and int(a[3])==0]
        for rec in steps:
            h=float(rec[8])
            report,q=TestTrial(model,metric,f[k-1],t[k-1,1],axis,dy,h)
            report.update(anchor=k,cut=int(rec[4]),step=h,success_vba=bool(int(rec[11])),reported_vba=float(rec[7]))
            if k<len(f) and abs(float(rec[7])-t[k,1])<1.e-10:
                report['distance_vba']=float(np.linalg.norm(metric@(f[k]-f[k-1]))/h)
            yield report,q


def TestNative(source,case,branch,control,mask,k,folder):
    """Проверяет каждую исключённую точку после точного повтора исходного префикса."""
    with ZipFile(bridge['SOURCE']) as ref:
        model,metric,_,_=bridge['TestFixture'](ref,folder)
    fields,trace=audit['TestRead'](source,case,branch)
    with ZipFile(base/'CoupledASDFastStablePair_20261216.zip') as ar:
        accepted,loads=audit['TestRead'](ar,control,branch)
        assert np.array_equal(fields[:k],accepted[:k]) and np.array_equal(trace[:k],loads[:k])
        for item in ('Parameters','Points','Operators','Steel-Rebar','Steel-A240'):
            suffix='/Independent/Inputs/'+item+'.bin'
            assert source.read(case+suffix)==ar.read(control+suffix)
    par=np.frombuffer(source.read(case+'/Independent/Inputs/Parameters.bin'),'<f8')
    model.offset,model.direction=par[-12:-6].copy(),par[-6:].copy()
    ordinary=np.frombuffer(source.read(case+'/TestOrdinary.bin'),'<f8').reshape(-1,60)
    records=np.loadtxt(BytesIO(source.read(case+'/TestOrdinary.tsv')),ndmin=2)
    assert len(ordinary)==len(records)
    guided=source.read(case+'/TestReduced.tsv').decode('cp1251').splitlines()
    results=[]
    for i,(v,row) in enumerate(zip(ordinary,records)):
        share,n,h,factor,length,residual,use,error,width=row
        if n!=k or share!=.125/(2**branch) or length<=2*h:continue
        assert width==60 and residual<=1 and use<1 and abs(error)<1.e-12
        assert abs(np.linalg.norm(metric@(v-fields[k-1]))-length)<1.e-14
        matches=[s.split('\t') for s in guided if len(s.split('\t'))>=8 and
                 abs(float(s.split('\t')[1])-trace[k-1,1])<1.e-10 and abs(float(s.split('\t')[2])-h)<1.e-14]
        assert len(matches)==1
        limit=float(matches[0][3])
        failure=matches[0][7].split(';')[0]
        assert matches[0][6]=='0'
        q=np.vstack((fields[:k],v))
        t=np.vstack((trace[:k],[1.,factor]))
        proof=bridge['REFERENCE']['verify_sequence'](model,q,t,.02,0,folder/f'Native{i}',componentwise_terminal=True)
        assert proof['verified_states']==k+1 and proof['maximum_residual_ratio']<=1.
        results.append(dict(mask=mask,anchor=k,h=float(h),factor=float(factor),distance=float(length),
                            use=float(residual),material=float(use),radius=limit,reason=failure,
                            checked=proof['verified_states'],max_residual=proof['maximum_residual_ratio']))
    return results

def TestReference(source):
    """Применяет обе независимые проверки, не объединяя истории разных попыток."""
    solved=[]
    verified=[]
    for mask,branch,start,archive,old,share,indices,k in [
            (60,1,49,'DeferredFastPairs','DeferredPairFast60',.0625,[51,77],51),
            (62,2,38,'DirectPeakPairs','StepPair16Fast62',.03125,[43,44,50,53],50)]:
        label=f'StableFineFast{mask}'
        with TemporaryDirectory() as td:
            for r,_ in TestCompare(label,branch,start,archive,old,share,indices,Path(td)):
                solved.append(dict(mask=mask,**r))
        with TemporaryDirectory() as td:
            verified.extend(TestNative(source,f'ArcLogFineFast{mask}',branch,label,mask,k,Path(td)))
    assert len(verified)==7 and len(solved)==22
    return dict(observed=verified,independent=solved)

def TestPrediction(archive, name, branch, share):
    """Проверяет все дополнительные шаги по ранее принятому полю и неизменной нормали."""
    if name.endswith("60") and share == .0625:
        original, source, anchor = "DeferredPairFast60", "DeferredFastPairs", 49
    else:
        original, source = "StepPair16Fast" + name[-2:], "DirectPeakPairs"
        anchor = 52 if name.endswith("60") else 38
    with ZipFile(base / f"CoupledASD{source}_20261216.zip") as previous:
        before, _ = audit["TestRead"](previous, original, 2)
    fields, trace = audit["TestRead"](archive, name, branch)
    assert np.array_equal(before[:anchor], fields[:anchor])
    metric = audit["TestStrainMetric"](*[archive.read(f"{name}/Independent/Inputs/{part}.bin")
                                         for part in ("Points", "Operators")])
    axis = metric @ (before[anchor-1] - before[anchor])
    axis /= np.linalg.norm(axis)
    intervals = []
    if name + "/TestLong.tsv" not in archive.namelist():
        return intervals
    for level, index, h, found in np.loadtxt(BytesIO(archive.read(name + "/TestLong.tsv")), ndmin=2):
        if level != share:
            continue
        i = int(index)
        assert i > anchor and i < len(fields) and abs(trace[i, 1] - found) < 1.e-10
        inc = metric @ (fields[i] - fields[i-1])
        prior = metric @ (fields[i-1] - fields[i-2])
        assert axis @ prior > 0. and abs(axis @ inc - h) <= min(1.e-4 / 30000., .05 * h)
        forecast = prior * (h / (axis @ prior))
        distance = np.linalg.norm(inc)
        assert 2. * h < distance <= 2. * np.linalg.norm(forecast)
        assert np.linalg.norm(inc - forecast) <= distance
        intervals.append(i)
    return intervals


def TestAudit(replay):
    """Проверяет обе траектории, целостность архива и обычные решения за границей радиуса."""
    from hashlib import sha256
    with ZipFile(base / "CoupledASDMatchedHistory_20261216.zip") as source:
        manifest = json.loads(source.read("manifest.json"))
        assert manifest["excel_workbooks"] == 0
        assert len(manifest["files"]) == len(source.namelist()) - 1
        for item in manifest["files"]:
            data = source.read(item["name"])
            assert len(data) == item["size"] and sha256(data).hexdigest() == item["sha256"]
        control = json.loads(source.read("Reference/Matched.json"))
        if replay:
            current = TestReference(source)
            for key in ("observed","independent"):
                assert len(current[key]) == len(control[key])
                for a,b in zip(control[key],current[key]):
                    assert set(a) == set(b)
                    for k,v in a.items():
                        if isinstance(v,float):
                            assert np.isclose(v,b[k],rtol=1.e-7,atol=1.e-11), (a,b)
                        else:
                            assert v == b[k]
        assert len(control["independent"]) == 22 and len(control["observed"]) == 7
        for row in control["observed"]:
            assert row["reason"] == "положительная нагрузка и радиус"
            assert row["max_residual"] <= 1. and row["material"] < 1. and row["use"] <= 1.
            assert row["distance"] > row["radius"] and row["distance"] > 2. * row["h"]
            matched = [x for x in control["independent"] if x["mask"] == row["mask"] and
                       x["anchor"] == row["anchor"] and abs(x["step"] - row["h"]) < 1.e-14]
            assert len(matched) == 1 and matched[0]["ok"] and not matched[0]["success_vba"]
            assert abs(matched[0]["load"] / row["factor"] - 1.) < .001
        summary = json.loads(source.read("Summary.json"))
        total = 0
        for name, run in summary["cases"].items():
            proof = json.loads(source.read(name + "/NativeProof.json"))
            assert proof["live_components"] == 314 and proof["source_unchanged"]
            assert run["status"] == proof["status"]
            for key, branch in proof["branches"].items():
                number = int(key[6:])
                fields, trace = audit["TestRead"](source, name, number)
                assert len(fields) == branch["verified_states"] and branch["maximum_residual_ratio"] <= 1.
                assert trace[:,1].max() == branch["peak"]["lambda"]
                total += len(fields)
            if run["status"] == "TimeOut":
                assert not proof["capacity_confirmed"] and run["factor"] is None
                assert proof["unresolved_output"]["ultimate_and_state_outputs_empty"]
            elif run["status"] == "OK":
                assert proof["capacity_confirmed"] and run["factor"] > 0.
                assert run["seconds"] <= 120. and run["branches"][1]["drop"] >= .05
            else:
                assert not proof["capacity_confirmed"] and run["factor"] is None
            if name.startswith("ArcLog"):
                continue
            long_steps = []
            if name + "/TestLong.tsv" in source.namelist():
                table = np.loadtxt(BytesIO(source.read(name + "/TestLong.tsv")), ndmin=2)
                for share in sorted(set(table[:,0])):
                    branch_index = 1 if "Fine" in name and share == .0625 else 2
                    long_steps.extend(TestPrediction(source, name, branch_index, share))
                assert len(long_steps) == len(table)
            print(name,run["status"],len(long_steps),run["branches"][1]["peak"])
        for mask in (60, 62):
            a = audit["TestRead"](source, f"ArcPredictPairFast{mask}", 2)
            b = audit["TestRead"](source, f"ArcPredictFineFast{mask}", 1)
            assert all(x.tobytes() == y.tobytes() for x, y in zip(a, b))
        assert total == summary["native_states_including_repeated_prefixes"]
        print("Checked",total,"VBA records and",sum(x["checked"] for x in control["observed"]),"prefix and candidate records")


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--replay",action="store_true",help="Повторить решения SciPy и проверку OpenSees")
    TestAudit(parser.parse_args().replay)
