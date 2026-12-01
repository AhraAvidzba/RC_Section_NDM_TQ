"""ДЛЯ ТЕСТОВ. Сравнивает независимые корни пробы 12 на неизменной физической истории H28."""
import json
import os
from pathlib import Path
import re
from runpy import run_path
import subprocess
import sys
import time


ROOT=Path(__file__).resolve().parents[2]
TOOLS=ROOT/'tmp/material-consistency'
SCRATCH=Path('D:/CodexScratch/RC_Section_NDM_TQ')
CASE=SCRATCH/'NativeGuidedFull1946_20261201_R01/H17'
REPORT=ROOT/'docs/reports/Coupled6DH28Projection_2026-12-01.json'


def worker(start):
    import numpy as np
    import scipy
    from scipy.optimize import root
    helpers=run_path(str(TOOLS/'TestFixedProjectionVBA.py'))
    packet,sha=helpers['TestReadPacket'],helpers['TestHash']
    prefix_file=CASE/'Input/SelectedHistory.bin'
    prefix=packet(prefix_file,b'NDMMAINHIST00003')
    states=[np.r_[field,factor[1]] for factor,field in zip(prefix[4::2],prefix[5::2],strict=True)]
    assert len(states)==17 and all(f[0]==1 for f in prefix[4::2])
    log=(CASE/'Native/Guided.log').read_text('utf-8-sig',errors='replace').splitlines()
    markers=[next(line for line in log if line.startswith(f'probe={i} ')) for i in range(1,13)]
    ds_log=float(re.search(r' ds=(\S+)',markers[11])[1])
    assert 'accepted=11 ' in markers[11] and 'strict=False' in markers[11]
    files=[CASE/'Native'/f'Field{i:03}.bin' for i in range(1,12)]
    raw=[]
    for i,(path,line) in enumerate(zip(files,markers[:11],strict=True)):
        info,field,forces,row,res,seed=packet(path,b'NDMGUIDEPOINT001')
        assert info[10]==19+i and int(info[11])==i and 'strict=True oriented=True' in line
        assert max(abs(res))<1e-6 and 0<info[0] and max(info[6:8])<=1
        states.append(np.r_[field,info[0]])
        raw.append((info,row,seed))
    states=np.array(states)
    operators=CASE/'Native/MainCapacity.Operators.csv'
    ctx=run_path(str(TOOLS/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](CASE,289,operators)
    ctx.TestForcePointCount=289
    ctx.ops.logFile(os.devnull,'-noEcho')
    assert ctx.test_steel_contract['post_yield_tangent_MPa']==100
    tangent=run_path(str(TOOLS/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    for z in states:
        ctx.ResponseTest(z[:60],True)
    direction=prefix[2]
    assert not prefix[1].any() and np.array_equal(direction,[-500000,-50e6,15e6,5e6,100000,-80000])
    weights=np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum())*[1,1,1,.5,.5,.5])
    B=(ctx.op[:,:,:,:56]*weights[None,:,:,None]).reshape(-1,56)
    G=B.T@B
    def norm(v):
        return float(np.sqrt(v[:56]@G@v[:56]))
    def projection(v):
        return np.r_[G@v[:56]/norm(v),np.zeros(4)]
    # Каждая из 11 реально сохранённых мер проверяет тот же способ назначения проекции и предиктора.
    row_err,seed_err=[],[]
    for i,(info,vba_row,vba_seed) in enumerate(raw):
        curr,prev=states[16+i],states[15+i]
        move=curr-prev
        pred=curr+info[2]/norm(move)*move
        row_err.append(float(max(abs(projection(move)-vba_row))/max(abs(vba_row))))
        seed_err.append(float(max(abs(vba_seed-pred[:60]))))
        assert abs(info[1]-(vba_row@curr[:60]+info[2]))<1e-14
    assert max(row_err)<1e-10 and max(seed_err)<1e-10
    last,before=states[-1],states[-2]
    delta=last-before
    row=projection(delta)
    spacing=norm(delta)
    ds=min(max(norm(states[16]-states[15]),.25*norm(last)),raw[-1][0][4])
    assert 'defect=' in markers[10] and abs(ds-ds_log)<1e-16
    scales=np.r_[.001/np.max(abs(ctx.op),axis=(0,1,2))[:56],np.ones(5)]
    column=-(ctx.L@direction)*np.r_[np.ones(56),np.full(4,30000)]
    c=float(row@last[:60])
    arrays={'history_28_fields_and_lambda':states,'projection12':row,'vba_step':np.array(ds)}
    events=[];guides=[]; accepted={}
    report=dict(case=str(CASE),history_length=28,prefix_count=17,own_subsequent_accepted_count=11,
        prefix_sha256=sha(prefix_file),accepted_field_packets_sha256=[sha(p) for p in files],operators_sha256=sha(operators),
        material_and_steel_sha256=[sha(CASE/'Input'/n) for n in ('MaterialContract.json','SteelContract.json')],
        OpenSees=ctx.ops.version(),SciPy=scipy.__version__,solver='MINPACK hybr with OpenSees ASD tangent',
        steel_tangent_MPa=100,trial_commits=0,source_lambda=float(last[-1]),incoming_coordinate=c,incoming_RMS=spacing,
        native_step=ds,reference_log_step=ds_log,full_target=c+ds,row_rel_error_prior_11=max(row_err),
        max_predictor_abs_error_prior_11=max(seed_err),native_probe12_wall_s=float(re.search(r'elapsed=(\S+)',markers[11])[1])-raw[-1][0][-1],
        native_probe12_diagnostic=markers[11],setup_s=time.monotonic()-start,physical=events,guides=guides)
    def save(status):
        report.update(status=status,elapsed_s=time.monotonic()-start)
        REPORT.write_text(json.dumps(report,ensure_ascii=False,indent=2,allow_nan=False)+'\n',encoding='utf-8')
        np.savez_compressed(REPORT.with_suffix('.npz'),**arrays)
    def run(fraction,transport=None):
        step=ds*fraction; target=c+step
        old_q=old_res=None
        def F(q):
            nonlocal old_q,old_res
            if time.monotonic()>start+112:
                raise TimeoutError
            if old_q is None or not np.array_equal(old_q,q):
                old_q=q.copy();z=q*scales
                old_res=ctx.EvaluateTest(z[:60],z[-1],prefix[1],direction,row,target,0.)[0].copy()
            return old_res
        def J(q):
            F(q);matrix=np.zeros((61,61))
            matrix[:60,:60]=tangent(ctx,(q*scales)[:60])
            matrix[:60,-1]=column;matrix[-1,:56]=30000*row[:56]
            return matrix*scales
        def physical(seed,label):
            stamp=time.monotonic()
            sol=root(F,seed/scales,jac=J,method='hybr',options=dict(xtol=1.e-10,maxfev=100,factor=.1))
            z=sol.x*scales;res,err,forces,_=ctx.EvaluateTest(z[:60],z[-1],prefix[1],direction,row,target,0.)
            move=z-last; distance=norm(move); advance=float(row@move[:60])
            cosine=advance/distance if distance else 0.
            strict=bool(max(max(abs(res)),max(err))<=1e-6)
            local=bool(advance>0 and distance<=3*min(advance,step))
            item=dict(mode=label,fraction=fraction,step=step,target=target,coordinate=float(row@z[:60]),lambda_value=float(z[-1]),
                      strict=strict,local=local,root_type='positive_local_equilibrium' if strict and local and z[-1]>0 else
                      'nonlocal_equilibrium' if strict and not local else 'nonpositive_equilibrium' if strict else 'unresolved',
                      errors_MPa=dict(zip(('weak','gauges','resultants','projection'),map(float,err))),forces_N_Nmm=forces.tolist(),
                      RMS=distance,signed_advance=advance,cosine=cosine,turn_deg=float(np.degrees(np.arccos(np.clip(cosine,-1,1)))),
                      nfev=int(sol.nfev),njev=int(sol.njev),MINPACK_status=int(sol.status),seconds=time.monotonic()-stamp)
            events.append(item)
            index=len(events)
            for key,arr in dict(state=z,seed=seed,residual=res,forces=forces,prescribed=z[-1]*direction).items():
                arrays[f'physical{index:02}_{key}']=arr.copy()
            if strict and local and z[-1]>0:
                strains=np.einsum('spcd,d,pc->sp',ctx.op[:,289:],z[:60],ctx.axis[289:])
                usage=abs(strains)/np.where(ctx.long[None,:],np.where(strains>=0,.025,.018),.02)
                item['steel_use']=float(usage.max())
                item['sampled_concrete_compression_use']=max(ctx.ops.NDTest('GetResponse',s*309+p+1,'equivalentTotalStrain')[1]
                                                              for s in range(3) for p in range(289))/.0035
                accepted[fraction]=z.copy()
            save('running')
            return strict and local and z[-1]>0
        seed=last+step/spacing*delta if transport is None else transport
        found=physical(seed,'ordinary_secant' if transport is None else 'secant_through_auxiliary_physical_root')
        if transport is not None or (fraction!=1 and found):
            return found
        q=last/scales;defect=F(q).copy();ds_aux=.25;s=0.;last_tried=0.
        for _ in range(12):
            if ds_aux<1/128 or s>=.95:
                break
            station=min(.95,s+ds_aux)
            guess=q+np.linalg.solve(J(q),-(station-s)*defect)
            Gaux=lambda u:F(u)-(1-station)*defect
            sol=root(Gaux,guess,jac=J,method='hybr',options=dict(xtol=1.e-10,maxfev=50,factor=.1))
            err=float(max(abs(Gaux(sol.x))))
            guides.append(dict(fraction=fraction,station=station,modified_error_MPa=err,nfev=int(sol.nfev)))
            if err>1e-8:
                ds_aux*=.5;continue
            q=sol.x.copy();s=station
            if s-last_tried>=.24 or s==.95:
                last_tried=s
                if physical(q*scales,f'defect_guide_s={s:g}'):
                    return True
        if s>last_tried and physical(q*scales,f'last_guide_s={s:g}'):
            return True
        return found
    save('restored_H28')
    try:
        full=run(1.)
        if not full:
            for factor in (.5,1.35):
                if run(factor):
                    bridge=last+(accepted[factor]-last)/factor
                    if run(1.,bridge):
                        break
        save('strict_full_target' if 1. in accepted else 'strict_alternative_only' if accepted else 'unresolved')
    except TimeoutError:
        save('time_limit')
    finally:
        ctx.CloseTest()


def finish(elapsed):
    """Записывает постусловия после выхода отдельного процесса и сравнение силы невязки на том же шаге."""
    data=json.loads(REPORT.read_bytes())
    ordinary=data['physical'][0]
    match=re.search(r'\[s=1,r=(\S+?),f=(\d+),j=(\d+),code=(\d+)\]',data['native_probe12_diagnostic'])
    data['comparison_on_original_secant']=dict(native_weak_MPa=float(match[1]),scipy_weak_MPa=ordinary['errors_MPa']['weak'],
        native_F=int(match[2]),native_J=int(match[3]),native_code=int(match[4]),
        scipy_F=ordinary['nfev'],scipy_J=ordinary['njev'],scipy_code=ordinary['MINPACK_status'])
    data['best_max_error_MPa_by_step_fraction']={str(f):min(max(e['errors_MPa'].values()) for e in data['physical'] if e['fraction']==f)
                                               for f in sorted({e['fraction'] for e in data['physical']})}
    data['complete_wall_s']=elapsed
    data['worker_exited']=True
    REPORT.write_text(json.dumps(data,ensure_ascii=False,indent=2,allow_nan=False)+'\n',encoding='utf-8')


if __name__=='__main__':
    if len(sys.argv)>1:
        worker(float(sys.argv[1]))
    else:
        common=run_path(str(ROOT/'tools/diagnostics/Test-CoupledSpatialContinuation.py'))
        assert common['has_reserve'](common['memory']()) and not REPORT.exists()
        env=dict(os.environ,PYTHONPATH=os.pathsep.join(map(str,[SCRATCH/'CoupledEvidencePython',SCRATCH/'OpenSeesCoupled/Lib/site-packages'])),
                 OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1',PYTHONDONTWRITEBYTECODE='1')
        start=time.monotonic()
        subprocess.run([sys.executable,'-B',__file__,str(start)],env=env,check=True,timeout=119)
        elapsed=round(time.monotonic()-start,3)
        finish(elapsed)
        print(REPORT,elapsed)
