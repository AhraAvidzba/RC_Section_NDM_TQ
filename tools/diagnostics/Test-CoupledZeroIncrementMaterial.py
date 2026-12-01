"""Проверяет смешанный спектр и вклад знаковых ветвей на определяющих точках одной нулевой пробы ASD."""
import json
import os
from pathlib import Path
from runpy import run_path
import subprocess
import sys
import time
import traceback

here=Path(__file__).resolve().parent
h=run_path(str(here/'Test-CoupledZeroIncrementLocality.py'))
case,lab,tail,tools=h['case'],h['lab'],h['tail'],h['tools']
bench=run_path(str(here/'Test-CoupledDenseASDSpeed.py'));load,write=h['load'],h['write']

def work():
    import numpy as np
    with np.load(lab/'Audit.npz') as z:
        diff=z['composite_stress_delta'];gross0=z['concrete_stress_before'];gross1=z['concrete_stress_after_zero'];weak=z['post_residual'][:56]-z['old_residual'][:56]
    with np.load(tail/'Selected.npz') as z:history=z['history']
    _,_,w,v,coords,_,B,G=run_path(str(tools/'Check-TestHardHalfSteps.py'))['TestOperators'](case/'Native/MainCapacity.Operators.csv',60,309)
    operators=np.asarray([B+i*.001*G for i in (-1,0,1)])
    eq=int(np.argmax(abs(weak)));changes=np.array([-(diff[0]*v[:,:,eq]).sum(axis=1)/.002,(diff[1]*w[:,:,eq]).sum(axis=1),(diff[2]*v[:,:,eq]).sum(axis=1)/.002])
    assert abs(changes.sum()-weak[eq])<1e-9
    selected={}
    for name,i,j in [('max_force_concrete_nominal',0,225),('max_working_boundary_nominal',225,289)]:
        a=abs(gross1[:,i:j]-gross0[:,i:j]);s,k,_=np.unravel_index(a.argmax(),a.shape);selected[name]=(int(s),int(k+i))
    k=int(abs(changes[:,:225].sum(axis=0)).argmax());s=int(abs(changes[:,k]).argmax());selected['max_force_point_weak_row']=(s,k)
    model=run_path(str(here/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](np.array([operators[s,k] for s,k in selected.values()]),load(case/'Input/MaterialContract.json'),load(bench['lab']/'Adjusted.json'))
    ops=bench['create_materials'](len(selected))
    def native(st):
        ans=[]
        for i,strain in enumerate(np.einsum('pcd,d->pc',model.op,st),1):
            xx,yy,zz,xy,xz,yz=strain;ops.NDTest('SetStrain',i,xx,yy,zz,xy,yz,xz)
            stress=np.asarray(ops.NDTest('GetStress',i))[[0,1,2,3,5,4]]
            measures=ops.NDTest('GetResponse',i,'equivalentTotalStrain')
            ans.append((stress,measures))
        return ans
    def commit():
        for tag in range(1,len(selected)+1):ops.NDTest('CommitState',tag)
    for st in history[:-1]:
        outs=model.evaluate(st);model.commit(outs)
        for tag,(xx,yy,zz,xy,xz,yz) in enumerate(np.einsum('pcd,d->pc',model.op,st),1):ops.NDTest('SetStrain',tag,xx,yy,zz,xy,yz,xz)
        commit()
    def snapshot(st,anchor):
        result=model.evaluate(st);results=native(st);e=result[0]-model.prior_strain
        S=model.effective.copy();mu=model.E/(2*(1+model.nu))
        d=2*mu*e[:,:3]+(2*mu*model.nu/(1-2*model.nu))*e[:,:3].sum(axis=1)[:,None]
        for i in range(3):S[:,i,i]+=d[:,i]
        for i,(l,r) in enumerate(((0,1),(0,2),(1,2)),3):S[:,l,r]+=mu*e[:,i];S[:,r,l]=S[:,l,r]
        out=[]
        def qy(k,x,which):
            if which=='q':return model.law(k,x)
            knots,y,q,xtol,ytol=model.laws[k];hi=np.searchsorted(knots+xtol,x,side='left').clip(1,len(knots)-1);lo=hi-1
            slope=(y[hi]-y[lo])/(knots[hi]-knots[lo])
            return np.maximum(ytol,np.where(x>knots[-1]+xtol,y[-1]+(x-knots[-1])*np.maximum(0.,slope),y[lo]+(x-knots[lo])*slope))
        for n,(name,(s,k)) in enumerate(selected.items()):
            eig,V=np.linalg.eigh(S[n]);effsc=[];nomsc=[]
            for i,branch in enumerate(('T','C')):
                old=model.measures[n,i];xp=old-qy(branch,old,'q')/model.E;xnew=result[-1][n,i];den=model.E*(xnew-xp)
                effsc.append(float(qy(branch,xnew,'q')/den if den>0 else 1))
                nomsc.append(float(qy(branch,xnew,'y')/den if den>0 else 1))
            fresh=(V*(eig*np.where(eig>=0,nomsc[0],nomsc[1]))[None,:])@V.T
            expected=np.r_[np.diag(fresh),fresh[0,1],fresh[0,2],fresh[1,2]]
            stress,native_measures=results[n];assert np.max(abs(stress-anchor[s,k]))<1e-10
            assert np.max(abs(expected-stress))<1e-8 and np.max(abs(np.asarray(native_measures)-result[-1][n]))<1e-12
            out.append(dict(name=name,station=s-1,point_index_one_based=k+1,xy_mm=coords[k,:2].tolist(),trial_effective_eigenvalues_MPa=eig.tolist(),prior_Xt_Xc=model.measures[n].tolist(),
                native_Xt_Xc=list(native_measures),computed_Xt_Xc=result[-1][n].tolist(),positive_negative_effective_scales=effsc,positive_negative_nominal_scales=nomsc,
                native_stress_MPa=stress.tolist(),reconstructed_stress_error_MPa=float(max(abs(expected-stress)))))
        return out,result
    before,tr=snapshot(history[-1],gross0);commit();model.commit(tr);after,_=snapshot(history[-1],gross1)
    for b,a in zip(before,after):
        a['change_Xt_Xc']=(np.array(a['native_Xt_Xc'])-b['native_Xt_Xc']).tolist()
        a['change_nominal_stress_MPa']=(np.array(a['native_stress_MPa'])-b['native_stress_MPa']).tolist()
    ops.wipe();write(lab/'MaterialMechanism.json',dict(before_commit=before,after_zero_trial=after,governing_weak_row=eq+1,governing_post_minus_pre_MPa=float(weak[eq]),max_point_weak_change_MPa=float(changes[:,selected['max_force_point_weak_row'][1]].sum()),
        material='OpenSees 3.8.0 ASDConcrete3D. Native tabulated Xt/Xc and six nominal stresses; trial effective principal stresses reconstructed from validated constitutive update and checked by reproducing the returned nominal stresses.'))

if __name__=='__main__':
    try:
        if sys.argv[1]=='run':
            assert not (lab/'MaterialMechanism.json').exists()
            check=run_path(str(here/'Test-CoupledSpatialContinuation.py'));assert check['has_reserve'](check['memory']());start=time.monotonic()
            py=Path(os.environ['LOCALAPPDATA'])/'Programs/Python/Python312/python.exe';scratch=h['h']['prior']['scratch']
            env=dict(os.environ,PYTHONPATH=os.pathsep.join(map(str,[scratch/'CoupledEvidencePython',scratch/'OpenSeesCoupled/Lib/site-packages'])),OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1',PYTHONDONTWRITEBYTECODE='1')
            p=subprocess.run([str(py),'-B',__file__,'worker'],env=env,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,timeout=30,creationflags=subprocess.CREATE_NO_WINDOW)
            write(lab/'MaterialMechanismClosure.json',dict(seconds=time.monotonic()-start,exit_code=p.returncode));p.check_returncode()
        else:work()
    except Exception:
        (lab/(sys.argv[1]+'MaterialMechanism.error')).write_text(traceback.format_exc(),encoding='utf-8');raise
