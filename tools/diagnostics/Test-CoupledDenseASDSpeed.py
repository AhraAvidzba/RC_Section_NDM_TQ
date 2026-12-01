"""Сравнивает все Xt и Xc ускоренного обновления с прямыми чтениями OpenSees на одних и тех же полях."""
import concurrent.futures
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import subprocess
import sys
import time
import traceback

repo=Path(__file__).resolve().parents[2];here=Path(__file__).resolve().parent
source=run_path(str(here/'Test-CoupledFullBranchFromPeak.py'))
base,old,case=source['scratch'],source['lab'],source['case']
lab=base/'FullNMTQDenseASDResponseBenchmark_20261201'
load=source['load'];write=source['write']
contract=case/'Input/MaterialContract.json'

def create_materials(count):
    import openseespy.opensees as ops
    c=load(contract);args=[c['concrete_E_MPa'],c['poisson']]
    for k,nodes in c['uniaxial_tables'].items():
        for i,col in enumerate(('e','s','d')):args.extend(['-'+k+col,*[p[i] for p in nodes]])
    assert ops.version()=='3.8.0'
    ops.wipe();ops.model('basic','-ndm',3,'-ndf',3);ops.logFile(os.devnull,'-noEcho')
    for tag in range(1,count+1):ops.nDMaterial('ASDConcrete3D',tag,*args,'-tangent')
    return ops

def archive():
    import numpy as np
    with np.load(old/'Setup.npz') as z:op=z['op'];prefix=z['prefix']
    raw=load(old/'Run.json')
    states=list(prefix)
    for row in raw['records']:
        if row['accepted']:
            with np.load(old/f"Probe{row['trial']:02}.npz") as a:states.append(a['state'][:60])
    assert len(states)==26
    return op,np.asarray(states)

def vector():
    import numpy as np
    op,states=archive()
    ops=create_materials(1);adjusted={k:list(ops.NDTest('GetResponse',1,k)) for k in ('Te','Ts','Tq','Ce','Cs','Cq')}
    ops.wipe();write(lab/'Adjusted.json',adjusted)
    cls=run_path(str(here/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures']
    model=cls(op,load(contract),adjusted);out=[]
    begin=time.perf_counter()
    for state in states:
        answer=model.evaluate(state);model.commit(answer);out.append(answer[-1])
    duration=time.perf_counter()-begin
    np.save(lab/'Vector.npy',np.asarray(out));np.save(lab/'Strains.npy',np.einsum('spcd,id->ispc',op,states).reshape(len(states),-1,6))
    write(lab/'Vector.json',dict(seconds=duration,shape=[len(states),1701,2],native_adjusted_table=True))

def block(first,count):
    import numpy as np
    strains=np.load(lab/'Strains.npy',mmap_mode='r')[:,first:first+count];vals=np.zeros((len(strains),count,2));ops=create_materials(count)
    try:
        for j,step in enumerate(strains):
            for tag,(xx,yy,zz,xy,xz,yz) in enumerate(step,1):
                ops.NDTest('SetStrain',tag,xx,yy,zz,xy,yz,xz);vals[j,tag-1]=ops.NDTest('GetResponse',tag,'equivalentTotalStrain');ops.NDTest('CommitState',tag)
        np.save(lab/f'Native{first:04}_{count:02}.npy',vals)
    finally:ops.wipe()

def execute(*args,timeout):
    common=run_path(str(here/'Test-CoupledSpatialContinuation.py'))
    assert common['has_reserve'](common['memory']())
    basepy=Path(os.environ['LOCALAPPDATA'])/'Programs/Python/Python312/python.exe'
    env=dict(os.environ,PYTHONPATH=os.pathsep.join(map(str,[base/'CoupledEvidencePython',base/'OpenSeesCoupled/Lib/site-packages'])),OPENBLAS_NUM_THREADS='1',OMP_NUM_THREADS='1',PYTHONDONTWRITEBYTECODE='1')
    p=subprocess.run([str(basepy),'-B',__file__,*map(str,args)],env=env,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,timeout=timeout,creationflags=subprocess.CREATE_NO_WINDOW)
    if p.returncode:raise RuntimeError(args)

def compare(all_positions):
    import numpy as np
    early=[(30,5),(370,5),(1000,5),(1467,5)]
    ranges=[(i,min(48,1701-i)) for i in range(0,1701,48)] if all_positions else early
    if not all_positions:
        lab.mkdir();execute('vector',timeout=30)
    vector=np.load(lab/'Vector.npy',mmap_mode='r');begin=time.perf_counter()
    with concurrent.futures.ThreadPoolExecutor(max_workers=4) as pool:
        list(pool.map(lambda p:execute('block',*p,timeout=48),ranges))
    elapsed=time.perf_counter()-begin;errors=np.zeros(2);where=None
    for i,k in ranges:
        actual=np.load(lab/f'Native{i:04}_{k:02}.npy')
        delta=abs(actual-vector[:,i:i+k])
        m=delta.max(axis=(0,1))
        if max(m)>max(errors):
            j,p,c=np.unravel_index(np.argmax(delta),delta.shape);where=dict(step=int(j+1),location=int(i+p),component=int(c),native=float(actual[j,p,c]),vector=float(vector[j,i+p,c]))
        errors=np.maximum(errors,m)
    data=dict(certified=bool(errors.max()<=1.e-12),positions=sum(k for _,k in ranges),histories=len(vector),max_abs_error_Xt_Xc=errors.tolist(),worst=where,real_native_wall_s=elapsed,vector_26_full_fields_s=load(lab/'Vector.json')['seconds'],
        material_sha256=source['sha'](contract),capture_digest=source['sha'](old/'Setup.npz'))
    write(lab/('All.json' if all_positions else 'Pilot.json'),data);print(data)
    if not data['certified']:raise ValueError('Measured ASD mismatch')

if __name__=='__main__':
    k=sys.argv[1]
    try:
        if k=='vector':vector()
        elif k=='block':block(int(sys.argv[2]),int(sys.argv[3]))
        elif k in ('pilot','all'):compare(k=='all')
    except Exception:
        if lab.exists():(lab/(k+''.join(sys.argv[2:])+'.error')).write_text(traceback.format_exc(),encoding='utf-8')
        raise
