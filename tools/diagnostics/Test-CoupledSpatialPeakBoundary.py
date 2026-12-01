"""ДЛЯ ТЕСТОВ. Повторяет поля двух пространственных пиков из Excel на плотной границе бетона."""

import argparse
from concurrent.futures import ThreadPoolExecutor
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
from time import perf_counter
import traceback


def TestInspect(args):
    """Принимает только фактические бинарные поля и историю VBA и проверяет усилия и деформации на трёх станциях."""
    import numpy as np
    lab=args.runs/args.path_name
    run=json.loads((lab/'Run.json').read_bytes())
    primary=json.loads((lab/'Independent.json').read_bytes())
    assert run['status']=='observed_first_maximum_and_drop' and primary['all_native_states_independently_strict']
    selected=run['first_maximum']['top'] if args.endpoint=='peak' else run['drop']['first_endpoint']
    end=selected['index']
    points=[p for p in run['records'] if p['accepted_by_test'] and p['index']<=end]
    assert points[-1]['index']==end
    accepted_ids={p['index'] for p in run['records'] if p['accepted_by_test']}
    checks={}
    for item in primary['results']:
        index=item['index']
        if index < 0:
            assert item['committed_into_main_path'] is False and (lab/'LeftWitness.json').is_file()
            continue
        assert index in accepted_ids and index not in checks
        if 'committed_into_main_path' in item:
            assert item['committed_into_main_path'] is True
        checks[index]=item
    assert set(checks)==accepted_ids
    read=run_path(str(args.helpers/'TestFixedProjectionVBA.py'))['TestReadPacket']
    make=run_path(str(args.helpers/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext']
    operator=args.dense/'Native/MainCapacity.Operators.csv'
    selection=json.loads((args.dense/'DenseOperatorSelection.json').read_bytes())
    assert hashlib.sha256(operator.read_bytes()).hexdigest().upper()==selection['merged_SHA256']
    assert selection['source_SHA256']==run['operators_sha256'] and selection['source_force_steel_G_and_L_rows_unchanged']
    source=args.case
    for leaf in ('MaterialContract.json','SteelContract.json','PhysicalLimits.bin','CapacityLoad.bin'):
        assert (source/'Input'/leaf).read_bytes()==(args.gate/'NMTQFirstPeak/Input'/leaf).read_bytes()
    with np.load(source/'Native/PeakSnapshots.npz',allow_pickle=False) as archive:
        fields=list(archive['case01_prefix'].reshape(-1,60))
    assert len(fields)==12
    n=selection['dense_concrete_points']
    ctx=make(source,n,operator)
    ctx.ops.logFile(os.devnull,'-noEcho')
    grade=ctx.test_steel_contract['grades']
    t=np.where(ctx.long,grade['A400']['tension_limit'],grade['A240']['tension_limit'])
    c=np.where(ctx.long,grade['A400']['compression_limit'],grade['A240']['compression_limit'])
    proof=[]
    try:
        for field in fields:
            ctx.ResponseTest(field,True)
        for row in points:
            i=row['index']
            folder=lab/f'{i:02}_spatial'
            packet=folder/'Native/ExactArcProbe.bin'
            h=read(folder/'Input/SelectedHistory.bin',b'NDMMAINHIST00003')
            assert h[3][0]==len(fields) and np.array_equal(h[5::2],fields)
            assert hashlib.sha256(packet.read_bytes()).hexdigest().upper()==row['packet_sha256']
            info,projection,_,field,forces,base,direction,_,task=read(packet,b'NDMARCEXACT00001')
            assert info[0]==1 and info[2]==row['vba_lambda'] and np.array_equal(h[1],base) and np.array_equal(h[2],direction)
            _,errors,actual,_=ctx.EvaluateTest(field,info[2],base,direction,projection,task[0],0.)
            assert max(errors)<=run['strict_MPa']
            np.testing.assert_allclose(errors,checks[i]['scaled_errors_MPa'],atol=1.e-9,rtol=0.)
            np.testing.assert_allclose(actual-forces,checks[i]['actual_minus_VBA_N_Nmm'],atol=1.e-6,rtol=0.)
            strain=np.einsum('spcd,d,pc->sp',ctx.op[:,n:],field,ctx.axis[n:])
            steel=float(np.max(abs(strain)/np.where(strain>=0.,t,c)))
            assert steel<=1.
            proof.append(dict(index=i,factor=float(info[2]),packet_sha256=row['packet_sha256'],max_error_MPa=float(max(errors)),steel_use=steel))
            if i!=end:
                ctx.ResponseTest(field,True)
                fields.append(field)
        count=len(ctx.coords)
        values=np.asarray([ctx.ops.NDTest('GetResponse',side*count+p+1,'equivalentTotalStrain')
                           for side in range(3) for p in range(n)]).reshape(3,n,2)
        _,limit,tension,_=struct.unpack('<i2di',(source/'Input/PhysicalLimits.bin').read_bytes())
        assert limit>0. and tension==0. and np.isfinite(values).all()
        station,point=np.unravel_index(values[:,:,1].argmax(),(3,n))
        use=float(values[station,point,1]/limit)
        result=dict(path=run['name'],endpoint=args.endpoint,target_index=end,factor=float(selected['lambda_value']),
                    accepted_fields_after_prefix=len(points),records=proof,governing_point=int(point)+1,governing_station=int(station)-1,
                    governing_xy_mm=ctx.coords[point,:2].tolist(),endpoint_maximum_Xc=float(values[:,:,1].max()),
                    endpoint_concrete_compression_use=use,endpoint_boundary_only_use=float(values[:,selection['force_points']:,1].max()/limit),
                    endpoint_max_steel_use=proof[-1]['steel_use'],checked_concrete_station_pairs=int(values.size//2),
                    admissible=use<=1.,dense_operator_sha256=selection['merged_SHA256'],run_sha256=hashlib.sha256((lab/'Run.json').read_bytes()).hexdigest())
    finally:
        ctx.CloseTest()
    args.output.write_text(json.dumps(result,ensure_ascii=False,indent=2,allow_nan=False)+'\n',encoding='utf-8')


def TestMain():
    """Ведёт раздельный счёт времени и памяти для каждой физической истории и её конечного состояния."""
    parser=argparse.ArgumentParser(description=__doc__)
    for name in ('case','gate','runs','dense','output'):
        parser.add_argument('--'+name,type=Path,required=True)
    parser.add_argument('--helpers',type=Path,default=Path('tmp/material-consistency'))
    parser.add_argument('--path-name',choices=('FullIncoming','HalfIncoming'),help=argparse.SUPPRESS)
    parser.add_argument('--endpoint',choices=('peak','drop'),help=argparse.SUPPRESS)
    args=parser.parse_args()
    if args.endpoint:
        try:
            TestInspect(args)
        except Exception:
            args.output.with_suffix('.error.txt').write_text(traceback.format_exc(),encoding='utf-8')
            raise
        return
    if args.output.exists():
        raise FileExistsError(args.output)
    guard=run_path(str(Path(__file__).with_name('Test-CoupledMaterialPartition.py')))['TestFreeMemory']
    folder=args.helpers/args.output.stem
    folder.mkdir()
    def TestRun(item):
        path,endpoint=item
        reserve=guard()
        dest=folder/(path+'_'+endpoint+'.json')
        command=[sys.executable,'-B',__file__,'--case',str(args.case),'--gate',str(args.gate),'--runs',str(args.runs),
                 '--dense',str(args.dense),'--helpers',str(args.helpers),'--output',str(dest),'--path-name',path,'--endpoint',endpoint]
        start=perf_counter()
        try:
            job=subprocess.run(command,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,timeout=60,creationflags=subprocess.CREATE_NO_WINDOW)
            code=job.returncode
        except subprocess.TimeoutExpired:
            code=None
        row=dict(path=path,endpoint=endpoint,exit_code=code,wall_s=perf_counter()-start,maximum_s=60,memory_before=reserve)
        if code==0:
            row.update(json.loads(dest.read_bytes()))
        elif dest.with_suffix('.error.txt').exists():
            row['error']=dest.with_suffix('.error.txt').read_text(encoding='utf-8')
        return row
    with ThreadPoolExecutor(max_workers=2) as pool:
        records=list(pool.map(TestRun,[(p,e) for p in ('FullIncoming','HalfIncoming') for e in ('peak','drop')]))
    good=all(r['exit_code']==0 and r['admissible'] for r in records)
    args.output.write_text(json.dumps(dict(verified=good,paths=records,force_points=225,boundary_points=342,steel_points=20,
                                          global_capacity_confirmed=False),indent=2,allow_nan=False)+'\n',encoding='utf-8')
    print('verified',good,len(records))
    if not good:
        raise SystemExit(1)


if __name__=='__main__':
    TestMain()
