"""ДЛЯ ТЕСТОВ. Сверяет реальные пробы контроллера Excel с равновесием на сохранённой истории."""
import argparse
from collections import Counter, defaultdict
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct

import numpy as np


TOOLS = Path(__file__).parent
REPLAY = run_path(str(TOOLS/'Test-CoupledSteelCornerReplay.py'))
CORNER = run_path(str(TOOLS/'Test-CoupledSteelCorner.py'))


def TestReadProbes(path):
    data = path.read_bytes()
    version,count = struct.unpack_from('<ii',data)
    if version!=1 or count<0:
        raise ValueError('Неверная шапка массива проб.')
    offset = 8
    records=[]
    for _ in range(count):
        columns=[]
        for expected in (32,60,60,60,60,60,6):
            width,=struct.unpack_from('<i',data,offset)
            if width!=expected:
                raise ValueError('Неверная размерность столбца пробы.')
            columns.append(np.frombuffer(data,'<f8',width,offset+4))
            offset+=4+8*width
        records.append(columns)
    if offset!=len(data):
        raise ValueError('Неверная длина записи контроллера.')
    return records


def TestMain():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case',type=Path,required=True)
    parser.add_argument('--reference',type=Path,required=True)
    parser.add_argument('--out',type=Path,required=True)
    args=parser.parse_args()
    args.out.mkdir(parents=True,exist_ok=False)
    source=args.case
    for name in ('Input.bin','Limits.bin','ReadBack.bin'):
        assert (source/name).read_bytes()==(args.reference/name).read_bytes()
    logged=REPLAY['TestColdFields'](source)
    indices=defaultdict(list)
    for i,(field,*_) in enumerate(logged):
        indices[field.tobytes()].append(i)
    probes=TestReadProbes(source/'ArcProbes.bin')
    phases=Counter(int(entry[0][1]) for entry in probes)
    decisions={}
    for packet,*_ in probes:
        if int(packet[1])==2:
            decisions[(int(packet[0]),int(packet[2]))]=int(packet[18])
    by_anchor=defaultdict(list)
    unmatched=0
    for packet,projection,seed,anchor,previous,trial,actual in probes:
        if int(packet[1])!=1:
            continue
        choices=[i for i in indices[anchor.tobytes()] if i>0 and np.array_equal(previous,logged[i-1][0])]
        if len(choices)!=1:
            unmatched+=1
            continue
        group=int(packet[0])
        probe=int(packet[2])
        by_anchor[choices[0]].append((packet,projection,seed,trial,actual,decisions.get((group,probe))))
    model=CORNER['SHEAR']['TestModel'](args.out,source)
    native=REPLAY['CREATE'](model,0,args.out)
    limits=np.fromfile(source/'ReadBack.bin','<f8')[:3]
    metric=CORNER['TestMetric'](model)
    offset=model.offset.copy()
    zero=np.zeros(60)
    coords=np.zeros((3,model.nc,2))
    records=[]
    try:
        for i,(field,fraction,factor,_) in enumerate(logged):
            model.offset=fraction*offset
            prior_coords=coords
            _,coords=CORNER['SHEAR']['TestRecord'](native,model,field,factor,model.offset,model.direction,limits,zero,coords)
            for packet,projection,seed,trial,actual,retained in by_anchor[i]:
                row=dict(anchor=i+1,probe=int(packet[2]),lambda_anchor=factor,
                         requested_step=float(packet[12]),raw_solved=bool(packet[17]),retained=retained,
                         iterations=int(packet[22]),result_code=int(packet[23]))
                records.append(row)
                if int(packet[21])!=1:
                    continue
                assert int(packet[17])==1
                candidate=float(packet[24])
                direction=metric@(field-logged[i-1][0])
                movement=metric@(trial-field)
                length=np.linalg.norm(movement)
                advance=float(direction@movement/np.linalg.norm(direction))
                _,errors,tol,concrete,steel,_=model.TestEvaluate(trial,candidate)
                _,external,forces,_=native.EvaluateTest(trial,candidate,model.offset,model.direction,zero,0.,0.)
                seed_length=float(np.linalg.norm(metric@(seed-field))) if packet[16] else None
                force_difference=float(np.max(abs((forces-actual)/model.force_scales)))
                ratio=float(max(max(errors),max(external))/tol)
                target=float(packet[14]-packet[9])
                coordinate=float(projection@(trial-field))
                row.update(candidate=candidate,length=float(length),advance=advance,control_advance=coordinate,
                           cosine=advance/length if length else None,requested_target_delta=target,
                           seed_length=seed_length,concrete=concrete,steel=steel,error_ratio=ratio,
                           force_difference_MPa=force_difference)
                if i>=1:
                    from_state=model.TestResponse(trial)[1][2][:,:,:model.nc].transpose(1,2,0)
                    positive=model.coords[:model.nc,2]>0.
                    row['new_internal_strain_at_force_points']=np.max((from_state-coords)[:,positive,:],axis=(0,1)).tolist()
                    row['preceding_internal_increment']=np.max((coords-prior_coords)[:,positive,:],axis=(0,1)).tolist()
        err=float(np.max(abs(CORNER['SHEAR']['TestReadCoordinates'](native)-coords)))
        assert err<1.e-10
    finally:
        native.CloseTest()
    same_history=all((source/name).read_bytes()==(args.reference/name).read_bytes() for name in ('History.bin','LoadTrace.bin'))
    result=dict(source={n:hashlib.sha256((source/n).read_bytes()).hexdigest() for n in ('History.bin','LoadTrace.bin','ArcProbes.bin')},
                native_coordinate_error=err,matched_predecessor=len(records),unmatched_predecessor=unmatched,
                same_reference_history=same_history,states=len(logged),phases=dict(phases),records=records)
    (args.out/'Proof.json').write_text(json.dumps(result,indent=2),encoding='utf-8')
    print('states',len(logged),'same reference',same_history,'initial trials:',len(records),'unmatched:',unmatched)
    for row in records:
        if row['anchor']>=83:
            print(row['anchor'],row['probe'],row['raw_solved'],row['retained'],row['requested_step'],row.get('cosine'),row.get('candidate'))


if __name__=='__main__':
    TestMain()
