"""ДЛЯ ТЕСТОВ. Минимакс-корректор смешанного My с независимым приложением нагрузки от нулевого поля."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
from time import monotonic

import numpy as np


API=run_path(str(Path(__file__).with_name('Test-CoupledMyMinimaxCompression.py')))
SHEAR=API['SHEAR']


def TestRisingCompression(model,anchor,previous):
    """Локальный прогноз с положительным My; управление включает также контрольные точки нулевой площади."""
    raw=model.TestRawCompression(anchor)[:,:model.nc]
    forecast=model.TestRawCompression(anchor+(anchor-previous))[:,:model.nc]
    change=forecast-raw
    active=(change>0.) & (forecast>=model.state[2][1,:,:model.nc])
    if not np.any(active):
        return None
    return tuple(map(int,np.unravel_index(np.argmax(np.where(active,change,-np.inf)),raw.shape)))


def TestMain():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--case',type=Path,required=True)
    p.add_argument('--out',type=Path,required=True)
    p.add_argument('--step',type=float,required=True)
    p.add_argument('--seconds',type=float,default=200.)
    p.add_argument('--first-load',type=float,default=1.)
    p.add_argument('--control',choices=('rising','largest'),default='rising')
    args=p.parse_args()
    if not (0.<args.seconds<=240. and 0.<args.first_load<=1. and 1.e-8<=args.step<=1.e-4):
        p.error('Шаг, начальная нагрузка или бюджет вне допустимых значений.')
    args.out.mkdir(parents=True,exist_ok=False)
    start=monotonic()
    model=SHEAR['TestModel'](args.out,args.case)
    assert np.flatnonzero(model.direction).tolist()==[2]
    true_offset=model.offset.copy()
    limits=np.fromfile(args.case/'ReadBack.bin','<f8')[:3]
    native=API['REPLAY']['CREATE'](model,0,args.out)
    metric=API['CORNER']['TestMetric'](model)
    basis=API['CORNER']['TestEquilibriumTangent'](model,metric).basis
    coords=np.zeros((3,model.nc,2))
    fields,trace,records,attempts=[],[],[],[]

    def record(field,factor,fraction):
        nonlocal coords
        row,coords=SHEAR['TestRecord'](native,model,field,factor,model.offset,model.direction,limits,np.zeros(60),coords)
        fields.append(field.copy())
        trace.append((fraction,factor))
        records.append(row)
        return row

    stop='TimeOut'
    try:
        anchor=np.zeros(60)
        # Пять постоянных усилий прикладываются долями, затем две нагрузки определяют направление My.
        for fraction,factor in [(i/4.,0.) for i in range(1,5)]+[(1.,.5*args.first_load),(1.,args.first_load)]:
            model.offset=true_offset*fraction
            anchor,_,_=SHEAR['TestSolve'](model,anchor,factor)
            record(anchor,factor,fraction)
        point=TestRisingCompression(model,fields[-1],fields[-2]) if args.control=='rising' else None
        step=args.step
        while monotonic()<start+args.seconds:
            anchor=fields[-1]
            raw=model.TestRawCompression(anchor)[:,:model.nc]
            if point is None:
                point=tuple(map(int,np.unravel_index(raw.argmax(),raw.shape)))
            current=float(model.state[2][1,point[0],point[1]])
            target=min(current+step,limits[2]*.99999)
            if target-current<=3.4e-9:
                stop='MaterialCoordinateResolution'
                break
            method=API['TestMinimax'](model,basis,anchor,trace[-1][1],target,target-current,point)
            solution,best,iterations=method.TestSolve(min(start+args.seconds,monotonic()+8.))
            attempts.append(dict(point=point,target=target,step=step,iterations=len(iterations),best=best,accepted=solution is not None))
            if solution is None:
                step*=.4
                if step<args.step/512.:
                    stop='StepResolution'
                    break
                continue
            field,factor=solution
            row=record(field,factor,1.)
            row['target']=target
            row['control_point']=point
            row['control_actual']=float(coords[point][1])
            if row['compression_use']>=.99:
                stop='NearMaterialLimit'
                break
            step=min(8.*args.step,step*1.6)
            # После смены ведущей точки управление передаётся только активно растущей мере.
            leading=tuple(map(int,np.unravel_index(coords[:,:,1].argmax(),raw.shape)))
            if coords[leading][1]>coords[point][1] and model.TestRawCompression(field)[leading]>=coords[leading][1]-1.e-10:
                point=leading
        error=float(np.max(abs(SHEAR['TestReadCoordinates'](native)-coords)))
        assert error<1.e-10
    finally:
        native.CloseTest()
        np.savez_compressed(args.out/'Fields.npz',fields=fields,trace=trace)
    proof=dict(source={n:hashlib.sha256((args.case/n).read_bytes()).hexdigest() for n in ('Input.bin','Limits.bin','ReadBack.bin')},
               records=records,attempts=attempts,seconds=monotonic()-start,budget=args.seconds,first_load=args.first_load,
               start_step=args.step,control=args.control,stop=stop,native_coordinate_error=error)
    (args.out/'Proof.json').write_text(json.dumps(proof,indent=2),encoding='utf-8')
    print(stop,len(records),max(r['factor'] for r in records),records[-1]['compression_use'],proof['seconds'])


if __name__=='__main__':
    TestMain()
