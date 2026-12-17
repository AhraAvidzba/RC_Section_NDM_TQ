"""ДЛЯ ТЕСТОВ. Сравнение двух знаков нагрузки при общей конечной мере сжатия бетона."""

import argparse
import json
from pathlib import Path
from runpy import run_path
import subprocess
import sys
from zipfile import ZipFile, Path as ZipPath

import numpy as np
from scipy.optimize import root


SIGNED = run_path(str(Path(__file__).with_name('Test-CoupledRecipeSingles.py')))


def solve(folder, component, sign, use):
    """Фиксирует предысторию своего знака. Не записывает новую точку в активные материалы."""
    modules = run_path(str(Path(__file__).with_name('Test-CoupledCompositeMyQx.py')))['test_operators']()
    case = folder/(component+sign)
    grid,_,saved = SIGNED['MATRIX']['SHIFT']['read_case'](case)
    args,limit = modules['DATA']['read_material'](case/'TestHollowMaterial.bin')
    sec = modules['REBALANCE']['Operator'](folder/'TestHollowEquations.bin',grid)
    fields,history,_ = SIGNED['fields'](sec,grid,saved,case)
    material = saved['criterion']
    assert material['reason']=='material' and material['limit_kind']==2
    assert saved['peak']==saved['curve'][-1] and .99<=use<=1.
    direction = np.array(saved['loads'])*[1.e3,1.e6,1.e6,1.e6,1.e3,1.e3]
    assert np.count_nonzero(direction)==1 and saved['offset']==[0.,0.]
    law = modules['Equilibrium'](sec,args,limit,direction,False)
    witness = modules['CompressionWitness'](modules['OPS'],sec,args,limit)
    for x,strain in zip(fields[:-1],history[:-1],strict=True):
        law.material.response(strain,accept=True)
        witness.commit(witness.evaluate(x))
    index = (material['station']+1)*sec.nc+material['point']-1
    assert 0<=index<3*sec.nc and witness.model.measures[index,1]<limit*use
    scale = saved['peak'][1]
    tol = modules['tolerance'](direction*scale,sec)
    start = law.coordinates(fields[-1])
    before = law.evaluate(start,direction*scale,verify=True)
    assert max(before['weak'],before['force_error'])<=tol
    last = witness.evaluate(law.basis@start)
    assert abs(last[-1][index,1]/limit-material['utilization'])<1.e-8

    def residual(z):
        target = direction*(z[-1]*scale)
        y = z[:-1]
        measure = witness.evaluate(law.basis@y)[-1][index,1]/limit
        return np.r_[law.evaluate(y,target)/tol, (measure-use)/.001]

    # Численное построение одного якобиана требует пробы по каждому неизвестному.
    result = root(residual,np.r_[start,1.],method='hybr',options=dict(maxfev=max(240,8*(len(start)+2)),xtol=1.e-10,factor=.5))
    factor = result.x[-1]*scale
    y = result.x[:-1]
    check = law.evaluate(y,direction*factor,verify=True)
    usage = max(check['weak'],check['force_error'])/check['tolerance']
    measured = witness.verify_leader(witness.evaluate(law.basis@y))
    steel = law.material.steel_criteria()
    assert result.success and usage<1.e-5 and abs(measured-use)<1.e-9 and max(steel.values())<1., (
        component,sign,result.message,usage,measured,use,steel,max(abs(result.fun)))
    assert max(abs((law.gauge @ (law.basis@y))*30000.))<check['tolerance']
    move = law.norm(y-start)
    last_step = law.norm(start-law.coordinates(fields[-2]))
    assert 0.<move<last_step and abs(factor-scale)<=material['lambda_error']
    return dict(original_lambda=scale,original_use=material['utilization'],
                original_residual_fraction=max(before['weak'],before['force_error'])/tol,
                lambda_corrected=factor,residual_fraction=usage,corrected_use=measured,
                calls=int(result.nfev),relative_field_move=move/last_step,steel=steel,
                strain=(law.strain@y).tolist())


def compare(archive,component,*,common):
    """Различает отличие последней поправки и расхождение накопленной материальной истории."""
    with ZipFile(archive) as source:
        folder = ZipPath(source)
        data = [SIGNED['READ'](folder/(component+sign)/'Readback.json') for sign in SIGNED['SIGNS']]
        assert data[0]['loads']==[-x for x in data[1]['loads']]
        use = sum(d['criterion']['utilization'] for d in data)/2.
        assert data[0]['criterion']['point']==data[1]['criterion']['point']
        if data[0]['criterion']['station']!=-data[1]['criterion']['station']:
            # При равенстве всех станций первый максимум может остаться на одной и той же стороне.
            point = data[0]['criterion']['point']-1
            for sign in SIGNED['SIGNS']:
                grid,_,_ = SIGNED['MATRIX']['SHIFT']['read_case'](folder/(component+sign))
                local = grid[-1][:,:,point,:]
                assert np.max(abs(local-local[:,1:2,:]))<1.e-12
    sides = {}
    fields = []
    for sign,saved in zip(SIGNED['SIGNS'],data,strict=True):
        measure = use if common else saved['criterion']['utilization']
        command = [sys.executable,'-B','-X','utf8',__file__,str(archive),component,'--side',sign,'--use',str(measure)]
        child = subprocess.run(command,capture_output=True)
        if child.returncode:
            raise RuntimeError(child.stderr.strip()[-1000:].decode('utf-8','replace'))
        sides[sign] = json.loads(child.stdout)
        fields.append(np.array(sides[sign].pop('strain')))
    difference = max(abs((fields[1]-fields[0][::-1]*SIGNED['TENSOR']).ravel()))
    scale = max(abs(fields[0]).max(),abs(fields[1]).max())
    lam = [a['lambda_corrected'] for a in sides.values()]
    drift = abs(lam[0]-lam[1])/max(lam)
    return dict(component=component,common_use=use if common else None,relative_lambda_difference=drift,
                max_strain_difference=difference,relative_strain_difference=difference/scale,**sides)


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('component',choices=('T','Qx','Qy'))
    parser.add_argument('--output',type=Path)
    parser.add_argument('--side',choices=SIGNED['SIGNS'],help=argparse.SUPPRESS)
    parser.add_argument('--use',type=float,help=argparse.SUPPRESS)
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    if args.side:
        with ZipFile(args.archive) as source:
            print(json.dumps(solve(ZipPath(source),args.component,args.side,args.use),allow_nan=False))
        raise SystemExit()
    summary = dict(at_recorded_use=compare(args.archive,args.component,common=False),
                   at_common_use=compare(args.archive,args.component,common=True))
    if args.output:
        SIGNED['MATRIX']['MATRIX']['write_json'](args.output,summary)
    for key in ('relative_lambda_difference','relative_strain_difference'):
        assert summary['at_common_use'][key]<=1.e-6, (args.component,key,summary['at_common_use'][key])
    print(json.dumps(summary,allow_nan=False))
