"""ДЛЯ ТЕСТОВ. Повторяет две истории полого сечения в ASDConcrete3D на двух квадратурах."""
import argparse
import hashlib
import json
import math
import os
from pathlib import Path
import struct
import sys
import traceback
from zipfile import Path as ArchivePath, ZipFile

import numpy as np
import openseespy.opensees as ops


def read_material(path):
    """Читает узлы номинальных ветвей и повреждение из фактической модели Excel."""
    raw = path.read_bytes()
    modulus, poisson, limit, single = struct.unpack_from('<3di', raw)
    assert single == 1 and limit in (.001, .0035)
    pos = 28
    args = [modulus, poisson]
    for branch in 'TC':
        size, = struct.unpack_from('<i', raw, pos)
        pos += 4
        curve = np.frombuffer(raw, '<f8', size*3, pos).reshape(size,3)
        pos += 24*size
        assert np.isfinite(curve).all() and (np.diff(curve[:,0]) > 0.).all()
        assert (curve[:,2] >= -1.e-14).all() and (curve[:,2] < 1.).all()
        for col, code in enumerate('esd'):
            args.extend(['-'+branch+code, *curve[:,col]])
    assert pos == len(raw)
    return args, limit


def read_grid(path):
    """Читает кинематику трёх станций, реальные веса и знаковые диаграммы стали."""
    raw = path.read_bytes()
    nc, count, count_steps = struct.unpack_from('<3i', raw)
    center = np.frombuffer(raw, '<f8', 2, 12)
    target_and_actual = np.frombuffer(raw, '<f8', 12, 28).reshape(6,2)
    points = np.frombuffer(raw, '<f8', 3*count, 124).reshape(count,3)
    steel_dtype = np.dtype([('hoop','<i4'),('axis','<f8',(6,)),('curve','<f8',(5,2))])
    pos = 124+points.nbytes
    steel = np.frombuffer(raw, steel_dtype, count-nc, pos)
    pos += steel.nbytes
    strains = np.frombuffer(raw, '<f8', offset=pos).reshape(count_steps,3,count,6)
    assert np.isfinite(strains).all() and (points[:,2] >= 0.).all()
    return nc, center, target_and_actual, points, steel, strains


def governing(values, points, indices=None):
    """Находит фактическую станцию и координаты максимума внутри выбранной группы."""
    station, index = np.unravel_index(values.argmax(), values.shape)
    value = float(values[station,index])
    if indices is not None:
        index = indices[index]
    return dict(use=value, station=int(station)-1, point=int(index)+1, xy=points[index,:2].tolist(), weight=points[index,2])


def replay(rows, material, compression_limit, scales):
    """Принимает каждый тензор в отдельном материале OpenSees и пересобирает шесть усилий."""
    nc, center, target_and_actual, points, steel, strains = rows
    count = len(points)
    dx,dy = (points[:,:2]-center).T
    weights = points[:,2]
    strength = steel['curve']
    curves_e, curves_s = strength[:,:,0],strength[:,:,1]
    slope = np.diff(curves_s)/np.diff(curves_e)
    es = slope[:,2]
    assert np.allclose(slope[:,1],es)
    hardening_t = slope[:,3]/(1.-slope[:,3]/es)
    hardening_c = slope[:,0]/(1.-slope[:,0]/es)
    fy_t, fy_c = curves_s[:,3],curves_s[:,1]
    plastic = np.zeros((3,len(steel)))
    backstress = np.zeros_like(plastic)
    hoops = np.flatnonzero(steel['hoop']>0)
    long = np.flatnonzero(steel['hoop']==0)
    sigma = np.empty((3,count,6))
    comp = np.empty((3,nc))
    states = []
    ops.wipe()
    ops.model('basic','-ndm',3,'-ndf',3)
    ops.logFile(os.devnull,'-noEcho')
    for tag in range(1,3*count+1):
        ops.nDMaterial('ASDConcrete3D',tag,*material,'-tangent')
    for step, field in enumerate(strains):
        terminal_step = (step == len(strains)-1)
        for index,(xx,yy,zz,xy,xz,yz) in enumerate(field.reshape(-1,6)):
            side, point = divmod(index,count)
            tag=index+1
            ops.NDTest('SetStrain',tag,xx,yy,zz,xy,yz,xz)
            a,b,c,d,e,f=ops.NDTest('GetStress',tag)
            sigma[side,point] = (a,b,c,d,f,e)
            if terminal_step and point<nc:
                comp[side,point]=ops.NDTest('GetResponse',tag,'equivalentTotalStrain')[1]
            ops.NDTest('CommitState',tag)
        epsilon = np.einsum('spc,pc->sp',field[:,nc:],steel['axis'])
        trial = es*(epsilon-plastic)
        relative = trial-backstress
        hardening = np.where(relative >= fy_t,hardening_t,hardening_c)
        increment = (relative-np.clip(relative,fy_c,fy_t))/(es+hardening)
        plastic += increment
        backstress += hardening*increment
        axial = trial-es*increment
        sigma[:,nc:] = axial[...,None]*steel['axis'][None,:,:]-sigma[:,nc:]
        limit = np.where(epsilon >= 0.,curves_e[:,4],curves_e[:,0])
        usage = epsilon/limit
        zz,xz,yz = sigma[1,:,2],sigma[1,:,4],sigma[1,:,5]
        integrands=np.array([zz,dy*zz,dx*zz,dx*yz-dy*xz,xz,yz])*weights
        forces=integrands.sum(axis=1)
        concrete_forces=integrands[:,:nc].sum(axis=1)
        states.append(dict(concrete=governing(comp/compression_limit,points) if terminal_step else None,
                           hoop=governing(usage[:,hoops],points,hoops+nc),
                           longitudinal=governing(usage[:,long],points,long+nc),
                           force=forces.tolist(),concrete_force=concrete_forces.tolist(),
                           net_rebar_force=(forces-concrete_forces).tolist()))
    ops.wipe()
    last_force=np.array(states[-1]['force'])
    return dict(steps=len(states), concrete_sites=nc, steel_points=len(steel),
                active_force_points=int((weights[:nc]>0).sum()),
                flex=np.max(abs((last_force-target_and_actual[:,0])/scales)),
                difference_from_excel=np.max(abs((last_force-target_and_actual[:,1])/scales)),
                terminal=states[-1],history=states)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('output',type=Path)
    args=parser.parse_args()
    with ZipFile(args.archive) as source:
        output = check(ArchivePath(source))
    args.output.write_text(json.dumps(output,indent=2,ensure_ascii=False)+'\n',encoding='utf-8')


def check(source):
    """Проверяет оба пути на собственном и другом наборе силовых точек."""
    output={"opensees":ops.version(),"cases":{}}
    for history_size in (100,225):
        folder=source/'Runs'/str(history_size)
        proof=json.loads((folder/'InputToResults.json').read_bytes())
        geometry=json.loads((folder/'Readback.json').read_bytes())
        assert proof['strength'][2][51]=='OK' and proof['actualForcePointCount']==history_size
        scales=geometry['area_mm2']*np.array([1.,geometry['length_mm'],geometry['length_mm'],geometry['length_mm'],1.,1.])
        paths={n:folder/f'TestHollowGrid{n}.bin' for n in (100,225)}
        paths['material']=folder/'TestHollowMaterial.bin'
        material,limit=read_material(paths['material'])
        grids={n:read_grid(paths[n]) for n in (100,225)}
        c0,c1=(grids[n][0] for n in (100,225))
        np.testing.assert_allclose(grids[100][4]['axis'],grids[225][4]['axis'],atol=1.e-14,rtol=0.)
        np.testing.assert_allclose(grids[100][5][:,:,c0:],grids[225][5][:,:,c1:],atol=1.e-13,rtol=0.)
        curve,peak=geometry['curve'],geometry['peak']
        own=grids[history_size]
        assert math.isclose(peak[1],proof['strength'][2][37],rel_tol=1.e-12)
        peak_index=curve.index(peak)
        assert peak_index+1==len(own[5]), (peak_index,len(own[5]))
        curve=curve[:peak_index+1]
        results={}
        factor=np.array(curve)[:,1]
        # Qx и момент его эксцентриситета масштабируются одновременно.
        direction=np.array([0.,0.,0.,240000.,12000.,0.])
        constant=own[2][:,0]-peak[1]*direction
        loads=np.array(proof['loadsAtPoint'])*[1000.,1.e6,1.e6,1.e6,1000.,1000.]
        centered=loads.copy()
        centered[1]-=20.*loads[0]
        centered[2]+=15.*loads[0]
        centered[3]+=15.*loads[5]+20.*loads[4]
        np.testing.assert_allclose(constant+direction,centered,rtol=1.e-12,atol=1.e-7)
        target_after=np.array([constant+t*direction for t in factor])
        design_index=int(np.flatnonzero(factor==1.)[0])
        for plan,grid in grids.items():
            parsed=replay(grid,material,limit,scales)
            for i,(state,t) in enumerate(zip(parsed['history'],factor,strict=True)):
                target=t*centered if i<=design_index else target_after[i]
                state['lambda']=float(t)
                state['residual_mpa']=float(max(abs((np.array(state['force'])-target)/scales)))
                state['residual_ratio']=state['residual_mpa']/(.0001+.001*max(abs(target/scales)))
            parsed['maximum_residual_mpa']=max(s['residual_mpa'] for s in parsed['history'])
            parsed['maximum_residual_ratio']=max(s['residual_ratio'] for s in parsed['history'])
            results[plan]=parsed
        selected=results[history_size]
        alternate=results[225 if history_size == 100 else 100]
        tolerance=.0001+.001*float(max(abs(own[2][:,0]/scales)))
        selected['nominal_tolerance_mpa']=tolerance
        assert selected['maximum_residual_ratio'] <= 1.+1.e-7, (history_size, selected['maximum_residual_ratio'])
        assert selected['difference_from_excel'] <= 2.e-8
        assert alternate['flex'] > tolerance
        for key in ('concrete','hoop','longitudinal'):
            a,b=(result['terminal'][key] for result in (selected,alternate))
            assert abs(a['use']-b['use']) <= 1.e-9 and a['station']==b['station']
            np.testing.assert_allclose(a['xy'],b['xy'],rtol=0.,atol=1.e-10)
        np.testing.assert_allclose(selected['terminal']['net_rebar_force'],alternate['terminal']['net_rebar_force'],rtol=0.,atol=1.e-6)
        output['cases'][history_size] = dict(lambda_limit=peak[1], points=results, hashes={str(n):hashlib.sha256(p.read_bytes()).hexdigest() for n,p in paths.items()})
        print(history_size, peak[1], {n:(p['terminal']['concrete']['use'],p['terminal']['hoop']['use'],p['flex']) for n,p in results.items()},flush=True)
    ops.wipe()
    return output


if __name__=='__main__':
    try:
        main()
    except Exception:
        Path(sys.argv[2]).with_suffix('.failure.txt').write_text(traceback.format_exc(),encoding='utf-8')
        raise
