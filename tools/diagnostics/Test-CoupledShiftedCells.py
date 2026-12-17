"""ДЛЯ ТЕСТОВ. Сверяет координаты, положительные веса и интегралы бикубического поля."""
from argparse import ArgumentParser
import json
import math
from pathlib import Path
from runpy import run_path
import traceback
from zipfile import ZipFile, Path as ZipPath

import numpy as np
from scipy.linalg import eigvalsh
from scipy.spatial.distance import pdist


HERE = Path(__file__).parent
CTRL = run_path(str(HERE/'Test-CoupledHollowDirectPoints.py'))
READ = CTRL['API']


def gram(points):
    """Возвращает интегралы всех попарных произведений бикубических функций на коробке."""
    basis = CTRL['basis'](points)
    return (basis.T * points[:,2]) @ basis


def direct_correction(initial, reference):
    """Независимо находит поправки к координатам и весам по хордам и SVD."""
    def matrices(points):
        x,y = (points[:,:2]/[250.,400.]).T
        px = np.polynomial.legendre.legvander(x,6)
        py = np.polynomial.legendre.legvander(y,6)
        derivative = np.polynomial.legendre.legder(np.eye(7))
        def product(a,b):
            return (a[:,:,None]*b[:,None,:]).reshape(len(x),49).T
        return (product(px,py),product(px[:,:6]@derivative,py)/250.,
                product(px,py[:,:6]@derivative)/400.)
    goal = matrices(reference)[0] @ reference[:,2]
    h = np.sqrt(goal[0]/len(initial))
    p = initial.copy()
    errors = []
    for _ in range(10):
        v,dx,dy = matrices(p)
        w = p[:,2]
        residual = goal - v @ w
        errors.append(float(np.max(abs(residual))/goal[0]))
        if errors[-1] < 1.e-11:
            return p, errors
        j = np.hstack([dx*w*h,dy*w*h,v*w])
        delta,_,rank,_ = np.linalg.lstsq(j,residual,rcond=None)
        assert rank == 49
        delta = delta.reshape(3,-1).T
        p[:,:2] += h*delta[:,:2]
        p[:,2] *= 1.+delta[:,2]
        assert (p[:,2] > 0.).all()
    raise ArithmeticError('Не восстановлены моменты по независимым срезам.')


def read_case(folder, request=100):
    """Сверяет исходные данные схемы с координатами выгруженной истории."""
    grid = READ['read_grid'](folder/f'TestHollowGrid{request}.bin')
    nc,_,_,points,_,history = grid
    plan = points[:nc][points[:nc,2]>0.]
    saved = json.loads((folder/'Readback.json').read_bytes())
    assert saved['target']==request and len(plan)==len(saved['points'])
    assert (plan[:,2]>0.).all() and np.isfinite(plan).all()
    np.testing.assert_allclose(plan[:,:2], saved['points'], atol=1.e-7,rtol=0.)
    assert np.isclose(saved['curve'][len(history)-1][1],saved['peak'][1],rtol=1.e-12)
    return grid, plan, saved


def circle_check(p):
    """Использует аналитические моменты единичного диска, включая все нечётные интегралы."""
    x,y = (p[:,:2]/250.).T
    assert (x*x+y*y<1.).all()
    errors = []
    for i in range(7):
        for j in range(7):
            exact = 0. if i%2 or j%2 else (math.gamma((i+1)/2.)*math.gamma((j+1)/2.) /
                                          math.gamma(2.+(i+j)/2.))
            approx = p[:,2] @ (x**i * y**j) / 250.**2
            errors.append(abs(approx-exact)/math.pi)
    assert max(errors)<1.e-10
    return max(errors)


def replay_to_peak(grid, saved, material, limit):
    """Восстанавливает все шесть усилий до возвращённого максимума, включая перенос от эксцентриситета."""
    size = len(grid[-1])
    factor = np.array(saved['curve'])[:size,1]
    at, = np.flatnonzero(factor==1.)
    mask = saved['mask']
    direction = np.array([bool(mask & (1<<j)) for j in range(6)])
    loads = np.array(saved['loads'])*[1.e3,1.e6,1.e6,1.e6,1.e3,1.e3]
    target = np.where(direction[None,:] | (np.arange(size)[:,None] <= at),factor[:,None],1.)*loads
    dx,dy = saved['offset']
    target[:,1] += dy*target[:,0]
    target[:,2] += dx*target[:,0]
    target[:,3] += dx*target[:,5] - dy*target[:,4]
    np.testing.assert_allclose(grid[2][:,0],target[-1],atol=1.e-6,rtol=1.e-13)
    scales = saved['area_mm2']*np.array([1.,*([saved['length_mm']]*3),1.,1.])
    proof = READ['replay'](grid,material,limit,scales)
    force = np.array([r['force'] for r in proof['history']])
    error = np.max(abs((force-target)/scales),axis=1)
    usage = error/(.0001+.001*np.max(abs(target/scales),axis=1))
    assert max(usage) <= 1.+1.e-8 and proof['difference_from_excel'] < 2.e-8
    return proof,usage,scales


def check_history(folder, name, reference=None, plans=None, *, expected_mask=None):
    """Проверяет историю с определяющим сжатием бетона и при необходимости повторяет интегрирование."""
    grid,p,saved = read_case(folder)
    if expected_mask is None:
        expected_mask = 16 if name.startswith('Qx') else 63 if name.startswith('Circle') else 32
    assert saved['mask'] == expected_mask
    material,limit = READ['read_material'](folder/'TestHollowMaterial.bin')
    proof,usage,scales = replay_to_peak(grid,saved,material,limit)
    assert .99 <= proof['terminal']['concrete']['use'] <= 1.
    result = dict(steps=proof['steps'],maximum=saved['curve'][proof['steps']-1][1],
                  max_use=max(usage),peak_error_mpa=proof['difference_from_excel'],
                  terminal=proof['terminal'])
    if reference is not None:
        # Повтор всего нагружения на контрольных хордах. Напряжения стали в пределах истории фиксированы.
        nc,center,_,pts,_,history = grid
        v = CTRL['basis'](pts[:nc])
        coefs = np.einsum('ip,tpc->tic',np.linalg.pinv(v),history[:,1,:nc],optimize=True)
        np.testing.assert_allclose(v@coefs,history[:,1,:nc],atol=1.e-12,rtol=0.)
        own = np.array([r['concrete_force'] for r in proof['history']])
        dense = CTRL['integrate'](reference,center,coefs,material)
        delta = (own-dense)/scales
        result.update(history_rms_mpa=np.sqrt(np.mean(delta**2)), maximum_mpa=np.max(abs(delta)),
                      terminal_difference=((own[-1]-dense[-1])/[1.e3,1.e6,1.e6,1.e6,1.e3,1.e3]).tolist())
        if plans is not None:
            result['fixed_field_rms_mpa'] = {}
            for label,rule in plans.items():
                if np.array_equal(rule,p):
                    trial = own
                else:
                    trial = CTRL['integrate'](rule,center,coefs,material)
                result['fixed_field_rms_mpa'][label] = np.sqrt(np.mean(((trial-dense)/scales)**2))
    return result


def check_reweighted(points, old, reference):
    """Проверяет положительность и независимо восстанавливает веса по системе моментов с помощью SVD."""
    def values(p):
        return np.polynomial.legendre.legvander2d(p[:,0]/250.,p[:,1]/400.,[6,6]).T
    np.testing.assert_array_equal(points[:,:2],old[:,:2])
    goal = values(reference) @ reference[:,2]
    matrix = values(old)*old[:,2]
    delta,_,rank,_ = np.linalg.lstsq(matrix,goal-values(old)@old[:,2],rcond=None)
    assert rank == 49 and (delta > -1.).all()
    predicted = (1.+delta)*old[:,2]
    np.testing.assert_allclose(predicted,points[:,2],atol=1.e-6,rtol=0.)
    error = max(abs(eigvalsh(gram(points),gram(reference))-1.))
    assert error < 1.e-10
    return dict(geometry=CTRL['verify_plan'](points),relative_gram_error=error,
                maximum_weight_difference=max(abs(predicted-points[:,2])))


def check(first, second, replay):
    """Сопоставляет начальную энергию и произвольные квадраты поля на одной области."""
    reference = CTRL['reference'](16)
    ref = gram(reference)
    g = {}
    data = {}
    for key in ('100','direct','204','Original'):
        folder = second/key if key=='Original' else first/key
        grid, points, saved = read_case(folder,225 if key=='204' else 100)
        nc,_,_,all_points,_,history = grid
        g[key] = points
        matrix = gram(points)
        eigen = eigvalsh(matrix,ref)
        E,nu = READ['read_material'](folder/'TestHollowMaterial.bin')[0][:2]
        mu = E/(2.*(1.+nu))
        lam = E*nu/((1.+nu)*(1.-2.*nu))
        elastic = mu*np.diag([2.,2.,2.,1.,1.,1.])
        elastic[:3,:3] += lam
        strains = history[:,1,:nc,:]
        v = CTRL['basis'](all_points[:nc])
        coefs = np.einsum('ip,tpc->tic',np.linalg.pinv(v),strains)
        np.testing.assert_allclose(v@coefs,strains,rtol=0.,atol=1.e-12)
        def energy(m):
            return .5*np.einsum('tic,ij,tjd,cd->t',coefs,m,coefs,elastic,optimize=True)
        at = np.flatnonzero(np.array(saved['curve'])[:len(history),1]==1.).item()
        data[key] = dict(count=len(points),lambda_limit=saved['peak'][1],
                         minimum_distance_mm=pdist(points[:,:2]).min(),
                         gram_ratio_bounds=eigen[[0,-1]].tolist(),
                         elastic_energy_ratio_at_design=energy(matrix)[at]/energy(ref)[at],
                         geometry=CTRL['verify_plan'](points))
    assert np.max(abs(np.array(data['Original']['gram_ratio_bounds'])-1.))<1.e-10
    predicted,errors = direct_correction(g['direct'],reference)
    np.testing.assert_allclose(predicted,g['Original'],atol=1.e-7,rtol=0.)
    data['motion'] = dict(error_sequence=errors,independent_difference=np.max(abs(predicted-g['Original']),axis=0).tolist(),
                          maximum_distance_mm=np.max(np.linalg.norm(g['direct'][:,:2]-g['Original'][:,:2],axis=1)))
    _,circle,c = read_case(second/'Circle')
    _,rotated,r = read_case(second/'Circle90')
    np.testing.assert_array_equal(circle,rotated)
    assert c['point_pairs']==len(circle)
    np.testing.assert_allclose(c['peak'][1],r['peak'][1],atol=0.,rtol=1.e-8)
    data['circle'] = dict(count=len(circle),error=circle_check(circle),maximum=c['peak'][1],rotated=r['peak'][1])
    _,mirror,m = read_case(second/'MirrorX')
    np.testing.assert_array_equal(mirror,g['Original'])
    data['mirror_limit'] = m['peak'][1]
    np.testing.assert_allclose(m['peak'][1],data['Original']['lambda_limit'],atol=0.,rtol=1.e-8)
    for label,plan in (('QxShift','Original'),('QxGroup','100')):
        _,qx,_ = read_case(second/label)
        np.testing.assert_array_equal(qx,g[plan])
    for label in ('QxWeight','QyWeight'):
        _,p,_ = read_case(second/label)
        data[label] = check_reweighted(p,g['100'],reference)
        if label == 'QxWeight':
            fixed = p
            g['reweighted'] = p
        else:
            np.testing.assert_array_equal(p,fixed)
    if replay:
        data['replay'] = CTRL['check'](first,second/'Original')
        data['controls'] = {}
        for label in ('Circle','Circle90','MirrorX','QxGroup','QxShift','QyWeight','QxWeight'):
            data['controls'][label] = check_history(second/label,label,reference if label.startswith('Q') else None,g)
    return data


if __name__ == '__main__':
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('previous',type=Path)
    parser.add_argument('shifted',type=Path)
    parser.add_argument('output',type=Path)
    parser.add_argument('--replay',action='store_true')
    args = parser.parse_args()
    try:
        with ZipFile(args.previous) as old:
            if args.shifted.is_file():
                with ZipFile(args.shifted) as new:
                    result = check(ZipPath(old)/'Runs',ZipPath(new)/'Runs',args.replay)
            else:
                result = check(ZipPath(old)/'Runs',args.shifted,args.replay)
        args.output.write_text(json.dumps(result,indent=2,allow_nan=False),encoding='utf-8')
    except Exception:
        args.output.with_suffix('.failure.txt').write_text(traceback.format_exc(),encoding='utf-8')
        raise
