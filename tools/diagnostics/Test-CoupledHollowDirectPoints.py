"""ДЛЯ ТЕСТОВ. Сравнение правил интегрирования на фиксированных историях полого сечения."""
from argparse import ArgumentParser
import json
import math
import os
from pathlib import Path
from runpy import run_path
import traceback
from zipfile import ZipFile, Path as ZipPath

import numpy as np
from scipy.integrate import quad_vec

HERE = Path(__file__).parent
API = run_path(str(HERE / 'Test-CoupledHollowQuadrature.py'))
OPS = API['ops']


def rounded_box(a, b, r):
    """Площадь и интегралы x² и y² прямоугольника за вычетом четырёх углов вне дуг."""
    square = r * r * (1. - np.pi / 4.)
    first = r**3 * (1./2. - 1./3.)
    second = r**4 * (1./3. - np.pi / 16.)
    def moment(h):
        return 4.*a*b*h*h/3. - 4.*((h-r)**2*square + 2.*(h-r)*first + second)
    return np.array([4.*(a*b - square), moment(a), moment(b)])


EXACT = rounded_box(250., 400., 60.) - rounded_box(100., 250., 30.)


def bounds(x):
    """Возвращает положительный интервал y полого сечения при заданном x."""
    x = abs(x)
    high = 340. + math.sqrt(max(0., 3600.-max(0., x-190.)**2))
    low = 220. + math.sqrt(max(0., 900.-max(0., x-70.)**2)) if x < 100. else 0.
    return low, high


def direct(target):
    """Один центроид на непустую ячейку, затем общая поправка весов по трём чётным моментам."""
    pitch = math.sqrt(EXACT[0] / target)
    nx, ny = round(500. / pitch), round(800. / pitch)
    edges_x, edges_y = np.linspace(-250.,250.,nx+1), np.linspace(-400.,400.,ny+1)
    bottom, top = edges_y[:-1], edges_y[1:]
    def strips(x):
        lo, hi = bounds(x)
        out = np.zeros((ny, 3))
        for ya, yb in ((lo, hi), (-hi, -lo)):
            a = np.maximum(ya, bottom)
            b = np.maximum(a, np.minimum(yb, top))
            out += np.column_stack((b-a, x*(b-a), .5*(b*b-a*a)))
        return out
    points = []
    events = [-190., -100., -70., 0., 70., 100., 190.]
    for y in np.abs(edges_y):
        for cx, cy, r in ((70.,220.,30.), (190.,340.,60.)):
            if cy < y < cy+r:
                x = cx + math.sqrt(r*r-(y-cy)**2)
                events.extend([-x, x])
    for a,b in zip(edges_x[:-1],edges_x[1:],strict=True):
        values,_ = quad_vec(strips, a, b, points=[x for x in events if a < x < b], epsrel=1.e-11)
        for w, sx, sy in values:
            if w > 1.e-8:
                points.append([sx/w, sy/w, w])
    points = np.array(points)
    x,y,w = points.T
    np.testing.assert_allclose(w.sum(), EXACT[0], rtol=1.e-10)
    matrix = np.array([np.ones(len(w)), (x/250.)**2, (y/400.)**2])
    rhs = EXACT / np.array([1.,250.**2,400.**2]) - matrix @ w
    w *= 1. + matrix.T @ np.linalg.solve((matrix*w) @ matrix.T, rhs)
    return points


def reference(n):
    """Независимая контрольная квадратура по фактическим хордам во всех четвертях."""
    g,weight = np.polynomial.legendre.leggauss(n)
    points = []
    for a,b in ((0.,70.), (70.,100.), (100.,190.), (190.,250.)):
        for t,wx in zip(g,weight,strict=True):
            s = (1.+t)*.5
            x = b - (b-a)*(1.-s)**2
            lo,hi = bounds(x)
            for u,wy in zip(g,weight,strict=True):
                y = lo + (hi-lo)*(.5+.5*u)
                w = wx * wy * (b-a)*(1.-s)*(hi-lo)*.5
                points.extend([[sx*x,sy*y,w] for sx in (-1,1) for sy in (-1,1)])
    return np.array(points)


def verify_plan(points):
    """Проверяет положительность, контур с отверстием, площадь и геометрические моменты."""
    x,y,w = points.T
    assert np.isfinite(points).all() and (w > 0.).all()
    for px,py in points[:,:2]:
        lo,hi = bounds(px)
        assert abs(px)<250. and (lo < abs(py) or (lo == 0. and abs(px)>100.)) and abs(py)<hi, (px,py,lo,hi)
    even = np.array([w.sum(), x**2 @ w, y**2 @ w])
    odd = np.array([x@w, y@w, (x*y)@w])
    error = max(np.max(abs(even/EXACT-1.)), np.max(abs(odd/EXACT[0]/[250.,400.,100000.])))
    assert error < 1.e-8, error
    return dict(count=len(w), max_moment_error=error, min_weight=w.min(), max_weight=w.max())


def basis(points):
    """В данной задаче однопролётный кубический базис восстанавливается по шестнадцати коэффициентам."""
    return np.polynomial.legendre.legvander2d(points[:,0]/250., points[:,1]/400., [3,3])


def stresses(field, material):
    """Проводит историю центральной станции в OpenSees на независимом наборе точек бетона."""
    OPS.wipe()
    OPS.model('basic','-ndm',3,'-ndf',3)
    OPS.logFile(os.devnull,'-noEcho')
    for tag in range(1,field.shape[1]+1):
        OPS.nDMaterial('ASDConcrete3D',tag,*material)
    result = np.empty((len(field),field.shape[1],3))
    for step,values in enumerate(field):
        for tag,(xx,yy,zz,xy,xz,yz) in enumerate(values,1):
            OPS.NDTest('SetStrain',tag,xx,yy,zz,xy,yz,xz)
            _,_,sz,_,ty,tx = OPS.NDTest('GetStress',tag)
            result[step,tag-1] = sz, tx, ty
            OPS.NDTest('CommitState',tag)
    OPS.wipe()
    return result


def integrate(points,center,coefs,material):
    """Интегрирует шесть компонент по центральной станции и возвращает вклад только бетона."""
    x,y = (points[:,:2]-center).T
    w = points[:,2]
    tensor = np.einsum('pi,tic->tpc',basis(points),coefs,optimize=True)
    sz,tx,ty = stresses(tensor,material).transpose(2,0,1)
    return np.column_stack((sz@w,sz@(w*y),sz@(w*x),ty@(w*x)-tx@(w*y),tx@w,ty@w))


def check(source, shifted=None):
    """Отделяет различие интегралов на одном поле от изменения самого поля в двух расчётах."""
    grids, plans = {}, {}
    for label,request in (('100',100),('204',225),('direct',100)):
        grid = API['read_grid'](source/label/f'TestHollowGrid{request}.bin')
        grids[label] = grid
        pts = grid[3][:grid[0]]
        plans[label] = pts[pts[:,2]>0.]
    analytic = direct(100)
    distance = np.linalg.norm(analytic[:,None,:2]-plans['direct'][None,:,:2],axis=2)
    chosen = distance.argmin(axis=1)
    assert len(np.unique(chosen)) == len(analytic) == len(plans['direct'])
    np.testing.assert_allclose(analytic,plans['direct'][chosen],atol=1.e-6,rtol=0.)
    if shifted is not None:
        grid = API['read_grid'](shifted/'TestHollowGrid100.bin')
        grids['shifted'] = grid
        pts = grid[3][:grid[0]]
        plans['shifted'] = pts[pts[:,2]>0.]
        assert len(plans['shifted']) == len(plans['direct'])
    plans['reference10'] = reference(10)
    plans['reference16'] = reference(16)
    checks = {name:verify_plan(p) for name,p in plans.items()}
    assert checks['100']['count']==100 and checks['204']['count']==204 and 80<=len(plans['direct'])<=120
    row = plans['204']
    row = row[(row[:,0]>180.)&(row[:,1]<-220.)&(row[:,1]>-300.)]
    assert len(row)==6
    np.testing.assert_allclose(row[:,1],[-.5*(400./3+float(bounds(x)[1])) for x in row[:,0]],atol=1.e-9,rtol=0.)
    out = dict(version=OPS.version(),plans=checks,highlighted=row.tolist(),direct=plans['direct'].tolist(),
               centroid_max_difference=np.max(abs(analytic-plans['direct'][chosen]),axis=0).tolist(),cases={})
    for size,grid in grids.items():
        nc,center,actual,points,steel,history = grid
        folder = shifted if size == 'shifted' else source/str(size)
        meta = json.loads((folder/'Readback.json').read_bytes())
        scales = meta['area_mm2']*np.array([1.,meta['length_mm'],meta['length_mm'],meta['length_mm'],1.,1.])
        curve = np.array(meta['curve'])[:len(history),1]
        assert len(history)==len(curve) and curve[-1]==max(curve) and abs(curve[-1]-meta['peak'][1])<1.e-10
        material,limit = API['read_material'](folder/'TestHollowMaterial.bin')
        assert (folder/'TestHollowMaterial.bin').read_bytes()==(source/'100'/'TestHollowMaterial.bin').read_bytes()
        np.testing.assert_allclose(points[nc:],grids['100'][3][grids['100'][0]:],rtol=0.,atol=1.e-7)
        assert np.array_equal(steel,grids['100'][4])
        excel = API['replay'](grid,material,limit,scales)
        assert excel['difference_from_excel']<2.e-8 and .99 <= excel['terminal']['concrete']['use'] <= 1.
        original = np.array([s['concrete_force'] for s in excel['history']])
        steel_force = np.array([s['net_rebar_force'] for s in excel['history']])
        target = curve[:,None]*np.array([-100000.,-6000000.,1500000.,1105000.,12000.,-9000.])
        at, = np.flatnonzero(curve==1.)
        target[at:] = target[at] + (curve[at:]-1.)[:,None]*np.array([0.,0.,0.,-135000.,0.,-9000.])
        np.testing.assert_allclose(target[-1],actual[:,0],rtol=2.e-14,atol=1.e-7)
        tolerance = .0001 + .001*np.max(abs(target/scales),axis=1)
        max_use = np.max(np.max(abs((original+steel_force-target)/scales),axis=1)/tolerance)
        assert max_use <= 1.+1.e-8
        v = basis(points[:nc])
        assert np.linalg.matrix_rank(v)==16
        coefs = np.einsum('ip,tpc->tic',np.linalg.pinv(v),history[:,1,:nc],optimize=True)
        residual = np.max(abs(np.einsum('pi,tic->tpc',v,coefs)-history[:,1,:nc]))
        assert residual < 1.e-12
        results = {name:integrate(p,center,coefs,material) for name,p in plans.items()}
        assert np.max(abs((results[str(size)]-original)/scales)) < 1.e-8
        rows = {}
        for name,forces in results.items():
            shift = (forces-results['reference16'])/scales
            rows[name] = dict(terminal_vs_reference=((forces[-1]-results['reference16'][-1])/[1.e3,1.e6,1.e6,1.e6,1.e3,1.e3]).tolist(),
                              peak_max_mpa=np.max(abs(shift[-1])), history_max_mpa=np.max(abs(shift)),
                              history_rms_mpa=np.sqrt(np.mean(shift**2)),concrete=forces.tolist())
        out['cases'][str(size)] = dict(curve=curve.tolist(),strain_fit_error=residual,equilibrium_use=max_use,
                                       peak_difference_mpa=excel['difference_from_excel'],terminal=excel['terminal'],
                                       steel=steel_force.tolist(),plans=rows)
    return out


if __name__ == '__main__':
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('source',type=Path)
    parser.add_argument('output',type=Path)
    args = parser.parse_args()
    try:
        if args.source.is_file():
            with ZipFile(args.source) as z:
                result = check(ZipPath(z)/'Runs')
        else:
            result = check(args.source)
        args.output.write_text(json.dumps(result,ensure_ascii=False,allow_nan=False,indent=2),encoding='utf-8')
    except Exception:
        args.output.with_suffix('.failure.txt').write_text(traceback.format_exc(),encoding='utf-8')
        raise
