"""ДЛЯ ТЕСТОВ. Сверяет фиксированные узлы до и после поправки весов в книгах разных рецептов."""
import argparse
import hashlib
import json
import math
import os
import re
import traceback
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile, Path as ZipPath

import numpy as np
from scipy.linalg import eigvalsh


HERE = Path(__file__).parent
SHIFT = run_path(str(HERE/'Test-CoupledShiftedCells.py'))
READ = run_path(str(HERE/'Test-CoupledQuadratureSymmetry.py'))
CHECK = READ['CHECK']
CASES = {
    'Angle': ('Rectangles',63),
    'Pointed': ('PointedSection',4),
    'Reverse': ('PointedSection',4),
    'Circle': ('Circle',63),
    'Rotated': ('Circle',63),
    'Qx': ('HollowRectangle',16),
    'Qy': ('HollowRectangle',32),
    'Mirror': ('HollowRectangle',32),
}


def reference(key,order):
    """Строит независимую квадратуру контрольной области по аналитическим вертикальным срезам."""
    g,w = np.polynomial.legendre.leggauss(order)
    if key=='HollowRectangle':
        return SHIFT['CTRL']['reference'](order)
    if key=='Circle':
        # Отдельная радиальная формула. Угловой шаг не связан с направлением срезов в VBA.
        theta = (np.arange(4*order)+.5)*math.pi/(2*order)
        r = (g+1.)*125.
        x,y = np.outer(r,np.cos(theta)), np.outer(r,np.sin(theta))
        area = np.outer(125.*w*r,np.full(len(theta),math.pi/(2*order)))
        return np.stack((x,y,area),axis=2).reshape(-1,3)
    if key=='Rectangles':
        strips = [(0.,450.,lambda x: (0.,150.)),(-115.,105.,lambda x: (150.,500.))]
    else:
        assert key=='PointedSection'
        cx = -450. + 1000.*(math.sqrt(1.25)-1.)*2.
        a = cx-1000./math.sqrt(5.)
        def arc(x):
            ymax = math.sqrt(1000.**2-(x-cx)**2)-800.
            return -ymax,ymax
        strips = [(-850.,a,lambda x: (-(850.+x)/2.,(850.+x)/2.)),
                  (a,cx,arc),(cx,450.,lambda x: (-200.,200.))]
    rows = []
    for left,right,bounds in strips:
        for u,wx in zip(g,w,strict=True):
            x = left+(right-left)*.5*(1.+u)
            lo,hi = bounds(x)
            for v,wy in zip(g,w,strict=True):
                rows.append([x,lo+(hi-lo)*.5*(1.+v),wx*wy*(hi-lo)*(right-left)*.25])
    return np.array(rows)


def read_book(folder,case,*,route=None,mode='full',single_load=None):
    """Извлекает из сохранённой книги узлы, исходные данные, состояния и причину остановки."""
    raw = json.loads((folder/'InputToResults.json').read_bytes())
    book = folder/'Route.xlsm'
    row = raw['strength'][2]
    key,mask = CASES[case] if route is None else route
    loads,offset = [-100.,-8.,3.,1.,12.,-9.],[15.,-20.]
    if case=='Reverse':
        loads[2] *= -1.
    if case=='Rotated':
        loads,offset = [-100.,3.,8.,1.,9.,12.],[20.,15.]
    if case=='Mirror':
        loads,offset = [-100.,-8.,-3.,-1.,-12.,-9.],[-15.,-20.]
    if single_load is not None:
        assert mask in (1,2,4,8,16,32) and route is not None and case==raw['geometryFixture']
        assert math.isfinite(single_load) and single_load!=0.
        loads,offset = [0.]*6,[0.,0.]
        loads[mask.bit_length()-1] = single_load
        assert raw['loads']==loads and not raw.get('orientation')
    assert raw['loadsAtPoint']==loads and raw['offset']==offset
    assert raw['mask']==mask and raw['recipe']==key
    assert mode in ('full','peak') and raw['full']==(mode=='full')
    assert raw['dropPercent']==(None if mode=='full' else 5) and raw['searchSeconds']==(240 if mode=='full' else 120)
    assert raw['integrationMode']=='User' and raw['forcePointTarget']==100
    assert raw['directStatus']==row[29]==row[51]=='OK',row[1]
    bars,points = READ['read_geometry'](book,loads,offset,mask)
    assert bars and len(points)==len(set(points))==raw['actualForcePointCount']
    curve,design,peak = CHECK['test_read_chart'](book)
    assert design in curve and design[1]==1. and peak in curve and peak[1]==max(y for _,y in curve)
    assert curve.index(design)>0 and curve[0][0]>=0. and curve[0][1]>0.
    assert all(a[0]<=b[0] for a,b in zip(curve,curve[1:]))
    assert all(a[1]<b[1] for a,b in zip(curve[:curve.index(design)],curve[1:]))
    assert math.isclose(peak[1],row[37],rel_tol=1.e-13)
    ultimate = [s*(peak[1] if mask&(1<<i) else 1.) for i,s in enumerate(loads)]
    np.testing.assert_allclose(ultimate,row[38:44],rtol=1.e-12,atol=1.e-9)
    report = (folder/'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    criterion = CHECK['test_termination'](dict(reason=row[34],mode=mode,compressionLimit=raw['compressionLimit']),
                                          report,curve,peak[1])
    seconds = float(re.findall(r'Поиск подтверждён за ([0-9.,]+) с от начала',report)[-1].replace(',','.'))
    assert 0.<seconds<=raw['searchSeconds']
    area = 300.*500. if case=='Rectangle' else reference(key,16)[:,2].sum()
    if key=='Circle':
        radii = {r[12] for r in raw['contours'][1:]}
        assert len(radii)==1 and next(iter(radii))>0.
        area = math.pi*radii.pop()**2
    balance = CHECK['test_saved_equilibrium'](book,loads,ultimate,area,offset,area_rel_tol=1.e-8)
    return dict(loads=loads,offset=offset,mask=mask,target=100,points=points,bars=bars,curve=curve,
                source=raw['source'],peak=peak,ultimate=ultimate,criterion=criterion,seconds=seconds,
                equilibrium=balance,area_mm2=balance['CapacityState']['area_mm2'],
                length_mm=balance['CapacityState']['length_mm'],
                workbook_sha256=hashlib.sha256(book.read_bytes()).hexdigest())


def basis(key,p,degree):
    """Использует заданные размеры контрольного контура и численно независимый базис Лежандра."""
    cx,cy,a,b = {'Rectangles':(167.5,250.,282.5,250.),'PointedSection':(-200.,0.,650.,200.),
                 'Circle':(0.,0.,250.,250.),'HollowRectangle':(0.,0.,250.,400.)}[key]
    return np.polynomial.legendre.legvander2d((p[:,0]-cx)/a,(p[:,1]-cy)/b,[degree,degree])


def compare_geometry(key,p,q):
    """Сопоставляет прямой расчёт SVD и поправки VBA. При проверке различаются веса и энергия."""
    np.testing.assert_array_equal(p[:,:2],q[:,:2])
    x,y = q[:,:2].T
    if key=='Rectangles':
        assert np.all(((0.<x)&(x<450.)&(0.<y)&(y<150.)) |
                      ((-115.<x)&(x<105.)&(150.<y)&(y<500.)))
    elif key=='Circle':
        assert np.all(x*x+y*y<250.**2)
    elif key=='PointedSection':
        cx = -450. + 2000.*(math.sqrt(1.25)-1.)
        on_arc = (x>cx-1000./math.sqrt(5.))&(x<cx)
        assert np.all((-850.<x)&(x<450.)&(abs(y)<200.)&(2.*abs(y)<x+850.))
        assert np.all((x[on_arc]-cx)**2+(800.+abs(y[on_arc]))**2<1000.**2)
    else:
        assert key=='HollowRectangle'
        SHIFT['CTRL']['verify_plan'](q)
    ref = reference(key,20)
    a = basis(key,p,6).T*p[:,2]
    b = basis(key,ref,6).T@ref[:,2]
    relative,_,rank,s = np.linalg.lstsq(a,b-a.sum(axis=1),rcond=None)
    assert rank==49 and min(relative)>-1.
    factor = q[:,2]/p[:,2]
    diff = np.max(abs(factor-1.-relative))
    condition = s[0]/s[-1]
    assert diff < max(1.e-10,32.*np.finfo(float).eps*condition)
    err = np.max(abs(a@factor-b))/b[0]
    assert err<1.e-10 and min(factor)>0.
    def gram(rule):
        v = basis(key,rule,3)
        return (v.T*rule[:,2])@v
    exact = gram(ref)
    bounds = [eigvalsh(gram(rule),exact)[[0,-1]].tolist() for rule in (p,q)]
    assert np.max(abs(np.array(bounds[1])-1.))<1.e-10
    return dict(condition=condition,rank=int(rank),relative_factor_range=[min(factor),max(factor)],
                factor_difference=diff,maximum_normalized_moment=err,gram_bounds=bounds)


def fixed_field(grid,saved,key,p,q,material):
    """При неизменном поле и общих координатах достаточно одного повтора материалов на обе схемы весов."""
    nc,center,_,pts,_,history = grid
    v = basis(key,pts[:nc],3)
    assert np.linalg.matrix_rank(v)==16
    c = np.linalg.pinv(v)@history[:,1,:nc]
    np.testing.assert_allclose(v@c,history[:,1,:nc],atol=1.e-12,rtol=0.)
    def forces(rule,stresses=None):
        if stresses is None:
            stresses = SHIFT['CTRL']['stresses'](basis(key,rule,3)@c,material)
        sz,tx,ty = stresses.transpose(2,0,1)
        x,y = (rule[:,:2]-center).T
        w = rule[:,2]
        return np.column_stack((sz@w,sz@(w*y),sz@(w*x),ty@(w*x)-tx@(w*y),tx@w,ty@w))
    stress = SHIFT['CTRL']['stresses'](basis(key,p,3)@c,material)
    scale = saved['area_mm2']*np.array([1.,*([saved['length_mm']]*3),1.,1.])
    a,b = forces(p,stress),forces(q,stress)
    coarse,dense = (forces(reference(key,order)) for order in (10,16))
    design, = np.flatnonzero(np.array(saved['curve'])[:len(history),1]==1.)
    out = {}
    for name,value in [('group',a),('corrected',b),('control',coarse)]:
        diff = (value-dense)/scale
        out[name] = dict(rms_mpa=np.sqrt(np.mean(diff**2)),at_design_mpa=np.max(abs(diff[design])),
                         after_design_mpa=np.sqrt(np.mean(diff[design+1:]**2)),
                         final_delta=((value[-1]-dense[-1])/[1.e3,1.e6,1.e6,1.e6,1.e3,1.e3]).tolist())
    return out


def verify_case(root,case,variants,replay):
    """Сравнивает независимые холодные траектории при одних входах и двух правилах интегрирования."""
    key,mask = CASES[case]
    folders = [root/(case+'-'+v) for v in variants]
    rows = [SHIFT['read_case'](f) for f in folders]
    (old,p,before),(_,q,after) = rows[:2]
    out = {'geometry':compare_geometry(key,p,q),'results':{}}
    for folder,label,(grid,nodes,saved) in zip(folders,variants,rows,strict=True):
        assert saved['mask']==mask
        for field in ('loads','offset','bars','points','target'):
            assert before[field]==saved[field],(case,label,field)
        # При вычислении площади стержней допускаем только накопление округления при суммировании.
        bar_points,baseline = grid[3][grid[0]:],old[3][old[0]:]
        np.testing.assert_array_equal(bar_points[:,:2],baseline[:,:2])
        np.testing.assert_allclose(bar_points[:,2],baseline[:,2],rtol=16.*np.finfo(float).eps,atol=0.)
        np.testing.assert_array_equal(grid[4],old[4])
        assert (folder/'TestHollowMaterial.bin').read_bytes()==(folders[0]/'TestHollowMaterial.bin').read_bytes()
        if label=='Weight':
            np.testing.assert_allclose(nodes,q,atol=1.e-6,rtol=0.)
        result = dict(peak=saved['peak'][1],seconds=saved['seconds'],criterion=saved['criterion'])
        if replay:
            proof = SHIFT['check_history'](folder,case,expected_mask=mask)
            assert proof['terminal']['concrete']['station']==saved['criterion']['station']
            assert proof['terminal']['concrete']['point']==saved['criterion']['point']
            result['proof'] = proof
            material,_ = SHIFT['READ']['read_material'](folder/'TestHollowMaterial.bin')
            result['integration'] = fixed_field(grid,saved,key,p,q,material)
        out['results'][label] = result
    out['change_percent'] = 100.*(after['peak'][1]/before['peak'][1]-1.)
    if len(variants)==3:
        controls = [r[2]['criterion'] for r in rows[1:]]
        sites = sorted(set((r['station'],r['point']) for r in controls))
        out['sensitivity'] = sensitivity(rows[1:],sites)
        if replay:
            for folder,label,(grid,_,saved) in zip(folders[1:],variants[1:],rows[1:],strict=True):
                material,limit = SHIFT['READ']['read_material'](folder/'TestHollowMaterial.bin')
                out['results'][label]['sites'] = probe_sites(grid,sites,material,limit,saved['criterion'])
    return out


def sensitivity(rows,sites):
    """Выделяет последнюю поправку из сравнения двух реализаций одного решения по весам."""
    (a,p,first),(b,q,second) = rows
    assert a[-1].shape==b[-1].shape
    np.testing.assert_array_equal(p[:,:2],q[:,:2])
    diff = np.max(abs(a[-1]-b[-1]),axis=(1,2,3))
    factors = np.array([s['curve'] for s in (first,second)])[:,:len(diff),1]
    return dict(sites=sites,weight_relative=max(abs(p[:,2]/q[:,2]-1.)),
                maximum_strain_before_last=max(diff[:-1]),maximum_strain_last=diff[-1],
                maximum_lambda_before_last=max(abs(factors[0,:-1]-factors[1,:-1])),
                change_percent=100.*(first['peak'][1]/second['peak'][1]-1.))


def probe_sites(grid,sites,material,limit,criterion):
    """Повторяет обе конкурирующие точки в свежем домене и фиксирует последние три состояния."""
    ops = SHIFT['READ']['ops']
    ops.wipe()
    ops.model('basic','-ndm',3,'-ndf',3)
    ops.logFile(os.devnull,'-noEcho')
    nc,_,_,points,_,history = grid
    result = []
    for tag,(station,point) in enumerate(sites,1):
        assert 1<=point<=nc and -1<=station<=1
        ops.nDMaterial('ASDConcrete3D',tag,*material,'-tangent')
        use = []
        for xx,yy,zz,xy,xz,yz in history[:,station+1,point-1]:
            ops.NDTest('SetStrain',tag,xx,yy,zz,xy,yz,xz)
            use.append(ops.NDTest('GetResponse',tag,'equivalentTotalStrain')[1]/limit)
            ops.NDTest('CommitState',tag)
        result.append(dict(point=point,station=station,xy=points[point-1,:2].tolist(),last_three=use[-3:]))
    ops.wipe()
    assert abs(max(r['last_three'][-1] for r in result)-criterion['utilization'])<1.e-10
    return result


def verify(root,cases,replay):
    """Выводит сравнение по каждому заданному пути, не смешивая шаги разных историй."""
    out = {}
    for case in cases:
        variants = ['Group','QR']
        if case in ('Circle','Rotated','Qx','Qy'):
            variants.append('Weight')
        out[case] = verify_case(root,case,variants,replay)
        print(case,out[case]['change_percent'],flush=True)
    return out


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source',type=Path)
    parser.add_argument('output',type=Path)
    parser.add_argument('cases',nargs='+',choices=CASES)
    parser.add_argument('--replay',action='store_true')
    args = parser.parse_args()
    try:
        if args.source.is_file():
            with ZipFile(args.source) as z:
                result = verify(ZipPath(z)/'Runs',args.cases,args.replay)
        else:
            result = verify(args.source,args.cases,args.replay)
        args.output.write_text(json.dumps(result,indent=2,allow_nan=False),encoding='utf-8')
    except Exception:
        args.output.with_suffix('.failure.txt').write_text(traceback.format_exc(),encoding='utf-8')
        raise
