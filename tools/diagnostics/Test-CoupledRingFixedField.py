
"""ДЛЯ ТЕСТОВ. Повтор полей Qy с неизменной предысторией ASD и несколькими квадратурами."""
import argparse
from hashlib import sha256
import json
from pathlib import Path
from runpy import run_path
import struct
from tempfile import TemporaryDirectory
from time import perf_counter
from zipfile import ZipFile

import numpy as np
import openseespy.opensees as ops


def TestReadMaterial(path):
    """Читает узлы номинальных напряжений и повреждений из сохранённой книги."""
    raw = path.read_bytes()
    modulus, poisson = struct.unpack_from('<2d', raw)
    names = ('T', 'C')
    tables = {}
    offset = 16
    for name in names:
        count, = struct.unpack_from('<i', raw, offset)
        offset += 4
        curve = np.frombuffer(raw, '<f8', offset=offset, count=3*count).reshape(count, 3)
        assert np.all(curve[0] == 0.) and np.all(np.diff(curve[:, 0]) > 0.)
        assert np.all((curve[:,2] >= 0.) & (curve[:,2] < 1.))
        tables[name] = curve
        offset += 24*count
    steel = np.frombuffer(raw, '<f8', offset=offset).reshape(5, 2)
    assert np.all(steel[2] == 0.) and np.all(np.diff(steel[:,0]) > 0.)
    slopes = np.diff(steel[:,1]) / np.diff(steel[:,0])
    assert np.isclose(slopes[1],slopes[2]) and np.isclose(slopes[0],slopes[3])
    return modulus, poisson, tables, steel


def TestReadOperators(path):
    """Восстанавливает центральный тензор из экспортированных крайних строк."""
    raw = path.read_bytes()
    width, count, concrete, cx, cy, area, length = struct.unpack_from('<3i4d', raw)
    points = np.frombuffer(raw, '<f8', offset=44, count=count*9).reshape(count,9)
    rows = np.frombuffer(raw, '<f8', offset=44+72*count).reshape(count,9,width)
    kinematics = np.stack((rows[:,0],rows[:,1], .5*(rows[:,3]+rows[:,4]),
                           rows[:,2],.5*(rows[:,5]+rows[:,6]),.5*(rows[:,7]+rows[:,8])),axis=1)
    assert width == 60 and np.isfinite(rows).all() and np.isfinite(points).all()
    assert np.all(points[:,2] >= 0.) and np.all(points[concrete:,2] > 0.)
    assert np.all(points[:concrete,3:] == 0.)
    assert np.isclose(points[:concrete,2].sum(), np.pi*(150.**2-80.**2), rtol=1.e-8)
    assert np.isclose(area, np.pi*(150.**2-80.**2), rtol=1.e-8)
    actual = points[:concrete][points[:concrete,2] > 0.]
    assert np.all(np.linalg.norm(actual[:,:2],axis=1) < 150.+1.e-7)
    assert np.all(np.linalg.norm(actual[:,:2]-[17.,-11.],axis=1) > 80.-1.e-7)
    return dict(concrete=concrete, center=np.array([cx,cy]), area=area,length=length,points=points,
                operators=kinematics, raw_operators=rows)


def TestCubicBasis(points):
    """Читает линейное по полю тензорное кубическое пространство на одном интервале."""
    x,y=(points[:,:2]/150.).T
    return np.polynomial.legendre.legvander2d(x,y,[3,3])


def TestFitOperators(reference, witnesses):
    """Восстанавливает коэффициенты полиномов и проверяет их на других точках Excel."""
    vandermonde=TestCubicBasis(reference['points'])
    data=reference['operators'].reshape(len(vandermonde),-1)
    coefficients,_,rank,_=np.linalg.lstsq(vandermonde,data,rcond=None)
    assert rank==16
    max_error=0.
    for model in [reference,*witnesses]:
        count=model['concrete']
        expected=model['operators'][:count].reshape(count,-1)
        fitted=TestCubicBasis(model['points'][:count])@coefficients
        max_error=max(max_error,float(np.max(abs(fitted-expected))))
    assert max_error<1.e-12,max_error
    return coefficients,max_error


def TestAnalyticRingNodes(order):
    """Готовит положительные узлы по точным хордам кольца с разбиением по касательным отверстия."""
    g,w=np.polynomial.legendre.leggauss(order)
    angle=.5*np.pi*(g+1.)
    samples=[]
    # Преобразование косинуса устраняет корневую особенность на концах диапазона хорды.
    for left,right,hole in ((-150.,-63.,False),(-63.,97.,True),(97.,150.,False)):
        half=.5*(right-left)
        x=.5*(right+left)-half*np.cos(angle)
        x_weight=.5*np.pi*w*half*np.sin(angle)
        outer=np.sqrt(150.**2-x*x)
        if hole:
            opening=np.sqrt(80.**2-(x-17.)**2)
            intervals=((-outer,-11.-opening),(-11.+opening,outer))
        else:
            intervals=((-outer,outer),)
        for low,high in intervals:
            ys=.5*(high+low)[:,None]+.5*(high-low)[:,None]*g[None,:]
            weight_grid=(.5*(high-low)*x_weight)[:,None]*w[None,:]
            samples.append(np.stack((np.broadcast_to(x[:,None],ys.shape),ys,weight_grid),axis=-1).reshape(-1,3))
    data=np.concatenate(samples)
    assert np.all(data[:,2]>0.)
    return data


def TestAnalyticRing(reference, coefficients, order):
    """Проверяет площадь и центр тяжести плотной квадратуры по аналитической геометрии."""
    data=TestAnalyticRingNodes(order)
    area=np.pi*(150.**2-80.**2)
    assert np.isclose(data[:,2].sum(),area,rtol=1.e-12)
    np.testing.assert_allclose(data[:,2]@data[:,:2]/area,[-17.*80.**2/(150.**2-80.**2),11.*80.**2/(150.**2-80.**2)],
                               atol=1.e-10,rtol=0.)
    points=np.column_stack((data,np.zeros((len(data),6))))
    return dict(concrete=len(points),center=reference['center'],area=reference['area'],length=reference['length'],points=points,
                operators=(TestCubicBasis(points)@coefficients).reshape(len(points),6,60))


def TestElasticConcrete(model, fields, elastic_modulus, poisson):
    """Интегрирует линейно-упругий бетон по тем же полям как контроль источника различий."""
    count = model['concrete']
    points = model['points'][:count]
    operators = model['operators'][:count]
    x,y = (points[:,:2]-model['center']).T
    weights = points[:,2]
    shear_modulus = elastic_modulus/(2.*(1.+poisson))
    lame = 2.*shear_modulus*poisson/(1.-2.*poisson)
    normal = lame*operators[:,:3].sum(axis=1)+2.*shear_modulus*operators[:,2]
    shear_x, shear_y = (shear_modulus*operators[:,component] for component in (4,5))
    integrals = np.stack((weights@normal, (weights*y)@normal, (weights*x)@normal,
                          (weights*x)@shear_y-(weights*y)@shear_x, weights@shear_x, weights@shear_y))
    return fields@integrals.T


def TestReplay(model, fields, material, *, extra_steel=None, concrete_stresses=None, steel_stresses=None):
    """Интегрирует шесть усилий и при запросе сохраняет тензоры бетона и поправки от стали."""
    E, nu, tables, steel = material
    points = model['points']
    x,y = (points[:,:2] - model['center']).T
    weights = points[:,2]
    all_strain = np.einsum('pcd,sd->spc',model['operators'],fields)
    concrete = model['concrete']
    positive = weights > 0.
    assert positive[concrete:].all()
    axes = points[concrete:,3:]
    bar_count = len(axes)
    for axis in axes:
        nx,ny,nz,xy,xz,yz = axis
        assert np.isclose(nx+ny+nz,1.) and np.isclose(xy*xy,nx*ny) and np.isclose(xz*xz,nx*nz) and np.isclose(yz*yz,ny*nz)
    elastic = (steel[3,1]-steel[2,1])/(steel[3,0]-steel[2,0])
    slope = (steel[-1,1]-steel[-2,1])/(steel[-1,0]-steel[-2,0])
    hardening = slope/(1.-slope/elastic)
    plastic = np.zeros(bar_count)
    output = np.zeros((len(fields),6))
    net_steel = np.zeros_like(output)
    concrete_output = np.zeros_like(output)

    def forces(stress, a, b, w):
        zz = stress[:,2]
        return np.array([w@zz, (w*b)@zz,(w*a)@zz,w@(a*stress[:,5]-b*stress[:,4]),
                         w@stress[:,4],w@stress[:,5]])

    weights = weights[positive]
    x,y = x[positive],y[positive]
    concrete_active = len(x)-bar_count
    if concrete_stresses is not None:
        assert concrete_stresses.shape == (len(fields),concrete_active,6)
    if steel_stresses is not None:
        assert steel_stresses.shape == (len(fields),bar_count,6)
    command = [E,nu]
    for name, curve in tables.items():
        for i,suffix in enumerate('esd'):
            command.extend(['-'+name+suffix,*curve[:,i]])
    ops.wipe()
    ops.model('basic','-ndm',3,'-ndf',3)
    for tag in range(1,len(x)+1):
        ops.nDMaterial('ASDConcrete3D',tag,*command,'-tangent')
    stress = np.empty((len(x),6))
    try:
        for i, strain in enumerate(all_strain[:,positive]):
            for tag,(xx,yy,zz,xy,xz,yz) in enumerate(strain,1):
                ops.NDTest('SetStrain',tag,xx,yy,zz,xy,yz,xz)
                a,b,c,d,e,f = ops.NDTest('GetStress',tag)
                stress[tag-1] = a,b,c,d,f,e
                ops.NDTest('CommitState',tag)
            if bar_count:
                bar_strain = np.einsum('pc,pc->p',strain[concrete_active:],axes)
                trial = elastic*(bar_strain-plastic)
                relative=trial-hardening*plastic
                increment=(relative-np.clip(relative,steel[1,1],steel[3,1]))/(elastic+hardening)
                plastic+=increment
                net = (trial-elastic*increment)[:,None]*axes - stress[concrete_active:]
                net_steel[i] = forces(net,x[concrete_active:],y[concrete_active:],weights[concrete_active:])
                if steel_stresses is not None:
                    steel_stresses[i] = net
            concrete_output[i]=forces(stress[:concrete_active],x[:concrete_active],y[:concrete_active],weights[:concrete_active])
            if concrete_stresses is not None:
                concrete_stresses[i] = stress[:concrete_active]
            output[i]=concrete_output[i]+(net_steel[i] if extra_steel is None else extra_steel[i])
    finally:
        ops.wipe()
    assert np.isfinite(output).all()
    return output,net_steel,concrete_output


def TestRingFolder(operators, history, target):
    """Проверяет один принятый путь. Разность двух интегралов относится только к замене бетонной квадратуры."""
    previous = run_path(str(Path(__file__).with_name('Test-CoupledFieldContinuationTrace.py')))
    fields,trace=previous['test_history'](history)
    material=TestReadMaterial(operators/'Material.bin')
    offset=np.array([-50000.,3400000.,-2450000.,330000.,2500.,0.])
    direction=np.array([0.,0.,0.,-28500.,0.,-1900.])
    applied=trace[:,:1]*offset+trace[:,1:]*direction
    native={}
    reference=None
    hashes={}
    models={}
    for name in ('Candidate','Contour1','Contour2','Contour4'):
        path=operators/(name+'.bin')
        ms=perf_counter()
        model=TestReadOperators(path)
        if reference is None:
            reference=model
        else:
            assert model['concrete']==len(model['points'])
            assert np.array_equal(model['center'], reference['center'])
            assert model['area']==reference['area'] and model['length']==reference['length']
        models[name]=model
        loads,bars,concrete=TestReplay(model,fields,material,
                                       extra_steel=None if name=='Candidate' else native['Candidate']['steel'])
        native[name]=dict(actual=loads, steel=bars, concrete=concrete,
                          nodes=int(np.count_nonzero(model['points'][:model['concrete'],2])),
                          seconds=perf_counter()-ms)
        hashes[name]=sha256(path.read_bytes()).hexdigest()
        print(name,native[name]['nodes'],round(native[name]['seconds'],2),flush=True)
    coefficients,fit_error=TestFitOperators(models['Contour4'],[models[k] for k in ('Candidate','Contour1','Contour2')])
    for order in (16,32,64):
        ms=perf_counter()
        analytic=TestAnalyticRing(reference,coefficients,order)
        loads,bars,concrete=TestReplay(analytic,fields,material,extra_steel=native['Candidate']['steel'])
        name='Analytic'+str(order)
        native[name]=dict(actual=loads,steel=bars,concrete=concrete,nodes=analytic['concrete'],seconds=perf_counter()-ms)
        print(name,native[name]['nodes'],round(native[name]['seconds'],2),flush=True)
    scales=reference['area']*np.array([1.,reference['length'],reference['length'],reference['length'],1.,1.])
    tolerance=.0001+.001*np.max(abs(applied/scales),axis=1)
    qy_error=abs(native['Candidate']['actual'][:,5]-applied[:,5])
    factor=trace[:,1]
    variable=np.flatnonzero((trace[:,0]==1.)&(factor>0.))
    peak=int(np.argmax(factor))
    low=peak+int(factor[peak:].argmin())
    before = next(j for j in variable if factor[j]==1.)
    close = sorted({before,peak,low-1,low,low+1,len(fields)-1})
    ratios={name:np.max(abs((data['actual']-applied)/scales),axis=1)/tolerance for name,data in native.items()}
    assert ratios['Candidate'].max() <= 1.+1.e-7
    elastic_candidate = TestElasticConcrete(reference,fields,*material[:2])
    elastic_analytic = TestElasticConcrete(analytic,fields,*material[:2])
    elastic_error = abs(elastic_analytic-elastic_candidate)
    unbalanced={name:(int(np.flatnonzero(part>1.)[0]+1) if np.any(part>1.) else None)
                for name,part in ratios.items()}
    for j in close:
        print(j+1,float(factor[j]),float(applied[j,5]),
              {name:(round(data['actual'][j,5],4),round(ratios[name][j],4)) for name,data in native.items()},flush=True)
    arrays={name+'_'+key:value for name,data in native.items() for key,value in data.items() if isinstance(value,np.ndarray)}
    np.savez_compressed(target/'Replay.npz',applied=applied,trace=trace,scales=scales,tolerance=tolerance,
                        elastic_candidate=elastic_candidate,elastic_analytic=elastic_analytic,**arrays)
    result=dict(history_states=len(fields),peak_index=peak+1,low_index=low+1,native=ops.version(),
                scale_area=reference['area'],scale_length=reference['length'],
                cubic_operator_error=fit_error,nodes={name:data['nodes'] for name,data in native.items()},
                first_imbalance=unbalanced,
                history_sha256=sha256((history/'History.bin').read_bytes()).hexdigest(),
                trace_sha256=sha256((history/'LoadTrace.bin').read_bytes()).hexdigest(),
                material_sha256=sha256((operators/'Material.bin').read_bytes()).hexdigest(),
                elastic_force_difference=elastic_error.max(axis=0).tolist(),
                maximum_candidate_force_ratio=float(ratios['Candidate'].max()),
                candidate_qy_error=float(qy_error.max()),hashes=hashes,
                checkpoints=[dict(state=int(j)+1,lambda_value=float(factor[j]),target=applied[j].tolist(),
                                  cases={name:dict(force=data['actual'][j].tolist(),ratio=float(ratios[name][j]))
                                         for name,data in native.items()}) for j in close])
    (target/'Replay.json').write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n','utf-8')


def TestArchivedRing(fixture, output):
    """Воспроизводит проверку из сохранённых численных входов без Excel."""
    names = ('Operators/Material.bin', 'Operators/Candidate.bin', 'Operators/Contour1.bin',
             'Operators/Contour2.bin', 'Operators/Contour4.bin', 'History/History.bin', 'History/LoadTrace.bin')
    with TemporaryDirectory(dir=output) as temp, ZipFile(fixture) as archive:
        root = Path(temp)
        for name in names:
            path = root/name
            path.parent.mkdir(exist_ok=True)
            path.write_bytes(archive.read(name))
        TestRingFolder(root/'Operators', root/'History', output)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--fixture', type=Path, default=Path(__file__).resolve().parents[2] /
                        'tests/fixtures/CoupledRingFixedField_20261217.zip')
    parser.add_argument('--operators', type=Path)
    parser.add_argument('--history', type=Path)
    parser.add_argument('--output', type=Path, required=True)
    args = parser.parse_args()
    if (args.operators is None) != (args.history is None):
        parser.error('Для отдельного запуска укажите оба каталога --operators и --history.')
    args.output.mkdir(exist_ok=True, parents=True)
    if args.operators is None:
        TestArchivedRing(args.fixture, args.output)
    else:
        TestRingFolder(args.operators, args.history, args.output)
