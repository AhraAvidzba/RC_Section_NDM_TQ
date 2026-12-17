"""ДЛЯ ТЕСТОВ. Одиночные усилия шести направлений обоих знаков в связанном расчёте."""

import argparse
from hashlib import sha256
import json
import os
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
from uuid import uuid4
from zipfile import ZIP_DEFLATED, ZipFile, Path as ZipPath

import numpy as np


HERE = Path(__file__).resolve().parent
MATRIX = run_path(str(HERE/'Test-CoupledRecipeMatrix.py'))
READ = MATRIX['read']
COMPONENTS = {'N': (1, 100.), 'Mx': (2, 8.), 'My': (4, 3.), 'T': (8, 1.), 'Qx': (16, 12.), 'Qy': (32, 9.)}
SIGNS = {'plus': 1., 'minus': -1.}
TENSOR = np.array([1., 1., 1., 1., -1., -1.])


def capture(folder, geometry, mask, load, mode, limits=MATRIX['STANDARD']):
    """Сверяет нулевое смещение, исходную нагрузку, диаграмму и результаты из сохранённого файла."""
    raw = READ(folder/'InputToResults.json')
    row = raw['strength'][2]
    assert raw['geometryFixture'] == geometry and raw['mask'] == mask
    MATRIX['MATRIX']['check_limits'](raw,limits)
    MATRIX['check_material'](folder,limits,geometry)
    assert raw['hoopSpacing'] == 37.5 and raw['maxLambda'] == 1024
    assert raw['batch'][0][5:7] == ['OK','OK'] and row[37] == row[50]
    assert row[35] == 'λ*'+next(k for k,(m,_) in COMPONENTS.items() if mask == m)
    assert row[36] in ('CoupledContinuation','CoupledDeformationControl')
    key = 'Rectangles' if geometry in ('Rectangle','CompositeRectangles') else geometry
    saved = MATRIX['QA']['read_book'](folder, geometry, route=(key,mask), mode=mode, single_load=load)
    report = (folder/MATRIX['FILES'][2]).read_text('utf-16')
    assert set(MATRIX['MATRIX']['QUADRATURE'].findall(report))=={('100',str(len(saved['points'])))}
    saved.update(key=key, geometry=geometry, mode=mode, attempt=1, axial=row[44:48],
                 comment=raw['batch'][0][2], cells=MATRIX['concrete_cells'](folder/'Route.xlsm'))
    return saved


def review_saved_single(folder, record, inputs):
    """Повторно сверяет сохранённый результат после сбоя проверки. Протокол запуска остаётся исходным."""
    if record['status']!='HarnessError' or record['return_code']!=0:
        return record
    assert not record['confirmed'] and READ(folder.with_suffix('.json'))==record
    raw = READ(folder/'InputToResults.json')
    row = raw['strength'][2]
    mask,load,mode = record['mask'],record['load'],record['mode']
    assert raw['source'].lower()==inputs['source_sha256']
    assert raw['loadsAtPoint']==raw['loads']==[load if mask==1<<i else 0. for i in range(6)]
    assert raw['offset']==[0.,0.] and raw['directStatus']==row[29]==row[51]=='OK'
    assert raw['full']==(mode=='full') and raw['searchSeconds']==record['budget']==(240 if mode=='full' else 120)
    assert raw['dropPercent']==(None if mode=='full' else 5.)
    assert raw['integrationMode']=='User' and raw['forcePointTarget']==inputs['points']==100
    assert (row[34],row[36],raw['actualForcePointCount'])==(record['reason'],record['method'],record['points'])
    saved = capture(folder,record['geometry'],mask,load,mode,inputs['limits'])
    assert saved['peak'][1]==row[37] and saved['ultimate']==row[38:44]
    assert 0.<saved['seconds']<=record['budget']
    branch = (folder/'TestAcceptedBranch.bin').read_bytes()
    n,d = struct.unpack_from('<2i',branch)
    assert n==len(saved['curve']) and d>0 and len(branch)==8+n*(2+d)*8
    factors = np.frombuffer(branch,'<f8',offset=8).reshape(n,2+d)[:,1]
    np.testing.assert_allclose(factors,np.asarray(saved['curve'])[:,1],rtol=1.e-12,atol=1.e-12)
    return dict(record,initial_status=record['status'],confirmed=True,status='OK',factor=row[37],
                ultimate=row[38:44],criterion=saved['criterion'],seconds=saved['seconds'],
                workbook_sha256=saved['workbook_sha256'])


def pack(destination, source, trace, components, geometry, mode):
    """Сохраняет общие операторы один раз. Для постпикового продолжения требуется отдельная запись до конца."""
    reference = None
    with ZipFile(destination,'w',ZIP_DEFLATED,compresslevel=9) as archive:
        for component in components:
            mask, value = COMPONENTS[component]
            for sign, multiplier in SIGNS.items():
                name = component+sign
                case = source/name
                saved = capture(case, geometry, mask, value*multiplier, mode)
                data = (case/'TestHollowEquations.bin').read_bytes()
                if reference is None:
                    reference = dict(geometry=geometry, mode=mode, components=components, limits=MATRIX['STANDARD'],
                                     source_sha256=saved['source'].lower(), operator_sha256=sha256(data).hexdigest())
                    MATRIX['write_record'](archive,'Inputs.json',reference)
                    archive.writestr('TestHollowEquations.bin',data)
                assert saved['source'].lower()==reference['source_sha256']
                assert sha256(data).hexdigest()==reference['operator_sha256']
                MATRIX['write_record'](archive,name+'/Readback.json',saved)
                for file in (*MATRIX['FILES'],'InputToResults.json'):
                    archive.write(case/file,name+'/'+file)
                if (case/'TestAcceptedBranch.bin').is_file():
                    archive.write(case/'TestAcceptedBranch.bin', name+'/TestAcceptedBranch.bin')
                elif saved['curve'][-1] != saved['peak']:
                    repeat = trace/name
                    other = capture(repeat, geometry, mask, value*multiplier, mode)
                    assert all(other[k]==saved[k] for k in ('curve','peak','ultimate','axial','criterion'))
                    for file in (*MATRIX['FILES'][:2], 'TestHollowEquations.bin'):
                        assert (case/file).read_bytes() == (repeat/file).read_bytes()
                    archive.write(repeat/'TestAcceptedBranch.bin', name+'/TestAcceptedBranch.bin')
                    MATRIX['write_record'](archive,name+'/TraceReadback.json',other)


def fields(sec, grid, saved, folder):
    """Восстанавливает коэффициенты из тензоров или читает исходные коэффициенты до конечной точки."""
    strain = grid[-1]
    n = len(saved['curve'])
    recorded = (folder/'TestAcceptedBranch.bin').exists()
    if recorded:
        raw = (folder/'TestAcceptedBranch.bin').read_bytes()
        assert struct.unpack_from('<2i',raw) == (n,sec.n)
        data = np.frombuffer(raw,'<f8',offset=8).reshape(n,2+sec.n)
        np.testing.assert_allclose(data[:,1],np.asarray(saved['curve'])[:,1],rtol=1.e-12,atol=1.e-12)
        design = next(i for i,(_,value) in enumerate(saved['curve']) if value==1.)
        np.testing.assert_allclose(data[:design,0],data[:design,1],atol=1.e-14,rtol=0.)
        np.testing.assert_array_equal(data[design:,0],np.ones(n-design))
        x = data[:,2:]
        strain = (sec.b @ x.T).transpose(3,0,1,2).copy()
        np.testing.assert_allclose(strain[:len(grid[-1])],grid[-1],atol=2.e-12,rtol=0.)
    else:
        assert len(strain)==n
        x = sec.coordinates(strain)
    return x,strain,recorded


def axial_balance(grid, stress, tensor, actual):
    """Независимо собирает N и оба момента из напряжений без матрицы интегрирования решателя."""
    nc, center, _, p, steel, _ = grid
    bars = p[nc:][steel['hoop']==0]
    area = p[:,2]
    dz = stress[:,2]*area
    direction = np.column_stack((np.ones(len(p)), p[:,1]-center[1], p[:,0]-center[0]))
    parts = np.vstack((dz[:nc]@direction[:nc], dz[nc:]@direction[nc:]))
    np.testing.assert_allclose(parts.sum(axis=0),actual[:3],rtol=1.e-11,atol=1.e-6)
    assert np.all(area[:nc]>=0.) and np.any(area[:nc]>0.)
    strain = tensor[:nc,2]
    return dict(concrete_center_mm=center.tolist(),
                bar_center_mm=np.average(bars[:,:2],axis=0,weights=bars[:,2]).tolist(),
                concrete_kN_kNm=(parts[0]/[1.e3,1.e6,1.e6]).tolist(),
                reinforcement_kN_kNm=(parts[1]/[1.e3,1.e6,1.e6]).tolist(),
                compressive_concrete_kN=float(np.minimum(dz[:nc],0.).sum()/1.e3),
                tensile_concrete_kN=float(np.maximum(dz[:nc],0.).sum()/1.e3),
                concrete_min_max_eps_z=[float(strain.min()),float(strain.max())])


def replay(root, name):
    """Принимает только фактические состояния. Восстанавливает реакции связей при отсутствии записи полей."""
    adapters = run_path(str(HERE/'Test-CoupledCompositeMyQx.py'))['test_operators']()
    folder = root/name
    grid,_,saved = MATRIX['SHIFT']['read_case'](folder)
    args,limit = adapters['DATA']['read_material'](folder/'TestHollowMaterial.bin')
    sec = adapters['REBALANCE']['Operator'](root/'TestHollowEquations.bin',grid)
    x,history,recorded = fields(sec, grid, saved, folder)
    assert not np.any(sec.steel['axis'][:,4:]), 'Для отражения нужны продольные стержни и плоские хомуты.'
    mat = adapters['REBALANCE']['NativeMaterial'](sec,args,limit,False)
    adapters['OPS'].logFile(os.devnull,'-noEcho')
    witness = adapters['CompressionWitness'](adapters['OPS'],sec,args,limit)
    forces = np.array(saved['loads'])*[1.e3,1.e6,1.e6,1.e6,1.e3,1.e3]
    assert saved['offset']==[0.,0.] and np.count_nonzero(forces)==1
    peak = len(grid[-1])-1
    result = dict(steps=len(x),peak_index=peak+1,recorded=recorded,weak=0.,balance=0.,prior_use=0.)
    for i,((_,factor),state,tensor) in enumerate(zip(saved['curve'],x,history,strict=True)):
        target = forces*factor
        sigma = mat.response(tensor,accept=True)
        trial = witness.evaluate(state)
        use = dict(concrete=witness.verify_leader(trial),**mat.steel_criteria())
        witness.commit(trial)
        assert all(0.<=v<=1.+1.e-8 for v in use.values())
        if i<len(x)-1:
            result['prior_use'] = max(result['prior_use'],max(use.values()))
        actual = np.einsum('npc,pc->n',sec.integrate,sigma[1])
        weak = (sec.g@state-sec.l@target+np.einsum('pcd,pc->d',sec.w,sigma[1])
                + np.einsum('pcd,pc->d',sec.v,(sigma[2]-sigma[0])/(2*adapters['HALF_STATION'])))
        if not recorded:
            reactions = sec.g[:,sec.physical:]
            weak += reactions @ np.linalg.lstsq(reactions,-weak,rcond=None)[0]
        tol = adapters['tolerance'](target,sec)
        error = max(abs((actual-target)/sec.scale))/tol
        residual = max(abs(weak*sec.row_scale))/tol
        assert np.isfinite(weak).all() and np.isfinite(actual).all()
        assert error<=1.+1.e-8 and residual<=1.+1.e-8, (name,i+1,error,residual)
        result['balance'] = max(result['balance'],error)
        result['weak'] = max(result['weak'],residual)
        if i==peak:
            np.testing.assert_allclose(grid[2][:,0],target,atol=1.e-6,rtol=1.e-12)
            result['difference_mpa'] = float(max(abs((actual-grid[2][:,1])/sec.scale)))
            assert result['difference_mpa']<2.e-8
        if i==peak or i==len(x)-1:
            assert abs(use['concrete']-mat.criteria()['concrete'])<1.e-8
            if i==peak:
                result['peak_use'] = use
                if saved['mask'] in (1,2,4):
                    result['axial_balance'] = axial_balance(grid,sigma[1],tensor[1],actual)
            if i==len(x)-1:
                result.update(end_use=use, end_actions=(actual/[1.e3,1.e6,1.e6,1.e6,1.e3,1.e3]).tolist())
                criterion = saved['criterion']
                if criterion['reason']=='material':
                    k = criterion['limit_kind']
                    assert k in (1,2)
                    expected = use['concrete'] if k==2 else max(use['hoop'],use['longitudinal'])
                    assert abs(expected-criterion['utilization'])<1.e-8
                    if k==1:
                        j = criterion['point']-1-grid[0]
                        assert 0<=j<len(sec.steel)
                        side = criterion['station']+1
                        strain = float(tensor[side,grid[0]+j]@sec.steel['axis'][j])
                        bound = float(sec.steel['curve'][j,4 if strain>=0. else 0,0])
                        assert abs(strain/bound-expected)<1.e-8
                        assert abs(abs(bound)-criterion['strain_limit'])<1.e-11
                        assert abs(strain-criterion['strain'])<1.e-11
                        result['control_steel'] = dict(hoop=bool(sec.steel['hoop'][j]),
                            x_y_area=grid[3][grid[0]+j].tolist(),strain=strain,limit=bound)
                    else:
                        tag = (criterion['station']+1)*len(sec.points)+criterion['point']
                        local = adapters['OPS'].NDTest('GetResponse',tag,'equivalentTotalStrain')[1]
                        assert abs(local/limit-expected)<1.e-8
                        q = criterion['point']-1
                        assert 0<=q<grid[0]
                        result['control_concrete'] = dict(x_y_weight=grid[3][q].tolist(),
                            strain=tensor[criterion['station']+1,q].tolist(),equivalent=float(local))
    result.update(witness_checks=witness.witness_checks,witness_error=witness.max_witness_error)
    return result


def compare_full_path(peak, full):
    """Проверяет все принятые состояния до остановки быстрого режима на одной сборке и одном сечении."""
    plan = READ(peak/'Inputs.json')
    other = READ(full/'Inputs.json')
    assert plan['mode']=='peak' and other['mode']=='full'
    assert all(plan[k]==other[k] for k in ('geometry','source_sha256','operator_sha256','limits'))
    assert set(plan['components'])<=set(other['components'])
    result = {}
    for component in plan['components']:
        for sign in SIGNS:
            key = component+sign
            a,b = peak/key,full/key
            quick,complete = (READ(f/'Readback.json') for f in (a,b))
            assert all(quick[k]==complete[k] for k in ('loads','offset','mask','points','bars','cells'))
            assert (a/'TestHollowMaterial.bin').read_bytes()==(b/'TestHollowMaterial.bin').read_bytes()
            x,y = ((f/'TestAcceptedBranch.bin').read_bytes() for f in (a,b))
            n,d = struct.unpack_from('<2i',x)
            m,e = struct.unpack_from('<2i',y)
            width = (2+d)*8
            assert 0<n<=m and d==e>0 and len(x)==8+n*width and len(y)==8+m*width
            assert n==len(quick['curve']) and m==len(complete['curve'])
            assert x[8:]==y[8:len(x)], (key,'Расходятся принятые поля до первой остановки.')
            if quick['criterion']['reason']=='material':
                assert n==m and quick['criterion']==complete['criterion'] and quick['ultimate']==complete['ultimate']
            result[key] = dict(common_steps=n, full_steps=m, common_sha256=sha256(x[8:]).hexdigest(),
                               peak_factor=quick['peak'][1], full_factor=complete['peak'][1])
    return result


def compare(archive, do_replay):
    """Сопоставляет отражённые поля, положения пиков и контрольные значения обоих знаков."""
    root = ZipPath(archive)
    inputs = READ(root/'Inputs.json')
    assert sha256((root/'TestHollowEquations.bin').read_bytes()).hexdigest()==inputs['operator_sha256']
    adapters = run_path(str(HERE/'Test-CoupledCompositeMyQx.py'))['test_operators']()
    result = {}
    for component in inputs['components']:
        mask,value = COMPONENTS[component]
        runs = []
        pair = {}
        for sign,multiplier in SIGNS.items():
            name = component+sign
            folder = root/name
            saved,grid,summary = MATRIX['verify_one'](folder,inputs,inputs['mode'],mask,False,archive.filename,
                                                      single_load=value*multiplier)
            sec = adapters['REBALANCE']['Operator'](root/'TestHollowEquations.bin',grid)
            _,history,_ = fields(sec,grid,saved,folder)
            if do_replay:
                child = subprocess.run([sys.executable,'-B','-X','utf8',__file__,str(archive.filename),
                                        '--history',name],capture_output=True)
                if child.returncode:
                    raise RuntimeError(child.stderr.strip()[-1400:].decode('utf-8','replace'))
                summary.update(json.loads(child.stdout))
            pair[sign] = summary
            runs.append((saved,grid,history))
        (left,a,first),(right,b,second) = runs
        for index in (1,3,4):
            np.testing.assert_array_equal(a[index],b[index])
        assert all(left[k]==right[k] for k in ('points','cells','bars'))
        if mask in (1,2,4):
            # Смена знака N меняет растяжение на сжатие. Для несимметричного изгиба меняется сжатая зона.
            pair['opposite_limits'] = [left['ultimate'][mask.bit_length()-1],right['ultimate'][mask.bit_length()-1]]
            result[component] = pair
            print(component,*pair['opposite_limits'],len(first),len(second),flush=True)
            continue
        scale = max(abs(first).max(),abs(second).max())
        n = min(len(first),len(second))
        error = np.max(abs(second[:n] - first[:n,::-1]*TENSOR),axis=(1,2,3))
        difference = abs(left['peak'][1]-right['peak'][1])/max(left['peak'][1],right['peak'][1])
        pair.update(max_abs_strain_difference=float(max(error)),max_fraction_of_strain=float(max(error)/scale),
                    relative_peak_difference=difference,
                    max_abs_lambda_difference=float(np.max(abs(np.array(left['curve'][:n])[:,1]-np.array(right['curve'][:n])[:,1]))),
                    same_step_count=len(first)==len(second))
        # Это контроль зеркального опыта на одной дискретизации. Критерии приёмки VBA он не меняет.
        assert scale>0.
        pair['same_steps_within_ppm'] = bool(pair['same_step_count'] and
            np.allclose(left['curve'],right['curve'],atol=1.e-9,rtol=1.e-6) and
            pair['max_fraction_of_strain']<=1.e-6)
        pair['field_before_last'] = float(max(error[:-1]))
        pair['lambda_before_last'] = float(np.max(abs(np.array(left['curve'][:n-1])[:,1]-np.array(right['curve'][:n-1])[:,1])))
        # Сохраняем обе истории при нарушении симметрии. Ошибку сообщаем после проверки остальных пар.
        lcrit,rcrit = left['criterion'],right['criterion']
        pair['same_stop'] = lcrit['reason']==rcrit['reason']
        if lcrit['reason']==rcrit['reason']=='material':
            pair['use_difference'] = abs(lcrit['utilization']-rcrit['utilization'])
            pair['same_stop'] = lcrit['limit_kind']==rcrit['limit_kind'] and pair['use_difference']<=1.e-6
        result[component] = pair
        print(component, pair['plus']['peak'], pair['minus']['peak'],len(first),len(second),max(error),flush=True)
    return dict(inputs=inputs,replayed=do_replay,cases=result)


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('--output',type=Path)
    parser.add_argument('--pack',type=Path,nargs=2,metavar=('SERIES','TRACE'))
    parser.add_argument('--geometry',default='CompositeRectangles',choices=MATRIX['MATRIX']['GEOMETRIES'])
    parser.add_argument('--components',nargs='+',choices=COMPONENTS,default=list(COMPONENTS))
    parser.add_argument('--mode',choices=MATRIX['MODES'],default='full')
    parser.add_argument('--replay',action='store_true')
    parser.add_argument('--full-reference',type=Path,help='Архив полного режима той же сборки для сверки быстрого поиска.')
    parser.add_argument('--history',help=argparse.SUPPRESS)
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    if args.history:
        with ZipFile(args.archive) as source:
            print(json.dumps(replay(ZipPath(source),args.history),allow_nan=False))
        raise SystemExit()
    if not args.components or len(set(args.components))!=len(args.components):
        parser.error('Каждое направление указывается один раз.')
    temporary = args.archive.with_name(args.archive.name+'.'+uuid4().hex+'.tmp') if args.pack else None
    try:
        if args.pack:
            pack(temporary,*args.pack,args.components,args.geometry,args.mode)
        with ZipFile(temporary or args.archive) as source:
            report = compare(source,args.replay)
            if args.full_reference:
                with ZipFile(args.full_reference) as reference:
                    report['same_build'] = compare_full_path(ZipPath(source),ZipPath(reference))
        if temporary is not None:
            temporary.replace(args.archive)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)
    if args.output:
        MATRIX['MATRIX']['write_json'](args.output,report)
    failed = [key for key,case in report['cases'].items()
              if case.get('same_steps_within_ppm') is False or case.get('same_stop') is False]
    if failed:
        raise SystemExit('Требуется разбор расхождения зеркальных ветвей на одинаковых шагах: '+', '.join(failed))
