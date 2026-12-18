"""ДЛЯ ТЕСТОВ. Сверяет два критерия остановки на одном пути в фактически сохранённых книгах ASD."""

import argparse
from hashlib import sha256
import json
import math
from pathlib import Path
from runpy import run_path
import subprocess
import sys
from uuid import uuid4
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile, Path as ZipPath

import numpy as np


HERE = Path(__file__).parent
QA = run_path(str(HERE/'Test-CoupledRecipeWeights.py'))
SHIFT = QA['SHIFT']
MATRIX = run_path(str(HERE/'Run-CoupledWorksheetForcePointMatrix.py'))
MODES = ('full','peak')
FILES = ('TestHollowGrid100.bin','TestHollowMaterial.bin','RC_Section_NDM_execution_report.txt')
STANDARD = MATRIX['STANDARD_LIMITS']
LEGACY = dict(compressionLimit=.001)


def check_material(folder, limits, geometry='Rectangle'):
    """Сверяет фактические границы диаграмм всех стержней и критерий бетона с планом испытаний."""
    _, compression = SHIFT['READ']['read_material'](folder/FILES[1])
    assert compression == limits['compressionLimit']
    if 'steelLimits' in limits:
        steel = SHIFT['READ']['read_grid'](folder/FILES[0])[4]
        # Ноль обозначает продольный стержень. Положительные номера различают контуры хомутов.
        groups = set(steel['hoop'])
        expected = {0,1,2} if geometry=='HollowRectangle' else {0,1}
        assert groups==expected, (geometry,groups,expected)
        for group in groups:
            curve = steel['curve'][steel['hoop']==group]
            start = 2 if group else 0
            low,high = limits['steelLimits'][start:start+2]
            np.testing.assert_allclose(curve[:,0,0],-low,atol=1.e-14,rtol=0.)
            np.testing.assert_allclose(curve[:,4,0],high,atol=1.e-14,rtol=0.)


def read(path):
    """Читает данные как из каталога, так и из архива без распаковки книг."""
    return json.loads(path.read_bytes())


def concrete_cells(book):
    """Извлекает центры реальных ячеек для проверки отображаемых продольных деформаций."""
    with ZipFile(book) as package:
        strings = [''.join(e.itertext()) for e in ET.fromstring(package.read('xl/sharedStrings.xml'))]
        rows = QA['READ']['read_sheet'](package,5,strings,{'C','D','E'})
        cells = [(r['D'],r['E']) for i,r in rows if i>156 and r.get('C')=='Concrete']
    assert cells
    return cells


def capture(series,inputs,row):
    """Сверяет исходную строку, оформление графика, комментарий, λ и все шесть возвращённых усилий."""
    mode,mask = row['mode'],row['mask']
    name = f"{mode}-{mask:02d}-{row['attempt']}"
    assert name==row['folder'] and read(series/(name+'.json'))==row
    assert row['confirmed'] and row['return_code']==0 and row['status']==row['direct_status']=='OK'
    folder = series/name
    raw = read(folder/'InputToResults.json')
    r = raw['strength'][2]
    geometry = inputs['geometry']
    key = 'Rectangles' if geometry in ('Rectangle','CompositeRectangles') else geometry
    assert geometry==row['geometry']==raw['geometryFixture']
    assert inputs['source_sha256']==raw['source'].lower()
    assert inputs['max_lambda']==raw['maxLambda']==row['max_lambda']
    limits = inputs.get('limits',LEGACY)
    MATRIX['check_limits'](raw,limits)
    check_material(folder,limits,geometry)
    assert raw['hoopSpacing']==37.5
    assert raw['batch'][0][5:7]==['OK','OK'] and r[34]==row['reason']
    assert r[37]==r[50]==row['factor'] and r[38:44]==row['efforts']
    saved = QA['read_book'](folder,geometry,route=(key,mask),mode=mode)
    assert len(saved['points'])==row['actual_points'][0] and saved['seconds']==row['seconds']
    report = (folder/FILES[2]).read_text('utf-16')
    assert set(MATRIX['QUADRATURE'].findall(report))=={('100',str(len(saved['points'])))}
    comment = raw['batch'][0][2]
    if saved['criterion']['reason']=='drop':
        assert 'подтверждён спад 5%' in comment
    else:
        criterion = saved['criterion']
        if criterion['limit_kind']==1:
            grid = SHIFT['READ']['read_grid'](folder/FILES[0])
            index = criterion['point']-grid[0]-1
            assert 0<=index<len(grid[4])
            group = 'хомута' if grid[4]['hoop'][index] else 'продольной арматуры'
            sign = 'растяжения' if criterion['strain']>0. else 'сжатия'
            assert f'предел {sign} {group}.' in comment or f'предел деформации {group}.' in comment
        else:
            sign = {2:'сжатии',3:'растяжении'}[criterion['limit_kind']]
            assert f'предел деформации бетона при {sign}.' in comment
    saved.update(mode=mode,key=key,geometry=geometry,attempt=row['attempt'],comment=comment,
                 cells=concrete_cells(folder/'Route.xlsm'),axial=r[44:48],path=row['path'])
    return saved


def write_record(archive,name,value):
    """Сохраняет численные показания без Excel и без файлов окружения."""
    archive.writestr(name,json.dumps(value,ensure_ascii=False,allow_nan=False).encode('utf-8'))


def pack(series,destination,masks):
    """Создаёт воспроизводимую выборку законченных пар, исключая подмену рецепта или сборки."""
    selected,common = {},None
    for folder in series:
        inputs = read(folder/'Inputs.json')
        modes = tuple(inputs['modes'])
        assert inputs['points']==100 and modes in (MODES,('full',),('peak',))
        assert sha256((folder/MATRIX['DRIVER'].name).read_bytes()).hexdigest()==inputs['driver_sha256']
        assert sha256(Path(inputs['source']).read_bytes()).hexdigest()==inputs['source_sha256']
        fingerprint = {k:inputs[k] for k in ('geometry','source_sha256','driver_sha256','points','max_lambda')}
        fingerprint['limits'] = inputs.get('limits',LEGACY)
        if common is None:
            common = fingerprint
        assert common==fingerprint
        for row in read(folder/'Latest.json'):
            k = row['mask'],row['mode']
            assert k not in selected and k[0] in inputs['masks'] and k[1] in modes
            selected[k] = (folder,inputs,row)
    assert masks and len(set(masks))==len(masks) and set(masks)<=set(range(1,64))
    missing = [(m,t) for m in masks for t in MODES if (m,t) not in selected or not selected[m,t][2]['confirmed']]
    if missing:
        raise ValueError(f'Нет подтверждённых результатов Excel для {missing}')
    # Архив наследует права целевой папки, в том числе при подготовке из песочницы Windows.
    temporary = destination.with_name(destination.name+'.'+uuid4().hex+'.tmp')
    try:
        with ZipFile(temporary,'x',compression=ZIP_DEFLATED,compresslevel=5) as z:
            write_record(z,'Inputs.json',dict(**common,masks=masks))
            for mask in masks:
                for mode in MODES:
                    root,inputs,row = selected[mask,mode]
                    folder = root/row['folder']
                    saved = capture(root,inputs,row)
                    name = f'{mode}-{mask:02d}/'
                    write_record(z,name+'Readback.json',saved)
                    for filename in FILES:
                        z.write(folder/filename,name+filename)
        temporary.replace(destination)
    finally:
        temporary.unlink(missing_ok=True)


def check_axial(grid,saved):
    """Восстанавливает бикубическое εzz в центрах ячеек и на продольных стержнях в точке максимума."""
    nc,_,_,points,steel,strains = grid
    values = strains[-1,1,:,2]
    basis = QA['basis'](saved['key'],points[:nc],3)
    coef,_,rank,_ = np.linalg.lstsq(basis,values[:nc],rcond=None)
    assert rank==16
    np.testing.assert_allclose(basis@coef,values[:nc],atol=1.e-12,rtol=0.)
    concrete = QA['basis'](saved['key'],np.asarray(saved['cells']),3)@coef
    bars = values[nc:][steel['hoop']==0]
    extrema = [min(0.,min(concrete)),max(0.,max(concrete)),min(0.,min(bars)),max(0.,max(bars))]
    np.testing.assert_allclose(extrema,[v or 0. for v in saved['axial']],atol=1.e-12,rtol=0.)


def test_history(folder):
    """Запускает отдельный домен OpenSees для одной последовательности деформаций."""
    grid,_,saved = SHIFT['read_case'](folder)
    material,limit = SHIFT['READ']['read_material'](folder/FILES[1])
    proof,usage,_ = SHIFT['replay_to_peak'](grid,saved,material,limit)
    return dict(max_balance_ratio=max(usage),difference_mpa=proof['difference_from_excel'],at_peak=proof['terminal'])


def test_isolated_history(archive,mode,mask):
    """Ограничивает рост диагностического вывода нативной библиотеки при многократном создании материалов."""
    command = [sys.executable,'-B','-X','utf8',__file__,str(archive),'-','--history',mode,'--masks',str(mask)]
    child = subprocess.run(command,capture_output=True,check=False)
    message = child.stderr.strip()
    if message:
        sys.stderr.buffer.write(message+b'\n')
    child.check_returncode()
    return json.loads(child.stdout)


def verify_one(folder,inputs,mode,mask,replay,archive,*,single_load=None):
    """Отделяет историю до выданного максимума от последующих контрольных точек диаграммы."""
    grid,p,saved = SHIFT['read_case'](folder)
    assert saved['source'].lower()==inputs['source_sha256'] and saved['geometry']==inputs['geometry']
    assert saved['mode']==mode and saved['mask']==mask
    if single_load is None:
        assert saved['loads']==[-100.,-8.,3.,1.,12.,-9.] and saved['offset']==[15.,-20.]
    else:
        assert mask in (1,2,4,8,16,32) and math.isfinite(single_load) and single_load!=0.
        expected = [single_load if mask==1<<i else 0. for i in range(6)]
        assert saved['loads']==expected and saved['offset']==[0.,0.]
    assert 0.<saved['seconds']<=(240. if mode=='full' else 120.)
    curve,peak = saved['curve'],saved['peak']
    assert len(grid[-1])==curve.index(peak)+1 and peak[1]==max(y for _,y in curve)
    ultimate = [s*(peak[1] if mask&(1<<i) else 1.) for i,s in enumerate(saved['loads'])]
    np.testing.assert_allclose(saved['ultimate'],ultimate,rtol=1.e-12,atol=1.e-9)
    report = (folder/FILES[2]).read_bytes().decode('utf-16')
    reason = 'Максимум нагрузки на прослеженной ветви' if saved['criterion']['reason']=='material' else (
        'Первый максимум нагрузки, подтверждённый спадом lambda на 5%')
    limits = inputs.get('limits',LEGACY)
    check_material(folder,limits,inputs['geometry'])
    criterion = QA['CHECK']['test_termination'](dict(reason=reason,mode=mode,compressionLimit=limits['compressionLimit']),
                                               report,curve,peak[1])
    assert criterion==saved['criterion']
    assert math.isclose(sum(p[:,2]),saved['area_mm2'],rel_tol=1.e-8)
    check_axial(grid,saved)
    result = dict(peak=peak[1],steps=len(grid[-1]),chart_steps=len(curve),seconds=saved['seconds'],
                  criterion=criterion,axial=saved['axial'],attempt=saved['attempt'])
    if replay:
        result.update(test_isolated_history(archive,mode,mask))
        if criterion['reason']=='material' and len(curve)==len(grid[-1]) and criterion['limit_kind']==2:
            c = result['at_peak']['concrete']
            assert c['station']==criterion['station'] and c['point']==criterion['point']
            assert math.isclose(c['use'],criterion['utilization'],abs_tol=1.e-8)
    return saved,grid,result


def verify(archive,replay):
    """Сравнивает принятые состояния до общей точки двух режимов и измеряет дальнейший рост нагрузки."""
    root = ZipPath(archive)
    inputs = read(root/'Inputs.json')
    results = {}
    baseline = None
    for mask in inputs['masks']:
        runs = {}
        for mode in MODES:
            folder = root/f'{mode}-{mask:02d}'
            saved,grid,result = verify_one(folder,inputs,mode,mask,replay,archive.filename)
            if baseline is None:
                baseline = saved,grid,(folder/FILES[1]).read_bytes()
            ref,ref_grid,material = baseline
            assert material==(folder/FILES[1]).read_bytes()
            assert all(ref[k]==saved[k] for k in ('cells','bars','points','offset','loads'))
            np.testing.assert_allclose(grid[3],ref_grid[3],rtol=1.e-13,atol=1.e-10)
            np.testing.assert_array_equal(grid[4],ref_grid[4])
            runs[mode] = saved,grid,result
        full,a,x = runs['full']
        fast,b,y = runs['peak']
        n = min(len(a[-1]),len(b[-1]))
        overlap = min(len(fast['curve']),len(full['curve']))
        curve_delta = float(np.max(abs(np.array(fast['curve'][:overlap])-full['curve'][:overlap])))
        strain_delta = float(np.max(abs(a[-1][:n]-b[-1][:n])))
        results[mask] = dict(path=full['path'],full=x,peak=y,curve_delta=curve_delta,strain_delta=strain_delta,
                             confirmed_prefix=len(fast['curve'])<=len(full['curve']) and curve_delta==strain_delta==0.,
                             first_below_full_percent=100.*(1.-y['peak']/x['peak']))
        print(mask,full['path'],x['peak'],y['peak'],curve_delta,strain_delta,flush=True)
    return dict(inputs=inputs,replayed=replay,cases=results)


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('output',type=Path)
    parser.add_argument('--series',type=Path,nargs='+')
    parser.add_argument('--masks',type=int,nargs='+',default=list(range(1,64)))
    parser.add_argument('--replay',action='store_true')
    parser.add_argument('--history',choices=MODES,help=argparse.SUPPRESS)
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    if args.history:
        mask, = args.masks
        with ZipFile(args.archive) as source:
            print(json.dumps(test_history(ZipPath(source)/f'{args.history}-{mask:02d}'),allow_nan=False))
        raise SystemExit(0)
    if args.series:
        pack(args.series,args.archive,args.masks)
    with ZipFile(args.archive) as source:
        data = verify(source,args.replay)
    MATRIX['write_json'](args.output,data)
