"""ДЛЯ ТЕСТОВ. Сравнение двух моделей на одном наборе ячеек и стержней при одинаковых пределах."""

import argparse
from hashlib import sha256
import json
from math import cos, isclose, pi, sin
from pathlib import Path
from runpy import run_path
from uuid import uuid4
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED


PLANAR = run_path(str(Path(__file__).with_name('Test-CoupledRectangleSingles.py')))
SINGLE = PLANAR['SINGLE']
MATRIX = PLANAR['MATRIX']
DRIVER = MATRIX['MATRIX']
LIMITS = MATRIX['STANDARD']
READ = MATRIX['read']


def geometry(book):
    """Читает все численные характеристики сетки и продольной арматуры сохранённого листа Results."""
    with ZipFile(book) as package:
        strings = [''.join(e.itertext()) for e in ET.fromstring(package.read('xl/sharedStrings.xml'))]
        keys = 'BCDEFGHIJKLMN'
        rows = MATRIX['QA']['READ']['read_sheet'](package,5,strings,set(keys))
        elements = [[r.get(k) for k in keys] for i,r in rows if i>156 and r.get('C') in ('Concrete','Rebar')]
    assert elements and len({r[0] for r in elements})==len(elements)
    assert {r[1] for r in elements}=={'Concrete','Rebar'}
    return elements


def save(source, singles, output, circle_bars=None):
    """Хранит сжатые численные данные. Каждый результат ASD привязан к своей расчётной книге."""
    queue = READ(singles/'Inputs.json')
    assert queue['points']==100 and queue['limits']==LIMITS
    rows = READ(singles/'Latest.json')
    assert len(rows)<=len(queue['queue'])
    for row,test in zip(rows,queue['queue']):
        assert all(row[k]==v for k,v in test.items())
    shapes = ('Circle',) if circle_bars else PLANAR['RECIPES']
    with ZipFile(output,'x',ZIP_DEFLATED,compresslevel=8) as z:
        MATRIX['write_record'](z,'Inputs.json',dict(limits=LIMITS,source=queue['source_sha256'],circle_bars=circle_bars,shapes=shapes))
        for shape in shapes:
            case = source/(shape+'Standard035Steel025')
            raw = READ(case/'InputToResults.json')
            PLANAR['test_planar'](raw,shape,cracked=True)
            elements = geometry(case/'Route.xlsm')
            data = dict(planar=raw,elements=elements,book=sha256((case/'Route.xlsm').read_bytes()).hexdigest(),asd={})
            for record in rows:
                if record['geometry']!=shape or record['mode']!='full' or record['mask']>4:
                    continue
                name = record['component']+record['sign']
                folder = singles/shape/'full'/name
                record = SINGLE['review_saved_single'](folder,record,queue)
                limits = READ(folder/'InputToResults.json')
                DRIVER['check_limits'](limits,LIMITS)
                assert limits['source'].lower()==queue['source_sha256']
                assert geometry(folder/'Route.xlsm')==elements, (shape,name)
                if record['confirmed']:
                    saved = SINGLE['capture'](folder,shape,record['mask'],record['load'],'full')
                    assert saved['workbook_sha256']==record['workbook_sha256']
                    assert saved['criterion']==record['criterion'] and saved['peak'][1]==record['factor']
                assert name not in data['asd']
                data['asd'][name] = dict(record=record,raw=limits)
            MATRIX['write_record'](z,shape+'.json',data)


def section_data(elements, circle_bars):
    """По фактическим элементам Results различает вклад арматуры и ранний пик на бетоне."""
    bars = [v for v in elements if v[1]=='Rebar']
    area = sum(v[4] for v in elements if v[1]=='Concrete')*1.e6
    steel = sum(v[4] for v in bars)*1.e6
    assert 0.<steel<area
    if circle_bars:
        assert len(bars)==circle_bars and isclose(area,pi*450.**2,rel_tol=1.e-8)
        for i,bar in enumerate(bars):
            angle = i*2*pi/circle_bars
            assert bar[8]==22. and isclose(bar[4]*1.e6,pi*11.**2,rel_tol=1.e-12)
            assert abs(bar[2]-400.*sin(angle))<1.e-7 and abs(bar[3]-400.*cos(angle))<1.e-7
    return dict(concrete_mm2=area,bar_count=len(bars),steel_mm2=steel,steel_percent=100.*steel/area)


def compare(source):
    """Различает полученный максимум ветви и причину завершения после него."""
    planar_sources = set()
    cfg = json.loads(source.read('Inputs.json'))
    assert cfg['limits']==LIMITS
    circle_bars = cfg.get('circle_bars')
    shapes = tuple(cfg.get('shapes',('Circle',) if circle_bars else PLANAR['LEGACY_RECIPES']))
    assert shapes == ('Circle',) if circle_bars else shapes in (PLANAR['LEGACY_RECIPES'],PLANAR['RECIPES'])
    out = dict(limits=LIMITS,planned=6*len(shapes),planar=0,asd_checked=0,asd_confirmed=0,sections={},shapes={})
    for shape in shapes:
        data = json.loads(source.read(shape+'.json'))
        out['sections'][shape] = section_data(data['elements'],circle_bars)
        planar_sources.add(data['planar']['source'])
        checks = PLANAR['test_planar'](data['planar'],shape,cracked=True)
        out['planar']+=len(checks)
        for name,run in data['asd'].items():
            planar = checks[name]
            row,raw = run['record'],run['raw']
            DRIVER['check_limits'](raw,LIMITS)
            assert row['component']+row['sign']==name and row['geometry']==raw['geometryFixture']==shape
            assert raw['source'].lower()==cfg['source'] and raw['full'] and raw['offset']==[0.,0.]
            assert raw['mask']==row['mask']==SINGLE['COMPONENTS'][row['component']][0]
            axis = row['mask'].bit_length()-1
            load = SINGLE['COMPONENTS'][row['component']][1]*SINGLE['SIGNS'][row['sign']]
            assert raw['loads']==[load if i==axis else 0. for i in range(6)]
            r = raw['strength'][2]
            assert r[29]=='OK' and row['status']==r[51]
            out['asd_checked']+=1
            planar['asd_status']=r[51]
            if 'initial_status' in row:
                planar['initial_status']=row['initial_status']
            if not row['confirmed']:
                assert r[51] in ('NumFail','TimeOut') and all(v in ('',None) for v in [*r[37:44],r[50]])
                planar['comment']=r[34]
                continue
            assert r[51]=='OK' and r[36] in ('CoupledContinuation','CoupledDeformationControl')
            actual = r[38+axis]
            assert row['ultimate']==r[38:44] and abs(actual-row['factor']*load)<1.e-8
            criterion = row['criterion']
            assert criterion['reason']=='material' and .99<=criterion['utilization']<=1.
            assert criterion['strain_limit']==(.0035 if criterion['limit_kind']==2 else .025)
            end = load*criterion['end_lambda']
            assert 0.<criterion['end_lambda']<=row['factor']+1.e-10
            planar.update(asd=actual,delta_percent=100.*(actual/planar['ultimate']-1.),criterion=criterion,
                          at_material_limit=end,material_delta_percent=100.*(end/planar['ultimate']-1.))
            out['asd_confirmed']+=1
        out['shapes'][shape]=checks
    assert len(planar_sources)==1 and out['planar']==out['planned']
    return out


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('report',type=Path)
    parser.add_argument('--pack',nargs=2,type=Path,metavar=('PLANAR','SINGLES'))
    parser.add_argument('--circle-bars',type=int,help='Отдельная проверка круга Ø900 с заданным числом Ø22.')
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    args = parser.parse_args()
    if args.circle_bars is not None and (not args.pack or args.circle_bars<2):
        parser.error('Для отдельного опыта укажите --pack и не менее двух стержней.')
    temp = args.archive.with_name(args.archive.name+'.'+uuid4().hex+'.tmp') if args.pack else None
    try:
        if temp:
            save(*args.pack,temp,args.circle_bars)
        with ZipFile(temp or args.archive) as source:
            result = compare(source)
        if temp:
            temp.replace(args.archive)
    finally:
        if temp:
            temp.unlink(missing_ok=True)
    result['archive_sha256']=sha256(args.archive.read_bytes()).hexdigest()
    DRIVER['write_json'](args.report,result)
    print('Плоская НДМ',result['planar'],'ASD проверено',result['asd_checked'],'подтверждено',result['asd_confirmed'])
    raise SystemExit(int(result['asd_confirmed']!=result['planned']))
