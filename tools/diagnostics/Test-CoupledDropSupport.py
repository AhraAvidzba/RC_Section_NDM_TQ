"""ДЛЯ ТЕСТОВ. Сверяет спад по нижней границе максимума с соседним равновесием ASD."""

from argparse import ArgumentParser
from hashlib import sha256
import json
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile, Path as ZipPath

import numpy as np


QA = run_path(str(Path(__file__).with_name('Test-CoupledRecipeMatrix.py')))


def test_clean_output(archive):
    """Сравнивает выдачу классов без диагностики с проверенными полями и другой сборкой Excel."""
    root = ZipPath(archive)
    build = QA['read'](root/'Clean'/'Build.json')
    assert build['Compiled'] and not build['ProductionChanged']
    assert set(build['Modules'])=={'CCoupledFieldContinuation','CCoupledFieldPeakSearch'}
    result = {}
    with ZipFile(Path(archive.filename).with_name('CoupledASDCompositePairs_20261217.zip')) as pairs:
        for mask in (8,16,48,63):
            name = f'peak-{mask:02d}'
            reference = (root if mask==16 else ZipPath(pairs))/name
            actual = root/'Clean'/name
            old,saved = [QA['read'](folder/'Readback.json') for folder in (reference,actual)]
            assert saved['source'].lower()==build['WorkbookSHA256'].lower()
            assert saved['mask']==mask and saved['mode']=='peak' and 0.<saved['seconds']<=120.
            for key in ('loads','offset','bars','points','peak','curve','axial','ultimate','comment','criterion','equilibrium'):
                assert old[key]==saved[key],(mask,key)
            for key,filename in zip(('grid_sha256','material_sha256'),QA['FILES'][:2],strict=True):
                assert saved[key]==sha256((reference/filename).read_bytes()).hexdigest()
            report = (actual/QA['FILES'][2]).read_bytes().decode('utf-16')
            assert float(QA['MATRIX']['CONFIRMED'].findall(report)[-1].replace(',','.'))==saved['seconds']
            assert ('Опорное равновесие' in report)==(mask==16)
            result[mask] = saved['seconds']
    return result


def test_invalid_support(saved,report):
    """Искажает только доказательство спада, сохраняя физические данные исходной ветви."""
    check = QA['QA']['CHECK']
    match, = check['SUPPORT'].finditer(report)
    position,load,error = match.groups()
    record = dict(mode='peak',reason='Первый максимум нагрузки, подтверждённый спадом lambda на 5%')
    for replacement in ('',f'Опорное равновесие {int(position)-1}, lambda {load}, неопределённость {error}.',
                        f'Опорное равновесие {position}, lambda 29, неопределённость {error}.',
                        f'Опорное равновесие {position}, lambda {load}, неопределённость 4.',
                        f'Опорное равновесие {position}, lambda {load}, неопределённость -1.'):
        invalid = report[:match.start()]+replacement+report[match.end():]
        try:
            check['test_termination'](record,invalid,saved['curve'],saved['peak'][1])
        except AssertionError:
            continue
        raise AssertionError('Принята неверная опорная точка')


def test_support(archive,replay):
    """Проверяет неизменность ветви, независимость опорной точки от остановки и оба интервала."""
    root = ZipPath(archive)
    before = QA['read'](root/'Baseline'/'InputToResults.json')
    after = QA['read'](root/'Support'/'InputToResults.json')
    for key in ('mask','maxLambda','full','forcePointTarget','loadsAtPoint','offset','searchSeconds',
                'compressionLimit','hoopSpacing','dropPercent','geometryFixture','actualForcePointCount'):
        assert before[key]==after[key],key
    assert before['searchSeconds']==120 and before['dropPercent']==5 and not before['full']
    assert before['mask']==16 and before['forcePointTarget']==100
    prior = before['strength'][2]
    assert prior[29]=='OK' and prior[51]=='TimeOut' and 'нисходящей' in prior[34]
    assert all(v in ('',None) for v in [*prior[37:44],prior[50]])
    records = {}
    for mode in QA['MODES']:
        folder = root/(mode+'-16')
        saved = QA['read'](folder/'Readback.json')
        inputs = dict(geometry='CompositeRectangles',source_sha256=saved['source'].lower())
        records[mode] = QA['verify_one'](folder,inputs,mode,16,replay,archive.filename)
    a,full,complete = records['full']
    b,fast,result = records['peak']
    assert b['source'].lower()==after['source'].lower()
    assert a['curve'][:len(b['curve'])]==b['curve']
    np.testing.assert_array_equal(full[-1][:len(fast[-1])],fast[-1])
    np.testing.assert_array_equal(full[3],fast[3])
    np.testing.assert_array_equal(full[4],fast[4])
    assert (root/'full-16'/QA['FILES'][1]).read_bytes()==(root/'peak-16'/QA['FILES'][1]).read_bytes()
    c = result['criterion']
    test_invalid_support(b,(root/'peak-16'/QA['FILES'][2]).read_bytes().decode('utf-16'))
    assert c['reason']=='drop' and c['certified_drop_percent']>=5.
    assert result['peak']==after['strength'][2][37] and result['peak']>c['support_factor']
    assert complete['peak']>result['peak'] and complete['criterion']['reason']=='material'
    assert after['strength'][2][29]==after['strength'][2][51]=='OK'
    np.testing.assert_allclose(after['strength'][2][38:44],b['ultimate'],rtol=1.e-13,atol=1.e-10)
    for label,record in [('Baseline',before),('Support',after)]:
        build = QA['read'](root/label/'Build.json')
        assert build['Compiled'] and not build['ProductionChanged'] and build['WorkbookSHA256'].lower()==record['source'].lower()
        trace = (root/label/'TestQxTrace.txt').read_bytes().decode('cp1251').splitlines()
        estimates = {int(t[2]):(float(t[3]),float(t[4])) for t in (line.split('|') for line in trace) if t[1]=='estimate'}
        for i,load,error in [(result['steps'],result['peak'],c['peak_error']),(result['chart_steps'],c['end_lambda'],c['end_error'])]:
            np.testing.assert_allclose(estimates[i],(load,error),rtol=1.e-12,atol=1.e-12)
        if label=='Support':
            np.testing.assert_allclose(estimates[c['support_point']],(c['support_factor'],c['support_error']),rtol=1.e-12,atol=1.e-12)
    return dict(full=complete,peak=result,clean_seconds=test_clean_output(archive))


if __name__=='__main__':
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('--replay',action='store_true')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    with ZipFile(args.archive) as source:
        print(json.dumps(test_support(source,args.replay),indent=2,allow_nan=False))
