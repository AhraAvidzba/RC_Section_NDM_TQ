"""ДЛЯ ТЕСТОВ. Сверяет уточнение равновесия без следующего шага по деформации."""

import argparse
from hashlib import sha256
import math
from pathlib import Path
import re
from runpy import run_path
from zipfile import ZIP_DEFLATED, ZipFile, Path as ZipPath

import numpy as np


QA = run_path(str(Path(__file__).with_name('Test-CoupledRecipeMatrix.py')))
CASES = ('peak-14','full-14','full-40','peak-40','full-01','peak-08','full-63')
FIXED = CASES[:3]
NUMBER = r'([0-9.,Ee+\-]+)'
ESTIMATE = re.compile('До уточнения ошибка lambda '+NUMBER+', после уточнения невязка, МПа '+NUMBER+
                      ', оценка по невязке '+NUMBER+', остаток до предела '+NUMBER+r'\.(?: |$)')


def test_capture(folder, mode, mask, build):
    """Проверяет входы, график, флаги, сообщения и равновесие по фактической книге Excel."""
    raw = QA['read'](folder/'InputToResults.json')
    row = raw['strength'][2]
    assert raw['source'].lower()==build['WorkbookSHA256'].lower()
    assert raw['batch'][0][5:7]==['OK','OK'] and row[37]==row[50]
    assert raw['compressionLimit']==.001 and raw['hoopSpacing']==37.5 and raw['maxLambda']==1024.
    saved = QA['QA']['read_book'](folder,'CompositeRectangles',route=('Rectangles',mask),mode=mode)
    assert len(saved['points'])==100
    saved.update(key='Rectangles',geometry='CompositeRectangles',mode=mode,attempt=1,comment=raw['batch'][0][2],
                 axial=row[44:48],cells=QA['concrete_cells'](folder/'Route.xlsm'))
    return saved


def test_pack(destination, clean, balance, pilot, diagnostic):
    """Сохраняет результаты сборки и контрольные состояния без самих книг."""
    build = QA['read'](clean/'Private/docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged']
    assert sha256((clean/'Private/docs/regression/Test.xlsm').read_bytes()).hexdigest()==build['WorkbookSHA256'].lower()
    with ZipFile(destination,'x',compression=ZIP_DEFLATED,compresslevel=5) as z:
        QA['write_record'](z,'Build.json',build)
        for module in build['Modules']:
            source = (clean/'Private/src'/(module+'.cls')).read_bytes()
            assert source==Path('src/Solver',module+'.cls').read_bytes()
            z.writestr('Sources/'+module+'.cls',source)
        for name in CASES:
            mode,number = name.split('-')
            mask = int(number)
            current = clean/name
            saved = test_capture(current,mode,mask,build)
            QA['write_record'](z,name+'/Readback.json',saved)
            for filename in (*QA['FILES'],'InputToResults.json'):
                z.write(current/filename,name+'/'+filename)
            series = pilot if mask in (8,63) else balance
            base = series/(name+'-1')
            z.write(base/'InputToResults.json','Before/'+name+'/InputToResults.json')
            if name in FIXED:
                experiment = diagnostic/('TQy' if mask==40 else 'MxMyT')
                z.write(experiment/'TestStepTrace.txt',name+'/Trace.txt')
                for filename in QA['FILES'][:2]:
                    assert (experiment/filename).read_bytes()==(current/filename).read_bytes()
            else:
                record = QA['capture'](series,QA['read'](series/'Inputs.json'),QA['read'](series/(name+'-1.json')))
                for filename in QA['FILES'][:2]:
                    assert (base/filename).read_bytes()==(current/filename).read_bytes()
                QA['write_record'](z,'Before/'+name+'/Readback.json',record)


def test_correction(folder, report, saved, grid):
    """Сопоставляет допуски, остатки и фактическую смену поля с независимым диагностическим запуском."""
    criterion = saved['criterion']
    assert criterion['reason']=='material' and criterion['limit_kind']==2
    assert .99<=criterion['utilization']<=1. and criterion['strain_limit']==.001
    assert saved['peak']==saved['curve'][-1] and len(grid[-1])==len(saved['curve'])
    match, = ESTIMATE.findall(report)
    before,residual,measured,remainder = (float(x.replace(',','.')) for x in match)
    assert 0.<=residual<1.e-4 and measured>0. and remainder>=0.
    error = measured+remainder
    assert math.isclose(error,criterion['lambda_error'],rel_tol=1.e-10)
    assert error<=.02*saved['peak'][1]<before
    trace = [s.split('|') for s in (folder/'Trace.txt').read_bytes().decode('cp1251').splitlines()]
    prior,trial,final,accepted = trace[-4:]
    assert [r[1] for r in trace[-4:]]==['accept','refine','measured','accept']
    assert int(prior[2])+1==int(trial[2])==int(final[2])==int(accepted[2])==len(saved['curve'])
    assert accepted[-1]=='True' and int(accepted[11])==criterion['point'] and int(accepted[12])==criterion['station']
    assert np.isclose(float(trial[4])+float(trial[5]),before) and 0.<float(trial[7])<1.
    assert abs(float(trial[3])-float(final[3]))<float(trial[6])
    assert 0.<=float(final[7])<float(trial[8])
    np.testing.assert_allclose([float(t) for t in final[3:8]],
        [saved['peak'][1],measured,remainder,criterion['utilization'],residual/1.e-4],rtol=1.e-10)
    return dict(initial_error=before,residual_mpa=residual,measured=measured,remainder=remainder)


def test_rollback(archive):
    """Сравнивает принятые тензоры до и после искусственного отказа на контрольном шаге."""
    root = ZipPath(archive)
    trace = [s.split('|') for s in (root/'Rollback'/'TestStepTrace.txt').read_bytes().decode('cp1251').splitlines()]
    attempt, = [i for i,t in enumerate(trace) if t[1]=='rollback']
    failed,restored,accepted,last = trace[attempt:attempt+4]
    assert restored[1]=='restored' and restored[-1]=='True' and failed[5]==restored[4]
    assert failed[3]==restored[3]==accepted[3] and failed[3]!=failed[4]
    assert accepted[1]==last[1]=='accept' and accepted[-1]=='False' and last[-1]=='True'
    n = int(failed[2])
    assert n==int(accepted[2])==int(restored[2])==int(last[2])-1
    fields = []
    for label in ('Before','Rollback'):
        folder = root/label
        build = QA['read'](folder/'Build.json')
        assert build['Compiled'] and not build['ProductionChanged']
        data = QA['read'](folder/'Readback.json')
        assert data['source'].lower()==build['WorkbookSHA256'].lower() and data['mask']==14
        assert data['criterion']['reason']=='material'
        grid = QA['SHIFT']['READ']['read_grid'](folder/QA['FILES'][0])
        QA['check_axial'](grid,data)
        fields.append((data,grid))
    (before,a),(after,b) = fields
    assert before['curve'][:n]==after['curve'][:n] and len(b[-1])==n+1
    assert math.isclose(after['curve'][n-1][1],float(failed[3]),rel_tol=1.e-12)
    np.testing.assert_array_equal(a[-1][:n],b[-1][:n])
    return n


def test_verify(archive,replay):
    """Проверяет прежние TimeOut, равновесия, общую ветвь на обоих режимах и контрольные нагрузки."""
    root = ZipPath(archive)
    build = QA['read'](root/'Build.json')
    assert build['Compiled'] and not build['ProductionChanged']
    assert set(build['Modules'])=={'CCoupledFieldContinuation','CCoupledFieldPeakSearch'}
    inputs = dict(geometry='CompositeRectangles',source_sha256=build['WorkbookSHA256'].lower())
    records,results = {},{}
    for name in CASES:
        folder = root/name
        mode,number = name.split('-')
        saved,grid,result = QA['verify_one'](folder,inputs,mode,int(number),replay,archive.filename)
        raw,base = [QA['read'](p/'InputToResults.json') for p in (folder,root/'Before'/name)]
        for key in ('geometryFixture','compressionLimit','hoopSpacing','full','dropPercent','mask','loadsAtPoint',
                    'offset','maxLambda','searchSeconds','forcePointTarget','actualForcePointCount','integrationMode'):
            assert raw[key]==base[key],(name,key)
        current,old = raw['strength'][2],base['strength'][2]
        assert current[29]==current[51]==old[29]=='OK'
        assert current[37]==current[50]==result['peak']
        np.testing.assert_allclose(current[38:44],saved['ultimate'],rtol=1.e-12,atol=1.e-9)
        report = (folder/QA['FILES'][2]).read_bytes().decode('utf-16')
        if name in FIXED:
            assert old[51]=='TimeOut' and all(v in ('',None) for v in [*old[37:44],old[50]])
            assert 'предел деформации бетона при сжатии' in saved['comment']
            result.update(test_correction(folder,report,saved,grid))
        else:
            prior = QA['read'](root/'Before'/name/'Readback.json')
            assert old[51]=='OK' and not ESTIMATE.search(report)
            for key in ('curve','peak','ultimate','criterion','axial','comment','points','bars','equilibrium'):
                assert prior[key]==saved[key],(name,key)
        records[name] = saved,grid
        results[name] = result
    for mask in ('14','40'):
        full,a = records['full-'+mask]
        peak,b = records['peak-'+mask]
        assert full['curve'][:len(peak['curve'])]==peak['curve']
        np.testing.assert_array_equal(a[-1][:len(b[-1])],b[-1])
    return results


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('--pack',type=Path,nargs=4,metavar=('CLEAN','BALANCE','PILOT','TRACE'))
    parser.add_argument('--replay',action='store_true')
    parser.add_argument('--rollback',type=Path)
    args = parser.parse_args()
    if not __debug__:
        parser.error('Нужны включённые проверки assert.')
    if args.pack:
        test_pack(args.archive,*args.pack)
    if args.rollback:
        with ZipFile(args.rollback) as z:
            print('Rollback',test_rollback(z))
    with ZipFile(args.archive) as z:
        for name,result in test_verify(z,args.replay).items():
            print(name,result['peak'],result['seconds'],result['steps'],result.get('max_balance_ratio'),
                  result.get('difference_mpa'),result.get('residual_mpa'))
