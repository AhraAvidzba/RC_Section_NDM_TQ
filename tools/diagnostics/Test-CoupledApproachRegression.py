"""ДЛЯ ТЕСТОВ. Сравнение выбора шага на одних входах до и после изменения продолжения."""

import argparse
from hashlib import sha256
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import Path as ZipPath, ZipFile, ZIP_DEFLATED

import numpy as np


CAMPAIGN = run_path(str(Path(__file__).with_name('Test-CoupledStandardCampaign.py')))
DRIVER = CAMPAIGN['DRIVER']
READ = CAMPAIGN['READ']
QA = CAMPAIGN['QA']
GRID = QA['FILES'][:2]


def series(folder, reference):
    """Фиксирует источник и исключает повтор одного режима под разными номерами попыток."""
    data = CAMPAIGN['plan'](folder,reference)
    assert data['source_sha256']==sha256(Path(data['source']).read_bytes()).hexdigest()
    assert data['modes']==list(CAMPAIGN['MODES'])
    records = READ(folder/'Latest.json')
    lookup = {(r['mask'],r['mode']):r for r in records}
    assert len(records)==len(lookup)
    return data,lookup


def inspect(folder, inputs, record):
    """Проверяет статус, фактические усилия и окончание ветви, включая повторную попытку."""
    mode,mask = record['mode'],record['mask']
    case = folder/record['folder']
    assert case.name==f"{mode}-{mask:02d}-{record['attempt']}"
    assert record['budget']==(240 if mode=='full' else 120)
    result = CAMPAIGN['case'](case,record,inputs,inputs['geometry'],mode,mask)
    raw = READ(case/'InputToResults.json')
    if record['confirmed']:
        result['field_sha256'] = sha256((case/GRID[0]).read_bytes()).hexdigest()
        result['material_sha256'] = sha256((case/GRID[1]).read_bytes()).hexdigest()
    return result,raw


def replay(folder,inputs,record):
    """Проверяет один успешный расчёт при отличии полей, даже если второй режим ещё открыт."""
    saved = QA['capture'](folder,inputs,record)
    mode,mask = record['mode'],record['mask']
    key = f'{mode}-{mask:02d}'
    with TemporaryDirectory() as work:
        archive = Path(work)/'Fields.zip'
        with ZipFile(archive,'x',ZIP_DEFLATED) as z:
            QA['write_record'](z,key+'/Readback.json',saved)
            for file in QA['FILES']:
                z.write(folder/record['folder']/file,key+'/'+file)
        with ZipFile(archive) as z:
            _,grid,result = QA['verify_one'](ZipPath(z)/key,inputs,mode,mask,True,z.filename)
    return grid,result


def compare(original,changed,review=False):
    """Отличает восстановленный путь от сохранения прежнего результата на контрольных путях."""
    driver = READ(original/'Inputs.json')['driver_sha256']
    a,before = series(original,driver)
    b,after = series(changed,driver)
    common = {k:a[k] for k in ('geometry','limits','max_lambda','points','modes','driver_sha256')}
    assert all(b[k]==v for k,v in common.items())
    assert set(b['masks'])<=set(a['masks'])
    assert set(after)=={(k,m) for k in b['masks'] for m in b['modes']}
    out = dict(inputs=common,before=a['source_sha256'],after=b['source_sha256'],cases={})
    for key in sorted(after):
        x,y = before[key],after[key]
        old,first = inspect(original,a,x)
        new,second = inspect(changed,b,y)
        assert x['path']==y['path']
        for field in ('loadsAtPoint','offset','geometryFixture','steelLimits','compressionLimit',
                      'dropPercent','searchSeconds','forcePointTarget','hoopSpacing','integrationMode'):
            assert first[field]==second[field],(key,field)
        row = dict(mask=key[0],mode=key[1],path=y['path'],before=old,after=new)
        if x['confirmed'] and y['confirmed']:
            row['identical'] = all(old[k]==new[k] for k in ('field_sha256','material_sha256','factor','criterion'))
            row['peak_change_percent'] = 100.*(new['factor']/old['factor']-1.)
            if review and not row['identical']:
                assert old['material_sha256']==new['material_sha256']
                lhs,old['review'] = replay(original,a,x)
                rhs,new['review'] = replay(changed,b,y)
                for i in (1,3,4):
                    np.testing.assert_array_equal(lhs[i],rhs[i])
                n = min(len(lhs[-1]),len(rhs[-1]))
                different = np.flatnonzero(np.any(lhs[-1][:n]!=rhs[-1][:n],axis=(1,2,3)))
                row['identical_prefix'] = int(different[0]) if len(different) else n
        out['cases'][f'{key[1]}-{key[0]:02d}']=row
        print(*key,old['status'],new['status'],row.get('identical','-'),flush=True)
    return out


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('original',type=Path)
    parser.add_argument('changed',type=Path)
    parser.add_argument('report',type=Path)
    parser.add_argument('--replay-changes',action='store_true')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    result = compare(args.original,args.changed,args.replay_changes)
    DRIVER['write_json'](args.report,result)
    raise SystemExit(int(any(r['after']['status']!='OK' or r.get('identical') is False
                             for r in result['cases'].values())))
