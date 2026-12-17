"""ДЛЯ ТЕСТОВ. Сверяет все состояния при перестановке проб и выделяет время между принятыми шагами."""

import argparse
import csv
from hashlib import sha256
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
CHECK = run_path(str(HERE/'Test-CoupledApproachRegression.py'))
READ = CHECK['READ']
ARCHIVE = HERE.parents[1]/'tests/fixtures/CoupledStandardForecast57_20261218.zip'


def attempts(source):
    """Различает попытки внешнего шага и принятые состояния, включая короткие пробы корректора."""
    data = np.asarray(list(csv.reader(source.read_text().splitlines())),dtype=float)
    assert data.shape[1]==13 and np.all(np.isfinite(data)) and np.all(np.diff(data[:,0])>=0.)
    accepted = data[data[:,2]==1.]
    np.testing.assert_array_equal(accepted[:,1],np.arange(21,47))
    np.testing.assert_array_equal(data[:,1],20+np.cumsum(data[:,2]))
    return dict(columns='elapsed_s index accepted predictor cut stage step lambda utilization material guess nominal previous'.split(),
                attempts=data.tolist(),between_37_and_38_s=float(accepted[17,0]-accepted[16,0]),
                accepted=len(accepted),rows=len(data))


def inspect(root):
    """Сверяет источники, критерии остановки и полные тензоры диагностических и обычных сборок."""
    driver = READ(root/'Rectangle/Inputs.json')['driver_sha256']
    with ZipFile(ARCHIVE) as archive:
        grid = sha256(archive.read('full-57/TestHollowGrid100.bin')).hexdigest()
        material = sha256(archive.read('full-57/TestHollowMaterial.bin')).hexdigest()
    output = dict(reference=sha256(ARCHIVE.read_bytes()).hexdigest(),cases={})
    for label,folder,modes,profile in (
        ('baseline','Rectangle',['full','peak'],False),
        ('cached','ApproachCache/Rectangle',['full','peak'],False),
        ('before','TraceForecast57/Remaining',['full'],True),
        ('trial','EarlierAffine/Remaining',['full','peak'],True),
        ('solver','EarlyForecast/Rectangle',['full','peak'],False),
    ):
        series = root/folder
        inputs = CHECK['CAMPAIGN']['plan'](series,driver)
        assert inputs['source_sha256']==sha256(Path(inputs['source']).read_bytes()).hexdigest()
        assert inputs['geometry']=='Rectangle' and inputs['points']==100 and inputs['max_lambda']==1024
        records = {r['mode']:r for r in READ(series/'Latest.json') if r['mask']==57}
        assert set(records)==set(modes)
        for mode,record in records.items():
            saved,raw = CHECK['inspect'](series,inputs,record)
            assert raw['loadsAtPoint']==[-100.,-8.,3.,1.,12.,-9.] and raw['offset']==[15.,-20.]
            assert raw['hoopSpacing']==37.5 and raw['mask']==57
            saved['source_sha256'] = inputs['source_sha256']
            if profile:
                saved['profile'] = attempts(series/record['folder']/'Attempts.csv')
            if saved['status']=='OK':
                assert saved['field_sha256']==grid and saved['material_sha256']==material
                assert saved['criterion']['reason']=='material' and saved['criterion']['strain_limit']==.0035
                assert saved['criterion']['point']==109 and saved['criterion']['station']==-1
            else:
                assert saved['status']=='TimeOut' and mode=='peak' and not profile
            output['cases'][label+'_'+mode] = saved
    before = output['cases']['before_full']['profile']
    after = output['cases']['trial_full']['profile']
    assert before['accepted']==after['accepted'] and before['rows']>after['rows']
    return output


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder',type=Path)
    parser.add_argument('report',type=Path)
    options = parser.parse_args()
    if not __debug__:
        parser.error('Для проверки требуется Python без отключения assert.')
    result = inspect(options.folder)
    CHECK['DRIVER']['write_json'](options.report,result)
    for key,case in result['cases'].items():
        print(key,case['status'],case.get('seconds'),case.get('factor'))
    raise SystemExit(int(result['cases']['solver_peak']['status']!='OK'))
