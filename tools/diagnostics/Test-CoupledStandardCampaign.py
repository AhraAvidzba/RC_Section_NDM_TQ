"""ДЛЯ ТЕСТОВ. Сводка путей и одиночных расчётов всех контрольных геометрий."""

import argparse
from collections import Counter
from hashlib import sha256
from math import isclose
from pathlib import Path
from runpy import run_path


SINGLES = run_path(str(Path(__file__).with_name('Run-CoupledRecipeSingles.py')))
DRIVER = SINGLES['MATRIX']
QA = SINGLES['SINGLE']['MATRIX']
READ = QA['read']
SHAPES = DRIVER['GEOMETRIES']
MODES = QA['MODES']
CHECK = QA['QA']['CHECK']


def plan(folder, expected_driver):
    """Сверяет закреплённый сценарий в каталоге прогона и заданные пределы."""
    data = READ(folder/'Inputs.json')
    assert data['points']==100 and data['limits']==DRIVER['STANDARD_LIMITS']
    assert data['driver_sha256']==expected_driver==sha256((folder/DRIVER['DRIVER'].name).read_bytes()).hexdigest()
    return data


def case(folder, record, inputs, name, mode, mask, *, load=None):
    """Не допускает выдачи ранней остановки за результат, проверяет повторно прочитанные компоненты пути."""
    assert READ(folder.with_suffix('.json'))==record
    if load is not None:
        record=SINGLES['SINGLE']['review_saved_single'](folder,record,inputs)
    result = dict(status=record['status'],attempt=record.get('attempt',1))
    if 'initial_status' in record:
        result.update(initial_status=record['initial_status'],initial_error=record['error'],
                      workbook_sha256=record['workbook_sha256'])
    if result['status']=='HarnessError':
        assert not record['confirmed']
        result['error']=record.get('error')
        return result
    raw = READ(folder/'InputToResults.json')
    DRIVER['check_limits'](raw,inputs['limits'])
    assert raw['source'].lower()==inputs['source_sha256']
    assert raw['geometryFixture']==record['geometry']==name
    assert raw['forcePointTarget']==100 and raw['integrationMode']=='User' and raw['hoopSpacing']==37.5
    assert raw['mask']==mask==record['mask'] and raw['full']==(mode=='full')
    assert raw['searchSeconds']==record['budget']==(240 if mode=='full' else 120)
    assert raw['dropPercent']==(None if mode=='full' else 5.)
    if load is None:
        loads = [-100.,-8.,3.,1.,12.,-9.]
        assert raw['offset']==[15.,-20.]
    else:
        loads = [load if mask==1<<i else 0. for i in range(6)]
        assert raw['loads']==loads and raw['offset']==[0.,0.]
    assert raw['loadsAtPoint']==loads
    row = raw['strength'][2]
    assert row[29]==raw['directStatus']=='OK' and row[51]==record['status']
    assert row[34]==record['reason'] and record['confirmed']==(row[51]=='OK')
    result['points']=raw['actualForcePointCount']
    if record['confirmed']:
        assert record['return_code']==0 and row[37]==row[50]==record['factor'] and row[37]>0
        assert row[36] in ('CoupledContinuation','CoupledDeformationControl')
        assert 0<record['seconds']<=record['budget']
        for i,value in enumerate(loads):
            expected = value*(row[37] if mask&(1<<i) else 1.)
            assert abs(row[38+i]-expected)<=1.e-9
        report = (folder/'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
        independent_retry = 'Независимый уточняющий повтор ASD с нулевой историей:' in report
        curve,design,peak = CHECK['test_read_chart'](folder/'Route.xlsm', independent_retry=independent_retry)
        assert design[1]==1. and peak in curve
        assert peak[1]==max(y for _,y in curve) and isclose(peak[1],row[37],rel_tol=1.e-13)
        criterion = CHECK['test_termination'](dict(reason=row[34],mode=mode,compressionLimit=raw['compressionLimit']),
                                               report,curve,peak[1])
        if load is not None:
            assert record['criterion']==criterion
        if criterion['reason']=='material':
            assert criterion['strain_limit']=={1:.025,2:.0035}[criterion['limit_kind']]
            assert .99<=criterion['utilization']<=1.
        else:
            assert mode=='peak' and criterion['reason']=='drop' and criterion['certified_drop_percent']>=5.
        result.update(factor=row[37],seconds=record['seconds'],criterion=criterion)
    else:
        assert row[51] in ('NumFail','TimeOut') and all(v in ('',None) for v in [*row[37:44],row[50]])
        result['reason']=row[34]
    return result


def path_case(series, record, inputs, shape, mode, mask):
    """Сохраняет последний проверяемый расчёт при сбое сбора данных в повторе."""
    def checked(candidate, attempt):
        assert candidate['attempt']==attempt
        assert candidate['folder']==f'{mode}-{mask:02d}-{attempt}'
        assert (candidate['geometry'],candidate['mode'],candidate['mask'])==(shape,mode,mask)
        return case(series/candidate['folder'],candidate,inputs,shape,mode,mask)

    latest = checked(record,record['attempt'])
    if latest['status']=='HarnessError':
        for attempt in range(record['attempt']-1,0,-1):
            sidecar = series/f'{mode}-{mask:02d}-{attempt}.json'
            if not sidecar.is_file():
                continue
            previous = checked(READ(sidecar),attempt)
            if previous['status']!='HarnessError':
                previous['interrupted_retry'] = latest
                return previous
    return latest


def inspect(root, equivalent_drivers=()):
    """Сверяет результаты очередей и отличает незавершённый повтор от численной остановки."""
    SINGLES['check_registry']()
    singles = root/'Singles'
    driver = READ(singles/'Inputs.json')['driver_sha256']
    single_inputs = plan(singles,driver)
    queue = single_inputs['queue']
    components = SINGLES['SINGLE']['COMPONENTS']
    queued_shapes = tuple(dict.fromkeys(test['geometry'] for test in queue))
    # Серия с частью геометрий оставляет остальные расчёты в числе ожидаемых.
    assert queued_shapes and set(queued_shapes) <= set(SHAPES)
    assert queue == list(SINGLES['cases'](queued_shapes, MODES, components))
    all_masks = tuple(range(1, 1 << len(components)))
    singles_per_mode = len(components) * len(SINGLES['SINGLE']['SIGNS'])
    signed = READ(singles/'Latest.json') if (singles/'Latest.json').exists() else []
    assert len(signed)<=len(queue)
    matrix_source = None
    summary = dict(limits=single_inputs['limits'],driver_sha256=driver,
                   singles_sha256=single_inputs['source_sha256'],planned=0,processed=0,confirmed=0,shapes={})
    for shape in SHAPES:
        series = root/shape
        matrix = {}
        if (series/'Inputs.json').exists():
            series_driver = READ(series/'Inputs.json')['driver_sha256']
            assert series_driver == driver or series_driver in equivalent_drivers
            inputs = plan(series,series_driver)
            if series_driver != driver:
                summary.setdefault('equivalent_path_driver_sha256', {})[shape] = series_driver
            assert inputs['geometry']==shape and inputs['modes']==list(MODES)
            assert tuple(sorted(inputs['masks'])) == all_masks and inputs['max_lambda']==1024
            matrix_source = matrix_source or inputs['source_sha256']
            assert matrix_source==inputs['source_sha256']
            if (series/'Latest.json').exists():
                for r in READ(series/'Latest.json'):
                    key = r['mode'],r['mask']
                    assert key[0] in MODES and key[1] in inputs['masks'] and key not in matrix
                    matrix[key]=path_case(series,r,inputs,shape,*key)
        details = {}
        for mode in MODES:
            singles_rows = {}
            for record,test in zip(signed,queue):
                if test['mode']!=mode or test['geometry']!=shape:
                    continue
                assert all(record[k]==v for k,v in test.items())
                label=test['component']+test['sign']
                singles_rows[label]=case(singles/shape/mode/label,record,single_inputs,shape,mode,test['mask'],load=test['load'])
            masks = {str(mask):matrix[mode,mask] for mask in all_masks if (mode,mask) in matrix}
            for category,items,total in [('paths',masks,len(all_masks)),('single',singles_rows,singles_per_mode)]:
                counts=Counter(r['status'] for r in items.values())
                details[category+'_'+mode]=dict(planned=total,processed=len(items),pending=total-len(items),
                                              confirmed=counts['OK'],counts=dict(counts),cases=items)
                summary['planned']+=total
                summary['processed']+=len(items)
                summary['confirmed']+=counts['OK']
        summary['shapes'][shape]=details
    assert summary['planned'] == len(SHAPES) * len(MODES) * (len(all_masks) + singles_per_mode)
    summary.update(matrix_sha256=matrix_source,pending=summary['planned']-summary['processed'],
                   unresolved=summary['processed']-summary['confirmed'])
    return summary


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('root',type=Path)
    parser.add_argument('report',type=Path)
    parser.add_argument('--equivalent-driver',action='append',default=[],metavar='SHA256',
                        help='Допустить отдельно проверенную эквивалентную версию сценария для путей.')
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    args = parser.parse_args()
    report=inspect(args.root,args.equivalent_driver)
    DRIVER['write_json'](args.report,report)
    for shape,groups in report['shapes'].items():
        print(shape,*(f"{key} {g['confirmed']}/{g['processed']}" for key,g in groups.items()))
    print({k:report[k] for k in ('planned','processed','confirmed','unresolved','pending')})
    raise SystemExit(int(report['confirmed']!=report['planned']))
