"""ДЛЯ ТЕСТОВ. Сверка быстрого поиска, двух контрольных геометрий и причин неподтверждённого спада."""

from io import BytesIO
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


SIGN = run_path(str(Path(__file__).with_name('Test-CoupledASDAdjointSignPlanes.py')))
EXT, SENS, BAND, read = (SIGN[k] for k in ('EXT', 'SENS', 'BAND', 'read'))
PILOT = 'PointedDualE20261219'
CASES = (
    ('Peak59', 'peak-59-1', 'PointedSection', 59, 'Singles/PointedSection/full/Tplus'),
    ('CirclePeak49', 'peak-49-1', 'Circle', 49, 'Singles/Circle/full/Tplus'),
    ('HollowFull18', 'full-18-1', 'HollowRectangle', 18, 'Reference'),
)


def verify_material(case, reference, audit):
    """Повторяет сохранённые поля по неизменным операторам и принятой истории материалов."""
    test = audit['TEST']
    vector = audit['PAIR']['VECTOR']
    geometry_check = test['AUDIT']['SINGLES']['test_geometry']
    assert geometry_check(read(case/'GeometryReadback.json')) == geometry_check(read(reference/'GeometryReadback.json'))
    _, sec, law, dense, offset, direction, states = vector['prepare'](case, reference)
    data = []
    for fraction, factor, *coords in states:
        field = np.array(coords)
        strain = sec.b @ field
        stress = law.material.response(strain).copy()
        assert np.max(abs(stress-dense.response(strain))) < 1.e-6
        balance = test['AUDIT']['residual'](sec, audit['OPS'], field, fraction*offset + factor*direction, stress)
        steel = law.material.steel_criteria()
        use = float(dense.raw_compression.max()/dense.limit)
        assert max(*balance.values(), *steel.values(), use) <= 1.
        data.append((use, steel, balance))
        law.material.response(strain, accept=True)
        dense.response(strain, accept=True)
    return states, data


def cycle(root, label, name, geometry, mask, reference, audit):
    """Проверяет статус Excel и восстанавливает материал и равновесие на всех сохранённых полях."""
    key = f'{PILOT}/{label}/{name}'
    case = root / key
    raw = read(case/'InputToResults.json')
    result, = read(case.parent/'Latest.json')
    settings = read(case/'SavedValues.json')
    limit = 240 if name.startswith('full-') else 120
    assert settings['values']['Capacity.CoupledRelativeTolerancePercent'] == ['2', '%']
    assert raw['searchSeconds'] == result['budget'] == limit and raw['mask'] == mask
    assert raw['geometryFixture'] == result['geometry'] == geometry
    assert raw['actualForcePointCount'] == 100 and not settings['adjoint']
    pilot = case.parents[1]
    build = read(pilot/'docs/regression/CodeUpdate.json')
    assert raw['source'].lower() == build['WorkbookSHA256'].lower() and build['Compiled'] and not build['ProductionChanged']
    states, data = verify_material(case, root / reference, audit)
    blob = BytesIO()
    with ZipFile(blob, 'w') as archive:
        for xml in (case/'xl/charts').glob('chart*.xml'):
            archive.write(xml, xml.relative_to(case).as_posix())
    chart, curve = BAND['EVENT']['CHART'](blob)
    assert chart == 'Нагружение'
    maximum = max(v for _, v in curve)
    np.testing.assert_allclose(np.array(curve)[:len(states), 1], states[:, 1], rtol=0., atol=1.e-10)
    check = dict(shape=geometry, mask=mask, mode=result['mode'], data=result, curve=curve,
                 source=raw['source'].lower(), efforts=result['efforts'], maximum=maximum)
    BAND['verify_worksheet'](root, key, check)
    print(label, 'поля',len(states),'график',len(curve),'максимум',maximum, 'последнее поле',states[-1,1])
    if result['status'] == 'TimeOut':
        lower = float(settings['values']['Coupled.Capacity.LowerLambda'][1])
        assert abs(lower-maximum) < 1.e-10 and not result['confirmed'] and result['factor'] is None
        if label == 'Peak59':
            assert len(states) == len(curve) == 47 and abs(states[-1, 1]-84.3507995737361) < 1.e-10
            assert 'на нисходящей ветви' in result['reason']
        else:
            assert len(states) == 60 and len(curve) == 61
            compare_circle(states, case)
        SIGN['verify_linear'](case)
    else:
        assert label == 'HollowFull18' and len(states) == len(curve) == 51 and result['confirmed']
        assert abs(result['factor']-65.04547256115832) < 1.e-10 and 0. < result['seconds'] <= limit
        with ZipFile('tests/fixtures/CoupledStandardHollowMaterialBridge20261218.zip') as archive:
            previous = json.loads(archive.read('Excel/full-18-1/InputToResults.json'))
        np.testing.assert_array_equal(raw['strength'][2][37:44], previous['strength'][2][37:44])
        assert abs(data[-1][1]['hoop']-.995) < 1.e-9
        report = (case/'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
        assert 'Пик ветви; предел растяжения хомута.' in report
    return states, curve, data


def compare_circle(states, case):
    """Локализует расхождение раньше первого вызова экспериментального корректора."""
    path = Path('tests/fixtures/CoupledStandardCircle49PeakSupport_20261218.zip')
    with ZipFile(path) as archive:
        previous = archive.read('TestAcceptedBranch.bin')
    n, size = np.frombuffer(previous, dtype='<i4', count=2)
    comparison = np.frombuffer(previous, dtype='<f8', offset=8).reshape(n, size+2)
    np.testing.assert_array_equal(states[:41], comparison[:41])
    assert abs(comparison[41, 1]-166.73983143) < 1.e-7 and abs(states[41, 1]-167.56360573) < 1.e-7
    cone = np.loadtxt(case/'TestNativeCone.tsv', delimiter='\t', encoding='cp1251', usecols=(0, 1, 3, 8))
    assert cone[0, 0] == 42 and abs(cone[0, 1]-states[41, 1]) < 1.e-10


def audit_drop(root, engine, expected):
    """Сравнивает порог спада с достижимыми границами на принятой истории полного поиска."""
    api = engine['A']
    case = root/PILOT/'Cases/full-59-1'
    fields = EXT['OLD']['ORDER']['fields'](case)
    np.testing.assert_array_equal(fields[:len(expected)], expected)
    top = fields[:, 1].max()
    assert abs(100*(1-expected[-1, 1]/top)-1.717512) < .001
    inputs = api['make'](case, root/SIGN['REF'], 37)
    low = 0.
    upper = []
    for index, state in enumerate(fields[37:52], 38):
        row = dict(factor=state[1], field=state[2:], accepted=True)
        a,b = [engine['C']['assess'](inputs, row, phase)['error'] for phase in ('previous','incoming')]
        uncertainty = min(a,b)
        if index <= 44:
            low = max(low, state[1]-uncertainty)
        if index >= 47:
            upper.append(state[1]+uncertainty)
        if index == 52:
            # Пробуем тот же входящий шаг и историю без принятия скорректированного поля.
            m = engine['T']['model'](inputs)
            seed = m.coordinates(state[2:], state[1])
            width = api['inspect'](m, seed)['length']
            candidate, trace = SENS['refine'](m, engine, seed, width, True, True, 60)
            balanced = api['inspect'](m, candidate)
            assert max(*balanced['equilibrium'].values(), balanced['longitudinal'], balanced['hoop'], balanced['concrete']) <= 1.
            bound = balanced['factor'] * (1.+trace[-1][4])
            assert 103.08 < bound < 103.10 and bound > .95*low
            print('Поправка 52', balanced['factor'], 'верхняя оценка',bound,'порог спада',.95*low)
        inputs = api['commit'](inputs, row)
    assert abs(low-83.695809) < .000001 and min(upper) > .95*low
    assert fields[47, 1] < .95*top < fields[46, 1]


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = SENS['load'](root)
        for name in ('CoupledStandardAdjointSigns20261219.zip', 'CoupledStandardAdjointControls20261219.zip'):
            BAND['EVENT']['load_evidence'](root, name)
        with ZipFile('tests/fixtures/CoupledStandardHollowMask21Output20261218.zip') as archive:
            for part in ('TestHollowGrid100.bin','TestHollowEquations.bin','TestHollowMaterial.bin','GeometryReadback.json'):
                target = root/'Reference'/part
                target.parent.mkdir(exist_ok=True)
                target.write_bytes(archive.read('Reference/'+part))
        audit = run_path(str(root/'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        for label, name, geometry, mask, reference in CASES:
            states, *_ = cycle(root, label, name, geometry, mask, reference, audit)
            if label == 'Peak59':
                audit_drop(root, engine, states)


if __name__ == '__main__':
    main()
