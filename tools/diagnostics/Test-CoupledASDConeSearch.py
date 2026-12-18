"""ДЛЯ ТЕСТОВ. Сверяет независимое продолжение ASD с поэтапной приёмкой полей в Excel."""

import argparse
import json
from pathlib import Path
import re
from runpy import run_path
import struct
from tempfile import TemporaryDirectory

import numpy as np


TURN = run_path(str(Path(__file__).with_name('Test-CoupledFieldTurn.py')))
ORDER, BAND, read = TURN['ORDER'], TURN['BAND'], TURN['read']
EXCEL = 'PointedConeReplay20261218/Cases/full-59-1'
DEMAND = 'PointedConeDemand20261218/Cases/full-59-1'
SEARCH = 'Pointed59WallRepeat_20261218.json'


def verify_fields(root, checks, rows, record, experiment=EXCEL):
    """Проверяет каждое принятие, отдельно от совпадения максимума и чисел графика."""
    folder = root / experiment
    accepted = ORDER['fields'](folder)
    source = ORDER['fields'](root / ORDER['GUARD'])
    variant = 'Demand' if experiment == DEMAND else ''
    forecast = (checks / f'Order/Pointed59Wall{variant}Forecast_20261218.bin').read_bytes()
    start, count, size = struct.unpack_from('<iii', forecast)
    assert (start, count, size) == (42, 145 if variant else 115, 60)
    values = np.frombuffer(forecast, dtype='<f8', offset=12).reshape(count-start, size+2)
    assert accepted.shape == (count, size+2)
    assert accepted[:start].tobytes() == source[:start].tobytes()
    assert values.tobytes() == np.array([[t['factor'], t['width'], *t['field']] for t in rows], dtype='<f8').tobytes()
    assert np.all(accepted[start:, 0] == 1.)
    np.testing.assert_array_equal(accepted[start:, 1], values[:, 0])
    np.testing.assert_array_equal(accepted[start:, 2:], values[:, 2:])
    # В книге допускается только фактический критерий. Последнее состояние отличается от возвращаемого пика.
    trace = np.loadtxt(folder / 'TestVerifiedSteps.tsv')
    assert trace.shape == (count-start, 10)
    np.testing.assert_array_equal(trace[:, 0], np.arange(start+1, count+1))
    np.testing.assert_allclose(trace[:, 1], values[:, 0], rtol=0., atol=1.e-10)
    np.testing.assert_allclose(trace[:, 2], [r['concrete'] for r in rows], rtol=0., atol=1.e-8)
    np.testing.assert_array_equal(trace[:, 3:6], [[(r['point']-1) % 167+1, (r['point']-1)//167-1, 2] for r in rows])
    assert np.all(trace[:-1, 8] == 0.) and trace[-1, 8] == -1.
    assert np.all(np.diff(trace[:, 9]) >= 0.)
    assert np.argmax(accepted[:, 1]) + 1 == 45 and len(record['curve']) == count
    np.testing.assert_allclose(accepted[:, 1], [t[1] for t in record['curve']], rtol=0., atol=1.e-10)
    assert record['data']['factor'] == record['maximum'] == accepted[44, 1]
    assert record['end'] == accepted[-1, 1] < record['maximum']
    assert record['data']['criterion']['reason'] == 'material'
    assert record['data']['criterion']['strain_limit'] == .0035
    assert record['data']['criterion']['point'] == (155 if variant else 154)
    assert record['data']['criterion']['station'] == 1
    assert record['data']['criterion']['limit_kind'] == 2
    print('Excel, состояний', len(accepted), 'максимум и последнее λ', record['maximum'], record['end'])
    return trace


def verify_mechanics(root, checks, rows, case, ref, trace, experiment=EXCEL):
    """Повторяет историю с OpenSees, включая ветвь после пика и две оценки чувствительности."""
    engine = run_path(str(checks / 'Test-ASDConeAdjoint20261218.py'))
    api, model_of = engine['A'], engine['T']['model']
    inputs = api['make'](case, ref, 42)
    folder = root / experiment
    report = (folder / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Пик ветви; предел деформации бетона при сжатии.' in report
    estimate = re.findall(r'Оценка погрешности множителя: ([0-9.]+)', report)
    assert len(estimate) == 1
    maximum = max(r['factor'] for r in rows)
    # Берём исходные реакции, не перераспределяя остатки между слабыми уравнениями.
    for i, row in enumerate(rows, 43):
        assert row['number'] == i
        assert row['protected'] == (i >= 47)
        model, x, state = TURN['verify_field'](api, inputs, row)
        assert state['point'] == row['point']
        assert state['cosine'] >= .5 and state['length'] <= 2. * row['width']
        assert state['length']*state['cosine'] >= .5 * row['width']
        assert max(*state['equilibrium'].values(), state['longitudinal'], state['hoop']) <= 1.
        assert state['gap'] < 1.e-6
        if i == 45:
            bound = engine['C']['assess'](inputs, row, 'previous')
            assert abs(float(estimate[0]) - bound['error']) < 1.e-3
            assert .29 < bound['ratio'] < .30 and maximum - bound['error'] > 1.
            print('Оценка чувствительности в максимуме', bound['ratio'])
        if i < 42 + len(rows):
            assert state['concrete'] < .99
            assert model.phase_value(x, row['selected']-1) >= row['aim']-1.e-4
        else:
            assert .99 <= state['concrete'] <= 1.
            # Повторный расчёт по всем уравнениям. Цель фиксируется на проверяемом поле.
            bound = engine['assess'](model_of(inputs), x, row['point']-1)
            assert bound['ratio'] <= .02
            np.testing.assert_allclose([bound['error'], bound['remainder']], trace[-1, 6:8], atol=1.e-6, rtol=0.)
            print('Сжатие', state['concrete']*.0035, 'оценка последнего шага', bound['ratio'])
        inputs = api['commit'](inputs, row)
    assert len(inputs[-1]) == 42 + len(rows)
    np.testing.assert_array_equal(inputs[-1], ORDER['fields'](folder))


def verify_neighbors(checks, case, ref):
    """Проверяет, что малой невязки и близости к предельной деформации по отдельности недостаточно."""
    nearby = run_path(str(checks / 'Test-ASDConeNeighborhood20261218.py'))['inspect'](case, ref)
    stored = read(checks / 'Pointed59WallNear_20261218.json')
    assert nearby['preceding'] == 114 and len(nearby['probes']) == 17
    for new, old in zip(nearby['probes'], stored['probes'], strict=True):
        assert new['accepted'] == old['accepted'] and new['part'] == old['part']
        assert abs(new['bound']['ratio'] - old['bound']['ratio']) < 1.e-6
    probe = {r['part']: r for r in nearby['probes']}
    assert .99 <= probe[0.]['concrete'] < 1. and max(probe[0.]['equilibrium'].values()) < 1.
    assert .071 < probe[0.]['bound']['ratio'] < .072 and not probe[0.]['accepted']
    assert all(probe[k]['accepted'] for k in (.98, .99, 1., 1.0001))
    assert not probe[1.001]['accepted'] and max(probe[1.001]['equilibrium'].values()) < 1.
    print('Соседние поля, прошло', sum(r['accepted'] for r in probe.values()), 'из', len(probe))


def time_breakdown(record, initial_use):
    """Каждая попытка входит в одну категорию. Перекрытия численно не вычитаются."""
    bins = {name: [] for name in ('accepted', 'rejected', 'terminal', 'correction')}
    level = initial_use
    plateau = []
    flat_forecast = []
    for row in record['probes']:
        if 'steps' in row:
            key = 'correction'
        elif 'bound' in row:
            key = 'terminal'
        elif row['accepted']:
            key = 'accepted'
        else:
            key = 'rejected'
            if max(row['equilibrium'].values()) <= 1. and row['concrete'] <= level + 1.e-7:
                plateau.append(row['seconds'])
                if row['aim'] <= level + 1.e-7:
                    flat_forecast.append(row['seconds'])
        if row['accepted']:
            level = row['concrete']
        bins[key].append(row['seconds'])
    cost = sum(sum(values) for values in bins.values())
    overhead = record['total'] - record['setup'] - cost
    assert overhead >= 0.
    print(record['reason'], 'всего', round(record['total'], 3), 'с',
          {key: (len(values), round(sum(values), 3)) for key, values in bins.items()},
          'без роста при равновесии', len(plateau), round(sum(plateau), 3))
    return bins, plateau, flat_forecast


def compare_cost(checks, search):
    """Выделяет стоимость отказов от уравновешенных полей и одного уточнения конечной точки."""
    isolated = read(checks / 'Pointed59WallIsolated_20261218.json')
    plateau = read(checks / 'Pointed59WallPlateau_20261218.json')
    assert isolated['reason'] == search['reason'] == 'material'
    for left, right in zip(search['probes'], isolated['probes'], strict=True):
        assert left['accepted'] == right['accepted']
        assert left['factor'] == right['factor'] and left['field'] == right['field']
    for data in (search, isolated):
        bins, flat, predicted = time_breakdown(data, .77227394364719)
        assert [len(v) for v in bins.values()] == [72, 33, 1, 1]
        assert len(flat) == 23 and len(predicted) == 21
        # Прогноз без прироста не запрещает продвижения после коррекции поля.
        use = .77227394364719
        recovered = []
        for row in data['probes']:
            if not row['accepted']:
                continue
            assert row['concrete'] > use + 1.e-7
            if 'aim' in row and row['aim'] <= use + 1.e-7:
                recovered.append(row['number'])
            use = row['concrete']
        assert len(recovered) == 14 and recovered[0] == 49
        assert data['probes'][-2]['concrete'] >= .99
        assert max(data['probes'][-2]['equilibrium'].values()) <= 1.
        assert data['probes'][-2]['factor'] < max(r['factor'] for r in data['probes'] if r['accepted'])
    normal = [r for r in search['probes'] if r['accepted']]
    alternate = [r for r in plateau['probes'] if r['accepted']]
    assert search['start'] == plateau['start'] and search['budget'] == plateau['budget']
    assert all(r['field'] == s['field'] for r, s in zip(normal[:6], alternate[:6], strict=True))
    assert normal[6]['field'] != alternate[6]['field'] and alternate[6]['would_reject_for_plateau']
    assert alternate[6]['field'] == next(t['field'] for t in search['probes']
                                        if t['number'] == 49 and t['width'] == .5)
    assert plateau['reason'] == 'time' and plateau['total'] >= plateau['budget']
    assert len(alternate) == 45 and all(r['would_reject_for_plateau'] for r in alternate[6:])
    assert max(r['factor'] for r in alternate) == max(r['factor'] for r in normal)
    assert abs(max(r['concrete'] for r in alternate) - .81539595796) < 1.e-8
    time_breakdown(plateau, .77227394364719)
    return alternate


def verify_plateau(checks, case, ref, rows):
    """Повторяет внешний опыт без требования монотонного роста сжатия, не смешивая две истории."""
    api = run_path(str(checks / 'Test-ASDFixedAfterDecline20261218.py'))
    inputs = api['make'](case, ref, 42)
    for i, row in enumerate(rows, 43):
        assert row['number'] == i
        assert row['cosine'] >= .5 and row['length'] <= 2. * row['width']
        assert row['length'] * row['cosine'] >= .5 * row['width']
        inputs = api['commit'](inputs, row)
        actual = inputs[2].raw_compression.max() / inputs[2].limit
        assert abs(actual - row['concrete']) < 1.e-8
    print('Альтернативная история, всего состояний', len(inputs[-1]), 'сжатие', actual)


def verify_demand(root, checks, case, ref, baseline, accepted):
    """Сравнивает равные начальные поля и разные продолжения после общего максимума."""
    data = read(checks / 'Pointed59WallDemand_20261218.json')
    isolated = read(checks / 'Pointed59WallDemandIsolated_20261218.json')
    record = read(checks / 'ReviewedASDDemand20261218.json')[DEMAND]
    BAND['verify_worksheet'](root, DEMAND, record)
    assert record['source'] == baseline['source']
    assert record['efforts'] == baseline['efforts'] and record['maximum'] == baseline['maximum']
    assert record['end'] != baseline['end']
    for result in (data, isolated):
        assert result['start'] == 42 and result['reason'] == 'material'
        assert result['mask'] == 59 and result['budget'] == 145.
        bins, _, _ = time_breakdown(result, .77227394364719)
        assert [len(v) for v in bins.values()] == [102, 6, 1, 1]
        assert result['probes'][-2]['bound']['ratio'] > .12
        assert result['probes'][-1]['bound']['ratio'] < .012
    for left, right in zip(data['probes'], isolated['probes'], strict=True):
        assert left['accepted'] == right['accepted']
        assert left['factor'] == right['factor'] and left['field'] == right['field']
    rows = [r for r in data['probes'] if r['accepted']]
    assert len(rows) == 103
    assert all(r['field'] == s['field'] for r, s in zip(rows[:6], accepted[:6], strict=True))
    assert rows[6]['field'] != accepted[6]['field']
    use = .77227394364719
    for row in rows:
        if 'aim' in row:
            assert row['aim'] >= use + 1.e-4 + 1.e-7 - 1.e-8
        assert row['concrete'] > use + 1.e-7
        use = row['concrete']
    trace = verify_fields(root, checks, rows, record, DEMAND)
    verify_mechanics(root, checks, rows, case, ref, trace, DEMAND)


def verify(root):
    """Проверяет архивы и входы, включая раздельные часы внешнего поиска и повторной приёмки."""
    checks = root / 'Checks'
    case, ref = root / ORDER['GUARD'], root / 'Singles/PointedSection/full/Tplus'
    record = read(checks / 'ReviewedASDCone20261218.json')[EXCEL]
    BAND['verify_worksheet'](root, EXCEL, record)
    source = read((root / EXCEL).parents[1] / 'docs/regression/CodeUpdate.json')
    assert source['Compiled'] and not source['ProductionChanged']
    assert record['source'] == source['WorkbookSHA256'].lower()
    search = read(checks / SEARCH)
    assert search['reason'] == 'material' and search['start'] == 42 and search['mask'] == 59
    rows = [r for r in search['probes'] if r['accepted']]
    assert len(rows) == 73 and len(search['probes']) == 107
    assert rows[-1]['seed'] == search['probes'][-2]['factor'] and not search['probes'][-2]['accepted']
    assert search['probes'][-2]['bound']['ratio'] > .07
    trace = verify_fields(root, checks, rows, record)
    verify_mechanics(root, checks, rows, case, ref, trace)
    verify_neighbors(checks, case, ref)
    alternate = compare_cost(checks, search)
    verify_plateau(checks, case, ref, alternate)
    verify_demand(root, checks, case, ref, record, rows)
    print('Продолжение, с', search['total'], 'в том числе уточнение, с', rows[-1]['seconds'],
          'отдельная проверка в Excel с исходной ветвью, с', record['data']['seconds'])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--repeat', type=Path, help='Новый JSON для повторного решения только от префикса из 42 точек')
    parser.add_argument('--demand', action='store_true', help='При повторе учитывать прирост сжатия внутри корректора')
    args = parser.parse_args()
    if args.demand and not args.repeat:
        parser.error('Для --demand нужен --repeat с путём нового протокола')
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as temp:
        root = Path(temp).resolve()
        for name in ('PostTargetRetry', 'MaterialEvent', 'IncomingLimit', 'BandCorrection', 'MaterialOrder',
                     'FieldTurn', 'ConeSearch'):
            BAND['EVENT']['load_evidence'](root, f'CoupledStandard{name}20261218.zip')
        if args.repeat:
            if args.repeat.exists():
                raise FileExistsError(args.repeat)
            # Исключаем сохранённые подсказки для продолжения. Исходная ветвь обрезается по последней общей точке.
            case = root / ORDER['GUARD']
            original = ORDER['fields'](case)[:42].copy()
            (case / 'TestAcceptedBranch.bin').write_bytes(struct.pack('<ii', 42, original.shape[1]-2) + original.tobytes())
            for path in (root / 'Checks').glob('Pointed59*.json'):
                path.unlink()
            method = 'Demand' if args.demand else 'Search'
            run = run_path(str(root / f'Checks/Run-ASDCone{method}20261218.py'))['run']
            run(case, root / 'Singles/PointedSection/full/Tplus', args.repeat, len(original), 145.)
            result = read(args.repeat)
            if result['reason'] != 'material':
                raise RuntimeError(result['reason'])
        else:
            verify(root)


if __name__ == '__main__':
    main()
