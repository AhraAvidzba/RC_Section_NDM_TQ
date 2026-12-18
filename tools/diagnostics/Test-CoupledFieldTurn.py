"""ДЛЯ ТЕСТОВ. Поворот поля ASD и альтернативные истории при фиксированном My."""

from contextlib import redirect_stdout
from io import StringIO
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


ORDER = run_path(str(Path(__file__).with_name('Test-CoupledMaterialOrder.py')))
BAND = ORDER['BAND']
FIRST = 'Pointed59BeforeSecant20261218/Cases/full-59-1'
SECOND = 'Pointed59KeepMaterial20261218/Cases/full-59-1'


def read(path):
    return json.loads(path.read_bytes())


def field_turns(law, states):
    """Измеряет полную длину и проекцию шага на прошлое направление в метрике решателя.

    Индекс указывает на конец второго приращения, нумерация с единицы.
    У нулевого приращения нет направления. Не смешиваем этап приложения
    постоянной части с продолжением вдоль выбранного пути.
    """
    coords = np.array([law.coordinates(t[2:]) for t in states])
    step = np.diff(coords @ np.linalg.cholesky(law.metric), axis=0)
    lengths = np.linalg.norm(step, axis=1)
    dots = np.einsum('ij,ij->i', step[1:], step[:-1])
    result = {}
    for i, dot in enumerate(dots):
        if not np.all(states[i:i+3, 0] == 1.) or min(lengths[i:i+2]) <= 1.e-14:
            continue
        projection = dot / lengths[i]
        length = lengths[i+1]
        angle = np.degrees(np.arccos(np.clip(projection / length, -1., 1.)))
        result[i+3] = (float(length), float(projection), float(angle))
    return result


def compare_turns(root, prepare):
    """Сопоставляет повороты с успешными расчётами и сверяет оба изменения порядка проб."""
    controls = {
        'Hollow63FractionNatural20261218/full-63-1': (37, 65.5827295),
        'ASDUnifiedPostTargetRecorded20261218/Cases/full-59-1': (42, 66.49444095),
    }
    cases = {**controls, ORDER['GUARD']: (43, 89.10705648), FIRST: (44, 79.36763508),
             SECOND: (44, 79.36763508)}
    for name, (index, expected) in cases.items():
        folder = root / name
        raw = read(folder / 'InputToResults.json')
        ref = root / 'Singles' / raw['geometryFixture'] / 'full/Tplus'
        _, _, law, _, _, _, states = prepare(folder, ref)
        turns = field_turns(law, states)
        assert max(turns, key=lambda i: turns[i][2]) == index
        length, projection, angle = turns[index]
        assert abs(angle - expected) < 1.e-6
        if name in controls:
            assert raw['strength'][2][51] == 'OK'
        elif name == ORDER['GUARD']:
            assert 64. < length / projection < 64.3
        else:
            assert abs(turns[43][2] - 51.54728803) < 1.e-6
        print(name, 'максимальный поворот', index, round(angle, 4))
    # Сравнение по всем неизвестным, включая реакции. Одной близости λ здесь недостаточно.
    old, early, retry = [ORDER['fields'](root / key) for key in (ORDER['GUARD'], FIRST, SECOND)]
    assert (len(old), len(early), len(retry)) == (67, 66, 65)
    assert early[:len(retry)].tobytes() == retry.tobytes()
    assert early[:42].tobytes() == old[:42].tobytes()
    assert old[42, 1] < 75. < early[42, 1] and early[43, 1] < 76.


def verify_books(root, checks, ref):
    """Сверяет записи результатов, поля и материальные отклики обеих испытательных книг."""
    review = read(checks / 'ReviewedASDTurn20261218.json')
    assert set(review) == {FIRST, SECOND}
    audit = run_path(str(checks / 'Replay-HollowMask21RecordedBranch20261218.py'))['audit']
    for name, report in review.items():
        BAND['verify_worksheet'](root, name, report)
        build = read((root / name).parents[1] / 'docs/regression/CodeUpdate.json')
        assert build['Compiled'] and not build['ProductionChanged']
        assert build['WorkbookSHA256'].lower() == report['source']
        assert report['data']['status'] == 'TimeOut'
        assert abs(report['maximum'] - 85.145871813988) < 1.e-9
        records = audit(root / name, ref, 59, 'PointedSection')
        for record, (_, factor) in zip(records, report['curve'], strict=True):
            assert abs(record['factor'] - factor) < 1.e-10
        assert abs(max(r['compression'] for r in records) - .78650775738) < 1.e-8
        print('Максимум и последнее состояние', report['maximum'], report['end'])


def verify_field(api, inputs, row):
    """Вычисляет отклик заново с записанными реакциями, история остаётся общей для всех проб."""
    model = api['MODEL'](api['balance'](inputs).b, inputs[2], explicit_reactions=True)
    x = model.coordinates(np.array(row['field']), row['factor'])
    fresh = api['inspect'](model, x)
    np.testing.assert_allclose(fresh['field'], row['field'], atol=1.e-9, rtol=1.e-10)
    for k in ('factor', 'concrete', 'longitudinal', 'hoop', 'cosine'):
        assert abs(fresh[k] - row[k]) < 1.e-7, (k, fresh[k], row[k])
    for key, value in fresh['equilibrium'].items():
        assert abs(value - row['equilibrium'][key]) < 1.e-5
    return model, x, fresh


def inside(row):
    """Для вспомогательных проб отделяет поворот от превышения радиуса."""
    return (max(row['equilibrium'].values()) <= 1. and row['cosine'] >= .5 and
            max(row[k] for k in ('concrete', 'longitudinal', 'hoop')) < .99)


def verify_zero(api, case, ref, checks):
    """Проверяет убывающие множители и семь соседних решений из единого состояния 84."""
    inputs = api['make'](case, ref, 67)
    offset = [0., 0., 3.e6, 0., 0., 0.]
    np.testing.assert_array_equal(inputs[3], offset)
    for start in (67, 76):
        part = read(checks / f'Pointed59FixedAfter{start}_20261218.json')
        assert len(inputs[-1]) == part['start'] == start
        assert part['closed'] == (start == 76)
        for row in part['history']:
            if not row['accepted']:
                continue
            assert 0. <= row['factor'] < inputs[-1][-1, 1]
            _, _, fresh = verify_field(api, inputs, row)
            assert inside(fresh) and fresh['length'] <= 2. * row['width']
            if row['factor'] == 0.:
                neighbors = read(checks / 'Pointed59Neighbors84_20261218.json')
                assert len(inputs[-1]) == neighbors['prefix'] == 84 and neighbors['offset'] == offset
                anchor = inputs[-1][-1, 1]
                assert abs(anchor - neighbors['anchor']) < 1.e-12
                forward = 0.
                for part_size, probe in zip((.5, .85, .98, 1., 1.02, 1.15, 1.5), neighbors['probes'], strict=True):
                    _, _, result = verify_field(api, inputs, probe)
                    assert probe['accepted'] and inside(result)
                    assert abs(result['factor'] - (1. - part_size) * anchor) < 1.e-10
                    assert result['length'] <= 2. * part_size * row['width']
                    assert result['cosine'] * result['length'] > forward
                    forward = result['cosine'] * result['length']
            inputs = api['commit'](inputs, row)
    assert len(inputs[-1]) == 85 and inputs[-1][-1, 1] == 0.
    assert abs(fresh['concrete'] - .77227394364775) < 1.e-9
    print('При λ = 0', fresh['equilibrium'], 'сжатие', fresh['concrete'])


def verify_growth(api, case, ref, checks):
    """Проверяет независимое продолжение от 42-го состояния и чувствительность к длине шага."""
    inputs = api['make'](case, ref, 42)
    probes = read(checks / 'Pointed59Ray_20261218.json')
    accepted = []
    balanced = []
    for row in probes:
        model, x, fresh = verify_field(api, inputs, row)
        actual = model.phase_value(x, row['point'] - 1)
        good = inside(fresh) and abs(actual - row['target']) < 1.e-9
        assert good == row['balanced']
        if good:
            balanced.append(row['ratio'])
        assert (good and fresh['length'] <= 2. * row['ratio']) == row['accepted']
        if row['accepted']:
            accepted.append(row['ratio'])
    assert balanced == [.98, .99, .995, 1., 1.005, 1.01, 1.02]
    assert accepted == [1., 1.005, 1.01, 1.02]
    for row in read(checks / 'Pointed59GrowFull_20261218.json')['probes']:
        if not row['accepted']:
            continue
        model, x, fresh = verify_field(api, inputs, row)
        target = row['target'] if 'target' in row else row['aim']
        assert model.check(x, row['width'], target, row['point'] - 1)['accepted']
        assert row['factor'] > inputs[-1][-1, 1]
        inputs = api['commit'](inputs, row)
    assert len(inputs[-1]) == 45 and abs(inputs[-1][-1, 1] - 86.44755102) < 1.e-8
    assert abs(fresh['concrete'] - .81551304877) < 1.e-8
    print('Альтернативные равновесия', inputs[-1][42:, 1], 'сжатие', fresh['concrete'])


def compare_history(case, ref, checks):
    """Разделяет входящий отклик и повторную пробу после фиксации истории."""
    replay = run_path(str(checks / 'Test-ASDIncrementTurn20261218.py'))['check']
    saved = read(checks / 'Pointed59Turn_20261218.json')
    for branch, count in (('original', 11), ('Pointed59GrowFull_20261218.json', 8),
                          ('Pointed59GrowQuarter_20261218.json', 6)):
        with redirect_stdout(StringIO()):
            actual = replay(case, ref, checks, '' if branch == 'original' else branch)
        assert len(actual) == count
        for record, prior in zip(actual, saved[branch], strict=True):
            for key in ('index', 'factor', 'degrees', 'compression', 'stress_change', 'changed'):
                assert abs(record[key] - prior[key]) < 1.e-7
            for key in ('equilibrium', 'reevaluation'):
                for component in ('weak', 'force'):
                    assert abs(record[key][component] - prior[key][component]) < 1.e-6
        # У всех ветвей общая история включительно до этого принятого состояния.
        anchor = actual[4]
        assert anchor['index'] == 42 and anchor['equilibrium']['weak'] < 1. < anchor['reevaluation']['weak']
        assert anchor['changed'] == 442 and .212 < anchor['stress_change'] < .213
    print('Состояние 42, слабое равновесие до и после записи истории',
          anchor['equilibrium']['weak'], anchor['reevaluation']['weak'])


def main():
    """Воспроизводит испытания по архивам с проверкой SHA-256 без запуска Excel."""
    with TemporaryDirectory() as temp:
        root = Path(temp).resolve()
        for name in ('PostTargetRetry', 'MaterialEvent', 'IncomingLimit', 'BandCorrection', 'MaterialOrder', 'FieldTurn'):
            BAND['EVENT']['load_evidence'](root, f'CoupledStandard{name}20261218.zip')
        case, ref = root / ORDER['GUARD'], root / 'Singles/PointedSection/full/Tplus'
        checks = root / 'Checks'
        api = run_path(str(checks / 'Test-ASDFixedAfterDecline20261218.py'))
        compare_turns(root, api['PAIR']['VECTOR']['prepare'])
        verify_books(root, checks, ref)
        compare_history(case, ref, checks)
        verify_zero(api, case, ref, checks)
        verify_growth(api, case, ref, checks)


if __name__ == '__main__':
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    main()
