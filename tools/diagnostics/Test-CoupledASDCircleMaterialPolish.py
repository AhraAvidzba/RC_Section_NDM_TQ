"""ДЛЯ ТЕСТОВ. Сверяет оценку нагрузки и доуточнение двух записанных материальных точек."""

import argparse
import csv
import json
from pathlib import Path
from runpy import run_path
import struct
from tempfile import TemporaryDirectory

import numpy as np


PROBE = run_path(str(Path(__file__).with_name('Test-CoupledASDCirclePhaseProgress.py')))
GUIDE, NATIVE, CASE = (PROBE[key] for key in ('GUIDE', 'NATIVE', 'CASE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardCircleMaterialPolish20261219.zip')
POINTS = ((PROBE['SHORT'], 116), (PROBE['MINIMAX'], 105))
WITNESS = 'Circle49EarlyMaterialWitness20261219'
ORIGINAL = 'Circle49EarlyMaterialNoBasis20261219'
BASIS = 'Circle49EarlyMaterialBasis20261219'
TOTAL = 'Circle49EarlyMaterialTotalObjective20261219'
COLD = 'Circle49EarlyMaterialTotalCold20261219'


def setup(root, engine, folder, index):
    """Восстанавливает историю до кандидата и исходную ширину фазового шага."""
    case = root / folder / CASE
    fields = GUIDE['SENS']['DATA']['ORDER']['fields'](case)
    reference = root / 'Singles/Circle/full/Tplus'
    _, *inputs = engine['A']['PAIR']['load_states'](case, reference, index - 1)
    model = engine['T']['model'](inputs)
    original = model.coordinates(fields[index - 1, 2:], fields[index - 1, 1])
    state = engine['A']['inspect'](model, original)
    trials = np.loadtxt(case / 'TestPhaseOnly.csv', delimiter=',')
    record, = trials[(trials[:, 0] == index - 1) & (trials[:, 3] == 1.)]
    np.testing.assert_allclose(state['factor'], record[5], rtol=0., atol=1.e-11)
    # Шаг VBA выражен в относительных деформациях, метрический шаг Python — в промилле.
    width = record[4] * 1000. / model.b.last_length
    return model, original, state['point'] - 1, width, fields[:index - 1]


def inspect(engine, model, field, point, width, target):
    """Повторно измеряет нагрузку, материал, равновесие и продвижение обновлённого поля."""
    state = engine['A']['inspect'](model, field)
    estimate = engine['assess'](model, field, point, target)
    assert state['point'] == point + 1 and state['factor'] > 0.
    assert .99 <= estimate['use'] <= 1. and max(state['concrete'], state['longitudinal'], state['hoop']) <= 1.
    assert max(state['equilibrium'].values()) <= 1.
    assert state['cosine'] >= .5 and state['length'] <= 2. * width
    assert state['length'] * state['cosine'] >= .5 * max(state['length'], width)
    assert abs(estimate['use'] - target) * model.dense.kernel.E * model.dense.limit <= .0001
    return state, estimate


def search(root, engine, output):
    """Испытывает два корректирующих режима на точках без приёма проб в историю."""
    output.mkdir()
    result = []
    for folder, index in POINTS:
        model, origin, point, width, prefix = setup(root, engine, folder, index)
        target = engine['assess'](model, origin, point)['use']
        data = {'folder': folder, 'index': index, 'point': point, 'width': width, 'target': target, 'trials': {}}
        for variant in ('original', 'guarded', 'free'):
            field, iterations = (origin, []) if variant == 'original' else engine['correct'](
                model, origin, width, point, target, guards=(variant == 'guarded'), steps=40, seconds=8.)
            state, estimate = inspect(engine, model, field, point, width, target)
            data['trials'][variant] = {'coordinates': field.tolist(), 'state': state, 'estimate': estimate,
                                       'iterations': iterations}
            print(f'{index} {variant}. λ = {state["factor"]:.9f}, '
                  f'неопределённость {estimate["ratio"]:.6%}, пол {estimate["floor"]:.6f}.', flush=True)
            if folder == PROBE['SHORT'] and variant == 'guarded' and estimate['ratio'] <= .02:
                # Сохраняет неизменённые опорные поля отдельно от двух проверяемых кандидатов.
                count, dofs = prefix.shape
                dofs -= 2
                (output / 'CondensedPrefix.bin').write_bytes(struct.pack('<ii', count, dofs) + prefix.astype('<f8').tobytes())
                original_state = data['trials']['original']['state']
                with (output / 'MaterialEndWitness.bin').open('wb') as stream:
                    stream.write(struct.pack('<iii', 0, 2, dofs))
                    for candidate in (original_state, state):
                        stream.write(struct.pack(f'<{dofs + 1}d', candidate['factor'], *candidate['field']))
                with (output / 'RawMaterialWitness.bin').open('wb') as stream:
                    stream.write(struct.pack('<iii', 0, 1, dofs))
                    stream.write(struct.pack(f'<{dofs + 1}d', original_state['factor'], *original_state['field']))
        result.append(data)
    (output / 'MaterialPolish.json').write_text(json.dumps(result, indent=2, allow_nan=False) + '\n', encoding='utf-8')


def check(root, engine, records):
    """Пересчитывает все сохранённые оценки и контролирует соблюдение исходного допуска."""
    for record, (folder, index) in zip(records, POINTS, strict=True):
        assert record['folder'] == folder and record['index'] == index
        model, origin, point, width, _ = setup(root, engine, folder, index)
        assert record['point'] == point
        np.testing.assert_allclose(record['width'], width, atol=1.e-10, rtol=0.)
        target = engine['assess'](model, origin, point)['use']
        np.testing.assert_allclose(record['target'], target, atol=1.e-10, rtol=0.)
        estimates = {}
        for variant, data in record['trials'].items():
            field = np.asarray(data['coordinates'])
            if variant == 'original':
                np.testing.assert_array_equal(field, origin)
            state, estimate = inspect(engine, model, field, point, width, target)
            for key, value in estimate.items():
                np.testing.assert_allclose(value, data['estimate'][key], rtol=1.e-8, atol=1.e-10)
            np.testing.assert_allclose(state['field'], data['state']['field'], rtol=0., atol=1.e-13)
            estimates[variant] = estimate['ratio']
        assert estimates['original'] > .02
        assert (estimates['guarded'] <= .02) == (folder == PROBE['SHORT'])
        print(f'{index}. Начальная оценка {estimates["original"]:.4%}, '
              f'после поправки {estimates["guarded"]:.4%}.')


def read_excel(root, name, reference, audit):
    """Сверяет исходную постановку, сохранённый результат и все его равновесия."""
    case = root / name / CASE
    raw = GUIDE['read'](case / 'InputToResults.json')
    proof = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    outcome, = GUIDE['read'](case.parent / 'Latest.json')
    assert proof['Compiled'] and not proof['ProductionChanged'] and raw['source'].lower() == proof['WorkbookSHA256'].lower()
    assert raw['mask'] == outcome['mask'] == 49 and raw['searchSeconds'] == outcome['budget'] == 240
    assert raw['geometryFixture'] == 'Circle' and len(raw['contours']) == 2 and raw['contours'][1][4] == 'Outer'
    assert raw['actualForcePointCount'] == 100 and raw['compressionLimit'] == .0035 and raw['full']
    states, material = GUIDE['CTRL']['verify_material'](case, reference, audit)
    if outcome['confirmed']:
        assert outcome['status'] == 'OK' and outcome['factor'] == max(states[:, 1])
        assert raw['strength'][2][37] == outcome['factor']
        expected = np.asarray(raw['loadsAtPoint']) * [outcome['factor'], 1., 1., 1., outcome['factor'], outcome['factor']]
        np.testing.assert_allclose(outcome['efforts'], expected, rtol=0., atol=1.e-9)
        assert 0. < outcome['seconds'] <= 240.
    else:
        assert outcome['status'] in {'NumFail', 'TimeOut'} and raw['strength'][2][37:44] == [None] * 7
    return case, outcome, states, material


def verify_peak_proof(case, outcome):
    """Проверяет опубликованный максимум и нижнюю опору на той же фазе."""
    with (case / 'TestMaterialPeakSupport.csv').open(encoding='ascii', newline='') as stream:
        row, = csv.reader(stream)
    assert row[0] == '63' and row[4] == '1'
    lower = float(row[2]) - float(row[3])
    assert 1. < lower < outcome['factor'] and (outcome['factor'] - lower) / outcome['factor'] <= .02


def verify_native(root, engine):
    """Проверяет отдельно независимый ввод и самостоятельную поправку VBA."""
    reference = root / 'Singles/Circle/full/Tplus'
    audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
    _, _, _, _, prefix = setup(root, engine, PROBE['SHORT'], 116)
    early, outcome, states, material = read_excel(root, WITNESS, reference, audit)
    np.testing.assert_array_equal(states[:-1], prefix)
    assert len(states) == 116 and outcome['confirmed'] and .994 < material[-1][0] < .995
    verify_peak_proof(early, outcome)
    with (early / 'TestMaterialWitness.csv').open(encoding='cp1251', newline='') as stream:
        raw, corrected = csv.reader(stream)
    assert raw[3] != 'OK' and corrected[3] == 'OK'
    assert (float(raw[10]) + float(raw[11])) / float(raw[4]) > .02
    assert 0. < (float(corrected[10]) + float(corrected[11])) / states[-1, 1] < .02

    original, status, fields, _ = read_excel(root, ORIGINAL, reference, audit)
    np.testing.assert_array_equal(fields, prefix)
    assert status['status'] == 'NumFail'
    with (original / 'TestMaterialPolish.csv').open(encoding='cp1251', newline='') as stream:
        failure, = csv.reader(stream)
    assert failure[0] == '1' and failure[2:5] == ['0', '0', 'базис или касательная']
    basis, status, fields, _ = read_excel(root, BASIS, reference, audit)
    np.testing.assert_array_equal(fields, prefix)
    with (basis / 'TestMaterialPolish.csv').open(encoding='cp1251', newline='') as stream:
        iterations = list(csv.reader(stream))
    assert len(iterations) == 20 and all(row[3] == '1' for row in iterations)
    assert 4. < float(iterations[-1][8]) < 4.1

    total, status, fields, material = read_excel(root, TOTAL, reference, audit)
    np.testing.assert_array_equal(fields[:-1], prefix)
    assert len(fields) == 116 and status['status'] == 'NumFail'
    assert .994 < material[-1][0] < .995
    with (total / 'TestMaterialPolish.csv').open(encoding='cp1251', newline='') as stream:
        iterations = list(csv.reader(stream))
    assert len(iterations) == 6 and float(iterations[-1][8]) / fields[-1, 1] <= .02
    with (total / 'TestMaterialWitness.csv').open(encoding='cp1251', newline='') as stream:
        checked, = csv.reader(stream)
    assert checked[3] == 'OK'
    score = PROBE['terminal_score'](total, reference, engine, fields)
    assert 0. < score['ratio'] <= .02
    np.testing.assert_allclose(score['total'], float(iterations[-1][8]), rtol=1.e-3, atol=1.e-5)
    print(f'VBA. Оценка материальной точки {score["ratio"]:.4%}.')
    return reference, audit, prefix


def verify_cold(root, engine, reference, audit, prefix):
    """Отличает холодное достижение материала от отдельной проверки опоры максимума."""
    case, outcome, fields, material = read_excel(root, COLD, reference, audit)
    continuation = (case.parents[1] / 'src/CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
    assert 'TestLoadCondensedPrefix' not in continuation and 'TestVerifyMaterialWitness' not in continuation
    np.testing.assert_array_equal(fields[:-1], prefix)
    assert outcome['confirmed'] and len(fields) == 116 and .994 < material[-1][0] < .995
    verify_peak_proof(case, outcome)
    score = PROBE['terminal_score'](case, reference, engine, fields)
    assert .018 <= score['ratio'] <= .02
    print(f'Холодная ветвь. Полей {len(fields)}, λmax {outcome["factor"]:.9f}, '
          f'сжатие {material[-1][0]:.6%}, оценка {score["ratio"]:.6%}, время {outcome["seconds"]:.3f} с.')


def main(output=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PROBE['ARCHIVE'])
        if output is not None:
            search(root, engine, output)
            check(root, engine, GUIDE['read'](output / 'MaterialPolish.json'))
        else:
            NATIVE['load_runs'](root, ARCHIVE)
            check(root, engine, GUIDE['read'](root / 'Independent/MaterialPolish.json'))
            reference, audit, prefix = verify_native(root, engine)
            verify_cold(root, engine, reference, audit, prefix)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--search-output', type=Path, help='Новый каталог для независимой поправки и входов проверки VBA.')
    main(parser.parse_args().search_output)
