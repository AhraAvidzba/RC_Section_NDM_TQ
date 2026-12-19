"""ДЛЯ ТЕСТОВ. Сверяет два продолжения кругового сечения от общей принятой истории."""

import argparse
import json
import struct
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from time import perf_counter

import numpy as np


TOOLS = Path(__file__).resolve().parent
PRODUCTION = run_path(str(TOOLS / 'Test-CoupledASDProductionGuarded.py'))
STOCK, NATIVE, GUIDE = (PRODUCTION[k] for k in ('STOCK', 'NATIVE', 'GUIDE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardCircleBranchChoice20261219.zip')
CIRCLE = Path('tests/fixtures/CoupledStandardProductionCircle20261219.zip')
ORIGIN = 'Circle49OriginFullTrace20261219/Cases/full-49-1'
COMPRESSION = 'Circle49CompressionFullTrace20261219/Cases/full-49-1'
REPLAY_PREFIX = 60


def verify_history(root, label, source_name, reference, audit):
    """Воспроизводит материал, равновесие, опубликованный статус и нагрузки графика."""
    case = root / label
    result, = GUIDE['read'](case.parent / 'Latest.json')
    raw = GUIDE['read'](case / 'InputToResults.json')
    proof = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    assert proof['Compiled'] and not proof['ProductionChanged'] and raw['source'].lower() == proof['WorkbookSHA256'].lower()
    assert proof['Modules'] == ['CCoupledFieldContinuation', 'CCoupledFieldPeakSearch']
    for module in proof['Modules']:
        path = f'src/{module}.cls'
        original = (root / source_name / path).read_text(encoding='utf-8-sig').strip()
        traced = (case.parents[1] / path).read_text(encoding='utf-8-sig')
        body = traced.split('Private Sub TestWriteAcceptedBranch', 1)[0].split("' -------------------- ДЛЯ ТЕСТОВ --------------------", 1)[0]
        body = '\n'.join(line for line in body.splitlines() if not line.lstrip().startswith(('TestWriteAcceptedBranch ', 'TestAttempt ')))
        assert body.strip() == original
    assert raw['full'] and raw['mask'] == 49 and raw['geometryFixture'] == 'Circle'
    assert raw['actualForcePointCount'] == 100 and raw['compressionLimit'] == .0035
    assert raw['steelLimits'] == [.025] * 4 and raw['searchSeconds'] == 240
    row = raw['strength'][2]
    assert row[29] == 'OK' and row[51] == result['status']
    states, material = GUIDE['CTRL']['verify_material'](case, reference, audit)
    curve = STOCK['chart'](case)
    assert len(curve) == len(states)
    np.testing.assert_allclose(curve[:, 1], states[:, 1], rtol=0., atol=1.e-10)
    maximum = max(states[:, 1])
    if result['status'] == 'OK':
        assert result['confirmed'] and abs(result['factor']-maximum) < 1.e-10
        GUIDE['BAND']['verify_worksheet'](root, label, dict(shape='Circle', mask=49, mode='full', data=result,
            curve=curve.tolist(), source=raw['source'].lower(), efforts=result['efforts'], maximum=maximum))
    else:
        assert not result['confirmed'] and result['factor'] is None
        assert all(value is None for value in [*result['efforts'], *row[37:44], row[50]])
        assert row[34] == result['reason']
        lower = GUIDE['read'](case / 'SavedValues.json')['values']['Coupled.Capacity.LowerLambda'][1]
        assert abs(float(lower) - maximum) < 1.e-10
    print(label, result['status'], len(states), 'состояний, λ', maximum,
          'максимум сжатия', max(value[0] for value in material))
    return result, states, material


def verify_direction(case, reference, engine, primary, alternative, shared):
    """Сопоставляет оба исходящих шага по тензорной метрике при одной истории."""
    raw, *inputs = engine['A']['PAIR']['load_states'](case, reference, shared)
    assert raw['geometryFixture'] == 'Circle' and raw['mask'] == 49
    model = engine['T']['model'](inputs)
    anchor = primary[shared - 1]
    previous = primary[shared - 2]
    center = model.coordinates(anchor[2:], anchor[1])[:model.n]
    incoming = center - model.coordinates(previous[2:], previous[1])[:model.n]
    for label, recorded in (('разгрузка', primary), ('рост сжатия', alternative)):
        point = recorded[shared]
        direction = model.coordinates(point[2:], point[1])[:model.n] - center
        distance = np.linalg.norm(direction)
        angle = np.degrees(np.arccos(np.clip(incoming @ direction / (np.linalg.norm(incoming)*distance), -1., 1.)))
        print(label, 'λ', point[1], 'длина к предыдущей', distance / np.linalg.norm(incoming), 'угол', angle)


def verify_independent_state(api, model, record):
    """Заново вычисляет усилия, слабое равновесие, деформации и направление шага."""
    point = model.coordinates(np.asarray(record['field']), record['factor'])
    state = api['inspect'](model, point)
    assert state['point'] == record['point'] and state['gap'] < 1.e-6
    assert max(state['equilibrium'].values()) <= 1.
    assert max(state[k] for k in ('concrete', 'longitudinal', 'hoop')) <= 1.
    assert state['factor'] > 0. and state['length'] > 0. and state['cosine'] >= .5
    for key in ('factor', 'concrete', 'longitudinal', 'hoop', 'length', 'cosine'):
        np.testing.assert_allclose(state[key], record[key], rtol=2.e-6, atol=1.e-8)
    for key in ('weak', 'force'):
        np.testing.assert_allclose(state['equilibrium'][key], record['equilibrium'][key], rtol=2.e-6, atol=1.e-8)
    return point


def verify_material_candidates(root, engine, model, last):
    """Сверяет четыре ширины шага и их уточнения на неизменной предыстории."""
    siblings = GUIDE['read'](root / 'Checks/CircleIndependentSiblings.json')
    assert [row['fraction'] for row in siblings] == [.25, .5, .75, 1.]
    np.testing.assert_allclose(siblings[-1]['raw']['field'], last['field'], rtol=1.e-12, atol=1.e-14)
    scores = []
    for row in siblings:
        raw = row['raw']
        aim = None
        for key in ('raw', 'corrected', 'refined'):
            record = row[key]
            point = verify_independent_state(engine['A'], model, record)
            assert record['point'] == raw['point'] and .99 <= record['concrete'] <= 1.
            assert record['length'] <= 2. * raw['length']
            score = engine['assess'](model, point, raw['point'] - 1, aim)
            saved = row['base_score'] if key == 'raw' else record['score']
            for name in ('error', 'remainder', 'ratio', 'prior', 'use'):
                np.testing.assert_allclose(score[name], saved[name], rtol=2.e-6, atol=1.e-8)
            aim = record['concrete']
        scores.append((row['fraction'], score['ratio']))
    assert [fraction for fraction, ratio in scores if ratio <= .02] == [1.]
    final = siblings[-1]['refined']
    print('Предел сжатия, λ', final['factor'], 'использование', final['concrete'],
          'оценка нагрузки', scores[-1][1])


def verify_independent_replay(root, case, reference, engine):
    """Повторяет проверку 43 полей и замену последней точки до принятия её истории."""
    saved = GUIDE['read'](root / 'Checks/CircleIndependentContinuation.json')
    assert saved['mask'] == 49 and saved['prefix'] == REPLAY_PREFIX
    assert saved['reason'] == 'local_failure' and len(saved['attempts']) == 43
    api = engine['A']
    _, *inputs = api['PAIR']['load_states'](case, reference, REPLAY_PREFIX)
    for index, row in enumerate(saved['attempts'], start=1):
        model = engine['T']['model'](inputs)
        verify_independent_state(api, model, row)
        if index == len(saved['attempts']):
            verify_material_candidates(root, engine, model, row)
        inputs = api['commit'](inputs, row)
    peak = max(saved['attempts'], key=lambda row: row['factor'])
    np.testing.assert_allclose(peak['factor'], 177.127152254064, rtol=0., atol=1.e-10)
    print('Независимое продолжение от состояния', REPLAY_PREFIX, 'максимум λ', peak['factor'])


def export_native_inputs(root, destination, states):
    """Записывает VBA-историю отдельно от полей, которым предстоит пройти проверку."""
    independent = GUIDE['read'](root / 'Checks/CircleIndependentContinuation.json')['attempts']
    endpoint = GUIDE['read'](root / 'Checks/CircleIndependentSiblings.json')[-1]
    prior = independent[:-1]
    candidates = [endpoint[key] for key in ('raw', 'corrected', 'refined')]
    n = states.shape[1] - 2
    assert all(len(row['field']) == n for row in [*prior, *candidates])
    destination.mkdir()
    with (destination / 'CondensedPrefix.bin').open('xb') as stream:
        stream.write(struct.pack('<ii', REPLAY_PREFIX, n))
        stream.write(states[:REPLAY_PREFIX].astype('<f8').tobytes())
    with (destination / 'MaterialEndWitness.bin').open('xb') as stream:
        stream.write(struct.pack('<iii', len(prior), len(candidates), n))
        for row in [*prior, *candidates]:
            stream.write(struct.pack(f'<{n + 1}d', row['factor'], *row['field']))


def follow_independently(case, reference, engine, out, resume):
    """Продолжает сохранённое поле SciPy по фазовой плоскости с независимым откликом OpenSeesPy."""
    test = run_path(str(TOOLS / 'Test-CoupledASDProjectedPhase.py'))
    api = engine['A']
    raw, *inputs = api['PAIR']['load_states'](case, reference, REPLAY_PREFIX)
    assert raw['geometryFixture'] == 'Circle' and raw['mask'] == 49
    result = dict(mask=49, prefix=REPLAY_PREFIX, attempts=[], reason='step_limit', seconds=0.)
    if resume is not None:
        prior = GUIDE['read'](resume)
        assert prior['mask'] == result['mask'] and prior['prefix'] == result['prefix']
        assert prior['reason'] != 'concrete_limit'
        for row in prior['attempts']:
            inputs = api['commit'](inputs, row)
        result['attempts'] = prior['attempts']
        result['seconds'] = prior['seconds']
    first = len(result['attempts']) + 1
    started = perf_counter()
    for step in range(first, first + 40):
        if perf_counter() - started > 200.:
            result['reason'] = 'time_limit'
            break
        model = engine['T']['model'](inputs)
        base, secant, basis = test['phase_coordinates'](model, inputs[-1])
        row, state = test['advance_phase'](model, api, base, secant, basis, 1.)
        if row is None:
            result['reason'] = 'local_failure'
            break
        print(f"Опора {REPLAY_PREFIX + step}. λ = {row['factor']:.6f}, сжатие {row['concrete']:.6f}, "
              f"хомут {row['hoop']:.6f}, невязка {row['error']:.6f}", flush=True)
        if row['concrete'] >= .99:
            score = engine['assess'](model, state, row['point'] - 1)
            row['concrete_end'] = {key: float(score[key]) for key in ('error', 'remainder', 'total', 'ratio', 'use')}
            if score['ratio'] <= .02:
                result['reason'] = 'concrete_limit'
        result['attempts'].append(row)
        inputs = api['commit'](inputs, row)
        if result['reason'] == 'concrete_limit':
            break
    result['seconds'] += perf_counter() - started
    with out.open('x', encoding='utf-8') as stream:
        json.dump(result, stream, ensure_ascii=False, indent=2, allow_nan=False)
        stream.write('\n')


def main(probe_out=None, probe_resume=None, native_inputs=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        reference = root / 'Singles/Circle/full/Tplus'
        NATIVE['load_runs'](root, ARCHIVE)
        NATIVE['load_runs'](root, CIRCLE)
        nominal, baseline, material = verify_history(root, ORIGIN, 'ProductionRecoveryTurn20261219', reference, audit)
        assert nominal['status'] == 'NumFail' and baseline[-1, 1] == 0.
        assert max(value[0] for value in material) < .99
        result, states, compression = verify_history(root, COMPRESSION, 'PointedGuardedStockDrop20261219', reference, audit)
        np.testing.assert_array_equal(baseline[:42], states[:42])
        assert baseline[42, 1] < baseline[41, 1] < states[42, 1]
        assert compression[42][0] > material[42][0]
        verify_direction(root / COMPRESSION, reference, engine, baseline, states, 42)
        verify_independent_replay(root, root / COMPRESSION, reference, engine)
        if native_inputs is not None:
            export_native_inputs(root, native_inputs, states)
        if probe_out is not None:
            follow_independently(root / COMPRESSION, reference, engine, probe_out, probe_resume)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--probe-out', type=Path, help='Новый JSON для независимого продолжения от 60-го состояния.')
    parser.add_argument('--probe-resume', type=Path, help='Продолжить ранее вычисленные принятые состояния из JSON.')
    parser.add_argument('--native-inputs', type=Path, help='Новая папка с опорой и пробными полями для проверки VBA.')
    args = parser.parse_args()
    if args.probe_resume and not args.probe_out:
        parser.error('--probe-resume требует новый --probe-out')
    main(args.probe_out, args.probe_resume, args.native_inputs)
