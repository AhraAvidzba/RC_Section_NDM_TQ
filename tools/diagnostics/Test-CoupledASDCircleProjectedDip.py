"""ДЛЯ ТЕСТОВ. Сравнивает принятые подшаги первой просадки ASD с исключением линейных неизвестных."""

import argparse
import json
from pathlib import Path
from runpy import run_path
from struct import unpack_from
from tempfile import TemporaryDirectory
from time import perf_counter

import numpy as np
from scipy.linalg import null_space, qr, solve_triangular
from scipy.optimize import least_squares


PREVIOUS = run_path(str(Path(__file__).with_name('Test-CoupledASDColdMaterialAdvance.py')))
DIP, GUIDE, NATIVE, CASE = (PREVIOUS[name] for name in ('DIP', 'GUIDE', 'NATIVE', 'CASE'))
PHASE = DIP['PHASE']
ARCHIVE = Path('tests/fixtures/CoupledStandardCircleProjectedDip20261219.zip')
TESTS = ((49, .5, False), (49, .25, False), (51, .5, False), (51, .5, True))
MAX_STEPS = 18
MAX_PROJECTED_STEPS = 42
PEAK = 43
LEFT = (41, 42, PEAK)
FIXED = 'Circle49FixedPhaseWidth49_20261219'
REPLAY = 'Circle49ProjectedDropWitness20261219'


class ProjectedEquations:
    """Исключает множитель и реакции связей из задачи на заданной фазовой плоскости."""

    def __init__(self, model, base, forecast):
        self.model = model
        self.forecast = forecast
        self.n = model.n
        self.null = null_space(model.b.axis[None, :])
        derivative = model.mechanical_jacobian(base)[:, self.n:]
        self.scale = np.linalg.norm(derivative, axis=0)
        if np.any(self.scale <= np.finfo(float).tiny):
            raise np.linalg.LinAlgError('Столбец множителя или реакции имеет нулевой масштаб.')
        self.q, self.r = qr(derivative / self.scale, mode='economic')
        if min(abs(np.diag(self.r))) <= np.finfo(float).eps * derivative.shape[0]:
            raise np.linalg.LinAlgError('Столбцы множителя и реакций линейно зависимы.')

    def equations(self, step):
        coords = self.forecast.copy()
        coords[:self.n] += self.null @ step
        residual = self.model.evaluate(coords)[4]
        component = self.q.T @ residual
        change = -solve_triangular(self.r, component) / self.scale
        coords[self.n:] += change
        return coords, residual - self.q @ component

    def tangent(self, step):
        coords = self.forecast.copy()
        coords[:self.n] += self.null @ step
        derivative = self.model.mechanical_jacobian(coords)[:, :self.n] @ self.null
        return derivative - self.q @ (self.q.T @ derivative)


def correct_projected(model, api, base, secant, width):
    """Решает только нелинейные координаты поля и проверяет восстановленные уравнения."""
    forecast = base + width * secant
    system = ProjectedEquations(model, base, forecast)
    initial = np.zeros(model.n - 1)

    def residual(step):
        return system.equations(step)[1]

    def stop(intermediate_result):
        point, value = system.equations(intermediate_result.x)
        if np.max(abs(value)) <= .95 and np.linalg.norm(point[:model.n]) <= 2. * width:
            raise StopIteration()

    result = least_squares(residual, initial, jac=system.tangent, method='trf', x_scale='jac',
                           max_nfev=36, callback=stop)
    point, projected = system.equations(result.x)
    actual = model.evaluate(point)[4]
    np.testing.assert_allclose(actual, projected, atol=1.e-8, rtol=0.)
    row = api['inspect'](model, point)
    use = max(row['concrete'], row['longitudinal'], row['hoop'])
    valid = (max(row['equilibrium'].values()) <= 1. and use <= 1. and row['factor'] > 0.
             and row['length'] <= 2. * width and row['cosine'] >= .5)
    return dict(row, accepted=bool(valid), width=width, evaluations=result.nfev), point


def substep(model, api, previous, nominal, projected):
    """При отказе сокращает фазу, сохраняя физическую историю исходной точки."""
    base, secant, basis = PHASE['phase_coordinates'](model, previous)
    if not projected:
        row, point = PHASE['advance_phase'](model, api, base, secant, basis, nominal)
        if row is not None:
            row['width'] = float(model.b.axis @ point[:model.n])
        return row, point
    for share in (1., .5, .25, .125):
        row, point = correct_projected(model, api, base, secant, nominal * share)
        if row['accepted']:
            return row, point
    return None, None


def lower_support(engine, case, reference, states):
    """Вычисляет нижнюю границу первого локального максимума по уже принятому подходу."""
    values = []
    for index in LEFT:
        _, *inputs = engine['A']['PAIR']['load_states'](case, reference, index - 1)
        model = engine['T']['model'](inputs)
        field = model.coordinates(states[index - 1, 2:], states[index - 1, 1])
        row = engine['A']['inspect'](model, field)
        assert max(*row['equilibrium'].values(), row['concrete'], row['longitudinal'], row['hoop']) <= 1.
        error, floor = DIP['estimate'](model, field)
        values.append(dict(index=index, factor=row['factor'], error=error, floor=floor))
    peak = float(states[PEAK - 1, 1])
    lower = max(row['factor'] - row['error'] for row in values)
    assert 0. <= (peak - lower) / peak <= .02
    return dict(peak=peak, lower=lower, threshold=.95 * lower, points=values)


def check_row(engine, model, row, point, threshold):
    """Повторяет принятие поля, фазовую координату и покомпонентную оценку нагрузки."""
    actual = engine['A']['inspect'](model, point)
    width = row['width']
    assert row['accepted'] and width > 0. and actual['factor'] > 0.
    assert max(*actual['equilibrium'].values(), actual['concrete'], actual['longitudinal'], actual['hoop']) <= 1.
    assert actual['length'] <= 2. * width + 1.e-10 and actual['cosine'] >= .5
    np.testing.assert_allclose(model.b.axis @ point[:model.n], width, rtol=0., atol=1.e-9)
    error, floor = DIP['estimate'](model, point)
    assert error >= floor > 0.
    upper = actual['factor'] + error
    material = None
    if actual['concrete'] >= .99:
        try:
            material = engine['assess'](model, point, actual['point'] - 1)
        except (np.linalg.LinAlgError, AssertionError):
            # Плохая обусловленность оценки оставляет материальный критерий открытым.
            pass
    verified = material is not None and .99 <= material['use'] <= 1. and material['ratio'] <= .02
    return dict(actual, accepted=True, width=width, error=error, floor=floor, upper=upper,
                drop=(upper <= threshold), material=material, material_end=verified)


def follow(engine, case, reference, anchor, share, projected, threshold, recorded=None):
    """Принимает подшаги последовательно. Каждая следующая проба получает обновлённый материал."""
    _, *inputs = engine['A']['PAIR']['load_states'](case, reference, anchor)
    model = engine['T']['model'](inputs)
    length = model.b.last_length * share
    if recorded is not None:
        np.testing.assert_allclose(length, recorded['phase'], rtol=1.e-10)
    rows = []
    started = perf_counter()
    trials = MAX_PROJECTED_STEPS if projected else MAX_STEPS
    for i in range(trials if recorded is None else len(recorded['rows'])):
        if recorded is None:
            row, point = substep(model, engine['A'], inputs[-1], length / model.b.last_length, projected)
            if row is None:
                break
        else:
            row = recorded['rows'][i]
            point = model.coordinates(row['field'], row['factor'])
        checked = check_row(engine, model, row, point, threshold)
        if recorded is not None:
            for key in ('factor', 'concrete', 'hoop', 'longitudinal', 'width', 'error', 'floor', 'upper'):
                np.testing.assert_allclose(checked[key], row[key], rtol=2.e-5, atol=1.e-9)
            assert checked['drop'] == row['drop'] and checked['material_end'] == row['material_end']
            if row['material'] is not None:
                np.testing.assert_allclose(checked['material']['ratio'], row['material']['ratio'], rtol=2.e-5)
        rows.append(checked)
        inputs = engine['A']['commit'](inputs, checked)
        model = engine['T']['model'](inputs)
    assert rows
    result = dict(anchor=anchor, share=share, projected=projected, phase=length, rows=rows,
                  seconds=perf_counter() - started)
    trough = min(rows[:10], key=lambda row: row['factor'])
    print(f'{anchor}, шаг {share:.2f}, исключение {projected}. Полей {len(rows)}, '
          f'наименьший λ в первых десяти {trough["factor"]:.6f}, верхняя оценка {trough["upper"]:.6f}. '
          f'Подтверждённый спад {any(row["drop"] for row in rows)}, максимум сжатия '
          f'{max(row["concrete"] for row in rows):.5%}, последнее λ {rows[-1]["factor"]:.6f}.', flush=True)
    material = [row['material']['ratio'] for row in rows if row['material'] is not None]
    if material:
        print(f'Наименьшая оценка неопределённости у границы сжатия {min(material):.5%}.', flush=True)
    best_drop = min(rows, key=lambda row: row['upper'])
    print(f'Наименьшая верхняя оценка нагрузки {best_drop["upper"]:.6f} при λ {best_drop["factor"]:.6f}.', flush=True)
    return result


def verify_drop_fields(engine, case, reference, states, branches, proof):
    """Восстанавливает отдельно левую и правую опоры на их собственных принятых историях."""
    left_values = []
    for saved in proof['left']:
        index, row = saved['index'], saved['row']
        _, *inputs = engine['A']['PAIR']['load_states'](case, reference, index - 1)
        model = engine['T']['model'](inputs)
        field = model.coordinates(row['field'], row['factor'])
        original = model.coordinates(states[index - 1, 2:], states[index - 1, 1])
        assert np.linalg.norm((field - original)[:model.n]) <= .5 * np.linalg.norm(original[:model.n])
        checked = check_row(engine, model, row, field, -np.inf)
        np.testing.assert_allclose(checked['error'], row['error'], rtol=2.e-5)
        left_values.append((checked['factor'] - checked['error'], index, row))
    lower, index, left = max(left_values, key=lambda row: row[0])
    assert 0. < (states[PEAK - 1, 1] - lower) / states[PEAK - 1, 1] <= .02
    branch, right = branches[-1], proof['right']
    count = right['index'] - 1
    _, *inputs = engine['A']['PAIR']['load_states'](case, reference, branch['anchor'])
    for row in branch['rows'][:count]:
        inputs = engine['A']['commit'](inputs, row)
    model = engine['T']['model'](inputs)
    for saved in right['probes']:
        row = saved['row']
        field = model.coordinates(row['field'], row['factor'])
        checked = check_row(engine, model, row, field, .95 * lower)
        np.testing.assert_allclose(checked['upper'], row['upper'], rtol=2.e-5)
    endpoint = right['probes'][-1]['row']
    assert endpoint['factor'] < branch['rows'][count - 1]['factor'] and endpoint['upper'] <= .95 * lower
    print(f'Независимый спад после уточнений {1. - endpoint["upper"] / lower:.5%}.', flush=True)
    prefix = np.vstack((states[:branch['anchor']],
                        [[1., row['factor'], *row['field']] for row in branch['rows'][:count]],
                        [1., endpoint['factor'], *endpoint['field']]))
    return prefix, index, left, endpoint


def verify_excel(root, engine, reference, states, proof):
    """Проверяет книгу с фиксированной фазой и отдельную перепроверку обеих опор спада."""
    audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
    guide = PREVIOUS['PREVIOUS']
    case, fixed, fixed_fields, indicators, _ = guide['read_native'](root, FIXED, reference, audit)
    np.testing.assert_array_equal(fixed_fields[:49], states[:49])
    score = PREVIOUS['MATERIAL']['PROBE']['terminal_score'](case, reference, engine, fixed_fields)
    assert fixed['confirmed'] and fixed['status'] == 'OK' and len(fixed_fields) == 88
    assert .9999 <= indicators[-1][0] <= 1. and score['ratio'] <= .02
    print(f'Excel после поля 49. Материальная граница {indicators[-1][0]:.5%}, '
          f'независимая оценка {score["ratio"]:.5%}, {fixed["seconds"]:.3f} с.', flush=True)

    prefix, index, left, endpoint = proof
    pilot = root / REPLAY
    case = pilot / 'Cases/peak-49-1'
    actual, = GUIDE['read'](case.parent / 'Latest.json')
    raw = GUIDE['read'](case / 'InputToResults.json')
    build = GUIDE['read'](pilot / 'docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert actual['confirmed'] and actual['status'] == actual['direct_status'] == 'OK'
    assert actual['mask'] == raw['mask'] == 49 and actual['budget'] == raw['searchSeconds'] == 120
    assert raw['actualForcePointCount'] == 100 and not raw['full']
    fields, _ = GUIDE['CTRL']['verify_material'](case, reference, audit)
    raw_prefix = (pilot / 'docs/regression/CondensedPrefix.bin').read_bytes()
    count, width = unpack_from('<ii', raw_prefix)
    assert prefix.shape == (count, width + 2)
    np.testing.assert_array_equal(fields, np.frombuffer(raw_prefix, dtype='<f8', offset=8).reshape(prefix.shape))
    # Повторный переход через ортонормированные координаты внешней модели меняет округление поля.
    np.testing.assert_allclose(fields, prefix, rtol=0., atol=1.e-14)
    assert actual['factor'] == max(prefix[:, 1])
    efforts = np.asarray(raw['loadsAtPoint']) * [actual['factor'], 1., 1., 1., actual['factor'], actual['factor']]
    np.testing.assert_allclose(actual['efforts'], efforts, rtol=0., atol=1.e-9)
    assert 0. < actual['seconds'] <= 120.
    data = (pilot / 'docs/regression/DropSupportWitness.bin').read_bytes()
    point, dofs, factor = unpack_from('<iid', data)
    assert point == index and factor == left['factor'] and len(data) == 16 + dofs * 8
    np.testing.assert_array_equal(np.frombuffer(data, dtype='<f8', offset=16), left['field'])
    recorded, peak, end, lower_factor, lower_error, tail, tail_error, lower = np.loadtxt(
        case / 'TestRecordedDropSupport.csv', delimiter=',')
    assert recorded == index and peak == PEAK and end == len(prefix)
    np.testing.assert_allclose([lower_factor, tail, tail_error], [left['factor'], endpoint['factor'], endpoint['error']], rtol=2.e-5)
    np.testing.assert_allclose(lower, lower_factor - lower_error, rtol=0., atol=1.e-10)
    assert (actual['factor'] - lower) / actual['factor'] <= .02
    assert tail + tail_error <= .95 * lower
    print(f'Перепроверка Excel. Нижняя опора {lower:.6f}, верхняя нагрузка {tail + tail_error:.6f}, '
          f'спад {1. - (tail + tail_error) / lower:.5%}, время повтора {actual["seconds"]:.3f} с.', flush=True)


def main(output=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREVIOUS['ARCHIVE'])
        reference = root / 'Singles/Circle/full/Tplus'
        case = root / PREVIOUS['COLD'] / CASE
        states = GUIDE['SENS']['DATA']['ORDER']['fields'](case)
        support = lower_support(engine, case, reference, states)
        print(f'Нижняя опора {support["lower"]:.6f}, верхняя граница нагрузки для спада {support["threshold"]:.6f}.')
        if output is None:
            NATIVE['load_runs'](root, ARCHIVE)
            data = GUIDE['read'](root / 'CircleProjectedDip.json')
            np.testing.assert_allclose(support['threshold'], data['support']['threshold'], rtol=1.e-8)
        else:
            data = None
        result = []
        for i, (anchor, share, projected) in enumerate(TESTS):
            record = data['cases'][i] if data is not None else None
            if record is not None:
                assert (anchor, share, projected) == (record['anchor'], record['share'], record['projected'])
            result.append(follow(engine, case, reference, anchor, share, projected, support['threshold'], record))
        if output is not None:
            with output.open('x', encoding='utf-8') as stream:
                json.dump(dict(support=support, cases=result), stream, ensure_ascii=False, indent=2, allow_nan=False)
                stream.write('\n')
        else:
            proof = verify_drop_fields(engine, case, reference, states, result, GUIDE['read'](root / 'CircleProjectedDipWitness.json'))
            verify_excel(root, engine, reference, states, proof)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out', type=Path, help='Новый JSON журнала подшагов.')
    main(parser.parse_args().out)
