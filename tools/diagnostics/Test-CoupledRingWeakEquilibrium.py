"""ДЛЯ ТЕСТОВ. Независимая сверка слабых уравнений кольца на трёх материальных станциях."""
import argparse
import csv
import json
from pathlib import Path
from runpy import run_path
import struct
from tempfile import TemporaryDirectory
from time import perf_counter
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE/'Test-CoupledRingFixedField.py'))
LOADS = run_path(str(HERE/'Test-CoupledRingHistoryWeights.py'))['TestLoads']
HALF_STATION = .001


def TestEndOperators(raw, side):
    """Восстанавливает тензорную матрицу одной крайней станции по сохранённым строкам."""
    at = int(side == 1)
    return raw[:, [0, 1, 3+at, 2, 5+at, 7+at]]


def TestShapes(points, operators, length):
    """Вычисляет 16 функций на одном кубическом интервале и сверяет порядок их производных."""
    x, y = ((points[:, :2]+150.)/300.).T

    def bernstein(t):
        remainder = 1.-t
        values = np.stack((remainder**3, 3.*t*remainder**2, 3.*t**2*remainder, t**3), axis=1)
        derivative = 3./300.*np.stack((-remainder**2, remainder**2-2.*t*remainder,
                                     2.*t*remainder-t**2, t**2), axis=1)
        return values, derivative

    bx, dx = bernstein(x)
    by, dy = bernstein(y)
    xp = np.einsum('pj,pi->pji', by, dx).reshape(-1, 16)*length
    yp = np.einsum('pj,pi->pji', dy, bx).reshape(-1, 16)*length
    np.testing.assert_allclose(xp, operators[:, 0, 4:52:3], atol=1.e-12, rtol=0.)
    np.testing.assert_allclose(yp, operators[:, 3, 4:52:3], atol=1.e-12, rtol=0.)
    return np.einsum('pj,pi->pji', by, bx).reshape(-1, 16)


def TestModel(base, coefficients, points):
    """Размещает новые точки бетона в исходном базисе. Арматура остаётся в своих точках."""
    count = len(points)
    concrete = np.column_stack((points, np.zeros((count, 6))))
    steel = base['points'][base['concrete']:]
    stencil = REPLAY['TestCubicBasis'](concrete)@coefficients
    raw = np.concatenate((stencil.reshape(count, 9, 60), base['raw_operators'][base['concrete']:]))
    operators = .5*(TestEndOperators(raw, -1)+TestEndOperators(raw, 1))
    return dict(base, points=np.vstack((concrete, steel)), concrete=count, raw_operators=raw, operators=operators)


def TestWeakHistory(model, fields, applied, material, *, concrete_response=None):
    """Интегрирует 56 уравнений, четыре связи и шесть результирующих из откликов OpenSees."""
    concrete = model['concrete']
    weight = model['points'][:, 2]/model['area']
    active = weight > 0.
    concrete_count = int(np.count_nonzero(active[:concrete]))
    steel_count = len(active)-concrete
    center_operators = model['operators'][active]
    points = model['points'][active]
    shape = TestShapes(points, center_operators, model['length'])
    weighted_shape = shape*weight[active, None]
    x, y = ((points[:, :2]-model['center'])/model['length']).T
    central = np.zeros((len(fields), 56))
    axial = np.zeros_like(central)
    force_current = None
    for side in (-1, 0, 1):
        actual = model if side == 0 else dict(model, operators=TestEndOperators(model['raw_operators'], side))
        concrete_stress = np.empty((len(fields), concrete_count, 6))
        steel_stress = np.empty((len(fields), steel_count, 6))
        force, _, _ = REPLAY['TestReplay'](actual, fields, material, concrete_stresses=concrete_stress,
                                           steel_stresses=steel_stress)
        if concrete_response is not None:
            concrete_response[side] = concrete_stress
        stress = np.concatenate((concrete_stress, steel_stress), axis=1)
        if side == 0:
            force_current = force
            central[:, :52] = (stress*weight[active][None, :, None]).reshape(len(fields), -1) @ (
                center_operators[:, :, :52].reshape(-1, 52))
            continue
        sign = side/(2.*HALF_STATION)
        axial[:, 4:52:3] -= sign*(stress[:, :, 4]@weighted_shape)
        axial[:, 5:52:3] -= sign*(stress[:, :, 5]@weighted_shape)
        axial[:, 6:52:3] -= sign*(stress[:, :, 2]@weighted_shape)
        axial[:, 52:56] += sign*(stress*weight[active][None, :, None]).reshape(len(fields), -1) @ (
            center_operators[:, :, :4].reshape(-1, 4))

    # Только бетон участвует в связях среднего перемещения и поворота.
    weights = weighted_shape[:concrete_count]
    average = weights.sum(axis=0)
    gauge = np.zeros((52, 4))
    gauge[4:52:3, 0] = average
    gauge[5:52:3, 1] = average
    gauge[6:52:3, 2] = average
    gauge[4:52:3, 3] = (-y[:concrete_count])@weights
    gauge[5:52:3, 3] = x[:concrete_count]@weights
    equations = np.zeros((len(fields), 60))
    equations[:, :56] = central+axial
    equations[:, :52] += fields[:, 56:]@gauge.T
    equations[:, 56:] = (fields[:, :52]@gauge)*material[0]
    equations[:, 0] -= applied[:, 0]/model['area']
    equations[:, 1:4] -= applied[:, 1:4]/(model['area']*model['length'])
    equations[:, 53] -= applied[:, 5]/model['area']
    equations[:, 54] -= applied[:, 4]/model['area']
    return equations, force_current, central, axial


def TestUniformAxialGradient(model, material):
    """Проверяет знак градиентного члена на упругом поле с известным постоянным градиентом."""
    count = model['concrete']
    concrete = dict(model, points=model['points'][:count], operators=model['operators'][:count],
                    raw_operators=model['raw_operators'][:count])
    fields = np.zeros((1, 60))
    fields[0, 0] = -1.e-5
    fields[0, 52] = 2.e-6
    equations, forces, _, axial = TestWeakHistory(concrete, fields, np.zeros((1, 6)), material)
    E, nu = material[:2]
    longitudinal = E*(1.-nu)/((1.+nu)*(1.-2.*nu))
    weight = concrete['points'][:, 2].sum()/concrete['area']
    expected_stress = longitudinal*fields[0, 0]*weight
    expected_gradient = longitudinal*fields[0, 52]*weight
    actual = [equations[0, 0], forces[0, 0]/concrete['area'], equations[0, 52],
              axial[0, 6:52:3].sum()]
    predicted = [expected_stress, expected_stress, expected_gradient, -expected_gradient]
    np.testing.assert_allclose(actual, predicted, atol=1.e-9, rtol=0.)
    return float(np.max(abs(np.array(actual)-predicted)))


def TestStatistics(residual, forces, applied, scales, tolerance):
    """Показывает первое превышение допуска и определяющее уравнение в каждой группе."""
    result = {}

    def series(data):
        scaled = abs(data)/tolerance[:, None]
        maxima = scaled.max(axis=1)
        failure = np.flatnonzero(maxima > 1.)
        state, equation = np.unravel_index(np.argmax(scaled), scaled.shape)
        return dict(first=int(failure[0])+1 if len(failure) else None, maximum=float(scaled[state, equation]),
                    maximum_state=int(state)+1, column=int(equation)+1, values=maxima.tolist())

    result['section_rows'] = series(residual[:, :4])
    result['in_plane'] = series(residual[:, 4:52].reshape(len(residual), 16, 3)[:, :, :2].reshape(len(residual), 32))
    result['warping'] = series(residual[:, 6:52:3])
    result['axial_gradients'] = series(residual[:, 52:56])
    result['gauges'] = series(residual[:, 56:])
    result['forces'] = series((forces-applied)/scales)
    result['all'] = series(np.column_stack((residual, (forces-applied)/scales)))
    return result


def TestArchivedHistory(folder, name, truncated=None):
    """Читает непрерывный префикс полей и его нагрузки из расчёта Excel."""
    raw = folder.read(name+'/History.bin')
    width, = struct.unpack_from('<i', raw)
    fields = np.frombuffer(raw, '<f8', offset=4).reshape(-1, width)
    raw = folder.read(name+'/LoadTrace.bin')
    count, = struct.unpack_from('<i', raw)
    trace = np.frombuffer(raw, '<f8', offset=4).reshape(-1, 2)
    assert width == 60 and count == len(trace) == len(fields)
    assert np.isfinite(fields).all() and np.isfinite(trace).all() and np.all(trace >= 0.)
    return fields[:truncated], trace[:truncated]


def TestRecordedNorm(archive, case, trace, statistics, tolerance, modulus):
    """Сверяет независимые невязки на исходных точках с опубликованными пробами VBA."""
    events = csv.DictReader(archive.read(case+'/FieldTrials.tsv').decode('cp1251').splitlines(), delimiter='\t')
    differences = []
    terminal_control = None
    for event in events:
        index = int(event['prefix'])
        if event['stage'] == 'accept' and index < len(trace):
            assert abs(float(event['lambda'])-trace[index, 1]) < 1.e-11
            detail = event['detail'].split('/')
            workbook_ratio = float(detail[-1].replace(',', '.'))
            predicted = statistics['all']['values'][index]
            if case == 'ColdAll6' and index == len(trace)-1:
                # Последний корректор All6 использует цель 0,995 от предела сжатия 0,001.
                assert detail[0] == '2'
                utilization = float(event['value1'].replace(',', '.'))
                terminal_control = abs(utilization-.995)*.001*modulus/tolerance[index]
                predicted = max(predicted, terminal_control)
            differences.append(abs(workbook_ratio-predicted))
    assert differences and max(differences) < 1.e-6, max(differences)
    return dict(states=len(differences), maximum_difference=max(differences), terminal_control=terminal_control)


def TestErrorTerms(reference, sparse, tolerance, state):
    """Различает вклад центральных напряжений и продольного градиента в ведущем слабом уравнении."""
    residual, central, axial = reference
    _, original_central, original_axial = sparse
    row = int(np.argmax(abs(residual[state, :56])))
    scale = tolerance[state]
    return dict(state=state+1, equation=row+1, ratio=float(residual[state, row]/scale),
                central_difference=float((central[state, row]-original_central[state, row])/scale),
                axial_difference=float((axial[state, row]-original_axial[state, row])/scale))


def TestAudit(ring, trial, output, selected_case=None):
    """Сопоставляет исходную и сгущённые квадратуры на принятых ветвях, не передвигая их поля."""
    operator_names = ('Candidate.bin', 'Contour4.bin', 'Material.bin')
    result = {}
    arrays = {}
    with TemporaryDirectory(dir=output) as temp, ZipFile(ring) as first, ZipFile(trial) as second:
        folder = Path(temp)
        for name in operator_names:
            (folder/name).write_bytes(first.read('Operators/'+name))
        base = REPLAY['TestReadOperators'](folder/'Candidate.bin')
        auxiliary = REPLAY['TestReadOperators'](folder/'Contour4.bin')
        material = REPLAY['TestReadMaterial'](folder/'Material.bin')
        coefficients, operator_error = REPLAY['TestFitOperators'](dict(auxiliary, operators=auxiliary['raw_operators']),
                                                                 [dict(base, operators=base['raw_operators'])])
        center_coefficients, _ = REPLAY['TestFitOperators'](auxiliary, [base])
        plans = {}
        for order in (32, 64):
            dense = REPLAY['TestAnalyticRing'](base, center_coefficients, order)
            plans[order] = TestModel(base, coefficients, dense['points'][:, :3])
        axial_check = TestUniformAxialGradient(plans[32], material)
        replacement = np.frombuffer(second.read('Results/exchange_all.bin'), '<f8').reshape(-1, 3).copy()
        replacement[:, :2] += base['center']
        candidate = TestModel(base, coefficients, replacement)
        cases = [('Qy', second, 'ColdQyFull', candidate, None), ('All6', second, 'ColdAll6', candidate, None),
                 ('QyOldFast', first, 'History', base, 37)]
        for label, source, name, sparse, count in cases:
            if selected_case is not None and label != selected_case:
                continue
            fields, trace = TestArchivedHistory(source, name, count)
            applied, scales, tolerance = LOADS(trace, base, 'Qy' if label.startswith('Qy') else 'All6')
            arrays[label+'_trace'] = trace
            result[label] = dict(states=len(fields), peak_state=int(np.argmax(trace[:, 1]))+1,
                                 operator_error=operator_error, uniform_gradient_error=axial_check,
                                 quadratures={})
            selected = [('sparse', sparse),('dense32', plans[32]),('dense64', plans[64])]
            for quad, model in selected:
                start = perf_counter()
                residual, forces, central, axial = TestWeakHistory(model, fields, applied, material)
                statistics = TestStatistics(residual, forces, applied, scales, tolerance)
                if quad == 'sparse':
                    assert statistics['all']['maximum'] <= 1.+1.e-5
                    original = (residual, central, axial)
                    if source is second:
                        result[label]['workbook_agreement'] = TestRecordedNorm(source, name, trace, statistics,
                                                                               tolerance, material[0])
                else:
                    observed = (residual, central, axial)
                    weak = np.max(abs(residual[:, :56]), axis=1)/tolerance
                    failed = np.flatnonzero(weak > 1.)
                    checkpoints = {'peak': result[label]['peak_state']-1, 'last': len(fields)-1,
                                   'maximum': int(np.argmax(weak))}
                    if len(failed):
                        checkpoints['first'] = int(failed[0])
                    statistics['weak_terms'] = {key:TestErrorTerms(observed, original, tolerance, state)
                                                for key,state in checkpoints.items()}
                result[label]['quadratures'][quad] = statistics
                arrays[label+'_'+quad+'_rows'] = residual
                arrays[label+'_'+quad+'_forces'] = forces
                print(label, quad, statistics['all']['maximum'], statistics['all']['first'],
                      round(perf_counter()-start, 2), flush=True)
    (output/'WeakEquilibrium.json').write_text(json.dumps(result, ensure_ascii=False, indent=2)+'\n', 'utf-8')
    np.savez_compressed(output/'WeakEquilibrium.npz', **arrays)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--ring', type=Path, default=ROOT/'tests/fixtures/CoupledRingFixedField_20261217.zip')
    parser.add_argument('--trial', type=Path, default=ROOT/'tests/fixtures/CoupledRingHistoryWeights_20261217.zip')
    parser.add_argument('--case', choices=('Qy', 'All6', 'QyOldFast'))
    parser.add_argument('--output', type=Path, required=True)
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=True)
    TestAudit(args.ring, args.trial, args.output, args.case)
