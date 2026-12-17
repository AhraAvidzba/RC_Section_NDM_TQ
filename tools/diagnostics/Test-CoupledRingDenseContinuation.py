"""ДЛЯ ТЕСТОВ. Заново решает слабое равновесие кольца на плотной квадратуре от подтверждённого префикса."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct
from tempfile import TemporaryDirectory
from time import perf_counter
from zipfile import ZipFile

import numpy as np
from scipy.optimize import root


ROOT = Path(__file__).resolve().parents[2]
HERE = Path(__file__).resolve().parent
WEAK = run_path(str(HERE/'Test-CoupledRingWeakEquilibrium.py'))
REPLAY = WEAK['REPLAY']
HALF_STATION = WEAK['HALF_STATION']


def TestKernel(folder, material):
    """Готовит проверенный NumPy-закон ASD из ранее сохранённой независимой реализации."""
    bundle = ROOT/'tests/fixtures/CoupledASDRawCompressionMx_20261202.zip'
    prefix = 'Full/Fixture/NativeAudit/'
    names = ('TestASDClosedVectorKernel.py', 'TestPinnedSection.py')
    with ZipFile(bundle) as archive:
        for name in names:
            (folder/name).write_bytes(archive.read(prefix+name))
    kernel = run_path(str(folder/names[0]))['TestASDClosedVectorKernel']
    modulus, poisson, tables, _ = material
    contract = dict(concrete_E_MPa=modulus, poisson=poisson, uniaxial_tables=tables)
    prepared = {}
    for kind, curve in tables.items():
        prepared[kind+'e'] = curve[:, 0]
        prepared[kind+'s'] = curve[:, 1]
        prepared[kind+'q'] = curve[:, 1]/(1.-curve[:, 2])
    return kernel(contract, prepared)


class TestRingEquations:
    """Держит неизменяемые операторы и продвигает материальные состояния только при приёмке."""

    def __init__(self, model, material, kernel, load_path='Qy'):
        self.kernel = kernel
        self.model = model
        self.concrete = model['concrete']
        self.axes = model['points'][self.concrete:, 3:]
        self.weight = model['points'][:, 2]/model['area']
        assert np.all(self.weight >= 0.) and np.any(self.weight > 0.)
        self.x, self.y = ((model['points'][:, :2]-model['center'])/model['length']).T
        self.stations = np.stack((WEAK['TestEndOperators'](model['raw_operators'], -1), model['operators'],
                                  WEAK['TestEndOperators'](model['raw_operators'], 1)))
        self.kinematics = self.stations.reshape(-1, 60).copy()
        self.state = kernel.InitialTest((3, len(self.weight)))
        steel = material[-1]
        self.Es = steel[3, 1]/steel[3, 0]
        self.yield_c, self.yield_t = steel[1, 1], steel[3, 1]
        slope = (steel[-1, 1]-steel[-2, 1])/(steel[-1, 0]-steel[-2, 0])
        self.hardening = slope/(1.-slope/self.Es)
        self.steel_bounds = steel[[0, -1], 0]
        self.plastic = np.zeros((3, len(self.axes)))
        self.backstress = np.zeros_like(self.plastic)
        self.scales = model['area']*np.array([1., model['length'], model['length'], model['length'], 1., 1.])
        self.area = model['area']
        self.modulus = material[0]
        self.calls = 0
        self.last_use = None
        self.last_compression_location = None
        components, _, _ = WEAK['LOADS'](np.eye(2), model, load_path)
        self.offset, self.direction = components

        shape = WEAK['TestShapes'](model['points'], model['operators'], model['length'])
        weighted_shape = shape*self.weight[:, None]
        self.central = (model['operators'][:, :, :52]*self.weight[:, None, None]).reshape(-1, 52)
        self.axial = np.zeros((len(self.weight), 6, 56))
        self.axial[:, 4, 4:52:3] = -weighted_shape
        self.axial[:, 5, 5:52:3] = -weighted_shape
        self.axial[:, 2, 6:52:3] = -weighted_shape
        self.axial[:, :, 52:] = model['operators'][:, :, :4]*self.weight[:, None, None]
        self.axial = self.axial.reshape(-1, 56)
        concrete_shape = weighted_shape[:self.concrete]
        average = concrete_shape.sum(axis=0)
        self.gauge = np.zeros((52, 4))
        self.gauge[4:52:3, 0] = average
        self.gauge[5:52:3, 1] = average
        self.gauge[6:52:3, 2] = average
        self.gauge[4:52:3, 3] = -self.y[:self.concrete]@concrete_shape
        self.gauge[5:52:3, 3] = self.x[:self.concrete]@concrete_shape
        self.scale = np.r_[.001/np.max(abs(self.stations[..., :56]), axis=(0, 1, 2)), np.full(4, .05)]

    def Target(self, factor, fraction=1.):
        """Возвращает нагрузку в численном начале, включая перенос поперечных сил в кручение."""
        return fraction*self.offset + factor*self.direction

    def Probe(self, field, target, accept=False, *, replay_material=False):
        """Считает пробу и при повторе переносит подтверждённое поле в материальные точки."""
        self.calls += 1
        strain = (self.kinematics@field).reshape(3, -1, 6)
        stress, state = self.kernel.SingleTest(strain, self.state)
        steel_strain = np.einsum('spc,pc->sp', strain[:, self.concrete:], self.axes)
        steel_trial = self.Es*(steel_strain-self.plastic)
        relative = steel_trial-self.backstress
        delta = (relative-np.clip(relative, self.yield_c, self.yield_t))/(self.Es+self.hardening)
        steel = steel_trial - self.Es*delta
        stress[:, self.concrete:] = steel[..., None]*self.axes[None, :, :]-stress[:, self.concrete:]
        center = stress[1]
        difference = (stress[2]-stress[0])/(2.*HALF_STATION)
        residual = np.zeros(60)
        residual[:56] = difference.ravel()@self.axial
        residual[:52] += center.ravel()@self.central + self.gauge@field[56:]
        residual[56:] = (field[:52]@self.gauge)*self.modulus
        used = target/self.scales
        residual[:4] -= used[:4]
        residual[53] -= used[5]
        residual[54] -= used[4]
        w = self.weight
        zz, xz, yz = center[:, 2], center[:, 4], center[:, 5]
        forces = np.array([w@zz, (w*self.y)@zz,(w*self.x)@zz,w@(self.x*yz-self.y*xz),w@xz,w@yz])
        tolerance = .0001 + .001*np.max(abs(used))
        compression = state[2][1, :, :self.concrete]
        utilization = float(np.max(compression))/.001
        steel_usage = np.where(steel_strain >= 0., steel_strain/self.steel_bounds[1],
                               steel_strain/self.steel_bounds[0]).max()
        errors = dict(weak=float(np.max(abs(residual[:56]))/tolerance), gauge=float(np.max(abs(residual[56:]))/tolerance),
                      forces=float(np.max(abs(forces-used))/tolerance), concrete=utilization, steel=float(steel_usage))
        if accept:
            assert max(errors.values()) <= 1.+1.e-7, errors
        if accept or replay_material:
            self.state = state
            self.plastic = self.plastic+delta
            self.backstress = self.backstress+self.hardening*delta
            self.last_use = errors
            station, point = np.unravel_index(compression.argmax(), compression.shape)
            self.last_compression_location = dict(station=int(station)-1, point=int(point)+1,
                                                  boundary=bool(self.weight[point] == 0.))
        return residual, errors


class TestClockExpired(Exception):
    """Прерывает только текущую пробу, сохраняя проверенный префикс."""


def TestPhaseStep(system, anchor, anchor_factor, prediction, factor_guess, phase, limit_seconds, distance=None, material_target=None):
    """Решает равновесие на фазовой плоскости или при заданном использовании сжатия."""
    scale = system.scale
    load_scale = max(abs(factor_guess-anchor_factor), .2)
    before = system.calls
    started = perf_counter()
    if material_target is not None:
        distance = material_target-system.last_use['concrete']
    elif distance is None:
        distance = phase @ ((prediction-anchor)/scale)
    assert distance > 0.
    initial = np.r_[(prediction-anchor)/scale, (factor_guess-anchor_factor)/load_scale]
    equilibrium_scale = .0001 + .001*np.max(abs(system.Target(factor_guess)/system.scales))

    def control(coordinates, use):
        if material_target is not None:
            return (use['concrete']-material_target)/distance
        return (phase@coordinates[:60]-distance)/distance

    def equations(coordinates):
        if perf_counter() >= limit_seconds:
            raise TestClockExpired()
        field = anchor + scale*coordinates[:60]
        factor = anchor_factor + load_scale*coordinates[60]
        residual, use = system.Probe(field, system.Target(factor))
        return np.r_[residual/equilibrium_scale, control(coordinates, use)]

    try:
        solution = root(equations, initial, method='hybr',
                        options=dict(xtol=1.e-8, maxfev=190, eps=1.e-11, diag=np.ones(61)))
    except TestClockExpired:
        return None, dict(reason='TimeOut', seconds=perf_counter()-started, calls=system.calls-before)
    coordinates = solution.x
    field = anchor + scale*coordinates[:60]
    factor = anchor_factor + load_scale*coordinates[60]
    _, use = system.Probe(field, system.Target(factor))
    if perf_counter() >= limit_seconds:
        return None, dict(reason='TimeOut', seconds=perf_counter()-started, calls=system.calls-before)
    phase_error = abs(control(coordinates, use))
    correction = np.linalg.norm(coordinates[:56]-initial[:56])/np.linalg.norm(initial[:56])
    accepted = bool(factor > 0. and max(use.values()) <= 1. and phase_error < 1.e-4 and correction <= 3.)
    evidence = dict(accepted=accepted, factor=float(factor), phase_error=float(phase_error), correction=float(correction),
                    calls=system.calls-before, seconds=perf_counter()-started, use=use, root_status=int(solution.status))
    return (field, factor) if accepted else None, evidence


def TestSeed(system, fields, trace, before_accept=None):
    """Повторяет зафиксированную материальную историю по принятому пути."""
    maximum = 0.
    for index, (field, (fraction, factor)) in enumerate(zip(fields, trace, strict=True), 1):
        if before_accept is not None:
            before_accept(index-1)
        try:
            _, use = system.Probe(field, system.Target(factor, fraction), accept=True)
        except AssertionError as error:
            raise AssertionError(f'Не подтверждено поле префикса № {index}: {error}') from error
        maximum = max(maximum, use['forces'], use['weak'], use['gauge'])
    return maximum


def TestSpatialDistance(system, field, other):
    """Вычисляет тензорную норму приращения деформаций на трёх станциях."""
    strain = system.stations @ (field-other)
    tensor_weight = [1., 1., 1., .5, .5, .5]
    squares = (strain**2)@tensor_weight
    return float(np.sqrt(np.mean(squares @ system.weight)/system.weight.sum()))


def TestLoadSensitivity(system, fields, trace, index):
    """Независимо оценивает ошибку lambda по численной касательной той же точки и истории."""
    field, factor = fields[index], trace[index, 1]
    movement = fields[index-1]-fields[index-2]
    tensor = (system.stations@movement)*np.array([1., 1., 1., .5, .5, .5])
    tensor *= system.weight[None, :, None]
    plane = np.einsum('spci,spc->i', system.stations, tensor)/(3.*system.weight.sum())
    plane /= np.sqrt(plane@movement)
    target = system.Target(factor)
    residual, _ = system.Probe(field, target)
    load_derivative = np.zeros(60)
    direction = system.direction/system.scales
    load_derivative[:4] = -direction[:4]
    load_derivative[[53, 54]] = -direction[[5, 4]]
    rhs = np.zeros(61)
    rhs[-1] = 1.
    point_bounds = np.maximum(.0001, np.r_[abs(residual), 0.])
    matrix = np.zeros((3, 61, 61))
    matrix[:, -1, :60] = plane*system.scale*system.modulus
    matrix[:, :60, -1] = load_derivative
    estimates = []
    for increment in (.0001, .00002, .000004):
        for degree in range(60):
            probe = field.copy()
            probe[degree] += increment*system.scale[degree]
            plus, _ = system.Probe(probe, target)
            probe[degree] = field[degree]-increment*system.scale[degree]
            minus, _ = system.Probe(probe, target)
            matrix[0, :60, degree] = (plus-minus)/(2.*increment)
            matrix[1, :60, degree] = (plus-residual)/increment
            matrix[2, :60, degree] = (residual-minus)/increment
        values = []
        for linearization in matrix:
            adjoint = np.linalg.solve(linearization.T, rhs)
            values.append(float(abs(adjoint)@point_bounds + 2.e-12*(1.+abs(factor))))
        estimates.append(dict(normalized_increment=increment, centered=values[0], forward=values[1], backward=values[2]))
    maximum = max(max(row[key] for key in ('centered', 'forward', 'backward')) for row in estimates)
    return dict(state=index+1, factor=float(factor), estimates=estimates, conservative=maximum)


def TestDropSensitivity(system, fields, trace):
    """Оценивает отделение фактического спада от локальной погрешности двух равновесий."""
    variable = np.flatnonzero(trace[:, 0] == 1.)
    peak = int(variable[trace[variable, 1].argmax()])
    tail = len(trace)-1
    assert 2 <= peak < tail and trace[tail, 0] == 1.
    estimates = []

    def measure(index):
        if index in (peak, tail):
            estimates.append(TestLoadSensitivity(system, fields, trace, index))

    maximum = TestSeed(system, fields, trace, before_accept=measure)
    top, following = estimates
    separation = .95*(top['factor']-top['conservative']) - (following['factor']+following['conservative'])
    return maximum, dict(peak=top, following=following, required_drop=.05, separation=separation,
                         numerical_drop_confirmed=separation >= 0.)


def TestContinuation(system, fields, trace, prefix, last, seconds, accepted_prefix=None):
    """Проверяет историю и заново решает заданные фазовые шаги без замены равновесия прогнозом."""
    deadline = perf_counter()+seconds
    initial_fields, initial_loads = accepted_prefix if accepted_prefix is not None else (fields[:prefix], trace[:prefix])
    accepted, path, attempts = list(initial_fields), initial_loads.tolist(), []
    initial_error = TestSeed(system, accepted, path)
    assert path[-1][0] == 1.
    print('Prefix', prefix, 'maximum ratio', initial_error, flush=True)
    finish = 'Phase sequence complete'
    for j in range(prefix, last):
        template = (fields[j]-fields[j-1])/system.scale
        phase = template[:56]/np.linalg.norm(template[:56])
        previous = accepted[-1]
        previous_factor = path[-1][1]
        span = np.linalg.norm(template[:56])
        projection = phase@((fields[j]-previous)/system.scale)[:56]
        advance = max(projection, .5*span)
        base_prediction = fields[j] + (advance-projection)*np.r_[phase, np.zeros(4)]*system.scale
        for division in (1, 2, 4, 8):
            prediction = previous+(base_prediction-previous)/division
            factor_guess = previous_factor+(trace[j, 1]-previous_factor)/division
            full_phase = np.r_[phase, np.zeros(4)]
            proposal, evidence = TestPhaseStep(system, previous, previous_factor, prediction, factor_guess, full_phase, deadline)
            evidence.update(reference_state=j+1, division=division)
            attempts.append(evidence)
            print(j+1, division, evidence, flush=True)
            if proposal is not None:
                field, factor = proposal
                system.Probe(field, system.Target(factor), accept=True)
                accepted.append(field)
                path.append([1., factor])
                break
            if perf_counter() >= deadline:
                break
        if proposal is None:
            finish = 'TimeOut' if perf_counter() >= deadline else 'Unresolved phase'
            break
    return np.array(accepted), np.array(path), dict(prefix=prefix, prefix_maximum=initial_error, finish=finish,
                                                   attempts=attempts)


def TestMaterialContinuation(system, fields, trace, prefix, last, seconds):
    """От принятой истории независимо уточняет подход к активному пределу сжатия бетона."""
    deadline = perf_counter()+seconds
    solved, loads, report = TestContinuation(system, fields, trace, prefix, last-1, seconds)
    if report['finish'] != 'Phase sequence complete':
        return solved, loads, report
    accepted, path = list(solved), loads.tolist()
    assert path[-1][0] == 1. and system.last_use['concrete'] < .995
    ratio_before = system.last_use['concrete']
    prediction = fields[last-1]
    guess = trace[last-1, 1]
    attempts = []
    for utilization in (.995, .999):
        origin, factor = accepted[-1], path[-1][1]
        proposal, evidence = TestPhaseStep(system, origin, factor, prediction, guess, None, deadline, material_target=utilization)
        evidence['target_concrete'] = utilization
        attempts.append(evidence)
        print('Compression', evidence, flush=True)
        if proposal is None:
            break
        field, attained = proposal
        system.Probe(field, system.Target(attained), accept=True)
        accepted.append(field)
        path.append([1., attained])
        if utilization == .995:
            step = (.999-.995)/(.995-ratio_before)
            prediction = field+step*(field-origin)
            guess = attained+step*(attained-factor)
    verified = len(path) == last+1
    report['finish'] = 'Material neighborhood verified' if verified else attempts[-1].get('reason', 'Unresolved material point')
    report['material_attempts'] = attempts
    if verified:
        report['relative_load_change_between_strains'] = abs(path[-1][1]-path[-2][1])/path[-1][1]
    return np.array(accepted), np.array(path), report


def TestVbaHistory(system, folder, trial_number, reference, reference_trace, seconds, divisions=(1,), use_secant=False,
                   record_number=None):
    """Проверяет принятую ветвь VBA или решает отдельную плоскость из её журнала заново."""
    started = perf_counter()
    reader = run_path(str(HERE/'Test-CoupledFieldContinuationTrace.py'))
    fields, trace = reader['test_history'](folder)
    np.testing.assert_array_equal(fields[:33], reference[:33])
    np.testing.assert_array_equal(trace[:33], reference_trace[:33])
    if trial_number == 0 and record_number is None:
        maximum = TestSeed(system, fields, trace)
        return fields, trace, dict(prefix=len(fields), prefix_maximum=maximum, attempts=[], finish='VBA history verified')
    records, count = reader['test_frozen_records'](folder, trace, fields)
    key, number = ('trial', trial_number) if record_number is None else ('record', record_number)
    matches = [item for item in records if item[key] == number]
    if len(matches) != 1:
        raise ValueError(f'Число подходящих плоскостей по {key} {number}: {len(matches)}. Укажите точный --record.')
    entry, = matches
    prefix = entry['prefix']
    assert prefix >= 33 and count >= len(records)
    width = fields.shape[1]
    offset = (entry['record']-1)*(44+16*width)
    phase, forecast = np.frombuffer((folder/'FrozenPhases.bin').read_bytes(), '<f8',
                                    offset=offset+44, count=2*width).reshape(2, width)
    maximum = TestSeed(system, fields[:prefix], trace[:prefix])
    phase_scaled = phase*system.scale
    norm = np.linalg.norm(phase_scaled)
    anchor, anchor_factor = fields[prefix-1], entry['lambda_anchor']
    if use_secant:
        movement = anchor-fields[prefix-2]
        assert entry['incoming_projection'] > 0.
        extension = entry['requested_plane_advance']/entry['incoming_projection']
        forecast = anchor+extension*movement
        forecast_factor = anchor_factor+extension*(anchor_factor-entry['previous_lambda'])
    else:
        forecast_factor = entry['guess']
    attempts = []
    for division in divisions:
        prediction, guess = forecast, forecast_factor
        if division > 1:
            prediction = anchor+(forecast-anchor)/division
            guess = anchor_factor+(forecast_factor-anchor_factor)/division
        advance = entry['requested_plane_advance']/division
        work, evidence = TestPhaseStep(system, anchor, anchor_factor, prediction, guess, phase_scaled/norm,
                                      started+seconds, advance/norm)
        evidence.update(trial=entry['trial'], record=entry['record'], division=division, plane_advance=advance,
                        forecast_factor=guess, seed='secant' if use_secant else 'frozen')
        attempts.append(evidence)
        print('VBA plane', evidence, flush=True)
        if work is not None or perf_counter() >= started+seconds:
            break
    if work is not None:
        field, factor = work
        evidence.update(accepted_movement=TestSpatialDistance(system, fields[prefix-1], field),
                        forecast_correction=TestSpatialDistance(system, prediction, field))
        system.Probe(field, system.Target(factor), accept=True)
        fields = np.vstack((fields[:prefix], field))
        trace = np.vstack((trace[:prefix], [1., factor]))
    else:
        fields, trace = fields[:prefix], trace[:prefix]
    report = dict(prefix=prefix, prefix_maximum=maximum, attempts=attempts,
                  finish='VBA phase resolved' if work is not None else evidence.get('reason', 'Unresolved VBA phase'))
    return fields, trace, report


def TestSaveHistory(folder, fields, trace):
    """Сохраняет только принятые состояния в совместимом формате независимых проверок."""
    (folder/'History.bin').write_bytes(struct.pack('<i', fields.shape[1])+fields.astype('<f8').tobytes())
    (folder/'LoadTrace.bin').write_bytes(struct.pack('<i', len(trace))+trace.astype('<f8').tobytes())


def TestRun(output, order, verify_order, prefix, last, seconds, vba_history, trial_number, reference_history=None,
            material_end=False, replay_only=False, measure_drop=False, phase_divisions=(1,), use_secant=False,
            record_number=None, prefix_history=None):
    """Решает опыт и независимо повторяет историю с OpenSees на той же или более плотной квадратуре."""
    root = ROOT/'tests/fixtures'
    with TemporaryDirectory(dir=output) as temp, ZipFile(root/'CoupledRingFixedField_20261217.zip') as ring, \
            ZipFile(root/'CoupledRingHistoryWeights_20261217.zip') as trial:
        folder = Path(temp)
        for name in ('Candidate.bin', 'Contour4.bin', 'Material.bin'):
            (folder/name).write_bytes(ring.read('Operators/'+name))
        base = REPLAY['TestReadOperators'](folder/'Candidate.bin')
        auxiliary = REPLAY['TestReadOperators'](folder/'Contour4.bin')
        coefficients, _ = REPLAY['TestFitOperators'](dict(auxiliary, operators=auxiliary['raw_operators']),
                                                     [dict(base, operators=base['raw_operators'])])
        central, _ = REPLAY['TestFitOperators'](auxiliary, [base])
        material = REPLAY['TestReadMaterial'](folder/'Material.bin')
        load_path = 'Qy'
        if reference_history is None:
            fields, trace = WEAK['TestArchivedHistory'](trial, 'ColdQyFull')
        else:
            reader = run_path(str(HERE/'Test-CoupledFieldContinuationTrace.py'))
            fields, trace = reader['test_history'](reference_history)
            values = dict(line.split('=', 1) for line in (reference_history/'Trace.txt').read_text('utf-8-sig').splitlines() if '=' in line)
            assert values['Path'] in ('LambdaQx', 'LambdaQy', 'LambdaAll6')
            load_path = values['Path'][6:]
            if 'StartFields' in values:
                resume_prefix = int(values['StartFields'])
                if not 3 <= resume_prefix <= len(fields):
                    raise ValueError(f'Некорректная длина префикса VBA: {resume_prefix}.')
                if not replay_only and vba_history is None and prefix < resume_prefix:
                    raise ValueError(f'Для продолжения восстановленной ветви нужен префикс от {resume_prefix} полей.')
            else:
                expected, _, _ = WEAK['LOADS'](np.ones((1, 2)), base, load_path)
                supplied = [float(values[f'DirectTarget{component}']) for component in range(1, 7)]
                np.testing.assert_allclose(supplied, expected[0], atol=1.e-5, rtol=0.)
        if vba_history is None and not replay_only and not 2 <= prefix < last <= len(fields):
            raise ValueError(f'Некорректный диапазон фазовых шагов {prefix}..{last} для истории из {len(fields)} полей.')
        chosen = REPLAY['TestAnalyticRing'](base, central, order)
        old_concrete = base['points'][:base['concrete'], :3]
        boundary = old_concrete[old_concrete[:, 2] == 0.]
        assert len(boundary) > 0
        model = WEAK['TestModel'](base, coefficients, np.vstack((chosen['points'][:, :3], boundary)))
        system = TestRingEquations(model, material, TestKernel(folder, material), load_path)
        if replay_only:
            solved, path = fields, trace
            if measure_drop:
                maximum, sensitivity = TestDropSensitivity(system, fields, trace)
            else:
                maximum = TestSeed(system, fields, trace)
            report = dict(prefix=len(fields), prefix_maximum=maximum, finish='VBA history verified', attempts=[])
            if measure_drop:
                report['drop_sensitivity'] = sensitivity
        elif material_end:
            solved, path, report = TestMaterialContinuation(system, fields, trace, prefix, last, seconds)
        elif vba_history is not None:
            solved, path, report = TestVbaHistory(system, vba_history, trial_number, fields, trace, seconds,
                                                 phase_divisions, use_secant, record_number)
        else:
            accepted_prefix = None
            common_prefix = prefix
            if prefix_history is not None:
                previous = json.loads((prefix_history/'Continuation.json').read_text('utf-8'))
                if (previous['order'], previous['load_path'], previous['states']) != (order, load_path, prefix):
                    raise ValueError('Квадратура, путь или длина сохранённой истории не совпадают с заданием.')
                accepted_prefix = reader['test_history'](prefix_history)
                common_prefix = previous.get('common_prefix', previous['prefix'])
                assert 2 <= common_prefix <= prefix == len(accepted_prefix[0])
                np.testing.assert_array_equal(accepted_prefix[0][:common_prefix], fields[:common_prefix])
                np.testing.assert_array_equal(accepted_prefix[1][:common_prefix], trace[:common_prefix])
            solved, path, report = TestContinuation(system, fields, trace, prefix, last, seconds, accepted_prefix)
            report['common_prefix'] = common_prefix
        TestSaveHistory(output, solved, path)
        try_model = REPLAY['TestAnalyticRing'](base, central, verify_order)
        verification = WEAK['TestModel'](base, coefficients, try_model['points'][:, :3])
        applied, scales, tolerance = WEAK['LOADS'](path, verification, load_path)
        residual, forces, _, _ = WEAK['TestWeakHistory'](verification, solved, applied, material)
        stats = WEAK['TestStatistics'](residual, forces, applied, scales, tolerance)
        peak = int(np.argmax(path[:, 1]))
        report.update(order=order, verify_order=verify_order, boundary_points=len(boundary), load_path=load_path,
                      states=len(path), peak=float(path[peak, 1]),
                      peak_state=peak+1, minimum_after_peak=float(path[peak:, 1].min()), last=float(path[-1, 1]),
                      native=stats, final_material_use={key: system.last_use[key] for key in ('concrete', 'steel')},
                      final_compression_location=system.last_compression_location)
        (output/'Continuation.json').write_text(json.dumps(report, ensure_ascii=False, indent=2)+'\n', 'utf-8')
        print('Result', {name: report[name] for name in ('order','verify_order','states','peak','last','finish')},
              'OpenSees', stats['all']['maximum'], stats['all']['first'], flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--output', type=Path, required=True)
    parser.add_argument('--order', type=int, default=32, choices=(32, 64))
    parser.add_argument('--verify-order', type=int, default=64, choices=(32, 64))
    parser.add_argument('--prefix', type=int, default=33)
    parser.add_argument('--last', type=int, default=40)
    parser.add_argument('--seconds', type=float, default=120.)
    method = parser.add_mutually_exclusive_group()
    method.add_argument('--vba-history', type=Path, help='Папка истории VBA и FrozenPhases.bin')
    method.add_argument('--material-end', action='store_true', help='Уточнить равновесия при использовании сжатия 0,995 и 0,999')
    method.add_argument('--replay-only', action='store_true', help='Проверить все принятые состояния заданной истории')
    parser.add_argument('--from-history', type=Path, help='Папка с полями и нагрузкой для нового продолжения или сверки префикса')
    parser.add_argument('--prefix-history', type=Path, help='Папка уже уравновешенных полей для продолжения по тому же прогнозу')
    parser.add_argument('--measure-drop', action='store_true', help='При проверке истории оценить неопределённость пика и спада')
    selection = parser.add_mutually_exclusive_group()
    selection.add_argument('--trial', type=int, default=3, help='Номер пробы в журнале VBA или 0 для повтора принятой ветви')
    selection.add_argument('--record', type=int, help='Порядковый номер плоскости в FrozenPhases.bin с единицы')
    parser.add_argument('--phase-divisions', type=int, nargs='+', default=(1,),
                        help='Делители хода на параллельной фазовой плоскости пробы VBA')
    parser.add_argument('--secant-seed', action='store_true', help='Начать пробу VBA с секущей двух последних полей')
    args = parser.parse_args()
    if args.last <= args.prefix or not 1. <= args.seconds <= 240.:
        parser.error('Конечный индекс должен превышать начальный. Допустимый срок от 1 до 240 с.')
    if (args.material_end or args.replay_only) and args.from_history is None:
        parser.error('Для проверки материала или всей ветви укажите папку через --from-history.')
    if args.prefix_history is not None and (args.from_history is None or args.material_end or args.replay_only or args.vba_history):
        parser.error('Сохранённый префикс применяется при продолжении по --from-history.')
    if args.measure_drop and not args.replay_only:
        parser.error('Оценка спада требует проверки принятой истории (--replay-only).')
    if any(value < 1 for value in args.phase_divisions):
        parser.error('Делители фазового шага должны быть положительными.')
    if args.secant_seed and args.vba_history is None:
        parser.error('Секущий прогноз требует сохранённой пробы --vba-history.')
    if args.record is not None and (args.record < 1 or args.vba_history is None):
        parser.error('Номер плоскости --record должен быть положительным и требует --vba-history.')
    args.output.mkdir(parents=True, exist_ok=True)
    TestRun(args.output, args.order, args.verify_order, args.prefix, args.last, args.seconds, args.vba_history, args.trial,
            args.from_history, args.material_end, args.replay_only, args.measure_drop, args.phase_divisions,
            args.secant_seed, args.record, args.prefix_history)
