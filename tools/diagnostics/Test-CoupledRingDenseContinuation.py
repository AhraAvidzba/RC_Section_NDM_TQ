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

    def Probe(self, field, target, accept=False):
        """Считает пробу из принятой истории и по запросу фиксирует её целиком."""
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
            self.state = state
            self.plastic = self.plastic+delta
            self.backstress = self.backstress+self.hardening*delta
        return residual, errors


class TestClockExpired(Exception):
    """Прерывает только текущую пробу, сохраняя проверенный префикс."""


def TestPhaseStep(system, anchor, anchor_factor, prediction, factor_guess, phase, limit_seconds, distance=None):
    """Решает одну фазовую плоскость. Конечную точку принимает независимая проверка всех уравнений."""
    scale = system.scale
    load_scale = max(abs(factor_guess-anchor_factor), .2)
    before = system.calls
    started = perf_counter()
    if distance is None:
        distance = phase @ ((prediction-anchor)/scale)
    assert distance > 0.
    initial = np.r_[(prediction-anchor)/scale, (factor_guess-anchor_factor)/load_scale]
    equilibrium_scale = .0001 + .001*np.max(abs(system.Target(factor_guess)/system.scales))

    def equations(coordinates):
        if perf_counter() >= limit_seconds:
            raise TestClockExpired()
        field = anchor + scale*coordinates[:60]
        factor = anchor_factor + load_scale*coordinates[60]
        residual, _ = system.Probe(field, system.Target(factor))
        return np.r_[residual/equilibrium_scale, (phase@coordinates[:60]-distance)/distance]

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
    phase_error = abs(phase@coordinates[:60]-distance)/distance
    correction = np.linalg.norm(coordinates[:56]-initial[:56])/np.linalg.norm(initial[:56])
    accepted = bool(factor > 0. and max(use.values()) <= 1. and phase_error < 1.e-4 and correction <= 3.)
    evidence = dict(accepted=accepted, factor=float(factor), phase_error=float(phase_error), correction=float(correction),
                    calls=system.calls-before, seconds=perf_counter()-started, use=use, root_status=int(solution.status))
    return (field, factor) if accepted else None, evidence


def TestSeed(system, fields, trace):
    """Повторяет зафиксированную материальную историю по принятому пути."""
    maximum = 0.
    for field, (fraction, factor) in zip(fields, trace, strict=True):
        _, use = system.Probe(field, system.Target(factor, fraction), accept=True)
        maximum = max(maximum, use['forces'], use['weak'], use['gauge'])
    return maximum


def TestSpatialDistance(system, field, other):
    """Вычисляет тензорную норму приращения деформаций на трёх станциях."""
    strain = system.stations @ (field-other)
    tensor_weight = [1., 1., 1., .5, .5, .5]
    squares = (strain**2)@tensor_weight
    return float(np.sqrt(np.mean(squares @ system.weight)/system.weight.sum()))


def TestContinuation(system, fields, trace, prefix, last, seconds):
    """Проверяет историю и заново решает заданные фазовые шаги без замены равновесия прогнозом."""
    deadline = perf_counter()+seconds
    accepted, path, attempts = list(fields[:prefix]), trace[:prefix].tolist(), []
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


def TestVbaHistory(system, folder, trial_number, reference, reference_trace, seconds):
    """Проверяет принятую ветвь VBA или решает отдельную плоскость из её журнала заново."""
    started = perf_counter()
    reader = run_path(str(HERE/'Test-CoupledFieldContinuationTrace.py'))
    fields, trace = reader['test_history'](folder)
    np.testing.assert_array_equal(fields[:33], reference[:33])
    np.testing.assert_array_equal(trace[:33], reference_trace[:33])
    if trial_number == 0:
        maximum = TestSeed(system, fields, trace)
        return fields, trace, dict(prefix=len(fields), prefix_maximum=maximum, attempts=[], finish='VBA history verified')
    records, count = reader['test_frozen_records'](folder, trace, fields)
    entry, = [item for item in records if item['trial'] == trial_number]
    prefix = entry['prefix']
    assert prefix >= 33 and count >= len(records)
    width = fields.shape[1]
    offset = (entry['record']-1)*(44+16*width)
    phase, forecast = np.frombuffer((folder/'FrozenPhases.bin').read_bytes(), '<f8',
                                    offset=offset+44, count=2*width).reshape(2, width)
    maximum = TestSeed(system, fields[:prefix], trace[:prefix])
    phase_scaled = phase*system.scale
    norm = np.linalg.norm(phase_scaled)
    work, evidence = TestPhaseStep(system, fields[prefix-1], entry['lambda_anchor'], forecast, entry['guess'],
                                  phase_scaled/norm, started+seconds, entry['requested_plane_advance']/norm)
    evidence.update(trial=trial_number, record=entry['record'], plane_advance=entry['requested_plane_advance'],
                    forecast_factor=entry['guess'])
    print('VBA plane', evidence, flush=True)
    if work is not None:
        field, factor = work
        evidence.update(accepted_movement=TestSpatialDistance(system, fields[prefix-1], field),
                        forecast_correction=TestSpatialDistance(system, forecast, field))
        system.Probe(field, system.Target(factor), accept=True)
        fields = np.vstack((fields[:prefix], field))
        trace = np.vstack((trace[:prefix], [1., factor]))
    else:
        fields, trace = fields[:prefix], trace[:prefix]
    report = dict(prefix=prefix, prefix_maximum=maximum, attempts=[evidence],
                  finish='VBA phase resolved' if work is not None else evidence.get('reason', 'Unresolved VBA phase'))
    return fields, trace, report


def TestSaveHistory(folder, fields, trace):
    """Сохраняет только принятые состояния в совместимом формате независимых проверок."""
    (folder/'History.bin').write_bytes(struct.pack('<i', fields.shape[1])+fields.astype('<f8').tobytes())
    (folder/'LoadTrace.bin').write_bytes(struct.pack('<i', len(trace))+trace.astype('<f8').tobytes())


def TestRun(output, order, verify_order, prefix, last, seconds, vba_history, trial_number, reference_history=None):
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
            expected, _, _ = WEAK['LOADS'](np.ones((1, 2)), base, load_path)
            supplied = [float(values[f'DirectTarget{component}']) for component in range(1, 7)]
            np.testing.assert_allclose(supplied, expected[0], atol=1.e-5, rtol=0.)
        if vba_history is None and not 2 <= prefix < last <= len(fields):
            raise ValueError(f'Некорректный диапазон фазовых шагов {prefix}..{last} для истории из {len(fields)} полей.')
        chosen = REPLAY['TestAnalyticRing'](base, central, order)
        old_concrete = base['points'][:base['concrete'], :3]
        boundary = old_concrete[old_concrete[:, 2] == 0.]
        assert len(boundary) > 0
        model = WEAK['TestModel'](base, coefficients, np.vstack((chosen['points'][:, :3], boundary)))
        system = TestRingEquations(model, material, TestKernel(folder, material), load_path)
        if vba_history is None:
            solved, path, report = TestContinuation(system, fields, trace, prefix, last, seconds)
        else:
            solved, path, report = TestVbaHistory(system, vba_history, trial_number, fields, trace, seconds)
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
                      native=stats)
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
    history = parser.add_mutually_exclusive_group()
    history.add_argument('--vba-history', type=Path, help='Папка истории VBA и FrozenPhases.bin')
    history.add_argument('--from-history', type=Path, help='Папка с полями и нагрузкой для нового продолжения')
    parser.add_argument('--trial', type=int, default=3, help='Номер пробы в журнале VBA или 0 для повтора принятой ветви')
    args = parser.parse_args()
    if args.last <= args.prefix or not 1. <= args.seconds <= 240.:
        parser.error('Конечный индекс должен превышать начальный. Допустимый срок от 1 до 240 с.')
    args.output.mkdir(parents=True, exist_ok=True)
    TestRun(args.output, args.order, args.verify_order, args.prefix, args.last, args.seconds, args.vba_history, args.trial, args.from_history)
