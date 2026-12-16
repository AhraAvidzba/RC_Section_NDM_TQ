"""ДЛЯ ТЕСТОВ: исследует управление текущей мерой сжатия ASD на сохранённой истории, без изменения рабочего закона."""
import argparse
from datetime import datetime
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct
from time import monotonic
from uuid import uuid4
from zipfile import ZipFile

import numpy as np
from scipy.optimize import least_squares


ROOT = Path(__file__).resolve().parents[2]
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ/NativeSpatialArc')


class TestFrozenASDReference:
    """ДЛЯ ТЕСТОВ. Собирает те же 60 уравнений по сохранённым операторам и независимому векторному отклику."""

    def __init__(self, folder, *, concrete_count=None, compression_limit=.001, history=None):
        """Готовит геометрию, обе стали и неизменяемые таблицы один раз; внешний материал нужен только для проверки результата."""
        self.folder = folder
        with np.load(folder/'Scope.npz') as data:
            self.scope = {key: data[key] for key in data.files}
        self.nc = int(self.scope['nc']) if concrete_count is None else concrete_count
        if self.nc <= 0 or not np.isfinite(compression_limit) or compression_limit <= 0.:
            raise ValueError('Ожидаются положительные число бетонных точек и предельная деформация сжатия.')
        self.compression_limit = compression_limit
        self.contract = json.loads((folder/'MaterialContract.json').read_bytes())
        self.dependencies = folder/'NativeAudit'
        self.g, self.L, self.w, self.v, self.coords, self.axis, B, slope = run_path(str(self.dependencies/'Check-TestHardHalfSteps.py'))['TestOperators'](folder/'Reference/Operators.csv', 60, self.nc+20)
        self.op = np.array([B+side*.001*slope for side in (-1, 0, 1)])
        prepared = {}
        for kind in ('T', 'C'):
            table = self.scope['curve_'+kind]
            for column, suffix in enumerate(('e', 's', 'q')):
                prepared[kind+suffix] = table[:, column].tolist()
            prepared[kind+'q'][0] = 0.
        self.kernel = run_path(str(self.dependencies/'TestASDClosedVectorKernel.py'))['TestASDClosedVectorKernel'](self.contract, prepared)
        self.long = self.axis[self.nc:, 2] == 1.
        assert self.long.sum() == 4
        self.TestSetSteelLimits(np.where(self.long, .025, .02), np.where(self.long, .018, .02))
        self.fyt = np.where(self.long[None, :], float(self.scope['fyt']), 240.)
        self.fyc = np.where(self.long[None, :], float(self.scope['fyc']), 240.)
        self.E = 200000.
        self.H = 100./(1.-100./self.E)
        self.area = 1./self.L[0, 0]
        self.length = self.L[0, 0]/self.L[1, 1]
        self.force_scales = self.area*np.array([1., self.length, self.length, self.length, 1., 1.])
        center = np.average(self.coords[:self.nc, :2], axis=0, weights=self.coords[:self.nc, 2])
        self.x, self.y = (self.coords[:, :2]-center).T
        self.offset = np.array([-100000., 2.e6, 1.5e6, 1.105e6, 12000., -9000.])
        self.direction = np.array([0., -8.e6, 0., 0., 0., 0.])
        self.scale = np.r_[.001/np.max(abs(self.op[..., :56]), axis=(0, 1, 2)), np.ones(5)]
        if history is None:
            raw = (folder/'History.bin').read_bytes()
            assert struct.unpack_from('<i', raw)[0] == 60
            self.fields = np.frombuffer(raw, '<f8', offset=4).reshape(-1, 60)
            raw = (folder/'LoadTrace.bin').read_bytes()
            self.trace = np.frombuffer(raw, '<f8', offset=4).reshape(-1, 2)
            assert len(self.fields) == len(self.trace) == 58
        else:
            self.fields, self.trace = history
            if self.fields.shape != (len(self.trace), 60) or self.trace.shape != (len(self.fields), 2) or not len(self.fields):
                raise ValueError('Число состояний, нагрузок и размерность полей не согласованы.')

    def TestSetSteelLimits(self, tension, compression):
        """Задаёт фактические знаковые пределы каждого стержня без изменения закона напряжений."""
        tensile=np.broadcast_to(np.asarray(tension,dtype=float),self.long.shape).copy()
        compressive=np.broadcast_to(np.asarray(compression,dtype=float),self.long.shape).copy()
        if not (np.isfinite(tensile).all() and np.isfinite(compressive).all() and (tensile>0.).all() and (compressive>0.).all()):
            raise ValueError('Пределы деформаций каждого стержня должны быть положительными конечными числами.')
        self.steel_tension_limits=tensile
        self.steel_compression_limits=compressive

    def TestReset(self, count):
        """Повторяет заданный префикс с нулевой историей; не меняет законы и не пропускает состояния."""
        self.state = self.kernel.InitialTest((3, len(self.coords)))
        self.plastic = np.zeros((3, 20))
        self.back = np.zeros((3, 20))
        for field in self.fields[:count]:
            self.previous_state = self.state
            self.TestResponse(field, True)
        self.anchor = self.fields[count-1].copy()
        self.factor = float(self.trace[count-1, 1])

    def TestResponse(self, field, commit=False):
        """Возвращает пробу от неизменной истории; только явный commit продвигает бетон и независимую сталь."""
        strain = self.op@field
        nominal, state = self.kernel.SingleTest(strain, self.state)
        eps = np.einsum('spc,pc->sp', strain[:, self.nc:], self.axis[self.nc:])
        trial = self.E*(eps-self.plastic)
        relative = trial-self.back
        delta = np.where(relative > self.fyt, (relative-self.fyt)/(self.E+self.H), np.where(relative < -self.fyc, (relative+self.fyc)/(self.E+self.H), 0.))
        steel = trial-self.E*delta
        net = nominal.copy()
        net[:, self.nc:] = steel[..., None]*self.axis[None, self.nc:]-nominal[:, self.nc:]
        if commit:
            self.state = state
            self.plastic = self.plastic+delta
            self.back = self.back+self.H*delta
        return net, state, eps

    def TestRawCompression(self, field=None):
        """Вычисляет текущую меру ASD cdf=0; без поля использует принятый эффективный тензор, сохраняя разгрузку."""
        strain, effective, coordinates = self.state
        trial = effective if field is None else effective+np.einsum('ij,...j->...i', self.kernel.D, self.op@field-strain)
        tensor = np.empty((*trial.shape[:-1], 3, 3))
        for component, (i, j) in enumerate(self.kernel.components):
            tensor[..., i, j] = tensor[..., j, i] = trial[..., component]
        values = np.minimum(np.linalg.eigvalsh(tensor), 0.)
        mean = values.mean(axis=-1)
        q = np.sqrt(1.5*np.sum((values-mean[..., None])**2, axis=-1))
        excursion = (3*self.kernel.alpha*mean+q-3*np.maximum(-values[..., -1], 0.))/((1-self.kernel.alpha)*self.kernel.E)
        curve = self.kernel.curves[1]
        plastic = coordinates[1]-curve.value(coordinates[1], curve.effective)/self.kernel.E
        return excursion+plastic

    def TestEvaluate(self, field, factor, *, signed_forces=False):
        """Проверяет слабые уравнения, связи, все усилия и оба знака деформаций стали отдельно от управления."""
        net, state, eps = self.TestResponse(field)
        load = self.offset+factor*self.direction
        weak = self.g@field-self.L@load+np.einsum('pcd,pc->d', self.w, net[1])+np.einsum('pcd,pc->d', self.v, (net[2]-net[0])/.002)
        weights = self.coords[:, 2]
        forces = np.array([weights@net[1, :, 2], (weights*self.y)@net[1, :, 2], (weights*self.x)@net[1, :, 2],
                           weights@(self.x*net[1, :, 5]-self.y*net[1, :, 4]), weights@net[1, :, 4], weights@net[1, :, 5]])
        residual = weak*np.r_[np.ones(56), np.full(4, 30000.)]
        errors = np.array([max(abs(residual[:56])), max(abs(residual[56:])), max(abs((forces-load)/self.force_scales))])
        tolerance = .0001+.001*max(abs((self.L@load)[:56]))
        cuse = float(state[2][1, :, :self.nc].max())/self.compression_limit
        limits = np.where(eps >= 0., self.steel_tension_limits, self.steel_compression_limits)
        suse = float(max((abs(eps)/limits).flat))
        result = residual, errors, tolerance, cuse, suse, state
        if signed_forces:
            return (*result, (forces-load)/self.force_scales)
        return result


class TestFound(Exception):
    """ДЛЯ ТЕСТОВ. Завершает оптимизацию только после отдельной проверки всех уравнений и управления."""


def TestSolveRawControl(model, anchor, factor, station, point, target, seconds, initial=None, physical_tangent=None):
    """Решает одну материальную цель общим неизменным откликом; ни одна внутренняя проба не принимается в историю."""
    started = monotonic()
    best, best_score = None, float('inf')
    evaluations, jacobians = 0, 0

    def TestPhysical(q):
        """Возвращает точные уравнения кандидата и отдельный контроль фактического равновесия."""
        nonlocal evaluations
        if monotonic()-started > seconds:
            raise TimeoutError()
        evaluations += 1
        field = anchor+model.scale[:60]*q[:60]
        trial_factor = factor+q[60]
        r, errors, tolerance, cuse, suse, _ = model.TestEvaluate(field, trial_factor)
        control = 30000.*(model.TestRawCompression(field)[station, point]-target)
        return np.r_[r, control], errors, tolerance, cuse, suse

    def TestResidual(q):
        """Останавливается только при независимом выполнении силового допуска и допуска координаты."""
        nonlocal best, best_score
        r, errors, tolerance, cuse, suse = TestPhysical(q)
        score = max(max(errors)/tolerance, abs(r[-1])/.0001)
        if score < best_score:
            best_score = score
            best = (q.copy(), errors.copy(), float(tolerance), float(cuse), float(suse), float(r[-1]))
        if score <= 1.:
            raise TestFound()
        return r

    def TestJacobian(q):
        """Разностная касательная относится к исходному материалу; точная нагрузочная колонка сохраняет выбранную траекторию."""
        nonlocal jacobians
        jacobians += 1
        if physical_tangent is not None:
            field = anchor + model.scale[:60]*q[:60]
            matrix = physical_tangent(field)*model.scale[:60]
            load = -(model.L@model.direction)*np.r_[np.ones(56), np.full(4, 30000.)]
            return np.column_stack((matrix, np.r_[load, 0.]))
        columns = []
        h = 1.e-6
        for degree in range(60):
            d = np.zeros(61)
            d[degree] = h
            columns.append((TestPhysical(q+d)[0]-TestPhysical(q-d)[0])/(2*h))
        load = -(model.L@model.direction)*np.r_[np.ones(56), np.full(4, 30000.)]
        return np.column_stack((*columns, np.r_[load, 0.]))

    outcome = 'NumFail'
    start = np.zeros(61)
    if initial is not None:
        start[:60] = (initial[:60]-anchor)/model.scale[:60]
        start[60] = np.clip(initial[60], 2.e-8, 100.-1.e-8)-factor
    try:
        least_squares(TestResidual, start, jac=TestJacobian,
                      bounds=(np.r_[np.full(60, -np.inf), -factor+1.e-8], np.r_[np.full(60, np.inf), 100.-factor]),
                      method='trf', x_scale='jac', ftol=1.e-10, xtol=1.e-10, gtol=1.e-10, max_nfev=100)
    except TestFound:
        outcome = 'EquilibriumCandidate'
    except TimeoutError:
        outcome = 'TimeLimit'
    row = dict(outcome=outcome, seconds=monotonic()-started, evaluations=evaluations, jacobians=jacobians, best_score=float(best_score))
    candidate = None
    if best is not None:
        q, errors, tolerance, cuse, suse, control = best
        candidate = np.r_[anchor+model.scale[:60]*q[:60], factor+q[60]]
        row.update(lambda_value=float(candidate[-1]), errors_MPa=errors.tolist(), tolerance_MPa=tolerance,
                   concrete_use=cuse, steel_use=suse, control_error_MPa=control)
    return candidate, row


def TestMinimaxControl(model, anchor, factor, station, point, target, seed, seconds, *, score_limit=1.):
    """Уточняет пробу по наибольшей фактической невязке, включая все шесть усилий и условие управления."""
    from scipy.optimize import linprog

    if not 0. < score_limit <= 1.:
        raise ValueError('Уточняющий порог должен быть положительным и не больше штатного допуска.')
    start = monotonic()
    scale = model.scale[:60]
    q = np.r_[(seed[:-1] - anchor) / scale, seed[-1] - factor]
    radius = min(1., max(.001, np.linalg.norm(q, np.inf)))
    records = []

    def evaluate(position):
        if monotonic() - start > seconds:
            raise TimeoutError
        field = anchor + scale * position[:-1]
        load = factor + position[-1]
        weak, errors, tolerance, concrete, steel, _, forces = model.TestEvaluate(field, load, signed_forces=True)
        control = 30000. * (model.TestRawCompression(field)[station, point] - target)
        residual = np.r_[weak / tolerance, forces / tolerance, control / .0001]
        info = dict(errors_MPa=errors.tolist(), tolerance_MPa=tolerance, concrete_use=concrete, steel_use=steel,
                    lambda_value=float(load), control_error_MPa=float(control), best_score=float(max(abs(residual))))
        return residual, info

    residual, best = evaluate(q)
    outcome = 'NumFail'
    try:
        for _ in range(16):
            if best['best_score'] <= score_limit:
                outcome = 'EquilibriumCandidate'
                break
            h = np.cbrt(np.finfo(float).eps) * np.maximum(1., abs(q))
            tangent = np.column_stack([(evaluate(q + delta)[0] - evaluate(q - delta)[0]) / (2. * width)
                                       for delta, width in zip(np.diag(h), h, strict=True)])
            matrix = np.vstack((tangent, -tangent))
            bounds = [(-radius, radius)] * len(q) + [(0., None)]
            current_load = factor + q[-1]
            bounds[-2] = (max(-radius, 1.e-8 - current_load), min(radius, 100. - current_load))
            linear = linprog(np.r_[np.zeros(len(q)), 1.], A_ub=np.c_[matrix, -np.ones(len(matrix))],
                             b_ub=np.r_[-residual, residual], bounds=bounds, method='highs')
            if not linear.success:
                break
            previous = best['best_score']
            for fraction in (1., .5, .25, .125, .0625):
                proposed = q + fraction * linear.x[:-1]
                trial, info = evaluate(proposed)
                if info['best_score'] < previous:
                    q, residual, best = proposed, trial, info
                    break
            records.append(dict(before=previous, after=best['best_score'], radius=radius))
            if best['best_score'] == previous or fraction < .5:
                radius *= .5
    except TimeoutError:
        outcome = 'TimeLimit'
    if best['best_score'] <= score_limit:
        outcome = 'EquilibriumCandidate'
    best.update(outcome=outcome, seconds=monotonic()-start, corrections=records)
    return np.r_[anchor + scale * q[:-1], factor + q[-1]], best


def TestCreateNativeContext(model, prefix, folder):
    """Готовит самостоятельный нативный контекст на полном исходном префиксе, включая материальные точки нулевого веса."""
    case = folder/'NativeIndependent'
    (case/'Input').mkdir(parents=True, exist_ok=True)
    (case/'Native').mkdir(exist_ok=True)
    (case/'Input/MaterialContract.json').write_text(json.dumps(model.contract), encoding='utf-8')
    source = model.folder/'Reference/Operators.csv'
    (case/'Native/MainCapacity.Operators.csv').write_bytes(source.read_bytes())
    ctx = run_path(str(model.dependencies/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](case, model.nc, source)
    ctx.fy_t, ctx.fy_c, ctx.H = model.fyt, model.fyc, model.H
    for previous in model.fields[:prefix]:
        ctx.ResponseTest(previous, True)
    return ctx


def TestVerifyNative(model, prefix, field, factor, station, point, folder):
    """Повторяет всю исходную историю в настоящем ASD, включая нулевые граничные точки, и проверяет найденный кандидат."""
    ctx = TestCreateNativeContext(model, prefix, folder)
    _, errors, forces, _ = ctx.EvaluateTest(field, factor, model.offset, model.direction, np.zeros(60), 0., 0.)
    tag = int(station*len(model.coords)+point+1)
    coordinates = ctx.ops.NDTest('GetResponse', tag, 'equivalentTotalStrain')
    if coordinates is None:
        raise RuntimeError(f'NDTest не вернул эквивалентные деформации материальной точки {tag}.')
    _, np_errors, tolerance, cuse, suse, state = model.TestEvaluate(field, factor)
    control_coordinate = float(state[2][1, station, point])
    proof = dict(errors_MPa=errors.tolist(), numpy_errors_MPa=np_errors.tolist(), tolerance_MPa=float(tolerance),
                 native_coordinate=list(coordinates), numpy_coordinate=control_coordinate, concrete_use=cuse, steel_use=suse,
                 forces=forces.tolist(), passed=bool(max(errors) <= tolerance and abs(coordinates[1]-control_coordinate) < 1.e-10),
                 physical_limit_certified=False)
    ctx.CloseTest()
    (folder/'NativeVerification.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    return proof


def TestMain():
    """Сохраняет каждый отрицательный исход; тёплая материальная проба не объявляется полным холодным пределом."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--prefixes', default='53,58')
    parser.add_argument('--increment', type=float, default=1.e-5)
    parser.add_argument('--seconds', type=float, default=120.)
    parser.add_argument('--verify-native', action='store_true')
    args = parser.parse_args()
    assert 0. < args.seconds <= 240. and 0. < args.increment <= .001
    work = BASE/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'RawCompressionControl-'+uuid4().hex[:8])
    work.mkdir()
    (work/'ControlSource.py').write_bytes(Path(__file__).read_bytes())
    print(work, flush=True)
    with ZipFile(ROOT/'tests/fixtures/CoupledForceGuidedMx_20261202.zip') as fixture:
        fixture.extractall(work/'Fixture')
    model = TestFrozenASDReference(work/'Fixture')
    proof = dict(kind='raw_compression_control_research', physical_limit_certified=False,
                 source_sha256=hashlib.sha256((work/'ControlSource.py').read_bytes()).hexdigest(), cases=[])
    for prefix in map(int, args.prefixes.split(',')):
        assert 2 <= prefix <= 58
        model.TestReset(prefix)
        anchor = model.anchor.copy()
        raw = model.TestRawCompression(anchor)
        historic = model.state[2][1, :, :model.nc]
        station, point = np.unravel_index(np.argmax(historic), historic.shape)
        target = float(historic[station, point])+args.increment
        folder = work/str(prefix)
        folder.mkdir()
        candidate, row = TestSolveRawControl(model, anchor, model.factor, station, point, target, args.seconds)
        outcome = row['outcome']
        row.update(prefix=prefix, point=int(point)+1, station=int(station)-1, historical_measure=float(historic[station, point]),
                   current_raw_measure=float(raw[station, point]), target=target)
        if candidate is not None:
            field, factor = candidate[:60], candidate[60]
            difference = field-anchor
            movement = anchor-model.fields[prefix-2]
            G = model.scope['metric']
            advance = float((G@movement/np.sqrt(movement@G@movement))@difference)
            distance = float(np.sqrt(max(0., difference@G@difference)))
            row.update(directional_advance=advance, distance=distance, locality=distance/advance if advance else None)
            references = []
            for index in (46, 47, 48, 52, 53, 54, 57):
                if index >= prefix:
                    continue
                movement = anchor-model.fields[index-1]
                advance = float((G@movement/np.sqrt(movement@G@movement))@difference)
                references.append(dict(index=index, advance=advance, locality=distance/advance if advance else None))
            row['older_secant_checks'] = references
            np.save(folder/'Candidate.npy', np.r_[field, factor])
            if outcome == 'EquilibriumCandidate' and args.verify_native:
                row['native_verification'] = TestVerifyNative(model, prefix, field, factor, station, point, folder)
        proof['cases'].append(row)
        (work/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
        print(row, flush=True)
    if any(row['outcome'] != 'EquilibriumCandidate' or (args.verify_native and not row['native_verification']['passed']) for row in proof['cases']):
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
