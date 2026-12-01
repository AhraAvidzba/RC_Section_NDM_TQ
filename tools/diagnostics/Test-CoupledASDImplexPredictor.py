"""ДЛЯ ТЕСТОВ: исследует нативный IMPL-EX только как прогноз для исходного строго проверяемого ASD."""
from datetime import datetime
import hashlib
import json
from pathlib import Path
from runpy import run_path
from time import monotonic
from uuid import uuid4

import numpy as np
from scipy.optimize import least_squares


ROOT = Path(__file__).resolve().parents[2]
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ/NativeSpatialArc')


def TestContext(folder, source, alpha=None):
    """Готовит нативный материал; пробный IMPL-EX при принятии префикса обновляет ту же неявную историю."""
    helpers = ROOT/'tmp/material-consistency'
    arrays = run_path(str(helpers/'Check-TestHardHalfSteps.py'))['TestOperators'](
        source['path']/'Operators.csv', 60, source['nc']+20)
    positive = np.flatnonzero(arrays[4][:source['nc'], 2] > 0.)
    selected = np.r_[positive, np.arange(source['nc'], source['nc']+20)]
    reduced = (*arrays[:2], *(item[selected] for item in arrays[2:]))
    code = run_path(str(helpers/'Frozen-TestASDVariablePointContext.py'))['TestContextCode'](len(positive))
    anchor = next(line for line in code.splitlines() if 'self.g,self.L,self.w,self.v,self.coords,self.axis,B,gradient=' in line)
    code = code.replace(anchor, '        self.g,self.L,self.w,self.v,self.coords,self.axis,B,gradient=source', 1)
    if alpha is not None:
        assert code.count("command+=['-tangent']") == 1
        code = code.replace("command+=['-tangent']", f"command+=['-implex','-implexAlpha',{alpha!r}]", 1)
    scope = {'__file__': str(helpers/'Frozen-TestASDNativeContext.py'), '__name__': 'TestImplexContext'}
    exec(compile(code, scope['__file__'], 'exec'), scope)
    ctx = scope['TestFrozenASDNativeContext'](folder, [], 0, reduced)
    ctx.TestForcePointCount = len(positive)
    ctx.TestOriginalPointIndices = selected
    ctx.fy_t = np.where(ctx.long[None, :], source['fyt'], 240.)
    ctx.fy_c = np.where(ctx.long[None, :], source['fyc'], 240.)
    ctx.H = 100./(1.-100./ctx.E)
    if alpha is not None:
        # У невязкого закона единичное расчётное время влияет только на отношение шагов IMPL-EX.
        for tag in range(1, 3*len(selected)+1):
            ctx.ops.NDTest('UpdateDoubleParameter', tag, 2000, 1.)
            ctx.ops.NDTest('UpdateDoubleParameter', tag, 2001, 1.)
    return ctx


def TestMain():
    """Сохраняет прогнозы и строгие исходы; ни один прогноз сам по себе не подтверждает предел."""
    started = monotonic()
    folder = BASE/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'ImplexPredictor-'+uuid4().hex[:8])
    (folder/'Input').mkdir(parents=True)
    print(folder, flush=True)
    setup = run_path(str(ROOT/'tools/diagnostics/Test-CoupledNativeMetricContinuation.py'))
    source, _, _ = setup['TestInitialization']()
    (folder/'Input/MaterialContract.json').write_text(json.dumps(source['contract'], indent=2)+'\n', encoding='utf-8')
    (folder/'Executed.py').write_bytes(Path(__file__).read_bytes())
    original = np.column_stack((source['history'][:, 2:], source['history'][:, 1]))
    own = np.load(BASE/'20261202-005048-OwnLoadSeriesVBA-eb0861ce/Cold46Series/OwnAccepted.npy')
    histories = {'Cold46': original, 'Cold48': np.vstack((original, own))}
    direction = np.array([0., -8.e6, 0., 0., 0., 0.])
    offset = np.array([-100000., 2.e6, 1.5e6, 1.105e6, 12000., -9000.])
    zero = np.zeros(60)
    native_jac = run_path(str(ROOT/'tmp/material-consistency/Native-TestASDForceContext.py'))['TestNativeJacobian']
    records, packets, drift = [], {}, []

    def TestSave():
        """Фиксирует промежуточный журнал, включая незавершённые и неудачные попытки."""
        (folder/'Proof.json').write_text(json.dumps(dict(records=records, zero_increment=drift,
            seconds=monotonic()-started, strict_limit_MPa=1.e-6, physical_limit_certified=False), indent=2)+'\n', encoding='utf-8')
        if packets:
            np.savez_compressed(folder/'Fields.npz', **packets)

    for history_name, history in histories.items():
        # До принятия последней точки и после него используются один и тот же тензор и одна нагрузка.
        ctx = TestContext(folder, source)
        for point in history[:-1]:
            ctx.ResponseTest(point[:60], True)
        before = ctx.EvaluateTest(history[-1, :60], history[-1, -1], offset, direction, zero, 0., 0.)
        ctx.ResponseTest(history[-1, :60], True)
        after = ctx.EvaluateTest(history[-1, :60], history[-1, -1], offset, direction, zero, 0., 0.)
        drift.append(dict(history=history_name, lambda_value=float(history[-1, -1]),
                          errors_before=before[1].tolist(), errors_after=after[1].tolist(),
                          stress_change_MPa=float(np.max(abs(before[3]-after[3])))))
        ctx.CloseTest()
        TestSave()
        for alpha in (None, 0., .5, 1.):
            if monotonic()-started > 180.:
                TestSave()
                return
            begin = monotonic()
            target = history[-1, -1]*1.01
            label = history_name+('_Secant' if alpha is None else '_Implex'+str(alpha))
            predictor_errors = None
            if alpha is None:
                last, previous = history[-1], history[-2]
                seed = last[:60]+(target-last[-1])/(last[-1]-previous[-1])*(last[:60]-previous[:60])
            else:
                ctx = TestContext(folder, source, alpha)
                for point in history:
                    ctx.ResponseTest(point[:60], True)
                seed = history[-1, :60].copy()
                scale = np.r_[.001/np.max(abs(ctx.op), axis=(0, 1, 2))[:56], np.ones(4)]
                for iteration in range(6):
                    response = ctx.EvaluateTest(seed, target, offset, direction, zero, 0., 0.)
                    predictor_errors = response[1].tolist()
                    if max(predictor_errors) <= 1.e-6:
                        break
                    matrix = native_jac(ctx, seed)*scale[None, :]
                    seed += scale*np.linalg.solve(matrix, -response[0][:60])
                ctx.CloseTest()
            packets[label+'_seed'] = np.r_[seed, target]
            predictor_seconds = monotonic()-begin

            # Новая неявная модель заново воспроизводит исходный префикс: IMPL-EX не передаёт ей историю.
            ctx = TestContext(folder, source)
            for point in history:
                ctx.ResponseTest(point[:60], True)
            scale = np.r_[.001/np.max(abs(ctx.op), axis=(0, 1, 2))[:56], np.ones(4)]
            best, last, last_result = None, None, None
            strict_started = monotonic()

            def TestResidual(q):
                """Проверяет исходный неявный закон при неизменной принятой истории."""
                nonlocal best, last, last_result
                if monotonic()-strict_started > 15. or monotonic()-started > 195.:
                    raise TimeoutError()
                if last is not None and np.array_equal(last, q):
                    return last_result
                residual, errors, forces, _ = ctx.EvaluateTest(q*scale, target, offset, direction, zero, 0., 0.)
                if best is None or max(errors) < max(best[1]):
                    best = (q.copy(), errors.copy(), forces.copy())
                last, last_result = q.copy(), residual[:60].copy()
                return last_result

            def TestNativeJac(q):
                """Использует касательную исходного ASD, а не матрицу прогнозного закона."""
                TestResidual(q)
                ctx.ResponseTest(q*scale)
                return native_jac(ctx, q*scale)*scale[None, :]

            def TestDifferenceJac(q):
                """Резервная полная разностная матрица не меняет ни историю, ни критерии приёмки."""
                h = 2.e-7
                return np.column_stack([(TestResidual(q+e*h)-TestResidual(q-e*h))/(2*h) for e in np.eye(60)])

            reason = 'Time budget'
            try:
                start = seed/scale
                for jac in (TestNativeJac, TestDifferenceJac):
                    fit = least_squares(TestResidual, start, jac=jac, method='trf',
                        max_nfev=70, ftol=1.e-12, xtol=1.e-12, gtol=1.e-12)
                    reason = fit.message
                    if best is not None and max(best[1]) <= 1.e-6:
                        break
                    if best is not None:
                        start = best[0]
            except TimeoutError:
                pass
            row = dict(history=history_name, alpha=alpha, lambda_value=float(target),
                       predictor_seconds=predictor_seconds, predictor_errors_MPa=predictor_errors,
                       strict_seconds=monotonic()-strict_started, strict_errors_MPa=None if best is None else best[1].tolist(),
                       strict_solved=bool(best is not None and max(best[1]) <= 1.e-6), reason=reason,
                       material_and_path_not_certified=True)
            if best is not None:
                packets[label+'_strict'] = np.r_[best[0]*scale, target]
                row['strict_forces'] = best[2].tolist()
            records.append(row)
            ctx.CloseTest()
            TestSave()
            print(label, row['strict_solved'], row['strict_errors_MPa'], row['strict_seconds'], flush=True)
    TestSave()


if __name__ == '__main__':
    TestMain()
