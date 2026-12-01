"""ДЛЯ ТЕСТОВ. Сравнение вершин NMTQ при систематическом дроблении одной координаты из общего префикса."""

import argparse
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
from time import perf_counter
import traceback


COMMON = run_path(str(Path(__file__).with_name('Test-CoupledSpatialContinuation.py')))
BOUND = 1.e-6


def TestSolve(args):
    """Ведёт исходную скалярную координату равными шагами, используя лишь предшествующие поля для прогноза."""
    import numpy as np
    from scipy.optimize import least_squares, root
    started = perf_counter()
    source = args.case / 'Native'
    ops_file = source / 'SourceOperators.csv'
    raw = args.history.read_bytes()
    position = 16
    def TestVector():
        nonlocal position
        length, = struct.unpack_from('<i', raw, position)
        assert 0 < length < 1000
        values = np.frombuffer(raw, dtype='<f8', count=length, offset=position+4).copy()
        position += 4 + length*8
        return values
    header, offset, load, count = [TestVector() for _ in range(4)]
    assert tuple(header[:3]) == (60, 309, 289) and not offset.any() and count[0] >= 12
    assert np.array_equal(load, struct.unpack('<i6di', (args.case/'Input/CapacityLoad.bin').read_bytes())[1:7])
    factors, fields = [], []
    for _ in range(12):
        info, field = TestVector(), TestVector()
        assert info[0] == 1. and len(field) == 60
        factors.append(float(info[1]))
        fields.append(field)
    with np.load(source/'PeakSnapshots.npz', allow_pickle=False) as captured:
        assert np.array_equal(fields, captured['case01_prefix'].reshape(-1, 60))
        control = captured['case01_projection']
        assert all(np.array_equal(control, captured[f'case{i:02}_projection']) for i in range(2, 5))
        target_middle = float(captured['case02_info'][8])
        target_right = float(captured['case04_info'][8])
    make = run_path(str(args.helpers/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext']
    tangent = run_path(str(args.helpers/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    ctx = make(args.case, 289, ops_file)
    ctx.TestForcePointCount = 289
    ctx.ops.logFile(os.devnull, '-noEcho')
    scales = np.r_[1.e-3 / abs(ctx.op).max(axis=(0, 1, 2))[:56], np.ones(5)]
    load_column = -(ctx.L @ load)*np.r_[np.ones(56), np.full(4, 30000.)]
    weights = ctx.weights / (3. * ctx.weights.sum())
    metric_operator = (ctx.op[:, :, :, :56] * np.sqrt(weights[:, None]*np.array([1.,1.,1.,.5,.5,.5]))[None, :, :, None]).reshape(-1,56)
    start = float(control @ fields[-1])
    targets = np.r_[np.linspace(start, target_middle, args.divisions+1)[1:],
                     np.linspace(target_middle, target_right, args.divisions+1)[1:]]
    grade = ctx.test_steel_contract['grades']
    tension = np.where(ctx.long, grade['A400']['tension_limit'], grade['A240']['tension_limit'])
    compression = np.where(ctx.long, grade['A400']['compression_limit'], grade['A240']['compression_limit'])
    result = dict(status='starting', divisions_per_shoulder=args.divisions, records=[], input_sha256={},
                  initial_prefix=12, coordinate_left=start, coordinate_middle=target_middle, coordinate_right=target_right,
                  original_left_lambda=factors[-1], source_predictor='two preceding accepted states', strict_tolerance_MPa=BOUND,
                  global_capacity_confirmed=False, endpoint_compression_verified=False,
                  trust_region_retry_enabled=args.trust_region_retry)
    for key, path in [('history',args.history), ('operators',ops_file), ('shoulders',source/'PeakSnapshots.npz'),
                      ('concrete',args.case/'Input/MaterialContract.json'), ('steel',args.case/'Input/SteelContract.json'),
                      ('limits',args.case/'Input/PhysicalLimits.bin'), ('load',args.case/'Input/CapacityLoad.bin')]:
        result['input_sha256'][key] = hashlib.sha256(path.read_bytes()).hexdigest()
    def TestSave():
        temporary = args.output.with_suffix('.writing.npz')
        np.savez_compressed(temporary, accepted_fields=np.asarray(fields[12:]).reshape(-1,60), accepted_factors=np.asarray(factors[12:]))
        temporary.replace(args.output.with_suffix('.npz'))
        COMMON['write_json'](args.output, result)
    try:
        for field in fields:
            ctx.ResponseTest(field, True)
        result['status'] = 'following'
        TestSave()
        for index, target in enumerate(targets, 1):
            t0 = perf_counter()
            old = np.r_[fields[-2], factors[-2]]
            current = np.r_[fields[-1], factors[-1]]
            interval = float(control @ (current[:60]-old[:60]))
            assert interval > 0.
            seed = current + ((target-control @ fields[-1])/interval) * (current-old)
            last, response, calls = None, None, 0
            def TestResidual(q):
                nonlocal last, response, calls
                if perf_counter()-started > 103.:
                    raise TimeoutError('research path deadline')
                candidate = q*scales
                response = ctx.EvaluateTest(candidate[:60], float(candidate[-1]), offset, load, control, target, 0.)
                last, calls = q.copy(), calls+1
                return response[0]
            def TestTangent(q):
                if last is None or not np.array_equal(q,last):
                    TestResidual(q)
                matrix = np.zeros((61,61))
                matrix[:60,:60] = tangent(ctx,(q*scales)[:60])
                matrix[:60,-1], matrix[-1,:56] = load_column, 30000.*control[:56]
                return matrix*scales
            answer = root(TestResidual, seed/scales, jac=TestTangent, method='hybr',
                          options=dict(xtol=1.e-10, maxfev=100, factor=.1))
            r = TestResidual(answer.x)
            candidate = answer.x
            original_norm = float(max(max(abs(r)),max(response[1])))
            retry = None
            if args.trust_region_retry and original_norm > BOUND:
                # Тот же оператор и неизменная история. Пробу выбираем по фактическому максимуму механических невязок.
                before = calls
                polished = least_squares(TestResidual,candidate,jac=TestTangent,method='trf',x_scale='jac',
                                         ftol=1.e-14,xtol=1.e-12,gtol=1.e-12,max_nfev=55)
                trial = TestResidual(polished.x)
                norm = float(max(max(abs(trial)),max(response[1])))
                retry = dict(original_norm_MPa=original_norm,trial_norm_MPa=norm,calls=calls-before,
                             selected=norm < original_norm)
                if retry['selected']:
                    candidate,r = polished.x,trial
                else:
                    r = TestResidual(candidate)
            state = candidate*scales
            errors, actual = response[1:3]
            prev_move = metric_operator @ (current[:56]-old[:56])
            move = metric_operator @ (state[:56]-current[:56])
            norms = np.linalg.norm(move)*np.linalg.norm(prev_move)
            cosine = float(prev_move @ move / norms) if norms > 0 else 0.
            steel_strain = np.einsum('spcd,d,pc->sp',ctx.op[:,289:],state[:60],ctx.axis[289:])
            steel_use = float((abs(steel_strain)/np.where(steel_strain >= 0.,tension,compression)).max())
            passed = bool(np.isfinite(state).all() and max(abs(r).max(),max(errors)) <= BOUND and state[-1] > 0.
                          and float(control @ state[:60]) > float(control @ current[:60]) and cosine > 0. and steel_use <= 1.)
            result['records'].append(dict(step=index, target=float(target), factor=float(state[-1]), errors_MPa=errors.tolist(),
                                          resultants_N_Nmm=actual.tolist(), signed_secant_cosine=cosine, max_steel_use=steel_use,
                                          tensor_step=float(np.linalg.norm(move)), solver_calls=calls, accepted_for_history=passed,
                                          seconds=perf_counter()-t0,trust_region_retry=retry))
            if not passed:
                result['status'] = 'unresolved_step'
                break
            fields.append(state[:60].copy())
            factors.append(float(state[-1]))
            peak = max(factors[11:])
            result.update(observed_peak=peak, peak_index_relative_to_left=factors[11:].index(peak),
                          latest_drop_fraction=(peak-factors[-1])/peak, last_verified_coordinate=float(control @ fields[-1]))
            if result['latest_drop_fraction'] >= .05:
                result['status'] = 'sampled_drop_reached'
                break
            ctx.ResponseTest(fields[-1],True)
            TestSave()
        else:
            result['status'] = 'reached_right_endpoint'
    except TimeoutError:
        result['status'] = 'research_deadline'
    finally:
        TestSave()
        ctx.CloseTest()
    if len(fields) > 12:
        # Окончательная проба могла быть отклонена. Повторяем принятый путь, исключая лишний commit его конца.
        ctx = make(args.case,289,ops_file)
        ctx.ops.logFile(os.devnull,'-noEcho')
        try:
            for f in fields[:-1]:
                ctx.ResponseTest(f,True)
            ctx.ResponseTest(fields[-1])
            values = [ctx.ops.NDTest('GetResponse',side*309+p+1,'equivalentTotalStrain')[1] for side in range(3) for p in range(289)]
            _, limit, tension_limit, _ = struct.unpack('<i2di',(args.case/'Input/PhysicalLimits.bin').read_bytes())
            assert limit > 0. and tension_limit == 0.
            result.update(endpoint_maximum_compression_use=float(max(values)/limit), endpoint_compression_verified=True)
        finally:
            ctx.CloseTest()
    TestSave()


def TestMain():
    """Ограничивает отдельный исследовательский путь 120 секундами и сохраняет все полученные точки."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case',type=Path,required=True)
    parser.add_argument('--history',type=Path,required=True)
    parser.add_argument('--helpers',type=Path,default=Path('tmp/material-consistency'))
    parser.add_argument('--divisions',type=int,choices=(1,2,4,8,16,32),required=True)
    parser.add_argument('--trust-region-retry',action='store_true',help='Один повтор TRF на неизменной истории при незамкнутом равновесии')
    parser.add_argument('--output',type=Path,required=True)
    parser.add_argument('--worker',action='store_true',help=argparse.SUPPRESS)
    args = parser.parse_args()
    if args.worker:
        try:
            TestSolve(args)
        except Exception:
            args.output.with_suffix('.error.txt').write_text(traceback.format_exc(),encoding='utf-8')
            raise
        return
    reserve = COMMON['memory']()
    if not COMMON['has_reserve'](reserve):
        raise MemoryError(reserve)
    if args.output.exists() or args.output.with_suffix('.npz').exists():
        raise FileExistsError(args.output)
    COMMON['write_json'](args.output,dict(status='starting',records=[],global_capacity_confirmed=False))
    started = perf_counter()
    try:
        run = subprocess.run([sys.executable,'-B',__file__,*sys.argv[1:],'--worker'], timeout=120,
                             stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,creationflags=subprocess.CREATE_NO_WINDOW)
        code = run.returncode
    except subprocess.TimeoutExpired:
        code = None
    result = json.loads(args.output.read_bytes())
    result['process'] = dict(exit_code=code,wall_s=perf_counter()-started,hard_limit_s=120,memory_at_start=reserve)
    COMMON['write_json'](args.output,result)
    print(result['status'],len(result['records']),result.get('observed_peak'),result.get('latest_drop_fraction'))
    if code != 0:
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
