"""ДЛЯ ТЕСТОВ. Проверяет возврат изменяемой поперечной силы к нулю после пика при пяти постоянных усилиях."""
import argparse
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import struct
from time import monotonic
from zipfile import ZipFile

import numpy as np
from scipy.optimize import least_squares, root


ROOT = Path(__file__).resolve().parents[2]
TOOLS = ROOT/'tools/diagnostics'


def TestContext(folder, readback):
    """Использует проверенные операторы прямоугольника и значения стали из фактической книги Excel."""
    source = ROOT/'docs/reports/Coupled6DConcreteRefinedN_2026-12-01.zip'
    operators = folder/'Operators.csv'
    if not operators.exists():
        assert hashlib.sha256(source.read_bytes()).hexdigest().upper() == json.loads(source.with_suffix('.json').read_bytes())['archive_sha256']
        with ZipFile(source) as archive:
            operators.write_bytes(archive.read('Cold/Native/MainCapacity.Operators.csv'))
            for name in ('SteelContract.json', 'MaterialContract.json'):
                (folder/'Input'/name).write_bytes(archive.read('Cold/Input/'+name))
    native = folder/'Fixture/NativeAudit/Frozen-TestASDVariablePointContext.py'
    ctx = run_path(str(native))['TestVariablePointContext'](folder, 89, operators)
    assert np.count_nonzero(ctx.weights[:89]) == 25 and ctx.E == readback[6]
    ctx.fy_c[:, ctx.long] = readback[4]
    ctx.fy_t[:, ctx.long] = readback[5]
    ctx.TestForcePointCount = 89
    return ctx


def TestReadCoordinates(ctx):
    """Считывает обе необратимые координаты настоящего ASD на всех трёх станциях."""
    saved = os.dup(2)
    try:
        with open(os.devnull, 'wb') as sink:
            os.dup2(sink.fileno(), 2)
            return np.array([ctx.ops.NDTest('GetResponse', s*len(ctx.coords)+p+1, 'equivalentTotalStrain')
                             for s in range(3) for p in range(89)]).reshape(3, 89, 2)
    finally:
        os.dup2(saved, 2)
        os.close(saved)


def TestModel(folder, source):
    """Готовит векторный закон ASD для всех точек и обеих сталей из воспроизводимого эталона."""
    fixture = folder/'Fixture'
    if not fixture.exists():
        with ZipFile(ROOT/'tests/fixtures/CoupledASDRawCompressionMx_20261202.zip') as archive:
            for name in archive.namelist():
                if name.startswith('Full/Fixture/'):
                    path = fixture/name.removeprefix('Full/Fixture/')
                    path.parent.mkdir(parents=True, exist_ok=True)
                    path.write_bytes(archive.read(name))
    model = run_path(str(TOOLS/'Test-CoupledASDStrainControl.py'))['TestFrozenASDReference'](fixture)
    reader = run_path(str(TOOLS/'Test-CoupledVBARawCompression.py'))
    reader['TestApplyInputPath'](model, source)
    if (source/'ReadBack.bin').is_file():
        reader['TestApplySteelReadback'](model, source)
    model.state = model.kernel.InitialTest((3,len(model.coords)))
    model.plastic = np.zeros((3,20))
    model.back = np.zeros((3,20))
    return model


def TestRecord(ctx, model, field, factor, offset, direction, limits, shear, previous):
    """Принимает только уравновешенное состояние с допустимыми деформациями и фиксирует историю материала."""
    _, errors, forces, native = ctx.EvaluateTest(field, factor, offset, direction, np.zeros(60), 0., 0.)
    tolerance = .0001+.001*np.max(abs((ctx.L@(offset+factor*direction))[:56]))
    old_plastic = model.plastic.copy()
    net, state, _ = model.TestResponse(field, True)
    stress_difference = float(np.max(abs(native-net)))
    assert stress_difference < 1.e-6, stress_difference
    coordinates = state[2][:, :, :89].transpose(1,2,0)
    force_points = ctx.weights[:89] > 0.
    increment = coordinates-previous
    assert np.min(increment) >= -1.e-12
    strain = np.einsum('spcd,d,pc->sp', ctx.op[:, 89:], field, ctx.axis[89:])
    bar_limits = np.where(ctx.long, np.where(strain >= 0., limits[1], limits[0]), .02)
    use = abs(strain)/bar_limits
    row = dict(factor=float(factor), resultant_N_Nmm=forces.tolist(), max_error_MPa=float(max(errors)),
               tolerance_MPa=float(tolerance), compression_use=float(coordinates[:, :, 1].max()/limits[2]),
               bar_use=float(use[:, ctx.long].max()), hoop_use=float(use[:, ~ctx.long].max()),
               signed_mean_shear=float(shear@field), max_stress_difference_MPa=stress_difference,
               max_steel_plastic_increment=float(np.max(abs(model.plastic-old_plastic))),
               max_material_increment_force_points=increment[:, force_points].max(axis=(0, 1)).tolist(),
               max_material_increment_boundary=increment[:, ~force_points].max(axis=(0, 1)).tolist())
    assert row['max_error_MPa'] <= tolerance and max(row[k] for k in ('compression_use','bar_use','hoop_use')) <= 1.
    ctx.ResponseTest(field, True)
    return row, coordinates


def TestCompressionTangent(model, station, point):
    """Собирает производные равновесия и управляющей координаты при той же принятой истории."""
    operator = model.op[station, point]
    perturbations = np.linalg.pinv(operator).T * 2.e-10

    def tangent(field):
        gradient = np.array([(model.TestRawCompression(field + delta)[station, point]
                              - model.TestRawCompression(field - delta)[station, point]) / 4.e-10
                             for delta in perturbations]) @ operator
        return np.vstack((TestTangent(model, field), 30000. * gradient))

    return tangent


def TestTangent(model, field, strain_step=2.e-10, shear_resultants=False, *, all_resultants=False):
    """Дифференцирует отклик шести компонент внутри каждой материальной точки при одной неизменной предыстории."""
    strains = model.op@field
    h = strain_step
    columns = []
    for perturbation in np.eye(6)*h:
        plus = model.kernel.SingleTest(strains+perturbation,model.state)[0]
        minus = model.kernel.SingleTest(strains-perturbation,model.state)[0]
        columns.append((plus-minus)/(2*h))
    tangent = np.stack(columns,axis=-1)
    axis = model.axis[model.nc:]
    relative = model.E*(np.einsum('spc,pc->sp',strains[:,model.nc:],axis)-model.plastic)-model.back
    modulus = np.where((relative > model.fyt) | (relative < -model.fyc), model.E*model.H/(model.E+model.H), model.E)
    tangent[:,model.nc:] = modulus[:,:,None,None]*np.einsum('pi,pj->pij',axis,axis)[None]-tangent[:,model.nc:]
    def project(weight, station):
        return np.einsum('pci,pcd,pdj->ij',weight,tangent[station],model.op[station],optimize=True)
    matrix = model.g+project(model.w,1)+(project(model.v,2)-project(model.v,0))/.002
    matrix[56:] *= 30000.
    if all_resultants:
        weights = model.coords[:, 2]
        stress = tangent[1] @ model.op[1]
        normal, shear_x, shear_y = (stress[:, component] for component in (2, 4, 5))
        global_rows = np.stack((weights @ normal, (weights*model.y) @ normal, (weights*model.x) @ normal,
                                (weights*model.x) @ shear_y - (weights*model.y) @ shear_x,
                                weights @ shear_x, weights @ shear_y))
        return np.vstack((matrix, global_rows / model.force_scales[:, None]))
    if shear_resultants:
        weights=model.coords[:,2]/model.area
        shear=np.einsum('p,pcd,pdj->cj',weights,tangent[1,:,4:6],model.op[1],optimize=True)
        return np.vstack((matrix,shear))
    return matrix


def TestSolve(model, seed, factor, projection=None, target=0., *, exact_plane=False):
    """Использует одну систему равновесия для заданной нагрузки и локальной линейной меры деформации."""
    scales = model.scale[:60]
    started = monotonic()
    basis = None
    if exact_plane:
        from scipy.linalg import null_space
        if projection is None:
            raise ValueError("Для исключения координаты нужна заданная плоскость.")
        row = projection * scales
        length = np.linalg.norm(row)
        if not np.isfinite(length) or length <= 0.:
            raise ValueError("Нулевая нормаль плоскости управления.")
        seed = seed + scales * (row / length) * ((target - projection @ seed) / length)
        basis = null_space((row / length)[None, :])

    def physical(q):
        if basis is not None:
            return seed + scales * (basis @ q[:-1]), factor + q[-1]
        return seed+q[:60]*scales, factor if projection is None else factor+q[-1]
    def residual(q):
        if monotonic()-started > 12.:
            raise TimeoutError
        field, value = physical(q)
        r = model.TestEvaluate(field, value)[0]
        return r if projection is None or basis is not None else np.r_[r,30000.*(projection@field-target)]
    def jacobian(q):
        if monotonic()-started > 12.:
            raise TimeoutError
        matrix = TestTangent(model, physical(q)[0])*scales
        if projection is None:
            return matrix
        external = -(model.L@model.direction)*np.r_[np.ones(56), np.full(4,30000.)]
        if basis is not None:
            return np.column_stack((matrix @ basis, external))
        return np.vstack((np.column_stack((matrix,external)), np.r_[30000.*projection*scales,0.]))
    start = np.zeros(60 if projection is None or basis is not None else 61)
    solved = root(residual,start,jac=jacobian,method='hybr',options={'xtol':1.e-10,'maxfev':100})
    calls = solved.nfev
    if max(abs(residual(solved.x))) > 1.e-7:
        solved = least_squares(residual,solved.x,jac=jacobian,method='trf',x_scale='jac',max_nfev=65,
                               ftol=1.e-12, xtol=1.e-12, gtol=1.e-12)
        calls += solved.nfev
    field, value = physical(solved.x)
    return field, value, int(calls)


def TestTarget(model, previous, current, prior_factor, last_factor, factor):
    """На неизменной предыстории решает 60 уравнений при заданной силе и проверяет близость к продолжению ветви."""
    step = (current-previous)*((factor-last_factor)/(last_factor-prior_factor))
    seed = current+step
    try:
        field, _, calls = TestSolve(model, seed, factor)
    except TimeoutError:
        return seed, dict(factor=float(factor),accepted=False,reason='TimeLimit')
    errors = model.TestEvaluate(field, factor)[1]
    predicted = (model.op@step).ravel()
    actual = (model.op@(field-current)).ravel()
    correction = np.linalg.norm(actual-predicted)/np.linalg.norm(predicted)
    accepted = bool(max(errors) <= 1.e-6 and correction <= .25)
    return field, dict(factor=float(factor), accepted=accepted, max_error_MPa=float(max(errors)),
                       correction_over_prediction=float(correction), calls=calls)


def TestDepart(source, folder, fields, trace, history, shear, readback):
    """Возвращается к последнему растущему среднему сдвигу и сравнивает два способа продолжить нагружение."""
    initial = int(np.argmax([r['signed_mean_shear'] for r in history]))
    assert 1 < initial < len(fields)-1
    results = {}
    accepted_fields = {}
    for mode in ('mean_shear','active_tension'):
        model = TestModel(folder,source)
        ctx = TestContext(folder,readback)
        try:
            for f in fields[:initial]:
                model.TestResponse(f,True)
                ctx.ResponseTest(f,True)
            current, previous = fields[initial], fields[initial-1]
            last, before = trace[initial,1], trace[initial-1,1]
            strain = model.op@current
            coords = model.TestResponse(current)[1][2]
            increments = coords[0,:,:89]-model.state[2][0,:,:89]
            increments[:,model.coords[:89,2]==0.] = 0.
            side,p = np.unravel_index(increments.argmax(),increments.shape)
            assert increments[side,p] > 1.e-10
            projection = shear
            if mode == 'active_tension':
                gradient = []
                for d in np.eye(6)*2.e-10:
                    plus = model.kernel.SingleTest(strain+d,model.state)[1][2][0,side,p]
                    minus = model.kernel.SingleTest(strain-d,model.state)[1][2][0,side,p]
                    gradient.append((plus-minus)/4.e-10)
                projection = np.asarray(gradient)@model.op[side,p]
            delta = float(projection@(current-previous))
            assert delta > 0.
            precommit_errors = ctx.EvaluateTest(current,last,model.offset,model.direction,np.zeros(60),0.,0.)[1]
            ctx.ResponseTest(current,True)
            model.TestResponse(current,True)
            zero_errors = ctx.EvaluateTest(current,last,model.offset,model.direction,np.zeros(60),0.,0.)[1]
            previous_measure = model.state[2][:,:,:89].transpose(1,2,0)
            steps = []
            accepted = 0
            amplitude = delta
            started = monotonic()
            while accepted < 8 and monotonic()-started < 40. and amplitude >= .1*delta:
                ratio = amplitude/float(projection@(current-previous))
                prediction = ratio*(current-previous)
                target = projection@current+amplitude
                try:
                    field,value,calls = TestSolve(model,current+prediction,last+ratio*(last-before),projection,target)
                except TimeoutError:
                    steps.append(dict(accepted=False,reason='TimeLimit',amplitude=amplitude))
                    amplitude *= .5
                    continue
                error = float(max(model.TestEvaluate(field,value)[1]))
                control = float(abs(projection@field-target)*30000.)
                correction = float(np.linalg.norm(model.op@(field-current-prediction))/np.linalg.norm(model.op@prediction))
                next_measure = model.TestResponse(field)[1][2][:,:,:89].transpose(1,2,0)
                growth = float((next_measure-previous_measure)[:,model.coords[:89,2]>0,0].max())
                good = value > 0. and max(error,control) <= 1.e-6 and correction <= .5 and growth > 1.e-10
                step = dict(accepted=bool(good),factor=float(value),max_error_MPa=error,control_MPa=control,
                            correction_over_prediction=correction,tension_growth=growth,calls=calls,amplitude=amplitude)
                steps.append(step)
                if not good:
                    amplitude *= .5
                    continue
                row,previous_measure = TestRecord(ctx,model,field,value,model.offset,model.direction,readback[:3],shear,previous_measure)
                assert row['max_error_MPa'] <= 1.e-6
                step.update(row)
                accepted += 1
                accepted_fields[f'{mode}_{accepted}'] = field
                previous,current,before,last = current,field,last,value
                amplitude = min(amplitude*1.25,2.*delta)
            results[mode] = dict(start_state=initial+1,station=int(side)-1,point=int(p)+1,initial_factor=float(trace[initial,1]),
                                 initial_mean_shear=float(shear@fields[initial]),incoming_measure_step=delta,accepted=accepted,steps=steps,
                                 initial_error_MPa=float(max(precommit_errors)), repeated_field_error_MPa=float(max(zero_errors)))
        finally:
            ctx.CloseTest()
    return results, accepted_fields


def TestRefineTurn(source, folder, fields, trace, history, shear, readback, workbook_tolerance=False):
    """Сравнивает независимые разбиения одного интервала сдвига, начиная на один шаг раньше поворота."""
    peak = int(np.argmax([r['signed_mean_shear'] for r in history]))
    start = peak-1
    increment = shear@(fields[peak]-fields[start])
    assert increment > 0.
    result = dict(start_state=start+1, previous_largest_mean_shear=float(shear@fields[peak]),
                  final_target=float(shear@fields[peak]+increment), trials={})
    saved = {}
    for parts in (2,4,8):
        model = TestModel(folder,source)
        ctx = TestContext(folder,readback)
        try:
            for f in fields[:start+1]:
                model.TestResponse(f,True)
                ctx.ResponseTest(f,True)
            coords = model.state[2][:,:,:89].transpose(1,2,0)
            before, current = fields[start-1:start+1]
            old, last = trace[start-1:start+1,1]
            steps = []
            started = monotonic()
            for i in range(1,parts+1):
                if monotonic()-started > 45.:
                    steps.append(dict(accepted=False,reason='TimeLimit'))
                    break
                target = float(shear@fields[start])+2.*increment*i/parts
                ratio = (target-shear@current)/(shear@(current-before))
                move = (current-before)*ratio
                try:
                    field,value,calls = TestSolve(model,current+move,last+ratio*(last-old),shear,target)
                except TimeoutError:
                    steps.append(dict(accepted=False,reason='TimeLimit'))
                    break
                _,errors,tolerance,_,_,_ = model.TestEvaluate(field,value)
                control = 30000.*abs(shear@field-target)
                delta_strain = model.op@(field-current)
                force_bound = tolerance if workbook_tolerance else 1.e-6
                control_bound = .0001 if workbook_tolerance else 1.e-6
                step = dict(accepted=bool(value > 0. and max(errors) <= force_bound and control <= control_bound),
                            max_error_MPa=float(max(errors)),control_MPa=float(control),factor=float(value),
                            test_force_bound_MPa=float(force_bound),test_control_bound_MPa=control_bound,
                            correction_over_prediction=float(np.linalg.norm(delta_strain-model.op@move)/np.linalg.norm(model.op@move)),calls=calls)
                steps.append(step)
                if not step['accepted']:
                    break
                row,coords = TestRecord(ctx,model,field,value,model.offset,model.direction,readback[:3],shear,coords)
                assert row['max_error_MPa'] <= force_bound
                step.update(row)
                saved[f'turn{parts}_{i}'] = field
                before,current,old,last = current,field,last,value
            result['trials'][str(parts)] = steps
        finally:
            ctx.CloseTest()
    result['pairs'] = []
    for a,b in ((2,4),(4,8)):
        for i in range(1,a+1):
            left = saved.get(f'turn{a}_{i}')
            right = saved.get(f'turn{b}_{2*i}')
            if left is None or right is None:
                break
            A,B = result['trials'][str(a)][i-1],result['trials'][str(b)][2*i-1]
            distance = np.linalg.norm(model.op@(right-left))/np.linalg.norm(model.op@(left-fields[start]))
            result['pairs'].append(dict(parts=[a,b], coarse_step=i,relative_field_distance=float(distance),
                                        relative_load_difference=abs(B['factor']/A['factor']-1.)))
    return result,saved


def TestExtend(source, folder, fields, trace, shear, readback, refinement, refined_fields):
    """Сравнивает продолжения двух достигнутых конечных полей на одинаковых следующих уровнях среднего сдвига."""
    catalog = json.loads((ROOT/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())
    pairs = [p for p in refinement['pairs'] if p['parts'] == [4,8] and p['coarse_step'] == 4]
    if not pairs or pairs[0]['relative_load_difference'] > catalog['relative_capacity_tolerance']:
        return dict(started=False,reason='No matching endpoint within the regression load tolerance'), {}
    start = refinement['start_state']
    first = refinement['final_target']
    width = first-refinement['previous_largest_mean_shear']
    result = dict(started=True, common_points={}, histories={})
    saved = {}
    for parts in (4,8):
        model = TestModel(folder,source)
        ctx = TestContext(folder,readback)
        try:
            data = refinement['trials'][str(parts)]
            current, last = fields[start-1], trace[start-1,1]
            for f in fields[:start]:
                model.TestResponse(f,True)
                ctx.ResponseTest(f,True)
            for i,step in enumerate(data,1):
                assert step['accepted']
                before,old = current,last
                current,last = refined_fields[f'turn{parts}_{i}'],step['factor']
                model.TestResponse(current,True)
                ctx.ResponseTest(current,True)
            coords = model.state[2][:,:,:89].transpose(1,2,0)
            rows = []
            started = monotonic()
            for block in range(10):
                base = first+width*(1.5**block-1.)/.5
                substeps = parts//2
                for i in range(1,substeps+1):
                    target = base+width*1.5**block*i/substeps
                    ratio = (target-shear@current)/(shear@(current-before))
                    move = ratio*(current-before)
                    step = dict(block=block+1,index=i,target=float(target),accepted=False)
                    rows.append(step)
                    try:
                        if monotonic()-started > 45.:
                            raise TimeoutError
                        f,value,calls = TestSolve(model,current+move,last+ratio*(last-old),shear,target)
                    except TimeoutError:
                        step['reason'] = 'TimeLimit'
                        break
                    _,err,tol,cuse,suse,_ = model.TestEvaluate(f,value)
                    control = 30000.*abs(shear@f-target)
                    step.update(factor=float(value),max_error_MPa=float(max(err)),control_MPa=float(control),
                                concrete_use=cuse,steel_use=suse,calls=calls)
                    if value <= 0. or max(err) > tol or control > .0001 or max(cuse,suse) > 1.:
                        step['reason'] = 'Target outside accepted equilibrium or material bounds'
                        break
                    row,coords = TestRecord(ctx,model,f,value,model.offset,model.direction,readback[:3],shear,coords)
                    step.update(row,accepted=True)
                    saved[f'extend{parts}_{block+1}_{i}'] = f
                    before,current,old,last = current,f,last,value
                if not rows[-1]['accepted']:
                    break
                result['common_points'].setdefault(str(block+1),{})[str(parts)] = dict(factor=last,mean_shear=float(shear@current))
            result['histories'][str(parts)] = rows
        finally:
            ctx.CloseTest()
    for block, pair in result['common_points'].items():
        if '4' in pair and '8' in pair:
            pair['relative_load_difference'] = abs(pair['8']['factor']/pair['4']['factor']-1.)
            a,b = saved[f'extend4_{block}_2'],saved[f'extend8_{block}_4']
            pair['relative_field_distance'] = float(np.linalg.norm(model.op@(b-a))/np.linalg.norm(model.op@(a-fields[start-1])))
    return result,saved


def TestMain():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run', type=Path, required=True)
    parser.add_argument('--case', choices=('PathQx','PathQy'), required=True)
    parser.add_argument('--out', type=Path, required=True)
    args = parser.parse_args()
    source = args.run/args.case
    folder = args.out
    folder.mkdir()
    (folder/'Input').mkdir()
    read = run_path(str(TOOLS/'Test-CoupledArchivedDirections.py'))['TestReadMatrix']
    fields = read(source/'History.bin', 60)
    trace = read(source/'LoadTrace.bin', 2)
    readback = struct.unpack('<7d', (source/'ReadBack.bin').read_bytes())
    cfg = json.loads((ROOT/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())['cases'][args.case]
    assert (source/'Input.bin').read_bytes() == struct.pack('<6dii5d', *cfg['loads'], cfg['path'], 5, 8., 37.5, 0., *cfg['reference_mm'])
    assert list(readback[:3]) == cfg['limits'] and (source/'Limits.bin').read_bytes() == struct.pack('<3d', *cfg['limits'])
    assert json.loads((source/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
    assert len(fields) == len(trace) and trace[-2, 1] > trace[-1, 1] > 0. and np.all(trace[-2:, 0] == 1.)
    inputs = {n:hashlib.sha256((source/n).read_bytes()).hexdigest() for n in ('Input.bin','Limits.bin','ReadBack.bin','History.bin','LoadTrace.bin','Result.bin')}
    proof = dict(case=args.case, input_sha256=inputs, capacity_confirmed=False, subdivisions={})
    extensions = {}
    for parts in (1, 4):
        model = TestModel(folder, source)
        ctx = TestContext(folder, readback)
        try:
            assert np.array_equal(model.op,ctx.op) and np.array_equal(model.fyt,ctx.fy_t) and np.array_equal(model.fyc,ctx.fy_c)
            run_path(str(TOOLS/'Test-CoupledVBARawCompression.py'))['TestApplyInputPath'](ctx, source)
            axis = cfg['path']-1
            shear = np.sign(cfg['loads'][axis])*np.average(ctx.op[1, :89, axis], weights=ctx.weights[:89], axis=0)
            coords = np.zeros((3, 89, 2))
            if parts == 1:
                history = []
                for field, (fraction, factor) in zip(fields, trace, strict=True):
                    row, coords = TestRecord(ctx, model, field, factor, fraction*ctx.offset, ctx.direction, readback[:3], shear, coords)
                    history.append(row)
                proof['history'] = history
                assert abs(history[-1]['compression_use']-struct.unpack('<33d',(source/'Result.bin').read_bytes())[20]) < 1.e-9
            else:
                for field in fields:
                    ctx.ResponseTest(field, True)
                    model.TestResponse(field, True)
                coords = model.state[2][:,:,:89].transpose(1,2,0)
            assert np.allclose(TestReadCoordinates(ctx),coords,atol=1.e-11,rtol=0.)
            print(args.case, 'checked prefix', len(fields), 'subdivisions', parts, flush=True)
            previous, current = fields[-2:]
            before, last = trace[-2:, 1]
            tests = []
            for index, target in enumerate(np.linspace(last, 0., parts+1)[1:], 1):
                field, test = TestTarget(model, previous, current, before, last, target)
                tests.append(test)
                if not test['accepted']:
                    break
                row, coords = TestRecord(ctx, model, field, target, ctx.offset, ctx.direction, readback[:3], shear, coords)
                assert row['max_error_MPa'] <= 1.e-6
                test.update(row)
                extensions[f'part{parts}_step{index}'] = field
                previous, current, before, last = current, field, last, target
            proof['subdivisions'][str(parts)] = tests
            assert np.allclose(TestReadCoordinates(ctx),coords,atol=1.e-11,rtol=0.)
        finally:
            ctx.CloseTest()
    proof['departure'], additional = TestDepart(source, folder, fields, trace, proof['history'], shear, readback)
    extensions.update(additional)
    proof['refinement'], additional = TestRefineTurn(source, folder, fields, trace, proof['history'], shear, readback)
    extensions.update(additional)
    proof['workbook_refinement'], additional = TestRefineTurn(source, folder, fields, trace, proof['history'], shear, readback, True)
    extensions.update({'workbook_'+k:v for k,v in additional.items()})
    proof['extension'], additional = TestExtend(source,folder,fields,trace,shear,readback,proof['workbook_refinement'],additional)
    extensions.update(additional)
    (folder/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    np.savez_compressed(folder/'Fields.npz', **extensions)
    for parts, tests in proof['subdivisions'].items():
        print(args.case, parts, tests[-1], flush=True)


if __name__ == '__main__':
    TestMain()
