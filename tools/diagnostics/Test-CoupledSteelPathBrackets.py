"""ДЛЯ ТЕСТОВ. Два независимых нативных пересечения предела хомута на сохранённых физических историях."""
import json
import os
import re
import struct
import sys
from pathlib import Path
from runpy import run_path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

import numpy as np

HERE = Path(__file__).resolve().parent
driver = run_path(str(HERE / 'Test-NativeGuidedBranchCandidate.py'))
lab = driver['scratch'] / 'NativeGuidedFull1946_20261201_R09'
reports = driver['repo'] / 'docs/reports'
helpers = driver['helpers']
read = driver['packets']['TestReadPacket']
pack = driver['packets']['TestPack']
digest = driver['sha']
output = reports / 'Coupled6DNativeSteelPathBrackets_2026-12-01.json'


def verify_path(percent, prefix, files, proximity=False):
    source = reports / ('Coupled6DCold66SteelStepReducedPath03InterpolatedProximity_2026-12-01.json'
                        if proximity else f'Coupled6DCold50SteelControlReducedPath{percent:02}_2026-12-01.json')
    panel = json.loads(source.read_bytes())
    track = panel['trajectory']
    assert track['stop'] == ('solved_admissible_material_proximity' if proximity else 'solved_material_crossing')
    assert digest(source.with_suffix('.npz')) == panel['fields_sha256'].upper()
    initial = np.array([np.r_[x, f[-1]] for x, f in zip(prefix[5::2], prefix[4::2], strict=True)])
    with np.load(source.with_suffix('.npz')) as archive:
        np.testing.assert_array_equal(initial, archive['history'])
        states = [archive[f'{k}_field'] for k in track['accepted']]
    case = lab / 'Cold'
    _, compression_limit, tension_limit, _ = struct.unpack('<i2di', (case/'Input/PhysicalLimits.bin').read_bytes())
    _, load_tolerance = struct.unpack('<id', (case/'Input/CapacityRelativeTolerance.bin').read_bytes())
    assert compression_limit>0 and tension_limit==0 and 0<load_tolerance<1
    operators = case / 'Native/MainCapacity.Operators.csv'
    concrete_count = int(prefix[0][2])
    ctx = run_path(str(helpers / 'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](case, concrete_count, operators)
    ctx.TestForcePointCount = concrete_count
    ctx.ops.logFile(os.devnull, '-noEcho')
    try:
        dense_test = run_path(str(HERE / 'Test-CoupledDenseASDSpeed.py'))
        dense_ops, _ = dense_test['archive']()
        laws = json.loads((case/'Input/MaterialContract.json').read_bytes())
        adjusted = {k:list(ctx.ops.NDTest('GetResponse', 1, k)) for k in ('Te','Ts','Tq','Ce','Cs','Cq')}
        model = run_path(str(HERE / 'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](dense_ops, laws, adjusted)
        bars = np.einsum('pc,spcd->spd', ctx.axis[concrete_count:], ctx.op[:,concrete_count:])
        grades = ctx.test_steel_contract['grades']
        limits = [np.where(ctx.long, grades['A400'][side+'_limit'], grades['A240'][side+'_limit']) for side in ('tension','compression')]
        weights = np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum()) * [1,1,1,.5,.5,.5])
        weighted = (ctx.op[:,:,:,:56] * weights[None,:,:,None]).reshape(-1,56)
        metric = weighted.T @ weighted
        fields = list(prefix)
        for z in initial:
            ctx.ResponseTest(z[:60], True)
            model.commit(model.evaluate(z[:60]))
        max_error = 0.
        for k, z in zip(track['accepted'], states, strict=True):
            step = panel['attempts'][k-1]
            res, errors, _, _ = ctx.EvaluateTest(z[:60], z[-1], prefix[1], prefix[2], np.zeros(60), 0., 0.)
            max_error = max(max_error, max(abs(res)), max(errors))
            trial = model.evaluate(z[:60])
            strain = bars @ z[:60]
            steel_use = np.max(abs(strain)/np.where(strain>=0, *limits))
            concrete_use = trial[-1][:,1].max()/compression_limit
            assert step['strict'] and step['oriented'] and z[-1] < track['prior_peak']
            assert max(steel_use, concrete_use) <= 1 and max_error <= 1.e-6
            np.testing.assert_allclose([steel_use, concrete_use], [step['steel_use'],step['concrete_use']], atol=1.e-10,rtol=0.)
            model.commit(trial)
            ctx.ResponseTest(z[:60], True)
            fields.extend(([1., z[-1]], z[:60]))
        count = len(fields[4::2])
        fields[3] = [count]
        previous, current = fields[-3], fields[-1]
        strain = bars @ current
        active_limits = np.where(strain>=0, *limits)
        station, bar = np.unravel_index((abs(strain)/active_limits).argmax(), strain.shape)
        signed = bars[station,bar]*np.sign(strain[station,bar])
        chord = current - previous
        spacing = np.sqrt(chord[:56] @ metric @ chord[:56])
        row_scale = spacing/(signed @ chord)
        assert row_scale > 0
        row = signed*row_scale
        origin, prior = [sum(map(float, row*x)) for x in (current, previous)]
        result = dict(replayed_new_fields=len(states), history=count, reference_panel=source.name,
                      maximum_replayed_residual_MPa=max_error, endpoints={})
        tangent = run_path(str(helpers/'Native-TestASDForceContext.py'))['TestNativeJacobian']
        endpoints=[('Lower', .999), ('Upper', 1.001)]
        if proximity:
            hard=active_limits[station,bar]
            use=float(abs(strain[station,bar])/hard)
            increment=float(signed@chord/hard)
            assert .0<use<.99 and increment>0.
            endpoints=[('Proximity',use+min(1.6*increment,.03,.999-use))]
        for label, usage in endpoints:
            role = f'H{count}Bar{label}'
            folder = lab/role
            target = usage*active_limits[station,bar]*row_scale
            ratio = (target-origin)/(origin-prior)
            assert ratio > 0
            seed = current + ratio*chord
            predicted = fields[-2][-1] + ratio*(fields[-2][-1]-fields[-4][-1])
            inputs = {p.name:p.read_bytes() for p in (case/'Input').iterdir()}
            inputs.update({'ShortProbe.flag':b'', 'Single.flag':b'',
                          'SelectedHistory.bin':pack(b'NDMMAINHIST00003', fields),
                          'ExactArcTask.bin':pack(b'NDMEXACTTASK0001', [[target,predicted,1.,30.,origin,prior,target-origin,1.],row,seed,current,previous])})
            if proximity:
                inputs.update({'SteelProbe.flag':b'', 'MeasureResolution.flag':b''})
            if not folder.exists():
                inp = folder/'Input'
                inp.mkdir(parents=True)
                (folder/'Native').mkdir()
                for name, data in inputs.items():
                    (inp/name).write_bytes(data)
                driver['run'](lab, role)
            assert {p.name:p.read_bytes() for p in (folder/'Input').iterdir()} == inputs
            native = folder/'Native'
            closure = json.loads((native/'Probe.txt.ProcessClosure.json').read_text('utf-8-sig'))
            assert closure['Passed'] and json.loads((lab/(role+'-closure.json')).read_bytes())['exit_code']==0
            files.extend((folder/'Input').iterdir())
            files.extend([lab/(role+'-closure.json'), *(native/n for n in ('GuidedSummary.txt','Guided.log','Probe.txt.ProcessClosure.json'))])
            info, x, forces, used_row, residual, used_seed = read(native/'Field001.bin', b'NDMGUIDEPOINT001')
            files.append(native/'Field001.bin')
            np.testing.assert_array_equal(row, used_row)
            np.testing.assert_array_equal(seed, used_seed)
            assert info[11]==0 and info[0]>0
            nr, errors, actual, _ = ctx.EvaluateTest(x, info[0], prefix[1], prefix[2], row, target, 0.)
            stress_scale = prefix[0][3]*np.array([1.,*[prefix[0][4]]*3,1.,1.])
            worst = max(max(abs(nr)),max(errors),max(abs(residual[:56])),30000*max(abs(residual[56:60])),
                        30000*abs(row@x-target),max(abs(actual-forces)/stress_scale))
            strain = bars@x
            uses = abs(strain)/np.where(strain>=0,*limits)
            assert (station,bar) == np.unravel_index(uses.argmax(), uses.shape)
            cc = model.evaluate(x)[-1][:,1].max()/compression_limit
            np.testing.assert_allclose([uses.max(), info[7]], [usage,usage], atol=1.e-8,rtol=0.)
            delta = (x-current)[:56]
            distance = np.sqrt(delta@metric@delta)
            advance = delta@metric@chord[:56]/spacing
            assert worst<=1.e-6 and 0<advance and distance<=3*min(advance, target-origin) and cc<1.
            matrix = np.zeros((61,61))
            matrix[:60,:60] = tangent(ctx,x)
            matrix[:60,-1] = -(ctx.L@prefix[2])*np.r_[np.ones(56),np.full(4,30000.)]
            matrix[-1,:60] = 30000.*row
            rhs = np.r_[np.zeros(60),1.]
            adjoint = np.linalg.solve(matrix.T,rhs)
            relative_error = np.max(abs(matrix.T@adjoint-rhs)/np.maximum(abs(matrix).T@abs(adjoint)+abs(rhs),np.finfo(float).tiny))
            assert relative_error<1.e-9
            uncertainty = float(1.e-6*np.sum(abs(adjoint)) + 2.e-12*(1.+abs(info[0])))
            ref_index=track['proximity']['lower_trial'] if proximity else track['bracket'][label.lower()+'_trial']
            ref = panel['attempts'][ref_index-1]
            result['endpoints'][label] = dict(lambda_value=info[0], independent_lambda=ref['lambda_value'],
                strain=float(strain[station,bar]), steel_point=int(bar)+1, station=int(station)-1,
                concrete_use=cc, steel_use=uses.max(), maximum_residual_MPa=worst, seconds=info[-1],
                linearized_lambda_uncertainty=uncertainty, adjoint_backward_error=relative_error,
                independent_lambda_difference=info[0]-ref['lambda_value'])
            if proximity:
                assert .99<=usage<=1. and abs(info[0]-ref['lambda_value'])<1.e-6
                assert (step['steel_point'],step['steel_station'])==(int(bar)+1,int(station)-1)
                assert np.isclose(use,step['steel_use'],rtol=0.,atol=1.e-10) and cc<usage and step['concrete_use']<use
                log=(native/'Guided.log').read_text('utf-8-sig')
                measured=float(re.search(r'lambdaUncertainty=([\d.E+\-]+)',log)[1])
                estimate=abs(info[0]-fields[-2][-1])*(1.-uses.max())/(uses.max()-use)
                allowed=load_tolerance*info[0]
                assert measured>0 and estimate+max(measured,uncertainty)<=allowed<abs(1.-info[0])
                assert info[0]+estimate+max(measured,uncertainty)<track['prior_peak']
                result.update(previous_steel_use=use,previous_lambda=fields[-2][-1],native_lambda_uncertainty=measured,
                              estimated_remaining_lambda=estimate,permitted_lambda_change=allowed,
                              peak_earlier_on_this_history=track['prior_peak'],one_sided_criterion_verified=True)
                return result
        low, high = result['endpoints'].values()
        result['lambda_interval'] = abs(high['lambda_value']-low['lambda_value'])
        worst_width = result['lambda_interval'] + low['linearized_lambda_uncertainty'] + high['linearized_lambda_uncertainty']
        allowed = load_tolerance * max(e['lambda_value'] for e in (low, high))
        assert all(abs(e['lambda_value']-1.)>allowed for e in (low,high))
        result.update(interval_with_linearized_errors=worst_width, permitted_interval=allowed,
                      resolved_within_load_tolerance=bool(worst_width<=allowed))
        return result
    finally:
        ctx.CloseTest()


if __name__ == '__main__':
    if sys.argv[1:] not in ([],['--proximity']):
        raise SystemExit('Use --proximity for the single-sided H86 experiment.')
    proximity=bool(sys.argv[1:])
    if proximity:
        lab=lab.with_name('NativeGuidedFull1946_20261201_R13')
        output=reports/'Coupled6DNativeSteelProximity86_2026-12-01.json'
    size=66 if proximity else 50
    parent = lab.with_name('NativeGuidedFull1946_20261201_R12' if proximity else 'NativeGuidedFull1946_20261201_R07')
    history = parent/'Cold/Native'/f'MainCapacityHistory.bin.Accepted.{size:06}.bin'
    proven='ColdSteelInterpolation' if proximity else 'ColdMidpointSecant'
    with ZipFile(reports/f'Coupled6D{proven}_2026-12-01.zip') as archive:
        assert archive.read(history.relative_to(parent).as_posix())==history.read_bytes()
        for p in (lab/'Cold/Input').iterdir():
            assert archive.read('Cold/Input/'+p.name)==p.read_bytes()
    assert (parent/'Cold/Native/MainCapacity.Operators.csv').read_bytes()==(lab/'Cold/Native/MainCapacity.Operators.csv').read_bytes()
    compilation = lab/'docs/regression/CodeUpdate.json'
    assert digest(lab/driver['book'])==json.loads(compilation.read_text('utf-8-sig'))['WorkbookSHA256']
    prefix = read(history, b'NDMMAINHIST00003')
    files = [compilation]
    assert int(prefix[3][0])==size
    record = dict(cold_fields=size, independent_tail=True, history_sha256=digest(history),
                  workbook_sha256=digest(lab/driver['book']), paths={})
    for percent in ((3,) if proximity else (6,3)):
        record['paths'][str(percent)] = verify_path(percent, prefix, files, proximity)
    with ZipFile(output.with_suffix('.zip'), 'w') as archive:
        for p in sorted(files):
            archive.writestr(ZipInfo(p.relative_to(lab).as_posix()),p.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(output.with_suffix('.zip')) as archive:
        assert archive.testzip() is None and all(archive.read(p.relative_to(lab).as_posix())==p.read_bytes() for p in files)
    record['archive_sha256'] = digest(output.with_suffix('.zip'))
    driver['write'](output,record)
    print(output.name)
