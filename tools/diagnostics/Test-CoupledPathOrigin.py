"""ДЛЯ ТЕСТОВ. Сверяет равновесие при возврате к нулевой переменной нагрузке."""

import argparse
from hashlib import sha256
import os
from pathlib import Path
from runpy import run_path
import struct
from time import perf_counter
from zipfile import ZIP_DEFLATED, ZipFile, Path as Entry

import numpy as np
from scipy.linalg import cholesky, solve_triangular
from scipy.optimize import root


HERE = Path(__file__).resolve().parent
AUDIT = run_path(str(HERE/'Test-CoupledStandardOutgoing.py'))
QA = AUDIT['QA']
READ = AUDIT['READ']
COMMON = ('InputToResults.json', 'TestAcceptedBranch.bin', 'RC_Section_NDM_execution_report.txt')


def pack(archive, series, mask):
    """Сверяет идентичность геометрии и записывает поля из двух повторно открытых книг."""
    plan = READ(series/'Inputs.json')
    full,peak = (series/f'{mode}-{mask:02d}-1' for mode in ('full','peak'))
    x,y = (READ(f.with_suffix('.json')) for f in (full,peak))
    assert x['status']=='NumFail' and not x['confirmed']
    saved = QA['capture'](series,plan,y)
    geometry = AUDIT['SINGLES']['test_geometry']
    assert geometry(READ(full/'GeometryReadback.json'))==geometry(READ(peak/'GeometryReadback.json'))
    assert saved['criterion']['reason']=='drop'
    assert x['mask']==y['mask']==mask
    with ZipFile(archive,'x',ZIP_DEFLATED,compresslevel=8) as z:
        z.write(series/'Inputs.json','Inputs.json')
        QA['write_record'](z,'Peak.json',saved)
        for folder in (full,peak):
            for name in COMMON:
                z.write(folder/name,folder.name.split('-')[0]+'/'+name)
            z.write(folder.with_suffix('.json'),folder.name.split('-')[0]+'/Run.json')
        for name in (*AUDIT['OPERATORS'],QA['FILES'][0]):
            z.write(peak/name,name)


def read_states(folder, n):
    raw = (folder/'TestAcceptedBranch.bin').read_bytes()
    count,dofs = struct.unpack_from('<ii',raw)
    assert dofs==n and count>=3
    result = np.frombuffer(raw,'<f8',offset=8).reshape(count,2+n)
    assert np.isfinite(result).all()
    return result


def check_near_origin(sec, law, witness, ops, states, before, direction, *, strict=True):
    """Проверяет знак выхода из границы на зафиксированной материальной истории."""
    origin = law.coordinates(states[-1,2:])
    past = law.coordinates(states[-2,2:])
    metric = cholesky(law.metric,lower=False)
    inverse = solve_triangular(metric,np.eye(len(origin)))
    secant = metric@(origin-past)
    secant /= np.linalg.norm(secant)
    tol = law.evaluate(origin,before,verify=True)['tolerance']

    def weak(x, factor):
        return law.evaluate(origin+inverse@x,before+factor*direction)/tol

    def derivative(x, step):
        return np.column_stack([(weak(x+d,0.)-weak(x-d,0.))/(2.*step)
                                for d in np.eye(len(x))*step])

    zero = np.zeros(len(origin))
    own = derivative(zero,1.e-6)
    norm = np.linalg.norm(own,ord=2)
    solved = root(lambda x:weak(x,0.),zero,jac=lambda x:own,method='hybr',options=dict(xtol=1.e-10))
    assert max(abs(weak(solved.x,0.)))<1.e-7
    own = derivative(solved.x,1.e-6)
    refined = derivative(solved.x,5.e-7)
    values = np.linalg.svd(own,compute_uv=False)
    condition = float(values[0]/values[-1])
    load_column = law.load_column/tol
    speed = np.linalg.solve(own,load_column)
    other_speed = np.linalg.solve(refined,load_column)
    cosine = float(secant@speed/np.linalg.norm(speed))
    probe_load = states[-2,1]/4.
    cases = []
    for factor in (-probe_load,0.,probe_load):
        ans = root(lambda x:weak(x,factor),solved.x+speed*factor,jac=lambda x:own,
                   method='hybr',options=dict(xtol=1.e-10))
        y = origin+inverse@ans.x
        field = np.zeros(sec.n)
        field[:sec.physical] = law.basis@y
        stress = law.material.response(sec.b@field)
        target = before+factor*direction
        ratio = AUDIT['residual'](sec,ops,field,target,stress,reactions=True)
        measure = witness.verify_leader(witness.evaluate(field))
        steel = law.material.steel_criteria()
        acceptable = max(ratio.values())<=1. and max(measure,*steel.values())<=1.
        if strict:
            assert max(ratio.values())<1.e-6 and acceptable
        probe = dict(lambda_value=factor,equilibrium=ratio,concrete=measure,**steel,
                     forward_projection_per_mille=float(secant@(ans.x-solved.x)))
        if not strict:
            probe['accepted'] = bool(acceptable)
        cases.append(probe)
    if strict:
        assert cases[0]['forward_projection_per_mille']>0. and cases[-1]['forward_projection_per_mille']<0.
    return dict(condition=condition,loading_tangent_cosine=cosine,
                tangent_relative_change=float(np.linalg.norm(speed-other_speed)/np.linalg.norm(speed)),
                weak_matrix_relative_change=float(np.linalg.norm(own-refined,ord=2)/norm),
                corrected_origin_distance_per_mille=float(np.linalg.norm(solved.x)),probes=cases)


def check_rising_path(sec, law, witness, ops, states, peak_index, before, direction, maximum_step,
                      *, minimum_field_step=0.):
    """Проверяет последовательный рост нагрузки от первого пика с обновлением материала."""
    origin = states[peak_index,2:]
    last = law.coordinates(origin)
    previous = law.coordinates(states[peak_index-1,2:])
    next_on_original = None
    if peak_index+1<len(states):
        next_on_original = law.coordinates(states[peak_index+1,2:])
    factor = states[peak_index,1]
    previous_factor = states[peak_index-1,1]
    reference = factor
    metric = cholesky(law.metric,lower=False)
    inverse = solve_triangular(metric,np.eye(len(last)))
    base_step = min(maximum_step,0.005*factor)
    step = base_step
    records, accepted = [], []
    started = perf_counter()
    reason = 'accepted_count_limit'
    for sequence in range(1,56):
        delta = metric@(last-previous)
        length = np.linalg.norm(delta)
        forward = delta/length
        span = max(length,minimum_field_step)
        scale = inverse*span
        tol = law.evaluate(last,before+factor*direction,verify=True)['tolerance']

        def equations(vector, load):
            return law.evaluate(last+scale@vector,before+load*direction)/tol

        shifts = np.eye(len(last))*1.e-5
        jacobian = np.column_stack([(equations(s,factor)-equations(-s,factor))/2.e-5 for s in shifts])
        success = False
        for _ in range(7):
            if perf_counter()-started>190.:
                reason = 'time_limit'
                break
            if step < base_step/128.:
                reason = 'minimum_step'
                break
            new = factor+step
            fraction = step/(factor-previous_factor)
            if span!=length:
                fraction = fraction*length/span
            seeds = [fraction*forward]
            if not records and next_on_original is not None:
                seeds.append(metric@(next_on_original-last)/span)
            for seed in seeds:
                ans = root(lambda z:equations(z,new),seed,jac=lambda z:jacobian,method='hybr',
                           options=dict(maxfev=200,factor=.5,xtol=1.e-10))
                y = last+scale@ans.x
                field = np.zeros(sec.n)
                field[:sec.physical] = law.basis@y
                strain = sec.b@field
                stress = law.material.response(strain)
                error = AUDIT['residual'](sec,ops,field,before+new*direction,stress,reactions=True)
                trial = witness.evaluate(field)
                concrete = witness.verify_leader(trial)
                steel = law.material.steel_criteria()
                distance = float(np.linalg.norm(ans.x))
                projection = float(forward@ans.x)
                use = max(concrete,*steel.values())
                success = max(error.values())<=1. and use<=1. and 0.<projection and distance<=2.
                records.append(dict(step=sequence,lambda_value=new,equilibrium=error,distance_ratio=distance,
                                    forward_projection_ratio=projection,concrete=concrete,**steel,
                                    accepted=bool(success),calls=ans.nfev))
                if success:
                    law.material.response(strain,accept=True)
                    witness.commit(trial)
                    accepted.append(dict(lambda_value=new,coordinates=field[:sec.physical].tolist()))
                    last,previous = y,last
                    factor,previous_factor = new,factor
                    break
            if success:
                break
            step *= 0.5
        if not success:
            if reason=='accepted_count_limit':
                reason = 'trial_limit'
            break
        if use>=.99:
            reason = 'material_band'
            break
        step = min(maximum_step,1.45*step)
    return dict(first_peak=reference,highest_followed=factor,reason=reason,
                maximum_step=maximum_step,attempts=records,accepted=accepted)


def inspect(source, forward_step=None):
    folder = Entry(source)
    data = READ(folder/'Inputs.json')
    raw,short = (READ(folder/m/'InputToResults.json') for m in ('full','peak'))
    full,peak = (READ(folder/m/'Run.json') for m in ('full','peak'))
    mark = READ(folder/'Peak.json')
    mask = raw['mask']
    assert full['status']=='NumFail' and not full['confirmed'] and peak['status']=='OK' and peak['confirmed']
    assert raw['full'] and not short['full'] and data['limits']==QA['STANDARD']
    assert raw['searchSeconds']==240 and short['searchSeconds']==120
    assert raw['dropPercent'] is None and short['dropPercent']==5.
    for k in ('geometryFixture','steelLimits','compressionLimit','loadsAtPoint','offset','mask','source'):
        assert raw[k]==short[k]
    assert raw['source'].lower()==data['source_sha256']
    assert raw['geometryFixture']==data['geometry'] and mask in data['masks']
    row = raw['strength'][2]
    assert row[29]=='OK' and row[51]=='NumFail' and 'λ = 0' in row[34]
    assert row[37:44]==[None]*7 and row[50] is None
    assert mark['criterion']['reason']=='drop'
    QA['check_material'](folder,QA['STANDARD'],raw['geometryFixture'])

    operators = run_path(str(HERE/'Test-CoupledCompositeMyQx.py'))['test_operators']()
    operators['OPS'].logFile(os.devnull,'-noEcho')
    grid = operators['DATA']['read_grid'](folder/QA['FILES'][0])
    sec = operators['REBALANCE']['Operator'](folder/AUDIT['OPERATORS'][0],grid)
    material,limit = operators['DATA']['read_material'](folder/AUDIT['OPERATORS'][1])
    before,direction = AUDIT['load_parts'](raw,mask)
    law = operators['Equilibrium'](sec,material,limit,direction,False)
    witness = operators['CompressionWitness'](operators['OPS'],sec,material,limit)
    states,quick = (read_states(folder/m,sec.n) for m in ('full','peak'))
    assert len(quick)<=len(states) and np.array_equal(states[:len(quick)],quick)
    assert states[-1,0]==1. and states[-1,1]==0. and np.any(states[:,1]==1.)
    assert np.count_nonzero(states[:-1,1]<=0.)==0
    index = np.argmax(states[:,1])
    assert states[index,1]==mark['peak'][1]==peak['factor']
    assert len(grid[-1])==index+1
    assert forward_step is None or index+1<len(states)

    records = []
    for i,state in enumerate(states):
        fraction,factor = state[:2]
        field = state[2:]
        target = fraction*before + factor*direction
        strain = sec.b@field
        if i<len(grid[-1]):
            np.testing.assert_allclose(strain,grid[-1][i],atol=1.e-12,rtol=0.)
        stress = law.material.response(strain,accept=True).copy()
        residual = AUDIT['residual'](sec,operators,field,target,stress)
        trial = witness.evaluate(field)
        use = witness.verify_leader(trial)
        steel = law.material.steel_criteria()
        witness.commit(trial)
        assert max(residual.values())<=1.+1.e-8 and max(use,*steel.values())<=1.
        following = law.material.response(strain,accept=False)
        records.append(dict(lambda_value=factor,weak=residual['weak'],force=residual['force'],
                            concrete=use,**steel,
                            next_stress_change_MPa=float(np.max(abs(stress[:,:sec.nc]-following[:,:sec.nc])))))
    assert max(records[-1][key] for key in ('concrete','longitudinal','hoop'))<.99
    neighborhood = check_near_origin(sec,law,witness,operators,states,before,direction)
    forward = None
    if forward_step is not None:
        law = operators['Equilibrium'](sec,material,limit,direction,False)
        witness = operators['CompressionWitness'](operators['OPS'],sec,material,limit)
        for state in states[:index+1]:
            field = state[2:]
            law.material.response(sec.b@field,accept=True)
            witness.commit(witness.evaluate(field))
        forward = check_rising_path(sec,law,witness,operators,states,index,before,direction,forward_step)
    return dict(archive_sha256=sha256(Path(source.filename).read_bytes()).hexdigest(),
                mask=mask,geometry=data['geometry'],source=data['source_sha256'],peak=mark['peak'][1],
                stop=mark['criterion'],steps=len(states),common_steps=len(quick),peak_index=int(index)+1,
                offset=before.tolist(),direction=direction.tolist(),history=records,near_origin=neighborhood,
                forward=forward)


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('output',type=Path)
    parser.add_argument('--series',type=Path)
    parser.add_argument('--mask',type=int)
    parser.add_argument('--forward-step',type=float,help='Наибольший диагностический шаг по λ после пика.')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    if args.forward_step is not None and not 0.<args.forward_step<float('inf'):
        parser.error('Диагностический шаг должен быть положительным и конечным.')
    if args.series:
        if args.mask is None:
            parser.error('Укажите маску для сборки архива.')
        pack(args.archive,args.series,args.mask)
    with ZipFile(args.archive) as source:
        result = inspect(source,args.forward_step)
    QA['MATRIX']['write_json'](args.output,result)
    print(result['steps'],result['common_steps'],result['peak'],result['history'][-1])
    if result['forward'] is not None:
        print(len(result['forward']['accepted']),result['forward']['highest_followed'],result['forward']['reason'])
