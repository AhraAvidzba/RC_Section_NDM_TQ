"""ДЛЯ ТЕСТОВ. Сверяет историю Excel и проверяет локальные секущие Qy на прямоугольнике."""

import argparse
from hashlib import sha256
import os
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZIP_DEFLATED, ZipFile, Path as Entry

import numpy as np
from scipy.optimize import root


HERE = Path(__file__).resolve().parent
AUDIT = run_path(str(HERE/'Test-CoupledStandardOutgoing.py'))
QA = AUDIT['QA']
READ = AUDIT['READ']
COMMON = (*AUDIT['OPERATORS'], 'TestHollowGrid100.bin')
CASE = ('InputToResults.json', 'TestAcceptedBranch.bin', 'Attempts.csv', 'RC_Section_NDM_execution_report.txt')


def pack(archive, reference, run):
    """Берёт геометрию и материалы из того же контрольного прямоугольника."""
    data = READ(run/'Full32/InputToResults.json')
    build = READ(run/'docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged'] and build['WorkbookSHA256']==data['source']
    geometry = AUDIT['SINGLES']['test_geometry']
    assert geometry(READ(run/'Full32/GeometryReadback.json'))==geometry(READ(reference/'GeometryReadback.json'))
    with ZipFile(archive,'x',ZIP_DEFLATED,compresslevel=8) as z:
        for name in COMMON:
            z.write(reference/name,name)
        for name in CASE:
            z.write(run/'Full32'/name,name)
        z.write(run/'docs/regression/CodeUpdate.json','Build.json')
        z.write(run/'src/CCoupledNewtonSolver.cls','Diagnostic.cls')


def prefix(folder, sec, law, witness, ops, before, direction, count):
    raw = (folder/'TestAcceptedBranch.bin').read_bytes()
    rows,dofs = struct.unpack_from('<2i',raw)
    assert rows>=count>=4 and dofs==sec.n
    states = np.frombuffer(raw,'<f8',offset=8).reshape(rows,dofs+2)[:count]
    ratio = 0.
    for fraction, factor, *field in states:
        field = np.array(field)
        target = fraction*before+factor*direction
        stress = law.material.response(sec.b@field,accept=True)
        error = AUDIT['residual'](sec,ops,field,target,stress)
        trial = witness.evaluate(field)
        use = witness.verify_leader(trial)
        witness.commit(trial)
        assert max(use,*law.material.steel_criteria().values())<=1.
        ratio = max(ratio,*error.values())
        assert ratio<=1.+1.e-8
    assert states[-1,0]==1.
    return states,ratio,use


def measure_trial(sec, law, witness, ops, before, direction, base, factor, phase, length, part, solved):
    """Проверяет исходные уравнения, управляющую плоскость и расстояние от принятого поля."""
    y = solved.x[:-1]
    lam = float(factor*solved.x[-1])
    stress = law.material.response(law.strain@y)
    physical = law.basis@y
    field = np.zeros(sec.n)
    field[:sec.physical] = physical
    error = AUDIT['residual'](sec,ops,field,before+direction*lam,stress,reactions=True)
    measure = witness.verify_leader(witness.evaluate(physical))
    distance = law.norm(y-base)
    phase_error = float(phase@(y-base)/length-part)
    steel = law.material.steel_criteria()
    return dict(part=part,lambda_value=lam,phase_error=phase_error,equilibrium=error,
                concrete_use=measure,steel_use=steel,length_per_mille=length,
                distance_per_mille=distance,calls=solved.nfev,
                equilibrium_confirmed=(max(error.values())<=1. and max(measure,*steel.values())<=1.),
                on_plane=abs(phase_error)<=1.e-9,local=distance<=2.*part*length)


def probes(sec, law, witness, ops, states, before, direction):
    """Запускает HYBRD на двух фазовых плоскостях без записи проб в историю."""
    factor = states[-1,1]
    base = law.coordinates(states[-1,2:])
    tol = law.evaluate(base,before+factor*direction,verify=True)['tolerance']
    result = []
    continued = []
    for window in (1,3):
        delta = base-law.coordinates(states[-1-window,2:])
        change = factor-states[-1-window,1]
        length = law.norm(delta)
        phase = law.metric@delta/length
        for part in (1/8,1/16,1/32,1/64,1/128,1/256):
            def equations(z):
                load = before+direction*factor*z[-1]
                projected = (phase@(z[:-1]-base)/length-part)*1.e3
                return np.r_[law.evaluate(z[:-1],load)/tol,projected]

            guess = np.r_[base+part*delta,1.+part*change/factor]
            solved = root(equations,guess,method='hybr',options=dict(maxfev=420,xtol=1.e-10,factor=.5))
            test = measure_trial(sec,law,witness,ops,before,direction,base,factor,phase,length,part,solved)
            result.append(dict(window=window,**test))
        if window==3 and test['equilibrium_confirmed'] and test['on_plane']:
            # Промежуточный корень служит прогнозом. Его история остаётся непринятой.
            seed = solved.x
            for part in (1/128,1/64,1/32,1/16):
                solved = root(equations,seed,method='hybr',options=dict(maxfev=420,xtol=1.e-10,factor=.5))
                next_trial = measure_trial(sec,law,witness,ops,before,direction,base,factor,phase,length,part,solved)
                continued.append(dict(window=window,**next_trial))
                if not (next_trial['equilibrium_confirmed'] and next_trial['on_plane'] and next_trial['local']):
                    break
                seed = solved.x
    return result,continued


def continue_minimax(sec, law, witness, ops, states, before, direction, steps):
    """Продолжает растущий участок из сохранённого состояния с обновлением материала после приёмки."""
    minimax = run_path(str(HERE/'Test-CoupledInterruptedMinimax.py'))
    records = []
    for step in range(steps):
        if states[-1,1]<=states[-2,1]:
            break
        balance = minimax['LocalBalance'](sec,law,ops,states,before,direction)
        attempts = (('last',.25),) if step==0 else (
            ('last',1.),('window',.5),('last',.5),('window',.25),('last',.25))
        accepted = False
        for axis_name,part in attempts:
            axis = balance.axis if axis_name=='last' else balance.window
            normal = np.r_[axis,0.]
            trial,_ = minimax['correction'](balance,np.r_[axis*part,part],normal,part)
            field,error,concrete,steel = balance.check(trial,witness)
            factor = balance.factor+balance.load_step*trial[-1]
            phase_error = float(normal@trial-part)
            distance = float(np.linalg.norm(trial[:-1]))
            accepted = (factor>0. and max(error.values())<=1. and max(concrete,*steel.values())<=1.
                        and abs(phase_error)<1.e-8 and distance<=2.*part)
            records.append(dict(step=step+1,axis=axis_name,part=part,lambda_value=factor,equilibrium=error,
                                concrete=concrete,**steel,phase_error=phase_error,distance=distance,
                                accepted=bool(accepted)))
            if accepted:
                law.material.response(sec.b@field,accept=True)
                witness.commit(witness.evaluate(field))
                states = np.vstack((states,np.r_[1.,factor,field]))
                break
        if not accepted:
            break
    return records


def inspect(source, count, minimax_steps=0):
    folder = Entry(source)
    build = READ(folder/'Build.json')
    raw = READ(folder/'InputToResults.json')
    row = raw['strength'][2]
    QA['MATRIX']['check_limits'](raw,QA['STANDARD'])
    QA['check_material'](folder,QA['STANDARD'])
    assert raw['source']==build['WorkbookSHA256'] and build['Compiled'] and not build['ProductionChanged']
    assert raw['geometryFixture']=='Rectangle' and raw['mask']==32 and raw['full']
    assert raw['loadsAtPoint']==[-100.,-8.,3.,1.,12.,-9.] and raw['offset']==[15.,-20.]
    assert raw['forcePointTarget']==raw['actualForcePointCount']==100 and raw['searchSeconds']==240
    assert row[29]=='OK' and row[51]=='TimeOut' and row[37:44]==[None]*7 and row[50] is None
    before,direction = AUDIT['load_parts'](raw,32)
    np.testing.assert_array_equal(before,[-100000.,-6000000.,1500000.,1240000.,12000.,0.])
    operators = run_path(str(HERE/'Test-CoupledCompositeMyQx.py'))['test_operators']()
    operators['OPS'].logFile(os.devnull,'-noEcho')
    grid = operators['DATA']['read_grid'](folder/'TestHollowGrid100.bin')
    sec = operators['REBALANCE']['Operator'](folder/'TestHollowEquations.bin',grid)
    parameters,limit = operators['DATA']['read_material'](folder/'TestHollowMaterial.bin')
    law = operators['Equilibrium'](sec,parameters,limit,direction,False)
    witness = operators['CompressionWitness'](operators['OPS'],sec,parameters,limit)
    states,ratio,use = prefix(folder,sec,law,witness,operators,before,direction,count)
    result = dict(archive_sha256=sha256(Path(source.filename).read_bytes()).hexdigest(),
                  count=count,lambda_value=states[-1,1],concrete_use=use,worst_residual=ratio)
    if minimax_steps:
        result['continuation'] = continue_minimax(sec,law,witness,operators,states,before,direction,minimax_steps)
    else:
        result['probes'],result['warm_probes'] = probes(sec,law,witness,operators,states,before,direction)
    return result


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('output',type=Path)
    parser.add_argument('--prefix',type=int,default=55)
    parser.add_argument('--minimax-steps',type=int,default=0,help='Количество продолжений на растущем участке после сохранённого префикса.')
    parser.add_argument('--pack',nargs=2,type=Path,metavar=('REFERENCE','RUN'))
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    if args.minimax_steps<0:
        parser.error('Количество шагов должно быть неотрицательным.')
    if args.pack:
        pack(args.archive,*args.pack)
    with ZipFile(args.archive) as source:
        result = inspect(source,args.prefix,args.minimax_steps)
    QA['MATRIX']['write_json'](args.output,result)
    if args.minimax_steps:
        completed = [row for row in result['continuation'] if row['accepted']]
        print(result['count'],result['lambda_value'],len(completed),completed[-1]['lambda_value'] if completed else None)
    else:
        accepted = [sum(p['equilibrium_confirmed'] and p['on_plane'] and p['local'] for p in result[key])
                    for key in ('probes','warm_probes')]
        print(result['count'],result['lambda_value'],result['worst_residual'],*accepted)
