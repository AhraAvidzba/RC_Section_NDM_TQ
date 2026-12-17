"""ДЛЯ ТЕСТОВ. Сверяет принятую ветвь VBA и следующую пробу ASD при том же поле без повторного принятия."""

import argparse
from hashlib import sha256
import os
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
from zipfile import ZIP_DEFLATED, ZipFile, Path as Entry

import numpy as np
from scipy.optimize import root


HERE = Path(__file__).resolve().parent
SINGLES = run_path(str(HERE/'Test-CoupledRectangleSingles.py'))
QA = SINGLES['MATRIX']
READ = QA['read']
MASKS = (27,31)
OPERATORS = ('TestHollowEquations.bin','TestHollowMaterial.bin')


def pack(folder, archive):
    """Сохраняет обе истории, числа до пика из исходной серии и сведения об отдельной сборке."""
    trace = folder/'ShearForward'
    reference = folder/'Singles/Rectangle/full/Tplus'
    with ZipFile(archive,'x',ZIP_DEFLATED,compresslevel=9) as output:
        output.write(trace/'docs/regression/CodeUpdate.json','Build.json')
        output.write(trace/'src/CCoupledFieldContinuation.cls','Diagnostic.cls')
        for file in OPERATORS:
            output.write(reference/file,file)
        for mask in MASKS:
            case = trace/f'Full{mask}'
            peak = folder/f'Rectangle/peak-{mask}-1'
            for file in OPERATORS:
                assert (peak/file).read_bytes()==(reference/file).read_bytes()
            cells = SINGLES['test_geometry']
            assert cells(READ(case/'GeometryReadback.json'))==cells(READ(reference/'GeometryReadback.json'))
            for file in ('InputToResults.json','Attempts.csv','RC_Section_NDM_execution_report.txt','TestAcceptedBranch.bin'):
                output.write(case/file,f'{mask}/'+file)
            output.write(folder/f'Rectangle/full-{mask}-1/InputToResults.json',f'{mask}/Original.json')
            output.write(peak/'InputToResults.json',f'{mask}/Peak.json')
            output.write(peak/'TestHollowGrid100.bin',f'{mask}/TestHollowGrid100.bin')


def inputs(path, build, mask):
    """Восстанавливает вектор в центре сечения, разделяя переменные и постоянные усилия до переноса."""
    test,original,quick = (READ(path/f) for f in ('InputToResults.json','Original.json','Peak.json'))
    assert build['Compiled'] and not build['ProductionChanged'] and test['source']==build['WorkbookSHA256']
    assert original['source']==quick['source'] and test['full'] and original['full'] and not quick['full']
    for data in (test,original,quick):
        QA['MATRIX']['check_limits'](data,QA['STANDARD'])
        assert data['mask']==mask and data['geometryFixture']=='Rectangle'
        assert data['loadsAtPoint']==[-100.,-8.,3.,1.,12.,-9.] and data['offset']==[15.,-20.]
        assert data['forcePointTarget']==data['actualForcePointCount']==100 and data['integrationMode']=='User'
        assert data['hoopSpacing']==37.5 and data['strength'][2][29]=='OK'
        row = data['strength'][2]
        if data['full']:
            assert row[51]=='NumFail' and 'λ = 0' in row[34] and row[37:44]==[None]*7 and row[50] is None
        else:
            assert data['dropPercent']==5 and row[51]=='OK' and row[37]==row[50]
    before,direction = load_parts(test,mask)
    return before,direction,quick['strength'][2][37]


def load_parts(data, mask):
    """Масштабирует выбранные усилия в точке приложения до переноса к центру."""
    loads = np.array(data['loadsAtPoint'])*[1.e3,1.e6,1.e6,1.e6,1.e3,1.e3]
    x,y = data['offset']
    def center(v):
        n,mx,my,t,qx,qy = v
        return np.array([n,mx+y*n,my+x*n,t+x*qy-y*qx,qx,qy])
    direction = center(loads*[bool(mask&(1<<i)) for i in range(6)])
    return center(loads)-direction,direction


def residual(sec, operators, field, target, stress, *, reactions=False):
    """Проверяет все слабые уравнения с исходными реакциями и повторно интегрирует шесть усилий."""
    derivative = (stress[2]-stress[0])/(2*operators['HALF_STATION'])
    weak = (sec.g@field-sec.l@target+np.einsum('pcd,pc->d',sec.w,stress[1])
            +np.einsum('pcd,pc->d',sec.v,derivative))
    if reactions:
        columns = sec.g[:,sec.physical:]
        weak += columns@np.linalg.lstsq(columns,-weak,rcond=None)[0]
    forces = np.einsum('npc,pc->n',sec.integrate,stress[1])
    tol = operators['tolerance'](target,sec)
    assert np.isfinite(weak).all() and np.isfinite(forces).all() and tol>0.
    return dict(weak=float(max(abs(weak*sec.row_scale))/tol),
                force=float(max(abs((forces-target)/sec.scale))/tol))


def control(folder, operators):
    """Проверяет, встречается ли эффект в успешном расчёте при тех же материалах и геометрии."""
    archive = HERE.parents[1]/'tests/fixtures/CoupledStandardApproach25_20261218.zip'
    with ZipFile(archive) as source:
        path = Entry(source)/'full-25'
        saved = READ(path/'Readback.json')
        grid = operators['DATA']['read_grid'](path/'TestHollowGrid100.bin')
        assert (path/OPERATORS[1]).read_bytes()==(folder/OPERATORS[1]).read_bytes()
    reference = operators['DATA']['read_grid'](folder/'27'/'TestHollowGrid100.bin')
    for key in (1,3,4):
        np.testing.assert_array_equal(grid[key],reference[key])
    assert saved['mask']==25 and saved['offset']==[15.,-20.] and saved['criterion']['reason']=='material'
    assert saved['criterion']['strain_limit']==.0035 and saved['criterion']['utilization']>=.99
    sec = operators['REBALANCE']['Operator'](folder/OPERATORS[0],grid)
    args,limit = operators['DATA']['read_material'](folder/OPERATORS[1])
    material = operators['REBALANCE']['NativeMaterial'](sec,args,limit,False)
    fields = sec.coordinates(grid[-1])
    direction = np.array([-1.e5,2.e6,-1.5e6,1.24e6,1.2e4,0.])
    offset = np.array([0.,-8.e6,3.e6,-135000.,0.,-9000.])
    np.testing.assert_allclose(grid[2][:,0],offset+saved['peak'][1]*direction,atol=1.e-6,rtol=1.e-13)
    records = []
    for i,((_,factor),field,strain) in enumerate(zip(saved['curve'],fields,grid[-1],strict=True)):
        target = min(factor,1.)*offset+factor*direction
        stress = material.response(strain,accept=True).copy()
        original = residual(sec,operators,field,target,stress,reactions=True)
        assert max(original.values())<=1.
        after = material.response(strain,accept=False)
        outgoing = residual(sec,operators,field,target,after,reactions=True)
        records.append(dict(index=i+1,factor=factor,accepted=original,outgoing=outgoing))
    return dict(archive_sha256=sha256(archive.read_bytes()).hexdigest(),history=records)


def correction(law, witness, field, previous, target):
    """Ищет стартовое поле на прежней нагрузке. Пробу не добавляет к истории материала."""
    base = law.coordinates(field)
    scale = law.evaluate(base,target,verify=True)['tolerance']
    solution = root(lambda y:law.evaluate(y,target)/scale,base,method='hybr',
                    options=dict(maxfev=480,xtol=1.e-10,factor=.5))
    result = law.evaluate(solution.x,target,verify=True)
    ratio = max(result['weak'],result['force_error'])/result['tolerance']
    trial = witness.evaluate(law.basis@solution.x)
    measure = witness.verify_leader(trial)
    length = law.norm(solution.x-base)/law.norm(base-law.coordinates(previous))
    return dict(ratio=ratio,concrete=measure,relative_step=length,evaluations=solution.nfev,
                within_equilibrium=bool(ratio<=1.),committed=False)


def inspect(folder, operators, mask, solve):
    """Сопоставляет полную нисходящую ветвь и независимую запись того же поля в быстром режиме."""
    path = folder/str(mask)
    offset,direction,peak = inputs(path,READ(folder/'Build.json'),mask)
    grid = operators['DATA']['read_grid'](path/'TestHollowGrid100.bin')
    sec = operators['REBALANCE']['Operator'](folder/OPERATORS[0],grid)
    args,limit = operators['DATA']['read_material'](folder/OPERATORS[1])
    assert limit==.0035 and sec.n==60 and sec.nc==164
    for hoop in (0,1):
        curve = grid[4]['curve'][grid[4]['hoop']==hoop]
        assert len(curve)>0
        np.testing.assert_allclose(curve[:,[0,-1],0],np.tile([-.025,.025],(len(curve),1)),rtol=0.,atol=1.e-14)
    law = operators['Equilibrium'](sec,args,limit,direction,False)
    witness = operators['CompressionWitness'](operators['OPS'],sec,args,limit)
    raw = (path/'TestAcceptedBranch.bin').read_bytes()
    count,size = struct.unpack_from('<2i',raw)
    assert count==51 and size==sec.n
    states = np.frombuffer(raw,'<f8',offset=8).reshape(count,size+2)
    np.testing.assert_array_equal(states[:12,0],states[:12,1])
    assert states[11,1]==1. and np.all(states[12:,0]==1.) and states[-1,1]==0.
    assert max(states[:,1])==peak and np.argmax(states[:,1])==35 and np.all(np.diff(states[35:,1])<0.)
    np.testing.assert_allclose(grid[2][:,0],offset+peak*direction,atol=1.e-6,rtol=1.e-13)
    records = []
    for i,state in enumerate(states):
        field = state[2:]
        target = state[0]*offset+state[1]*direction
        strain = sec.b@field
        if i<len(grid[-1]):
            np.testing.assert_allclose(strain,grid[-1][i],atol=1.e-12,rtol=0.)
        # NativeMaterial повторно заполняет тот же массив, поэтому первая проба требует копии.
        stress = law.material.response(strain,accept=True).copy()
        original = residual(sec,operators,field,target,stress)
        assert max(original.values())<=1.
        trial = witness.evaluate(field)
        use = witness.verify_leader(trial)
        steel = law.material.steel_criteria()
        assert max(use,*steel.values())<.99
        leader = int(np.argmax(trial[-1][:,1]))
        station,point = divmod(leader,sec.nc)
        witness.commit(trial)
        after = law.material.response(strain,accept=False)
        outgoing = residual(sec,operators,field,target,after)
        delta = abs(after[:,:sec.nc]-stress[:,:sec.nc])
        entry = dict(index=i+1,factor=state[1],concrete=use,point=point+1,station=station-1,**steel,
                     accepted=original,outgoing=outgoing,stress_change_MPa=float(delta.max()))
        if solve and 33<=i<=35:
            entry['correction'] = correction(law,witness,field,states[i-1,2:],target)
        records.append(entry)
    assert len(grid[-1])==36 and abs(records[-1]['concrete']-law.material.criteria()['concrete'])<1.e-9
    assert all(max(r['outgoing'].values())>1. for r in records[33:36])
    return dict(peak=peak,verified_prefix=len(grid[-1]),compression_at_peak=records[35]['concrete']*limit,
                max_ratio=max(max(r['accepted'].values()) for r in records),history=records)


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('report',type=Path)
    parser.add_argument('--pack',type=Path)
    parser.add_argument('--solve',action='store_true')
    parser.add_argument('--native',action='store_true',help=argparse.SUPPRESS)
    options = parser.parse_args()
    if not __debug__:
        parser.error('Для проверки требуется Python без отключения assert.')
    if options.pack:
        pack(options.pack,options.archive)
    if not options.native:
        # NDTest пишет большой служебный поток в stderr даже при отключённом echo.
        child = subprocess.run([sys.executable,'-B','-X','utf8',__file__,str(options.archive),
                                str(options.report),'--native']+(['--solve'] if options.solve else []),
                               stderr=subprocess.PIPE)
        if child.returncode:
            raise RuntimeError(child.stderr.strip()[-1800:].decode('utf-8','replace'))
        raise SystemExit()
    operators = run_path(str(HERE/'Test-CoupledCompositeMyQx.py'))['test_operators']()
    operators['OPS'].logFile(os.devnull,'-noEcho')
    result = dict(archive_sha256=sha256(options.archive.read_bytes()).hexdigest(),cases={})
    with ZipFile(options.archive) as source:
        result['control_25'] = control(Entry(source),operators)
        for mask in MASKS:
            case = inspect(Entry(source),operators,mask,options.solve)
            result['cases'][str(mask)] = case
            print(mask,case['peak'],case['compression_at_peak'],case['max_ratio'],flush=True)
    QA['MATRIX']['write_json'](options.report,result)
