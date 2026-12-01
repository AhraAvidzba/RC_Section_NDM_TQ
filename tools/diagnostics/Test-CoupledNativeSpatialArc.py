"""Сверяет дуговой шаг VBA с независимым продолжением OpenSees на той же истории."""
import argparse
from datetime import datetime
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct
from uuid import uuid4

import numpy as np


HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
RUNNER = run_path(str(HERE/'Run-CoupledCapacityRegression.py'))
HELPERS = ROOT/'tmp/material-consistency'
SOLVER = ROOT/'src/Solver/CCoupledNewtonSolver.cls'
OUTPUT_NAMES = ('solved','lambda','radius','advance','material','steel','control_residual',
                'weak_residual','seconds','has_uncertainty','lambda_uncertainty','initial_lambda')


def read_json(path):
    return json.loads(path.read_bytes())


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def reference(replay, subdivisions, follow=False):
    source = replay/'PathMx/History.bin'
    raw = source.read_bytes()
    width, = struct.unpack_from('<i',raw)
    original = np.frombuffer(raw[4:],'<f8').reshape(-1,width)
    prefix = 'ReducedShoulders4-weak-mode-right'
    anchor_file = replay/'PathMx'/f'{prefix}16-rotated.json'
    resumed = 10 if follow else 8
    reference_file = replay/'PathMx'/f'{prefix}{subdivisions}-rotated-refined-resume{resumed}-arc.json'
    anchor = read_json(anchor_file)
    proof = read_json(reference_file)
    initial_packet = anchor_file.with_suffix('.npz')
    proof_packet = reference_file.with_suffix('.npz')
    assert digest(source)==anchor['source_history_sha256']==proof['source_history_sha256']
    assert digest(initial_packet)==anchor['fields_sha256'] and digest(proof_packet)==proof['fields_sha256']
    with np.load(initial_packet) as initial, np.load(proof_packet) as accepted:
        states = initial['states']
        witness_index = len(states)
        assert witness_index == 8 and np.array_equal(states,accepted['states'][:witness_index])
        expected = accepted['states'][witness_index:]
    witnesses = list(zip(expected,proof['accepted'][witness_index:],strict=True))
    for values,witness in witnesses:
        assert values[-1]==witness['lambda_value'] and witness['normalized_residual_MPa']<=1.e-6
    fields = np.vstack((original[:anchor['source_peak_index']-1],states[:,:width]))
    return fields,states[-2:,-1],witnesses


def physical_metric(replay):
    native = replay/'Independent/Cold/Native'
    read_packet = run_path(str(HELPERS/'TestFixedProjectionVBA.py'))['TestReadPacket']
    concrete_count = int(read_packet(native/'MainCapacityHistory.bin',b'NDMMAINHIST00003')[0][2])
    read_operators = run_path(str(HELPERS/'Check-TestHardHalfSteps.py'))['TestOperators']
    _,loads,_,_,points,_,basis,gradient = read_operators(native/'MainCapacity.Operators.csv',60,concrete_count+20)
    stations = np.array([basis + side*.001*gradient for side in (-1,0,1)])
    weights = np.sqrt(points[:,2]/(3.*points[:,2].sum()))
    measure = (stations*weights[None,:,None,None]*np.sqrt([1,1,1,.5,.5,.5])[None,None,:,None]).reshape(-1,60)
    area = 1./loads[0,0]
    length = loads[0,0]/loads[1,1]
    return measure,np.array([area,area*length,area*length,area*length,area,area])


def run_case(work,book,name,seed_mode,case,metric,force_scales,reference_state,probe_transition=False):
    fields,factors,witness_field,witness = reference_state
    radius = witness['arc_radius']
    folder = work/name
    folder.mkdir()
    if probe_transition:
        (folder/'ProbeTransition.flag').touch()
    (folder/'Input.bin').write_bytes(struct.pack('<6dii5d',*case['loads'],case['path'],10,8.,37.5,0.,*case['reference_mm']))
    (folder/'Limits.bin').write_bytes(struct.pack('<3d',*case['limits']))
    use_witness = seed_mode=='witness'
    expected_lambda = witness_field[-1] if witness_field is not None else 0.
    packet = struct.pack('<iiidddd',fields.shape[1],len(fields),use_witness,radius,*factors,expected_lambda)
    packet += fields.astype('<f8',copy=False).tobytes()
    if use_witness:
        packet += witness_field[:-1].astype('<f8',copy=False).tobytes()
    (folder/'SpatialArc.bin').write_bytes(packet)
    RUNNER['run_ps'](work/'tools/build_workbook/Run-Audit03Watchdog.ps1',[
        '-SourceWorkbook',book,'-ReportPath',f'{name}/Probe.txt','-Macro','modTestConcreteCapacityPaths.TestRunConcreteCapacityPath',
        '-MacroArgument1',folder,'-TimeoutSeconds','150'],work,folder/'Runner.log')
    assert read_json(folder/'Probe.txt.ProcessClosure.json')['Passed']
    native = np.fromfile(folder/'ArcResult.bin',dtype='<f8')
    assert np.isfinite(native).all()
    record = dict(zip(OUTPUT_NAMES,native[:len(OUTPUT_NAMES)],strict=True))
    record.update(expected_lambda=expected_lambda,expected_radius=radius,seed=seed_mode,prefix_fields=len(fields))
    if witness_field is not None:
        record['expected_material']=max(witness[k] for k in ('concrete_compression','bar_compression','bar_tension','hoop'))
    record['details']=(folder/'ArcStatus.txt').read_text('utf-16').splitlines()
    event = folder/'TransitionStatus.txt'
    if event.is_file():
        record['transition'] = event.read_text('utf-16').splitlines()
    record['failures']=[]
    if not record['solved']:
        record['failures'].append('VBA не решил дуговое равновесие.')
        return record

    forces,field,projection = np.split(native[len(OUTPUT_NAMES):],[6,66])
    advance = field-fields[-1]
    independent_radius = np.linalg.norm(metric@advance)
    independent_row = metric.T@(metric@advance)/radius
    target=np.array(case['loads'],float)
    target[1]*=record['lambda']
    x,y=case['reference_mm']
    target[1]+=y*target[0]
    target[2]+=x*target[0]
    target[3]+=x*target[5]-y*target[4]
    record.update(radius_independent=independent_radius,resultants_N_Nmm=forces.tolist(),
                  force_residual_MPa=max(abs((forces-target)/force_scales)),
                  gradient_difference=max(abs(projection-independent_row)))
    checks = [
        (abs(record['radius']-radius)<=1.e-10 and abs(independent_radius-radius)<=1.e-10,'Длина дуги не совпала.'),
        (record['advance']>=.2*radius,'Решение развернулось против принятой ветви.'),
        (abs(record['control_residual'])<=1.e-6 and record['weak_residual']<=1.e-6 and record['force_residual_MPa']<=1.e-6,
         'Полная система равновесия не прошла строгую проверку.'),
        (record['gradient_difference']<=1.e-8,'Касательная уравнения дуги расходится с независимой.'),
        (0.<=record['material']<=1.,'Достигнуто недопустимое состояние материала.'),
        (record['has_uncertainty'],'Не оценена чувствительность множителя нагрузки.')
    ]
    if witness_field is not None:
        record['distance_from_witness']=np.linalg.norm(metric@(field-witness_field[:-1]))
        checks.extend((
            (abs(record['material']-record['expected_material'])<=1.e-6,'Контроль материала не совпал.'),
            (abs(record['lambda']-expected_lambda)<=1.e-4 and record['distance_from_witness']<=.05*radius,
             'Вычисленная ветвь расходится с независимым продолжением.')
        ))
    record['failures']=[message for check,message in checks if not check]
    return record


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('replay',type=Path)
    parser.add_argument('--workbook',type=Path,required=True)
    parser.add_argument('--scratch',type=Path,default=Path('D:/CodexScratch/RC_Section_NDM_TQ/NativeSpatialArc'))
    parser.add_argument('--subdivisions',type=int,nargs='+',choices=(32,64),default=(64,))
    parser.add_argument('--seed',nargs='+',choices=('secant','witness'),default=('secant','witness'))
    parser.add_argument('--follow',action='store_true',help='Последовательно рассчитывать шаги от полей VBA, проверяя указанные начальные приближения.')
    parser.add_argument('--probe-transition',action='store_true',help='Проверять материальную границу после неудачной дуговой пробы.')
    args = parser.parse_args()
    if args.follow and args.subdivisions not in ((64,),[64]):
        parser.error('Для последовательности подготовлен эталон на 64 подшагах.')
    work = (args.scratch/(datetime.now().strftime('%Y%m%d-%H%M%S-')+uuid4().hex[:8])).resolve()
    work.mkdir(parents=True)
    controller = ROOT/'src/Solver/CCoupledDeformationContinuation.cls'
    book = RUNNER['prepare'](work,args.workbook.resolve(strict=True),deformation_controller=controller,newton_solver=SOLVER)
    case = read_json(RUNNER['CATALOG'])['cases']['PathMx']
    metric,force_scales = physical_metric(args.replay)
    results = dict(workbook_sha256=digest(book),newton_solver_sha256=digest(work/'src'/SOLVER.name),cases={})
    def write_results():
        (work/'Results.json').write_text(json.dumps(results,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')

    def save_case(name,mode,fields,factors,witness_field,witness):
        state = (fields,factors,witness_field,witness)
        record = run_case(work,book,name,mode,case,metric,force_scales,state,args.probe_transition)
        results['cases'][name]=record
        print(name,'FAIL' if record['failures'] else 'PASS',record['lambda'],record['failures'],flush=True)
        write_results()
        return record

    if args.follow:
        fields,factors,witnesses = reference(args.replay,64,follow=True)
        accepted_modes = []
        for index,(witness_field,witness) in enumerate(witnesses,1):
            for mode in dict.fromkeys(args.seed):
                name = f'arc-{index}-{mode}'
                record = save_case(name,mode,fields,factors,witness_field,witness)
                if not record['failures']:
                    break
            else:
                break
            width = fields.shape[1]
            accepted = np.fromfile(work/name/'ArcResult.bin',dtype='<f8',count=width,offset=8*(len(OUTPUT_NAMES)+6))
            fields = np.vstack((fields,accepted))
            factors = (factors[-1],record['lambda'])
            accepted_modes.append(mode)
        failed = len(accepted_modes)!=len(witnesses)
        results.update(expected_steps=len(witnesses),accepted_modes=accepted_modes,complete=not failed)
        write_results()
    else:
        for subdivisions in dict.fromkeys(args.subdivisions):
            fields,factors,witnesses = reference(args.replay,subdivisions)
            witness_field,witness = witnesses[0]
            for mode in dict.fromkeys(args.seed):
                save_case(f'{subdivisions}-{mode}',mode,fields,factors,witness_field,witness)
        failed = any(r['failures'] for r in results['cases'].values())
    print(work/'Results.json')
    return int(failed)


if __name__=='__main__':
    raise SystemExit(main())
