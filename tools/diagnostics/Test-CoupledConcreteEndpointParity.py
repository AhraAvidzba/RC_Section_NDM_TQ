"""Проверка шестикомпонентного равновесия и предела бетона в Excel на той же предыстории, что и в OpenSees."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import shutil
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

import numpy as np


here = Path(__file__).resolve().parent
recovery = run_path(str(here/'Test-CoupledHoopRecovery.py'))
driver = recovery['driver']
fixture = recovery['fixture']
parent = driver['scratch']/'HoopRecoveryPacing_20261201'
lab = driver['scratch']/'ConcreteEndpointParity_20261201'
case = fixture['case_path'](8, 37.5, 1, parent)
module = 'modTestSelectableMaterialCore'
read_packet = driver['packets']['TestReadPacket']
pack = driver['packets']['TestPack']
sha = driver['sha']


def build():
    original = fixture['lab']/'tests'/(module + '.bas')
    source = original.read_text('utf-8-sig')
    gate = '        valid = valid And actualAdvance > 0# And distance <= 3# * actualAdvance And materialUse <= 1#'
    assert source.count(gate) == 1
    observation = r'''
        Dim testMaterial As Double, testSteel As Double, testPoint As Long, testKind As Long
        Dim testInfo As Variant, testRow() As Double, testField() As Double, testMatrix() As Double, testResidual() As Double, testPrefix() As Double
        solver.TestSpatialMaterialUtilization testMaterial, testSteel, testPoint, testKind
        solver.TestCopyControlledLinearization 0.000001, 0#, testInfo, testRow, testField, testMatrix, testResidual, testPrefix
        handle = FreeFile: Open folder & "\Native\ConcreteEndpoint.bin" For Binary Access Write As #handle
        magic = "NDMCONCENDPT0001": Put #handle, , magic
        TestWriteVector handle, Array(testMaterial, testSteel, testPoint, testKind, solver.GuidedMaterialStation)
        TestWriteVector handle, testInfo: TestWriteVector handle, testResidual: TestWriteVector handle, testPrefix
        Close #handle: handle = 0'''
    recovery['build_controller'](lab, parent, source.replace(gate, gate + observation), module)


def native_case(steps, index, mode, target=1.):
    history_record = json.loads((case/'NativeEvidence.json').read_bytes())['runs']['Cold']['longest_accepted']
    history = case/'Cold/Native'/history_record['file']
    name = f'MaterialRoot{steps}Modal' + ('' if target == 1. else f'Target{target}')
    report = json.loads((parent/(name+'.json')).read_bytes())
    states_file = parent/(name+'Fields.npz')
    assert sha(history) == history_record['sha256'] == report['history_sha256']
    assert report['completed'] and sha(states_file) == report['fields_sha256']
    accepted = [r for r in report['trials'] if r['accepted']]
    data = read_packet(history, b'NDMMAINHIST00003')
    prefix = list(data)
    with np.load(states_file, allow_pickle=False) as fields:
        states = fields['states']
    assert states.shape == (steps, 61) and index < steps
    for z in states[:index]:
        prefix.extend(([1., z[-1]], z[:60]))
    prefix[3] = [len(prefix[4::2])]
    a, b = [np.r_[field, factor[1]] for field, factor in zip(prefix[5::2][-2:],prefix[4::2][-2:],strict=True)]
    witness = states[index]
    operators = case/'Cold/Native/MainCapacity.Operators.csv'
    operators_reader = run_path(str(driver['helpers']/'Check-TestHardHalfSteps.py'))['TestOperators']
    _, load, _, _, coords, _, B, gradient = operators_reader(operators, 60, int(data[0][1]))
    tensor = np.stack([B + s*.001*gradient for s in (-1,0,1)])
    w = coords[:,2] / (3*coords[:,2].sum())
    increment = np.einsum('spcd,d->spc',tensor,b[:60]-a[:60])
    row = np.einsum('spcd,spc,p,c->d', tensor,increment,w,[1,1,1,.5,.5,.5],optimize=True)
    row /= np.sqrt(row @ (b[:60]-a[:60]))
    previous, current, requested = [sum(map(float, row * state[:60])) for state in (a,b,witness)]
    assert previous < current < requested
    seed = witness if mode == 'Witness' else b + (requested-current)/(current-previous)*(b-a)
    role = name + f'Step{index+1}' + mode
    root = lab/role
    (root/'Native').mkdir(parents=True)
    inputs = root/'Input'
    shutil.copytree(case/'Cold/Input', inputs)
    (inputs/'SelectedHistory.bin').write_bytes(pack(b'NDMMAINHIST00003',prefix))
    (inputs/'ExactArcTask.bin').write_bytes(pack(b'NDMEXACTTASK0001',[
        [requested, seed[-1], .1, 30, current, previous, requested-current, 1], row, seed[:60], b[:60], a[:60]]))
    driver['run'](lab,role,test_macro=module+'.TestRunExactArcTask')
    native = root/'Native'
    assert json.loads((native/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
    assert sha(operators) == sha(native/'MainCapacity.Operators.csv')
    info, projection, actual_seed, field, forces, offset, direction, header, task = read_packet(
        native/'ExactArcProbe.bin',b'NDMARCEXACT00001')
    assert info[6] == info[7] and np.array_equal(projection,row) and np.array_equal(actual_seed,seed[:60])
    ref = accepted[index]
    result = dict(role=role,external_seed=mode=='Witness',known_projection_target=True,
                  start_count=prefix[3][0],native_solved=bool(info[0]),native_valid=bool(info[1]),
                  external_lambda=ref['lambda_value'],external_use=ref['concrete_use'],
                  external_hoop_use=ref['hoop_use'],external_longitudinal_use=ref['longitudinal_use'],
                  external_Xc=ref['native_Xc'],solver_seconds=info[5],iterations=int(info[14]))
    if info[0]:
        materials, numbers, residual, replay = read_packet(native/'ConcreteEndpoint.bin',b'NDMCONCENDPT0001')
        assert np.array_equal(replay.reshape(-1,60),prefix[5::2]) and numbers[3]==info[2]
        scales = 1/np.array([load[0,0], load[1,1], load[1,1], load[1,1], load[0,0],load[0,0]])
        errors = [max(abs(residual[:56])),max(abs(residual[56:60]))*numbers[2],
                  max(abs(forces-offset-info[2]*direction)/scales),abs(residual[-1])]
        result.update(native_lambda=info[2],native_material_use=materials[0],native_steel_use=materials[1],
                      concrete_point=int(materials[2]),kind=int(materials[3]),station=int(materials[4]),
                      normalized_errors_MPa=errors,forces_N_Nmm=forces.tolist(),control_distance=info[10],
                      incoming_advance=info[11],max_field_difference=float(max(abs(field-witness[:60]))))
        result['field_parity'] = bool(max(errors)<=1.e-6 and materials[2]==ref['point'] and materials[3]==2
                                      and materials[4]==ref['station'] and abs(materials[0]-ref['concrete_use'])<1.e-8
                                      and abs(info[2]-ref['lambda_value'])<1.e-7 and info[11]>0)
    driver['write'](root/'Result.json',result)
    return result


def record():
    reports=driver['repo']/'docs/reports'
    files={}
    numerical={}
    for folder,label in [(parent,'H57'),(driver['scratch']/'HoopRecoveryProduct_20261201','H60')]:
        for path in sorted(folder.glob('MaterialRoot*Modal*.json')):
            data=json.loads(path.read_bytes())
            fields=path.with_name(path.stem+'Fields.npz')
            assert sha(fields)==data['fields_sha256']
            accepted=[r for r in data['trials'] if r['accepted']]
            assert all(max(r['normalized_errors_MPa'])<=1.e-6 and r['local'] for r in accepted)
            numerical[label+'/'+path.stem]=dict(completed=data['completed'],accepted=len(accepted),
                trials=len(data['trials']),wall_s=data['wall_s'],last=accepted[-1] if accepted else None)
            for f in (path,fields):
                files[label+'/'+f.name]=f
    workbook={}
    for path in sorted(lab.glob('*/Result.json')):
        role=path.parent.name
        data=json.loads(path.read_bytes())
        workbook[role]=data
        for f in [path,path.parent/'Input/ExactArcTask.bin',path.parent/'Input/SelectedHistory.bin',
                  *(path.parent/'Native').glob('*.bin'),path.parent/'Native/ExactArcResult.txt',
                  path.parent/'Native/Probe.txt.ProcessClosure.json']:
            files[role+'/'+f.relative_to(path.parent).as_posix()]=f
    assert len(workbook)==5 and all(r['field_parity'] for r in workbook.values() if r['external_seed'])
    results=[workbook[n]['native_lambda'] for n in ('MaterialRoot1ModalStep1Witness','MaterialRoot2ModalStep2Witness')]
    assert abs(results[1]/results[0]-1)<.001
    for f in (lab/'tests'/(module+'.bas'),lab/'docs/regression/CodeUpdate.json',lab/'Preparation.json',
              driver['scratch']/'ConcretePeakPrecision_20261201/src/CCoupledDeformationContinuation.cls'):
        files['VBA/'+f.name]=f
    out=reports/'Coupled6DConcreteEndpointParity_2026-12-01.json'
    with ZipFile(out.with_suffix('.zip'),'w') as archive:
        for name,f in files.items():
            archive.writestr(ZipInfo(name),f.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(out.with_suffix('.zip')) as archive:
        assert archive.testzip() is None
    driver['write'](out,dict(cold_search=False,history='Coupled6DRecoveryPacingD8S37.5_2026-12-01.json',
                             numerical=numerical,native_checks=workbook,
                             load_difference_fraction=abs(results[1]/results[0]-1),
                             archive_sha256=sha(out.with_suffix('.zip'))))


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action',choices=['build','run','record'])
    parser.add_argument('--steps',type=int,default=1)
    parser.add_argument('--index',type=int,default=0)
    parser.add_argument('--mode',choices=['Witness','Secant'],default='Witness')
    parser.add_argument('--target',type=float,default=1.)
    args = parser.parse_args()
    if args.action=='build':
        build()
    elif args.action=='record':
        record()
    else:
        print(native_case(args.steps,args.index,args.mode,args.target))
