"""Холодные проверки предельного сжатия бетона на одном сечении при разных траекториях нагрузки."""
import argparse
import json
import os
from pathlib import Path
from runpy import run_path
import shutil
import struct
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

import numpy as np
from scipy.optimize import root as solve


here = Path(__file__).resolve().parent
fixture = run_path(str(here/'Test-CoupledHoopMaterial.py'))
driver = fixture['driver']
source = driver['scratch']/'HoopRecoveryProduct_20261201'
reference = fixture['case_path'](8,37.5,1,source)
lab = driver['scratch']/'ConcreteDirections_20261201'
reports = driver['repo']/'docs/reports'
read_packet = driver['packets']['TestReadPacket']
sha = driver['sha']
catalog=json.loads((driver['repo']/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())['cases']
cases={key:(tuple(catalog[key]['loads']),catalog[key]['path'],catalog[key]['order'])
       for key in ('N','NM','NMT','MyPlus','MyMinus','NQx','NQy')}


def execute(key, source=source, output=lab):
    root = output/key
    root.mkdir(parents=True)
    assert sha(source/fixture['book']) == json.loads((source/'docs/regression/CodeUpdate.json').read_bytes())['WorkbookSHA256']
    for path in (fixture['book'],Path('docs/regression/CodeUpdate.json')):
        (root/path).parent.mkdir(parents=True,exist_ok=True)
        shutil.copyfile(source/path,root/path)
    shutil.copytree(source/'tools',root/'tools')
    (root/'Temp').mkdir()
    (root/'Cold/Native').mkdir(parents=True)
    inputs=root/'Cold/Input'
    shutil.copytree(reference/'Cold/Input',inputs)
    loads,path_code,n=cases[key]
    (inputs/'CapacityLoad.bin').write_bytes(struct.pack('<i6di',6,*loads,path_code))
    (inputs/'DiagnosticQuadrature.bin').write_bytes(struct.pack('<iii',2,n,1))
    driver['run'](root,'Cold')
    driver['audit'](root)


def correct_returned_load(context, dense, field, factor, offset, direction, limit, tension, compression):
    """Повторяет конечный шаг при неизменной нагрузке с собственной строгой коррекцией в OpenSees."""
    count=len(context.weights)-len(context.long)
    context.TestForcePointCount=count
    jacobian=run_path(str(driver['helpers']/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    amplitudes=np.max(abs(context.op),axis=(0,1,2))
    scales=np.divide(.001,amplitudes,out=np.ones_like(amplitudes),where=amplitudes>0)
    zero=np.zeros(60)
    def residual(q):
        return context.EvaluateTest(field+q*scales,factor,offset,direction,zero,0.,0.)[0][:-1]
    def tangent(q):
        x=field+q*scales
        context.ResponseTest(x)
        return jacobian(context,x)*scales
    solution=solve(residual,zero,jac=tangent,method='hybr',options={'xtol':1.e-10,'maxfev':100})
    x=field+solution.x*scales
    _,err,forces,_=context.EvaluateTest(x,factor,offset,direction,zero,0.,0.)
    trial=dense.evaluate(x)
    index=int(trial[2][:,1].argmax())
    station,point=divmod(index,count)
    xc=context.ops.NDTest('GetResponse',station*(count+20)+point+1,'equivalentTotalStrain')[1]
    assert abs(xc-trial[2][index,1])<1.e-9
    strains=np.einsum('spcd,d,pc->sp',context.op[:,count:],x,context.axis[count:])
    steel=abs(strains)/np.where(strains>=0,tension,compression)
    change=np.einsum('spcd,d->spc',context.op,x-field)
    return dict(lambda_value=factor,material_use=xc/limit,opensees_Xc=xc,point=point+1,station=station-1,
                hoop_use=steel[:,~context.long].max(),longitudinal_use=steel[:,context.long].max(),
                calls=int(solution.nfev),residuals_MPa=err[:3].tolist(),forces_N_Nmm=forces.tolist(),
                maximum_strain_component_correction=float(abs(change).max()))


def verify(key,output_root=lab,report_prefix='Coupled6DConcreteDirection',exact_terminal=False):
    root=output_root/key
    cold=root/'Cold'
    inputs=cold/'Input'
    native=cold/'Native'
    loads,path_code,n=cases[key]
    assert struct.unpack('<i6di',(inputs/'CapacityLoad.bin').read_bytes())==(6,*loads,path_code)
    assert struct.unpack('<iii',(inputs/'DiagnosticQuadrature.bin').read_bytes())==(2,n,1)
    assert all(sha(inputs/p.name)==sha(p) for p in (reference/'Cold/Input').iterdir()
               if p.name not in ('DiagnosticQuadrature.bin','CapacityLoad.bin'))
    assert struct.unpack('<i2d',(inputs/'HoopDimensions.bin').read_bytes())==(2,8.,37.5)
    limit=struct.unpack('<iddi',(inputs/'PhysicalLimits.bin').read_bytes())[1]
    evidence=json.loads((root/'NativeEvidence.json').read_bytes())['runs']['Cold']
    assert evidence['pid_closure']['Passed']
    capacity=evidence['capacity']
    kind,flag,*ultimate_forces=struct.unpack('<i8d',(native/'MaterialLimit.bin').read_bytes())[1:]
    status=(native/'MainCapacity.txt').read_text('utf-8-sig').splitlines()[:2]
    output=reports/f'{report_prefix}{key}_2026-12-01.json'
    observed={}
    states=[]
    histories=[]
    for field in ('MainCapacityHistory.bin',evidence.get('longest_accepted',{}).get('file')):
        if field and (native/field).is_file() and all(sha(native/field)!=sha(native/other) for other in histories):
            histories.append(field)
    for file in histories:
        packet=read_packet(native/file,b'NDMMAINHIST00003')
        count=int(packet[0][2])
        context=run_path(str(driver['helpers']/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](
            cold,count,native/'MainCapacity.Operators.csv')
        context.ops.logFile(os.devnull,'-noEcho')
        benchmark=run_path(str(here/'Test-CoupledDenseASDSpeed.py'))
        dense=run_path(str(here/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](
            context.op[:,:count],json.loads((inputs/'MaterialContract.json').read_bytes()),
            json.loads((benchmark['lab']/'Adjusted.json').read_bytes()))
        grades=context.test_steel_contract['grades']
        tension,compression=[np.where(context.long,grades['A400'][side+'_limit'],grades['A240'][side+'_limit'])
                             for side in ('tension','compression')]
        np.testing.assert_array_equal(packet[1]+packet[2],loads)
        assert np.count_nonzero(context.weights[:count])==n*n
        rows=[]
        try:
            for i,(factor,field) in enumerate(zip(packet[4::2],packet[5::2],strict=True),1):
                trial=dense.evaluate(field)
                _,err,forces,_=context.EvaluateTest(field,factor[1],packet[1]*factor[0],packet[2],np.zeros(60),0.,0.)
                idx=trial[2][:,1].argmax()
                station,point=divmod(int(idx),count)
                xc=trial[2][idx,1]
                eps=np.einsum('spcd,d,pc->sp',context.op[:,count:],field,context.axis[count:])
                steel=abs(eps)/np.where(eps>=0,tension,compression)
                row=dict(state=i,lambda_value=factor[1],concrete_use=xc/limit,point=point+1,station=station-1,
                         hoop_use=steel[:,~context.long].max(),longitudinal_use=steel[:,context.long].max(),
                         residuals_MPa=err[:3].tolist(),forces_N_Nmm=forces.tolist())
                if i==len(packet[4::2]) or abs(factor[1]-capacity['lambda_capacity'])<1.e-9:
                    actual=context.ops.NDTest('GetResponse',station*(count+20)+point+1,'equivalentTotalStrain')[1]
                    assert abs(actual-xc)<1.e-9
                    row['opensees_Xc']=actual
                    returned=capacity['has_ultimate'] and abs(factor[1]-capacity['lambda_capacity'])<1.e-8
                    near_end=i==len(packet[4::2]) and .99<=row['concrete_use']<=1.000000001
                    if (returned or near_end) and max(err[:3])>1.e-6:
                        row['fixed_load']=correct_returned_load(context,dense,field,factor[1],packet[1]*factor[0],
                                                                 packet[2],limit,tension,compression)
                rows.append(row)
                context.ResponseTest(field,True)
                dense.commit(trial)
        finally:
            context.CloseTest()
        observed[file]=rows
        states.extend(rows)
    endpoints=[r for r in states if 'opensees_Xc' in r and .99<=r['concrete_use']<=1.000000001
               and max(r['hoop_use'],r['longitudinal_use'])<1 and max(r['residuals_MPa'])<=1.e-6]
    at_capacity=[r for r in endpoints if abs(r['lambda_value']-capacity['lambda_capacity'])<1.e-8]
    matched=bool(capacity['has_ultimate'] and kind==2 and flag and at_capacity)
    checked=[r['fixed_load'] for r in states if 'fixed_load' in r and max(r['fixed_load']['residuals_MPa'])<=1.e-6
             and .99<=r['fixed_load']['material_use']<=1. and max(r['fixed_load']['hoop_use'],r['fixed_load']['longitudinal_use'])<1]
    corrected_capacity=[r for r in checked if kind==2 and flag and capacity['has_ultimate'] and abs(r['lambda_value']-capacity['lambda_capacity'])<1.e-8]
    peak_checked=bool(capacity['has_ultimate'] and capacity['peak_lambda']>0 and any(
        abs(r['lambda_value']-capacity['peak_lambda'])<1.e-8 and
        min(max(r['residuals_MPa']),max(r.get('fixed_load',{'residuals_MPa':[1.]})['residuals_MPa']))<=1.e-6
        for r in states))
    exact=None
    if exact_terminal or (peak_checked and not (checked or endpoints)):
        # У последней точки спада независимая силовая поправка может попасть в складку кривой.
        # Тогда проверяется новое равновесие при точном Xc с неизвестным множителем нагрузки.
        for file,rows in observed.items():
            end=rows[-1]
            if not .99<=end['concrete_use']<=1. or len(rows)<3:
                continue
            packet=read_packet(native/file,b'NDMMAINHIST00003')
            model=run_path(str(here/'Test-CoupledRecoveryMaterialRoot.py'))['MaterialRoot'](
                root,history_file=file,prefix=len(rows)-1)
            guess=np.r_[packet[-1],packet[-2][1]]
            try:
                trials,ok=model.search(1.,modal=True,guide=[('returned-endpoint',guess)])
                exact=dict(prefix=len(rows)-1,accepted=ok,trials=trials)
            finally:
                model.ctx.CloseTest()
            break
    files=[root/'NativeEvidence.json',root/'Cold-closure.json',native/'Probe.txt.ProcessClosure.json',native/'MainCapacity.txt',
           native/'MaterialLimit.bin',native/'MainCapacity.bin',native/'MainTiming.bin',native/'MainCapacity.Operators.csv',
           *(native/p for p in histories),*list(inputs.iterdir())]
    archive_path=output.with_suffix('.zip')
    with ZipFile(archive_path,'w') as archive:
        for p in files:
            archive.writestr(ZipInfo(p.relative_to(root).as_posix()),p.read_bytes(),compress_type=ZIP_DEFLATED)
    out=dict(load_case=key,loads_N_Nmm=loads,path_code=path_code,force_points=n*n,book_sha256=sha(root/fixture['book']),
             concrete_limit=limit,capacity=capacity,material_kind=kind,material_flag=flag,ultimate_forces=ultimate_forces,
             solver_seconds=evidence['timing']['SolveCapacity_s'],status=status,histories=observed,
             concrete_at_capacity=matched,witness=at_capacity[0] if at_capacity else None,
             concrete_at_fixed_load_after_correction=bool(corrected_capacity),corrected_witness=corrected_capacity[0] if corrected_capacity else None,
             peak_equilibrium_checked=peak_checked,near_concrete_endpoints_corrected=checked,
             exact_endpoint=exact,
             material_endpoints=len(endpoints),archive_sha256=sha(archive_path))
    driver['write'](output,out)
    print(key,status[0],matched,'lambda',capacity['lambda_capacity'],'material',kind,flag,
          'tail',[(r[-1]['concrete_use'],max(r[-1]['residuals_MPa'])) for r in observed.values() if r])


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('case',choices=cases)
    parser.add_argument('--verify-only',action='store_true')
    variant=parser.add_mutually_exclusive_group()
    variant.add_argument('--peak-precision',action='store_true')
    variant.add_argument('--peak-replay',action='store_true')
    parser.add_argument('--exact-terminal',action='store_true')
    args=parser.parse_args()
    build=driver['scratch']/'ConcretePeakPrecision_20261201' if args.peak_precision else source
    if args.peak_replay:
        build=driver['scratch']/'ConcretePeakReplay_20261201'
    workspace=build/'Directions' if args.peak_precision or args.peak_replay else lab
    if not args.verify_only:
        execute(args.case,build,workspace)
    label='Coupled6DConcreteReplay' if args.peak_replay else ('Coupled6DConcreteRefined' if args.peak_precision else 'Coupled6DConcreteDirection')
    verify(args.case,workspace,label,args.exact_terminal)
