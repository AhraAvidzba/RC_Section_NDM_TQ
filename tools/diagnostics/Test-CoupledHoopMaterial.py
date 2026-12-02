"""Контроль смены определяющего материала при усилении хомута на исходной шестикомпонентной траектории."""
import argparse
import json
import os
from pathlib import Path
from runpy import run_path
import shutil
import struct
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED


HERE=Path(__file__).resolve().parent
driver=run_path(str(HERE/'Test-NativeGuidedBranchCandidate.py'))
base=driver['scratch']/'NativeGuidedFull1946_20261201_R18'
lab=driver['scratch']/'HoopMaterial1948_20261201'
book=driver['book']
sha=driver['sha']


def build():
    assert json.loads((base/'docs/regression/CodeUpdate.json').read_text('utf-8-sig'))['WorkbookSHA256']==sha(base/book)
    lab.mkdir(exist_ok=False)
    for sub in ('src','tests','Temp','docs/regression','workbook/output'):
        (lab/sub).mkdir(parents=True)
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), lab / 'Guard-IsolatedOffice.ps1')
    for p in (book, Path('workbook/output/RC_Section_NDM.xlsm')):
        shutil.copyfile(base/p,lab/p)
    shutil.copytree(base/'tools',lab/'tools')
    name='modTestSelectableMaterialCore'
    test=(base/'tests'/f'{name}.bas').read_text('utf-8-sig')
    original='    Set layout = New CTransverseRebarLayout: layout.AddContourGroup section, "TestASDCapacityHoop", "", 8#, 150#, 30#, "A240"'
    assert test.count(original)==1
    test=test.replace(original,'''    Dim hoopDimensions() As Double, dimensionFile As Integer
    dimensionFile = FreeFile: Open folder & "\\Input\\HoopDimensions.bin" For Binary Access Read As #dimensionFile
    TestReadFrozenVector dimensionFile, hoopDimensions: Close #dimensionFile
    If UBound(hoopDimensions) <> 2 Then Err.Raise 5, , "Для опыта нужны диаметр хомута и его шаг."
    Set layout = New CTransverseRebarLayout: layout.AddContourGroup section, "TestASDCapacityHoop", "", hoopDimensions(1), hoopDimensions(2), 30#, "A240"''')
    target=lab/'tests'/f'{name}.bas'
    target.write_text(test,encoding='utf-8-sig',newline='\r\n')
    compiler=(base/'Compile.ps1').read_text('utf-8-sig')
    import re
    compiler,count=re.subn(r'-ModuleNames @\([^\r\n]+?\)',"-ModuleNames @('modTestSelectableMaterialCore')",compiler)
    assert count==1
    (lab/'Compile.ps1').write_text(compiler,encoding='utf-8-sig')
    driver['write'](lab/'ParentCodeUpdate.json',{'WorkbookSHA256':sha(base/book)})
    driver['write'](lab/'Preparation.json',{'inputs':{p.relative_to(lab).as_posix():sha(p) for p in (target,lab/'Compile.ps1',lab/'Guard-IsolatedOffice.ps1')}})
    driver['run'](lab,'compile')


def case_path(diameter,spacing,shear,workspace=lab):
    suffix='' if shear==1 else f'Q{shear:g}'
    return workspace/(f'D{diameter:g}S{spacing:g}'+suffix)


def execute(diameter,spacing,shear,workspace=lab):
    root=case_path(diameter,spacing,shear,workspace)
    root.mkdir(exist_ok=False)
    for rel in (book,Path('docs/regression/CodeUpdate.json')):
        (root/rel).parent.mkdir(parents=True,exist_ok=True)
        shutil.copyfile(workspace/rel,root/rel)
    shutil.copytree(base/'tools',root/'tools')
    (root/'Temp').mkdir()
    (root/'Cold/Native').mkdir(parents=True)
    inputs=root/'Cold/Input'
    shutil.copytree(base/'Cold/Input',inputs)
    (inputs/'HoopDimensions.bin').write_bytes(struct.pack('<i2d',2,diameter,spacing))
    if shear!=1:
        path=inputs/'CapacityLoad.bin'
        values=list(struct.unpack('<i6di',path.read_bytes()))
        assert values[0]==6 and values[7]==7
        values[5]*=shear
        values[6]*=shear
        path.write_bytes(struct.pack('<i6di',*values))
    driver['run'](root,'Cold')
    driver['audit'](root)


def material_history(diameter,spacing,shear,workspace=lab,report_prefix='Coupled6DHoopMaterial'):
    """Повторяет принятую историю через OpenSees ASD и интегрирует шесть усилий из напряжений на фактической квадратуре."""
    import numpy as np
    root=case_path(diameter,spacing,shear,workspace)
    case=root/'Cold'
    native=case/'Native'
    data=json.loads((root/'NativeEvidence.json').read_bytes())['runs']['Cold']
    assert data['pid_closure']['Passed']
    actual=struct.unpack('<i6di',(case/'Input/CapacityLoad.bin').read_bytes())[1:7]
    np.testing.assert_array_equal(actual,[-500000,-5e7,15e6,5e6,1e5*shear,-8e4*shear])
    assert struct.unpack('<i2d',(case/'Input/HoopDimensions.bin').read_bytes())==(2,diameter,spacing)
    assert all(sha(case/'Input'/p.name)==sha(p) for p in (base/'Cold/Input').iterdir() if p.name!='CapacityLoad.bin')
    concrete_limit=struct.unpack('<iddi',(case/'Input/PhysicalLimits.bin').read_bytes())[1]
    assert concrete_limit==.0035
    name=data['longest_accepted']['file']
    history=driver['packets']['TestReadPacket'](native/name,b'NDMMAINHIST00003')
    count=int(history[0][2])
    api=run_path(str(driver['helpers']/'Frozen-TestASDVariablePointContext.py'))
    ctx=api['TestVariablePointContext'](case,count,native/'MainCapacity.Operators.csv')
    ctx.TestForcePointCount=count
    ctx.ops.logFile(os.devnull,'-noEcho')
    benchmark=run_path(str(HERE/'Test-CoupledDenseASDSpeed.py'))
    dense=run_path(str(HERE/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](
        ctx.op[:,:count],json.loads((case/'Input/MaterialContract.json').read_bytes()),
        json.loads((benchmark['lab']/'Adjusted.json').read_bytes()))
    grades=ctx.test_steel_contract['grades']
    tension=np.where(ctx.long,grades['A400']['tension_limit'],grades['A240']['tension_limit'])
    compression=np.where(ctx.long,grades['A400']['compression_limit'],grades['A240']['compression_limit'])
    states=[]
    try:
        for i,(load,field) in enumerate(zip(history[4::2],history[5::2],strict=True),1):
            _,err,force,_=ctx.EvaluateTest(field,load[1],history[1]*load[0],history[2],np.zeros(60),0.,0.)
            trial=dense.evaluate(field)
            measures=trial[2][:,1].reshape(3,count)
            station,point=np.unravel_index(measures.argmax(),measures.shape)
            eps=np.einsum('spcd,d,pc->sp',ctx.op[:,count:],field,ctx.axis[count:])
            use=np.abs(eps)/np.where(eps>=0,tension,compression)
            row=dict(state=i,lambda_value=float(load[1]),Xc=float(measures[station,point]),
                     concrete_use=float(measures.max()/concrete_limit),concrete_point=int(point)+1,station=int(station)-1,
                     concrete_point_xy_mm=ctx.coords[point,:2].tolist(),longitudinal_use=float(use[:,ctx.long].max()),
                     hoop_use=float(use[:,~ctx.long].max()),maximum_hoop_strain=float(abs(eps[:,~ctx.long]).max()),
                     six_forces_N_Nmm=force.tolist(),normalized_errors_MPa=err[:3].tolist())
            states.append(row)
            if i==len(history[4::2]):
                critical_tag=int(station)*(count+20)+int(point)+1
                direct=ctx.ops.NDTest('GetResponse',critical_tag,'equivalentTotalStrain')[1]
                assert abs(direct-row['Xc'])<1.e-10
                row['native_opensees_Xc']=direct
                if data['capacity']['has_ultimate']:
                    from scipy.optimize import root as solve
                    def equations(x):
                        return ctx.EvaluateTest(x,load[1],history[1]*load[0],history[2],np.zeros(60),0.,0.)[0][:-1]
                    fixed=solve(equations,field,method='hybr',options={'xtol':1.e-9,'maxfev':250})
                    if not fixed.success and np.max(np.abs(fixed.fun))>1.e-6:
                        fixed=solve(equations,fixed.x,method='hybr',options={'xtol':1.e-9,'maxfev':1400,'factor':.15})
                    _,checked,forces,_=ctx.EvaluateTest(fixed.x,load[1],history[1]*load[0],history[2],np.zeros(60),0.,0.)
                    Xc=dense.evaluate(fixed.x)[2][:,1].reshape(3,count)
                    fixed_station,fixed_point=np.unravel_index(Xc.argmax(),Xc.shape)
                    tag=int(fixed_station)*(count+20)+int(fixed_point)+1
                    native_Xc=ctx.ops.NDTest('GetResponse',tag,'equivalentTotalStrain')[1]
                    assert abs(native_Xc-Xc.max())<1.e-10
                    fixed_eps=np.einsum('spcd,d,pc->sp',ctx.op[:,count:],fixed.x,ctx.axis[count:])
                    fixed_use=np.abs(fixed_eps)/np.where(fixed_eps>=0,tension,compression)
                    row['fixed_load_correction']=dict(calls=int(fixed.nfev),scipy_status=int(fixed.status),message=fixed.message,
                        normalized_errors_MPa=checked[:3].tolist(),six_forces_N_Nmm=forces.tolist(),max_abs_coordinate_change=float(max(abs(fixed.x-field))),
                        native_opensees_Xc=native_Xc,concrete_use=float(native_Xc/concrete_limit),station=int(fixed_station)-1,
                        concrete_point=int(fixed_point)+1,hoop_use=float(fixed_use[:,~ctx.long].max()),longitudinal_use=float(fixed_use[:,ctx.long].max()))
                    fixed_ok=max(checked[:3])<1.e-6 and .99<=native_Xc/concrete_limit<=1 and fixed_use.max()<1
                    row['fixed_load_correction']['verified']=bool(fixed_ok)
                    if fixed_ok:
                        dense.commit(dense.evaluate(fixed.x))
                        ctx.ResponseTest(fixed.x,True)
                        origin=fixed.x
                    else:
                        # Повторный поиск управляется деформацией от последнего принятого материала.
                        # Невязку неудачной силовой коррекции сохраняем; это поле не принимается.
                        origin=field
                        fixed_station,fixed_point=station,point
                        native_Xc=row['Xc']
                        tag=int(station)*(count+20)+int(point)+1
                    secant=field-history[5::2][-2]
                    fraction=(concrete_limit-native_Xc)/(native_Xc-states[-2]['Xc'])
                    seed=np.r_[origin+fraction*secant,load[1]+fraction*(load[1]-states[-2]['lambda_value'])]
                    def material_equilibrium(z):
                        x,lam=z[:-1],z[-1]
                        weak=ctx.EvaluateTest(x,lam,history[1],history[2],np.zeros(60),0.,0.)[0][:-1]
                        xc=dense.evaluate(x)[2][:,1].reshape(3,count)[fixed_station,fixed_point]
                        return np.r_[weak,30000*(xc-concrete_limit)]
                    terminal=solve(material_equilibrium,seed,method='hybr',options={'xtol':1.e-9,'maxfev':300})
                    if np.max(np.abs(terminal.fun))>1.e-6:
                        scale=np.max(np.abs(ctx.op),axis=(0,1,2))
                        steps=np.r_[np.divide(1.e-9,scale,out=np.full_like(scale,1.e-5),where=scale>0),1.e-6]
                        axes=np.diag(steps)
                        def central(x):
                            return np.column_stack([(material_equilibrium(x+d)-material_equilibrium(x-d))/(2*h)
                                                    for d,h in zip(axes,steps,strict=True)])
                        terminal=solve(material_equilibrium,seed,jac=central,method='hybr',options={'xtol':1.e-10,'maxfev':120})
                    x,lam=terminal.x[:-1],float(terminal.x[-1])
                    residual=material_equilibrium(terminal.x)
                    _,check,forces,_=ctx.EvaluateTest(x,lam,history[1],history[2],np.zeros(60),0.,0.)
                    xc=ctx.ops.NDTest('GetResponse',tag,'equivalentTotalStrain')[1]
                    eps=np.einsum('spcd,d,pc->sp',ctx.op[:,count:],x,ctx.axis[count:])
                    use=np.abs(eps)/np.where(eps>=0,tension,compression)
                    assert max(abs(residual))<1.e-6 and max(check[:3])<1.e-6 and abs(xc-concrete_limit)<1.e-9, (lam,check,xc)
                    assert abs(dense.evaluate(x)[2][:,1].max()-xc)<1.e-9 and use.max()<1
                    row['exact_material_control']=dict(lambda_value=lam,native_opensees_Xc=xc,calls=int(terminal.nfev),
                        relative_lambda_difference=lam/load[1]-1,normalized_errors_MPa=check[:3].tolist(),
                        six_forces_N_Nmm=forces.tolist(),hoop_use=float(use[:,~ctx.long].max()),longitudinal_use=float(use[:,ctx.long].max()))
                    break
            dense.commit(trial)
            ctx.ResponseTest(field,True)
    finally:
        ctx.CloseTest()
    last=states[-1]
    status=(native/'MainCapacity.txt').read_text('utf-8-sig').splitlines()[:2]
    if data['capacity']['has_ultimate']:
        assert 'Предел деформации бетона при сжатии.' in status[1]
        assert abs(last['lambda_value']-data['capacity']['lambda_capacity'])<1.e-8
        assert .99<=last['concrete_use']<=1. and max(last['longitudinal_use'],last['hoop_use'])<1
        assert all(max(v['longitudinal_use'],v['hoop_use'],v['concrete_use'])<=1 for v in states)
    else:
        assert 'NumFail' in status[0] and data['capacity']['has_lower_bound']
    record=dict(hoop_diameter_mm=diameter,spacing_mm=spacing,concrete_limit=concrete_limit,source_forces_N_Nmm=list(actual),
                status=status,capacity=data['capacity'],solver_seconds=data['timing']['SolveCapacity_s'],
                native_open_sees='3.8.0 ASDConcrete3D equivalentTotalStrain, compression component',
                stations=3,concrete_points_per_station=count,history_file=name,states=states)
    out=driver['repo']/'docs/reports'/f'{report_prefix}{root.name}_2026-12-01.json'
    files=[root/'NativeEvidence.json',root/'Cold-closure.json',native/name,native/'MainCapacity.txt',
           native/'Probe.txt.ProcessClosure.json',native/'MainTiming.bin',native/'MainCapacity.bin',
           native/'MainCapacity.Operators.csv',*list((case/'Input').iterdir())]
    if (native/'MaterialLimit.bin').is_file():
        files.append(native/'MaterialLimit.bin')
    with ZipFile(out.with_suffix('.zip'),'w') as archive:
        for p in sorted(files):
            archive.writestr(ZipInfo(p.relative_to(root).as_posix()),p.read_bytes(),compress_type=ZIP_DEFLATED)
    record['archive_sha256']=sha(out.with_suffix('.zip'))
    driver['write'](out,record)
    print(root.name,status[0].split(';')[0],last)


def workbooks():
    root=driver['scratch']/'UserFullMaterial1948_NMTQ_20261201'
    fixed=root.with_name(root.name+'MaterialComment')
    reports=driver['repo']/'docs/reports'
    def read(path):
        return json.loads(path.read_text('utf-8-sig'))
    before=read(root/'Trial01/InputsReadBack.json')
    files=[]
    result={}
    for label,parent in [('Hoop16',root),('Hoop8Step37p5',root),('Hoop8Step37p5Q0p1',root),('Hoop8Step37p5Q0p1',fixed)]:
        corrected=parent==fixed
        path=parent/label/'Trial01'
        folder=label+('Corrected' if corrected else '')
        inputs=read(path/'InputsReadBack.json')
        changed={k:v for k,v in inputs.items() if before[k]!=v}
        keys={'Сечения!C71'} if label=='Hoop16' else {'Сечения!D71'}
        success=label.endswith('Q0p1')
        if success:
            keys.update(['Config!P71','Config!Q71','Config!N71'])
        assert inputs.keys()==before.keys() and set(changed)==keys
        bookfile=path/'RC_Section_NDM_NMTQ_Demo.xlsm'
        if success:
            reopened=read(path/'Reopened.json')
            row=reopened['Summary'][-1]
            cold=read(reports/'Coupled6DHoopMaterialD8S37.5Q0.1_2026-12-01.json')
            assert row[6]=='OK' and abs(row[17]-cold['capacity']['lambda_capacity'])<1.e-8
            assert reopened['ReadOnly'] and reopened['SavedSHA']==sha(bookfile)
            if corrected:
                assert 'Предел деформации бетона при сжатии.' in row[2]
                ready=fixed/'Ready'
                ready.mkdir(exist_ok=True)
                final=ready/'RC_Section_NDM_ConcreteLimit_Demo.xlsm'
                if not final.exists():
                    shutil.copyfile(bookfile,final)
                assert sha(final)==reopened['SavedSHA']
                compare=read(root/label/'Trial01/Reopened.json')['Summary'][-1]
                assert row[:2]+row[3:]==compare[:2]+compare[3:]
            result[folder]=dict(changed_inputs=changed,status=row[6],lambda_capacity=row[17],comment=row[2],
                button_seconds=reopened['ButtonSeconds'],saved_sha=reopened['SavedSHA'],spatial_rows=reopened['SpatialRows'],
                saved_workbook=str(final if corrected else bookfile),quantity=reopened['SelectedQuantity'])
            files.append((folder,path/'Reopened.json'))
        else:
            reopened=read(path/'RecoveredResults.json')
            closure=read(path/'Closure.json')
            row=reopened['SummaryRow']
            assert row[6]=='NumFail' and not row[17] and '240 с' in row[2] and reopened['ReadOnly']
            assert closure['OwnedProcessAbsent'] and sha(bookfile)==reopened['SavedSHA']==closure['SavedSHA']
            result[folder]=dict(changed_inputs=changed,status=row[6],lambda_capacity=None,comment=row[2],saved_sha=reopened['SavedSHA'])
            files.extend((folder,path/n) for n in ('RecoveredResults.json','Closure.json','AdditionalCalculationNotices.txt'))
        files.extend((folder,path/n) for n in ('Input.json','InputsReadBack.json','Click.json','RC_Section_NDM_execution_report.txt'))
    files.extend(('ChangedSummary',p) for p in (fixed/'src/CStrengthResult.cls',fixed/'docs/regression/CodeUpdate.json',fixed/'CompileVariableOrderClosure.json'))
    files.extend(('DiagnosticFixture',p) for p in (lab/'tests/modTestSelectableMaterialCore.bas',lab/'docs/regression/CodeUpdate.json',lab/'CompileVariableOrderClosure.json'))
    out=reports/'Coupled6DHoopMaterialWorkbooks_2026-12-01.json'
    with ZipFile(out.with_suffix('.zip'),'w') as archive:
        for folder,path in files:
            archive.writestr(ZipInfo(folder+'/'+path.name),path.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(out.with_suffix('.zip')) as archive:
        assert archive.testzip() is None
    driver['write'](out,dict(cases=result,archive_sha256=sha(out.with_suffix('.zip'))))


def export_ready_case(retry=False):
    public=run_path(str(HERE/'Stage-CoupledColdMaterialDemo.py'))
    fixed=public['LAB'].with_name(public['LAB'].name+'MaterialComment')
    earlier=driver['scratch']/'UserDemo1946_NMTQ_20261201'
    script=(earlier/'Native/CAD02/TestCAD.ps1').read_text('utf-8-sig')
    assert script.count(str(earlier))==script.count('RC_Section_NDM_NMTQ_Demo.xlsm')==1
    script=script.replace(str(earlier),str(fixed)).replace('RC_Section_NDM_NMTQ_Demo.xlsm','RC_Section_NDM_ConcreteLimit_Demo.xlsm')
    name='CAD03' if retry else 'CAD02'
    if retry:
        previous=json.loads((fixed/'Native/CAD02/CADFailure.json').read_text('utf-8-sig'))
        assert '0x80010001' in previous['Message']
    script=script.replace('CAD02',name)
    old='foreach($entity in $document.ModelSpace){'
    assert script.count(old)==1
    script=script.replace(old,'''$space=Invoke-DemoCAD {$document.ModelSpace}
        $count=Invoke-DemoCAD {$space.Count}
        for($index=0;$index -lt $count;$index++){
            $entity=Invoke-DemoCAD {$space.Item($index)}
            $kind=Invoke-DemoCAD {$entity.ObjectName}''').replace("if($entity.ObjectName -eq 'AcDb","if($kind -eq 'AcDb")
    old='[object]$low=$null;[object]$high=$null;$entity.GetBoundingBox([ref]$low,[ref]$high)'
    assert script.count(old)==1
    script=script.replace(old,'''$pair=Invoke-DemoCAD {[object]$lo=$null;[object]$hi=$null;$entity.GetBoundingBox([ref]$lo,[ref]$hi);[pscustomobject]@{lo=$lo;hi=$hi}}
                $low=$pair.lo;$high=$pair.hi''')
    native=fixed/'Native'/name
    native.mkdir(parents=True,exist_ok=False)
    target=native/'TestCAD.ps1'
    target.write_text(script,encoding='utf-8-sig')
    public['powershell'](target,log_folder=fixed)


def verify_drawings():
    public=run_path(str(HERE/'Stage-CoupledColdMaterialDemo.py'))
    fixed=public['LAB'].with_name(public['LAB'].name+'MaterialComment')
    native=fixed/'Native/CAD03'
    workbook=fixed/'Ready/RC_Section_NDM_ConcreteLimit_Demo.xlsm'
    tables=run_path(str(HERE/'Check-UserNMTDemoFields.py'))['TestReadDemoTables'](workbook)
    centers={row[1]:(float(row[3]),float(row[4])) for row in tables['rngNDMSectionGeometry']['rows']}
    data=json.loads((native/'CADAcceptance.json').read_text('utf-8-sig'))
    files=[native/'CADAcceptance.json',native/'ReopenOwner.json']
    assert {(d['State'],d['Quantity']) for d in data}=={('StrengthState','Strain'),('StrengthState','Warping'),('CapacityState','Warping')}
    for d in data:
        reopened_file=native/f"{d['State']}_{d['Quantity']}_Reopened.json"
        opened=json.loads(reopened_file.read_text('utf-8-sig'))
        files.append(reopened_file)
        assert d['Saved'] and opened['Types']['AcDb3dSolid']==104 and opened['Types']['AcDbRegion']==105
        assert opened['SHA256']==sha(Path(d['Drawing']))
        table,col=('rngNDMElementResults',6) if d['Quantity']=='Strain' else ('rngNDMCoupledFields',9)
        values={r[4]:float(r[col]) for r in tables[table]['rows'] if r[3]==d['State']}
        assert values.keys()==centers.keys()
        scale=175/max(map(abs,values.values()))
        bodies={(round(b['X'],5),round(b['Y'],5)):b for b in opened['Bounds']}
        assert len(bodies)==len(values)
        errors=[]
        for key,(x,y) in centers.items():
            b=bodies[round(x,5),round(y,5)]
            expected=values[key]*scale
            errors.append(max(abs(b['ZMin']-min(0.,expected)),abs(b['ZMax']-max(0.,expected))))
        assert max(errors)<1.e-5
        d.update(live_solids=d.pop('Solids'),live_regions=d.pop('Regions'),
                 sha256=opened['SHA256'],reopened_solids=len(bodies),reopened_regions=opened['Types']['AcDbRegion'],
                 max_height_error_mm=max(errors))
    out=driver['repo']/'docs/reports/Coupled6DConcreteFirstCAD_2026-12-01.json'
    with ZipFile(out.with_suffix('.zip'),'w') as archive:
        for path in files:
            archive.writestr(ZipInfo(path.name),path.read_bytes(),compress_type=ZIP_DEFLATED)
    driver['write'](out,dict(workbook_sha256=sha(workbook),drawings=data,archive_sha256=sha(out.with_suffix('.zip'))))


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('role',choices=['build','run','verify','workbooks','cad','cad-retry','verify-cad'])
    parser.add_argument('--diameter',type=float,default=8)
    parser.add_argument('--spacing',type=float,default=37.5)
    parser.add_argument('--shear',type=float,default=1.)
    args=parser.parse_args()
    if args.role=='build':
        build()
    elif args.role=='workbooks':
        workbooks()
    elif args.role in ('cad','cad-retry'):
        export_ready_case(args.role=='cad-retry')
    elif args.role=='verify-cad':
        verify_drawings()
    else:
        assert 0<args.diameter<=args.spacing
        if args.role=='run':
            execute(args.diameter,args.spacing,args.shear)
        else:
            material_history(args.diameter,args.spacing,args.shear)
