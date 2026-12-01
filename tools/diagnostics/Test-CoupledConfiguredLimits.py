"""Проверяет три остановки Excel по полным историям через OpenSees, отдельно уточняя нагрузку пика и конца."""
import argparse
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

import numpy as np
from scipy.optimize import root


ROOT = Path(__file__).resolve().parents[2]
REPORTS = ROOT/'docs/reports'
HELPERS = ROOT/'tmp/material-consistency'


def correct(ctx, field, previous, factor, loads, offset, maximum_correction=.25, initial=None):
    """Решает 60 уравнений равновесия и условие продолжения по направлению последнего приращения."""
    increment = field-previous
    change = np.einsum('spcd,d->spc', ctx.op, increment)
    row = np.einsum('spc,spcd->d', change, ctx.op)
    row /= np.sqrt(increment@row)
    scale = np.ones(60)
    scale[:56] = .001/np.max(abs(ctx.op[:,:,:,:56]), axis=(0,1,2))
    target = row@field
    tangent = run_path(str(HELPERS/'Native-TestASDForceContext.py'))['TestNativeJacobian']
    def residual(q):
        x = field+q[:60]*scale
        return ctx.EvaluateTest(x, factor+q[-1], offset, loads, row, target, 0.)[0]
    def jacobian(q):
        x = field+q[:60]*scale
        ctx.ResponseTest(x)
        matrix = np.zeros((61,61))
        matrix[:60,:60] = tangent(ctx,x)*scale
        matrix[:60,-1] = -ctx.L@loads
        matrix[-1,:60] = 30000*row*scale
        return matrix
    guess=np.zeros(61)
    if initial is not None:
        guess[:60]=(initial-field)/scale
    sol = root(residual, guess, jac=jacobian, method='hybr', options={'maxfev':100,'xtol':1.e-10})
    x = field+sol.x[:60]*scale
    lam = factor+sol.x[-1]
    _,error,forces,_ = ctx.EvaluateTest(x,lam,offset,loads,row,target,0.)
    distance = np.linalg.norm(np.einsum('spcd,d->spc',ctx.op,x-field))/np.linalg.norm(change)
    assert max(error)<=1.e-6 and distance<maximum_correction, (error,distance)
    return x,dict(factor=lam,normalized_residual_MPa=max(error),field_correction_over_step=distance,
                  resultants_N_Nmm=forces.tolist())


def correct_witness(ctx, field, prior, factor, loads, offset):
    try:
        return correct(ctx,field,prior,factor,loads,offset)
    except AssertionError:
        # Сокращение последнего шага у границы материала может уменьшить
        # знаменатель нормы. Более далёкую поправку принимаем при совпадении
        # двух решений того же уравнения от разных начальных полей.
        refined,row=correct(ctx,field,prior,factor,loads,offset,maximum_correction=.5)
        other,_=correct(ctx,field,prior,factor,loads,offset,maximum_correction=.5,initial=2*refined-field)
        step=np.linalg.norm(np.einsum('spcd,d->spc',ctx.op,field-prior))
        difference=np.linalg.norm(np.einsum('spcd,d->spc',ctx.op,refined-other))/step
        assert difference<1.e-5
        row['independent_start_agreement_over_step']=difference
        ctx.ResponseTest(refined)
        return refined,row


def measures(ctx, x, limits):
    n = ctx.TestForcePointCount
    eps = np.einsum('spcd,d,pc->sp',ctx.op[:,n:],x,ctx.axis[n:])
    comp,ten,concrete = limits
    axial = eps[:,ctx.long]
    maximum = max(ctx.ops.NDTest('GetResponse', s*len(ctx.coords)+p+1,'equivalentTotalStrain')[1]
                  for s in range(3) for p in range(n))
    return dict(concrete_compression=maximum/concrete,bar_compression=max(0.,-axial.min())/comp,
                bar_tension=max(0.,axial.max())/ten,hoop=np.max(abs(eps[:,~ctx.long]))/.02)


def verify(group,selected,accepted_only=False):
    source_results = (group/'Results.json').read_bytes()
    results = json.loads(source_results)
    operators = {5:'Coupled6DConcreteRefinedN',10:'Coupled6DConcreteReplayNQx',15:'Coupled6DConcreteRefinedMyPlus'}
    order=results.get('force_quadrature_order') or 5
    reference = REPORTS/f'{operators[order]}_2026-12-01.zip'
    assert hashlib.sha256(reference.read_bytes()).hexdigest().upper()==json.loads(reference.with_suffix('.json').read_bytes())['archive_sha256']
    config = json.loads((ROOT/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())['cases']
    verified = {}
    with ZipFile(reference) as archive:
        for path in ('Cold/Input/MaterialContract.json','Cold/Input/SteelContract.json','Cold/Native/MainCapacity.Operators.csv','Cold/Native/MainCapacityHistory.bin'):
            archive.extract(path,group/'Independent')
    source = group/'Independent/Cold'
    packet = run_path(str(HELPERS/'TestFixedProjectionVBA.py'))['TestReadPacket'](source/'Native/MainCapacityHistory.bin',b'NDMMAINHIST00003')
    n = int(packet[0][2])
    masks = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))['SCALED']
    for key,v in results['cases'].items():
        if selected and key not in selected:
            continue
        case=dict(config[key]); loads=np.array(case['loads'],float); limits=case['limits']
        assert (results.get('force_quadrature_order') or case['order'])==order
        if results.get('drop_percent') is not None:
            case['drop_percent']=results['drop_percent']
            if v['comment'].startswith('Первый пик: спад'):
                case['stop']='drop'
        x,y = case.get('reference_mm',(0,0))
        def at_center(values):
            n,mx,my,t,qx,qy=values
            return np.array([n,mx+y*n,my+x*n,t+x*qy-y*qx,qx,qy])
        mask=np.zeros(6,bool)
        mask[list(masks[case['path']])]=True
        offset=at_center(np.where(mask,0.,loads))
        loads=at_center(np.where(mask,loads,0.))
        assert bool(v['has_ultimate'])!=accepted_only and v['readback']==limits
        if accepted_only:
            assert .99<=v['material_use']<=1.000000001
        data=(group/key/'History.bin').read_bytes()
        width,=struct.unpack_from('<i',data); assert width==60
        fields=np.frombuffer(data[4:],'<f8').reshape(-1,width)
        ctx=run_path(str(HELPERS/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](source,n,source/'Native/MainCapacity.Operators.csv')
        ctx.TestForcePointCount=n
        ctx.ops.logFile(os.devnull,'-noEcho')
        sc,st,modulus=v['steel_MPa']; assert ctx.E==modulus
        ctx.fy_c[:,ctx.long]=sc; ctx.fy_t[:,ctx.long]=st
        state_rows=[]; corrected={}
        try:
            for field in fields:
                _,_,forces,_=ctx.EvaluateTest(field,0.,np.zeros(6),loads,np.zeros(60),0.,0.)
                direction=loads/ctx.force_scales
                factor=((forces-offset)/ctx.force_scales)@direction/(direction@direction)
                state_rows.append(dict(factor=factor))
                ctx.ResponseTest(field,True)
            peak=int(np.argmax([r['factor'] for r in state_rows]))
            ctx.CloseTest()
            ctx=run_path(str(HELPERS/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](source,n,source/'Native/MainCapacity.Operators.csv')
            ctx.TestForcePointCount=n;ctx.fy_c[:,ctx.long]=sc;ctx.fy_t[:,ctx.long]=st
            ctx.ops.logFile(os.devnull,'-noEcho')
            for j,field in enumerate(fields):
                if (j==peak and not accepted_only) or j==len(fields)-1:
                    prior=fields[j-1] if j else np.zeros(60)
                    x,row=correct_witness(ctx,field,prior,state_rows[j]['factor'],loads,offset)
                    row.update(measures(ctx,x,limits));corrected[j]=row
                ctx.ResponseTest(field,True)
        finally:
            ctx.CloseTest()
        quantity={-1:'bar_compression',1:'bar_tension',0:'concrete_compression'}[case.get('bar_sign',0)]
        terminal=corrected[len(fields)-1]
        if accepted_only:
            assert abs(terminal['factor']/v['terminal_lambda']-1)<.02
        else:
            assert abs(corrected[peak]['factor']/v['lambda']-1)<.02
        if case.get('stop')=='drop':
            assert 100*(1-terminal['factor']/corrected[peak]['factor'])>=case['drop_percent']
            assert max(terminal[x] for x in ('bar_compression','bar_tension','concrete_compression','hoop'))<.99
            quantity='peak_drop'
        else:
            if 'material' not in case:
                quantity=max(('bar_compression','bar_tension','concrete_compression','hoop'),key=terminal.get)
            assert .99<=terminal[quantity]<=1.000000001
            assert max(terminal[x] for x in ('bar_compression','bar_tension','concrete_compression','hoop') if x!=quantity)<1
        verified[key]=dict(peak=corrected.get(peak),terminal=terminal,peak_index=peak+1,states=len(fields),
                           largest_observed_factor=state_rows[peak]['factor'],vba_confirmed_capacity=bool(v['has_ultimate']),
                           mechanism=quantity,loads_N_Nmm=case['loads'],configured_limits=limits,vba_lambda=v['lambda'],
                           vba_comment=v['comment'],vba_seconds=v['seconds'],vba_signed_strain=v['signed_bar_strain'])
    if not verified or (selected and set(verified)!=set(selected)):
        raise ValueError('В протоколе Excel отсутствует хотя бы один запрошенный завершённый случай.')
    suffix='-'+'-'.join(verified) if selected else ''
    output=group/f'OpenSeesCapacityEvidence{suffix}.zip'
    with ZipFile(output,'w') as archive:
        archive.writestr(ZipInfo('Results.json'),source_results,compress_type=ZIP_DEFLATED)
        for name in ['docs/regression/CodeUpdate.json']+[f'{k}/{f}' for k in verified for f in
                ('Input.bin','Limits.bin','ReadBack.bin','Result.bin','History.bin','Status.txt','Probe.txt.ProcessClosure.json')]:
            archive.writestr(ZipInfo(name),(group/name).read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(output) as archive: assert archive.testzip() is None
    result=dict(workbook_sha256=results['workbook_sha256'],operator_reference=reference.name,
                archive_sha256=hashlib.sha256(output.read_bytes()).hexdigest().upper(),cases=verified)
    output.with_suffix('.json').write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print({k:((r['peak'] or r['terminal'])['factor'],r['mechanism']) for k,r in verified.items()})


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('group',type=Path)
    parser.add_argument('--case',dest='cases',nargs='+')
    parser.add_argument('--accepted-only',action='store_true',help='Проверить конечное материальное состояние при неподтверждённом максимуме.')
    options=parser.parse_args()
    verify(options.group,options.cases,options.accepted_only)
