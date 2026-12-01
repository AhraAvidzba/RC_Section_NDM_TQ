"""Проверка перегруппировки спектральной касательной ASD на материале и в полном поиске."""
import argparse
import json
from pathlib import Path
import re
from runpy import run_path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo


here=Path(__file__).resolve().parent
pacing=run_path(str(here/'Test-CoupledRecoveryPacing.py'))
fixture=pacing['fixture']
driver=pacing['driver']
lab=driver['scratch']/'HoopRecoveryProduct_20261201'


def build():
    name='CCoupledASDTangent'
    original=fixture['base']/'src'/(name+'.cls')
    assert driver['sha'](original)=='02459D2081EE8115E07C7A4533FF01B7A946EE676B3D302ABF13943A6151FA25'
    source=original.read_text('utf-8-sig')
    position=source.index('Private Sub AssembleTangent(')
    assert source[position:].count('End Sub')==1
    position=source.rindex('\nEnd Sub',0,position)+len('\nEnd Sub')
    source=source[:position]+'\n\n'+(here/'NativePrincipalTangentProduct.vba').read_text('utf-8')
    marker='Private mElasticRow(1 To 3, 1 To 6) As Long'
    assert source.count(marker)==source.count('    mReady = True')==1
    source=source.replace(marker,marker+'\nPrivate mTensorFirst(1 To 6) As Long, mTensorSecond(1 To 6) As Long')
    source=source.replace('    mReady = True','''    For i = 1 To 3: mTensorFirst(i) = i: mTensorSecond(i) = i: Next i
    mTensorFirst(4) = 1: mTensorSecond(4) = 2
    mTensorFirst(5) = 1: mTensorSecond(5) = 3
    mTensorFirst(6) = 2: mTensorSecond(6) = 3
    mReady = True''')
    pacing['recovery']['build_controller'](lab,pacing['lab'],source,name)
    driver['run'](lab,'MaterialTangent')
    test=lab/'MaterialTangent/Native/Probe.txt'
    assert 'TOTAL_COUPLED_ASD_TANGENT: passed=274; failed=0' in test.read_text('utf-8-sig')
    assert json.loads(test.with_name(test.name+'.ProcessClosure.json').read_text('utf-8-sig'))['Passed']


def record():
    reports=driver['repo']/'docs/reports'
    base=pacing['parent']
    sha=driver['sha']
    files=[]
    checks={}
    tangents=lab/'MaterialTangent'
    for path in sorted(tangents.glob('*.csv')):
        old=fixture['base']/'MaterialTangent'/path.name
        files.append(('Material/'+path.name,path))
        if not path.name.endswith('.Tangent.csv'):
            assert old.read_bytes()==path.read_bytes()
            continue
        errors=[]
        for a,b in zip(path.read_bytes().splitlines(),old.read_bytes().splitlines(),strict=True):
            if not a.startswith(b'TANGENT;'):
                assert a==b
                continue
            x,y=a.split(b';'),b.split(b';')
            assert x[:5]==y[:5] and len(x)==len(y)==11
            errors.extend(abs(float(u)-float(v)) for u,v in zip(x[5:],y[5:],strict=True))
        checks[path.name]=dict(components=len(errors),max_error_MPa=max(errors),reference_sha256=sha(old))
        assert checks[path.name]['max_error_MPa']<1.e-8
    assert len(checks)==2
    for path in (tangents/'Native/Probe.txt',tangents/'Native/Probe.txt.ProcessClosure.json'):
        files.append(('Material/'+path.name,path))
    runs={}
    for name,prefix,workspace in (('original','HoopRecovery',base),('paced','RecoveryPacing',pacing['lab']),
                                  ('product','PrincipalProduct',lab)):
        case=fixture['case_path'](8,37.5,1,workspace)
        report=reports/f'Coupled6D{prefix}D8S37.5_2026-12-01.json'
        data=json.loads(report.read_bytes())
        assert sha(report.with_suffix('.zip'))==data['archive_sha256']
        assert data['source_forces_N_Nmm']==[-500000,-5e7,15e6,5e6,1e5,-8e4]
        code=json.loads((workspace/'docs/regression/CodeUpdate.json').read_text('utf-8-sig'))
        assert code['Compiled'] and code['WorkbookSHA256']==sha(case/fixture['book'])
        closure=workspace/'CompileVariableOrderClosure.json'
        assert json.loads(closure.read_text('utf-8-sig'))['State']=='Absent'
        for path in (closure,workspace/'docs/regression/CodeUpdate.json',*sorted((workspace/'src').glob('*.cls'))):
            files.append((name+'/'+path.name,path))
        profile=(case/'Cold/Native/MainCapacity.txt').read_text('utf-8-sig')
        matrix,calls=re.search(r'TEST_PROFILE: matrix_s=([\d.]+); matrix_calls=(\d+)',profile).groups()
        runs[name]=dict(states=len(data['states']),last=data['states'][-1],status=data['status'][:2],
                        has_ultimate=bool(data['capacity']['has_ultimate']),seconds=data['solver_seconds'],
                        max_lambda=max(row['lambda_value'] for row in data['states']),
                        matrix_seconds=float(matrix),matrix_calls=int(calls),source_sha256=sha(report))
    roots={}
    for start,workspace,steps in (('H41',base,[1,2,4,8]),('paced',pacing['lab'],[1,4])):
        for n in steps:
            path=workspace/f'MaterialRoot{n}.json'
            packet=workspace/f'MaterialRoot{n}Fields.npz'
            result=json.loads(path.read_bytes())
            assert result['fields_sha256']==sha(packet)
            accepted=[r for r in result['trials'] if r['accepted']]
            assert all(max(r['normalized_errors_MPa'])<=1.e-6 and r['local'] for r in accepted)
            roots[start+f'_{n}']=dict(steps=n,accepted=len(accepted),completed=result['completed'],
                                      last=accepted[-1] if accepted else None,
                                      final_trial_residuals=result['trials'][-1]['normalized_errors_MPa'])
            files.extend(((start+'/'+p.name,p) for p in (path,packet)))
    path=base/'ReferenceRecoveredTangent.json'
    packet=base/'ReferenceRecoveredTangentFields.npz'
    chart=json.loads(path.read_bytes())
    assert chart['fields_sha256']==sha(packet)
    points=[p for p in chart['trials'] if p.get('accepted')]
    assert all(max(p['equilibrium_MPa'])<=1.e-6 for p in points)
    files.extend((('H41/'+p.name,p) for p in (path,packet)))
    out=reports/'Coupled6DRecoveryPacingControl_2026-12-01.json'
    with ZipFile(out.with_suffix('.zip'),'w') as archive:
        for key,p in files:
            archive.writestr(ZipInfo(key),p.read_bytes(),compress_type=ZIP_DEFLATED)
    driver['write'](out,dict(cold_runs=runs,material_checks=checks,material_roots=roots,
                             tangent_chart=dict(accepted=len(points),trials=len(chart['trials']),
                             maximum_lambda=max(p['lambda_value'] for p in points),
                             maximum_concrete_use=max(p['concrete_use'] for p in points)),
                             archive_sha256=sha(out.with_suffix('.zip'))))


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action',choices=('build-run','run','verify','record'))
    parser.add_argument('--spacing',type=float,default=37.5)
    args=parser.parse_args()
    if args.action=='build-run':
        build()
    if args.action=='record':
        record()
    elif args.action=='verify':
        fixture['material_history'](8,args.spacing,1,lab,'Coupled6DPrincipalProduct')
    else:
        fixture['execute'](8,args.spacing,1,lab)
