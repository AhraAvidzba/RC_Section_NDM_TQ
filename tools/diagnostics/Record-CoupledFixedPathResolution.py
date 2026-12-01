"""Сохраняет сравнение квадратуры, полные и быстрые поиски пределов и независимые проверки."""
import argparse
import hashlib
import json
from pathlib import Path
import struct
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo


ROOT=Path(__file__).resolve().parents[2]
REPORTS=ROOT/'docs/reports'


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def record(groups,reference):
    base=json.loads((REPORTS/'Coupled6DCriteriaAndLoadPaths_2026-12-01.json').read_bytes())
    workbook=base['workbook_sha256']
    packed={}
    report={}
    observer_history={}
    fast_history={}
    source_inputs={}
    for folder in reference:
        for path in folder.glob('Path*'):
            if (path/'Input.bin').is_file():
                source_inputs[path.name]=(path/'Input.bin').read_bytes()
            for item in path.glob('Independent*Tangent*.json'):
                data=json.loads(item.read_bytes())
                fields=item.with_suffix('.npz')
                assert digest(fields)==data['fields_sha256']
                assert all(row['factor']>0 and row['normalized_residual_MPa']<=1.e-6 for row in data['accepted'])
                for src in (item,fields):
                    packed[f'Tangent/{path.name}/{src.name}']=src
    for kind,folders in groups.items():
        cases={}
        references={}
        for folder in folders:
            data=json.loads((folder/'Results.json').read_bytes())
            assert data['workbook_sha256']==workbook
            for file in ('Results.json','Compile.log','docs/regression/CodeUpdate.json'):
                packed[f'{kind}/{folder.name}/{file}']=folder/file
            candidate=folder/'src/CCoupledDeformationContinuation.cls'
            if candidate.exists():
                assert digest(candidate)==data['deformation_controller_sha256'].upper()
                packed[f'{kind}/{folder.name}/{candidate.name}']=candidate
            for key,row in data['cases'].items():
                assert key not in cases and 'seconds' in row
                cases[key]=row
                raw=folder/key
                old=struct.unpack('<6dii5d',source_inputs[key])
                got=struct.unpack('<6dii5d',(raw/'Input.bin').read_bytes())
                assert old[:7]==got[:7] and old[8:10]==got[8:10] and old[11:]==got[11:]
                if 'force_quadrature_order' in data and data['force_quadrature_order']:
                    assert got[7]==data['force_quadrature_order']
                else:
                    assert got[7]==old[7]
                assert got[10]==(data.get('drop_percent') or 0.)
                if kind in ('fast','observer') and (raw/'History.bin').is_file():
                    (fast_history if kind=='fast' else observer_history)[key]=digest(raw/'History.bin')
                closure=raw/'Probe.txt.ProcessClosure.json'
                assert json.loads(closure.read_bytes())['Passed']
                for name in ('Input.bin','Limits.bin','Result.bin','ReadBack.bin','Status.txt',closure.name,'History.bin','IndependentShoulders.json'):
                    if (raw/name).exists():
                        packed[f'{kind}/{key}/{name}']=raw/name
            for file in folder.glob('OpenSeesCapacityEvidence*.json'):
                proof=json.loads(file.read_bytes())
                assert proof['workbook_sha256']==workbook
                assert digest(file.with_suffix('.zip'))==proof['archive_sha256']
                references.update(proof['cases'])
                packed[f'{kind}/{folder.name}/{file.name}']=file
        report[kind]=dict(cases=cases,independent=references)
    fast_verified={}
    for key,row in report['observer']['cases'].items():
        proof=report['observer']['independent'].get(key)
        if proof is None:
            assert observer_history[key]==fast_history[key]
            proof=report['fast']['independent'][key]
        assert proof['mechanism']=='peak_drop' and proof['vba_confirmed_capacity']
        peak,end=proof['peak'],proof['terminal']
        assert max(peak['normalized_residual_MPa'],end['normalized_residual_MPa'])<=1.e-6
        assert max(end[x] for x in ('bar_compression','bar_tension','concrete_compression','hoop'))<.99
        assert 100*(1-end['factor']/peak['factor'])>=5
        assert abs(peak['factor']/row['lambda']-1)<.02
        assert row['seconds']<=120 and row['has_ultimate'] and row['status']=='OK'
        fast_verified[key]=proof
    assert set(fast_verified)=={'PathMx','PathMy','PathQx','PathQy'}
    target=REPORTS/'Coupled6DFixedPathResolution_2026-12-01.zip'
    with ZipFile(target,'w') as archive:
        for name,path in sorted(packed.items()):
            archive.writestr(ZipInfo(name),path.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(target) as archive:
        assert archive.testzip() is None
    out=dict(workbook_sha256=workbook,stages=report,fast_verified=fast_verified,archive_sha256=digest(target))
    target.with_suffix('.json').write_text(json.dumps(out,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(target)


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--reference',nargs=2,type=Path,required=True)
    parser.add_argument('--quadrature',nargs=2,type=Path,required=True)
    parser.add_argument('--ramp',nargs=1,type=Path,required=True)
    parser.add_argument('--fast',nargs=1,type=Path,required=True)
    parser.add_argument('--observer',nargs=2,type=Path,required=True)
    args=parser.parse_args()
    record({k:v for k,v in vars(args).items() if k!='reference'},args.reference)
