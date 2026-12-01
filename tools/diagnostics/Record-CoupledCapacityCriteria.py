"""Сохраняет испытания критериев Config и девяти путей готовой книги Excel."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo


ROOT=Path(__file__).resolve().parents[2]
RUN=run_path(str(Path(__file__).with_name('Run-CoupledCapacityRegression.py')))


def record(groups,build,comparison):
    observed={}
    reference={}
    workbook=None
    files={'Build/Build.log':build}
    for folder in groups:
        run=json.loads((folder/'Results.json').read_bytes())
        if workbook is None:
            workbook=run['workbook_sha256']
        assert run['workbook_sha256']==workbook
        assert set(observed).isdisjoint(run['cases'])
        observed.update(run['cases'])
        for name in ('Results.json','Compile.log','docs/regression/CodeUpdate.json'):
            files[f'{folder.name}/{name}']=folder/name
        for key in run['cases']:
            path=folder/key
            closure=path/'Probe.txt.ProcessClosure.json'
            assert json.loads(closure.read_bytes())['Passed']
            for name in ('Input.bin','Limits.bin','Result.bin','ReadBack.bin','History.bin','Status.txt',closure.name):
                files[f'{key}/{name}']=path/name
            tail=path/'IndependentTail.json'
            if tail.is_file():
                files[f'{key}/{tail.name}']=tail
        for result in folder.glob('OpenSeesCapacityEvidence*.json'):
            verification=json.loads(result.read_bytes())
            assert verification['workbook_sha256']==workbook
            witness=result.with_suffix('.zip')
            assert RUN['digest'](witness).upper()==verification['archive_sha256']
            with ZipFile(witness) as archive:
                assert archive.testzip() is None
            files[f'OpenSees/{result.name}']=result
            reference.update(verification['cases'])
        config=folder/'Config.txt'
        if config.is_file():
            log=config.read_text('utf-8-sig')
            assert 'TOTAL_CONFIG_CAPACITY_CRITERIA: passed=1; failed=0' in log
            for path in (config,config.with_suffix('.txt.ProcessClosure.json')):
                files[f'Config/{path.name}']=path
    assert len(observed)==13 and len([n for n in observed if n.startswith('Path')])==9
    assert 'Config/Config.txt' in files
    alternate=json.loads((comparison/'Results.json').read_bytes())
    assert set(alternate['cases'])=={'PathMx','PathQx'}
    for key in alternate['cases']:
        for name in ('Input.bin','Limits.bin'):
            assert (comparison/key/name).read_bytes()==files[f'{key}/{name}'].read_bytes()
        for name in ('Result.bin','Status.txt','Probe.txt.ProcessClosure.json'):
            files[f'Alternate/{key}/{name}']=comparison/key/name
    files['Alternate/Results.json']=comparison/'Results.json'
    files['Alternate/CodeUpdate.json']=comparison/'docs/regression/CodeUpdate.json'
    catalog=json.loads(RUN['CATALOG'].read_bytes())
    verified={}
    for key,row in observed.items():
        case=catalog['cases'][key]
        verified[key]=RUN['evaluate'](dict(row),case,catalog['relative_capacity_tolerance'])
        if not verified[key]:
            assert key in reference
            proof=reference[key]
            assert max(proof[x]['normalized_residual_MPa'] for x in ('peak','terminal'))<=1.e-6
            assert abs(proof['peak']['factor']/case['baseline']-1)<catalog['relative_capacity_tolerance']
    files['Regression/ConcreteCapacityPaths.json']=RUN['CATALOG']
    target=ROOT/'docs/reports/Coupled6DCriteriaAndLoadPaths_2026-12-01.zip'
    with ZipFile(target,'w') as archive:
        for name,path in sorted(files.items()):
            archive.writestr(ZipInfo(name),path.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(target) as archive:
        assert archive.testzip() is None and len(archive.namelist())==len(files)
    result=dict(workbook_sha256=workbook,cases=observed,independent=reference,failures_after_reference=verified,alternate=alternate,
                archive_sha256=hashlib.sha256(target.read_bytes()).hexdigest().upper())
    target.with_suffix('.json').write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(target)


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('groups',nargs=3,type=Path)
    parser.add_argument('--build',required=True,type=Path)
    parser.add_argument('--comparison',required=True,type=Path)
    args=parser.parse_args()
    record(args.groups,args.build,args.comparison)
