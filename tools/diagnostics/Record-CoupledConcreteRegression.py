"""Архивирует законченные независимые группы одного регрессионного набора и сверяет физические критерии."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo


here=Path(__file__).resolve().parent
run=run_path(str(here/'Run-CoupledCapacityRegression.py'))
root=run['ROOT']
reports=root/'docs/reports'


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def record(groups,public):
    catalog=json.loads(run['CATALOG'].read_bytes())
    all_cases={}
    files={}
    source=None
    for group in groups:
        result=json.loads((group/'Results.json').read_bytes())
        assert result['catalog_sha256'].upper()==sha(run['CATALOG'])
        if source is None:
            source=result['workbook_sha256']
            book=Path(result['workbook'])
            receipt=book.with_name('CodeUpdate.json')
            build=json.loads(receipt.read_bytes())
            assert build['Compiled'] and build['WorkbookSHA256'].upper()==source.upper()==sha(book)
            for module in build['Modules']:
                component=book.parents[2]/'src'/(module+'.cls')
                files['Candidate/'+component.name]=component
            files['Candidate/CodeUpdate.json']=receipt
        assert source==result['workbook_sha256']
        for module in run['MODULES']:
            assert sha(root/'tests'/module)==sha(group/'tests'/module)
        name=group.name
        for f in (group/'Results.json',group/'Compile.log',group/'docs/regression/CodeUpdate.json'):
            files[name+'/'+f.name]=f
        signs=group/'SteelSigns'
        if signs.is_dir():
            probe=signs/'Probe.txt'
            closure=signs/'Probe.txt.ProcessClosure.json'
            log=probe.read_text('utf-8-sig')
            assert 'OK: steel sign dependent strain limits' in log and 'TOTAL_COUPLED_STEEL: passed=8; failed=0' in log
            assert json.loads(closure.read_bytes())['Passed']
            files['SteelSigns/Probe.txt']=probe
            files['SteelSigns/ProcessClosure.json']=closure
        for key,row in result['cases'].items():
            assert key not in all_cases
            case=catalog['cases'][key]
            binary=group/key/'Result.bin'
            values=struct.unpack('<25d',binary.read_bytes())
            assert (values[0],values[1],values[20],values[23],values[24])==(
                row['has_ultimate'],row['lambda'],row['material_use'],row['terminal_kind'],row['prior_max_use'])
            assert json.loads((group/key/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
            assert row['failures']==run['evaluate'](row,case,catalog['relative_capacity_tolerance'])
            all_cases[key]=row
            for f in ('Result.bin','Status.txt','Input.bin','Probe.txt.ProcessClosure.json'):
                files[key+'/'+f]=group/key/f
    assert set(all_cases)==set(catalog['cases'])
    public_result=json.loads((public/'Results.json').read_bytes())
    assert public_result['workbook_sha256'].upper()==sha(root/'workbook/output/RC_Section_NDM.xlsm')
    assert public_result['cases']['NM']['failures']==[]
    files['Public/Results.json']=public/'Results.json'
    files['Public/NMClosure.json']=public/'NM/Probe.txt.ProcessClosure.json'
    references={}
    for prefix in ('ConcreteDirection','ConcreteRefined','ConcreteReplay'):
        for p in reports.glob('Coupled6D'+prefix+'*_2026-12-01.json'):
            d=json.loads(p.read_bytes())
            if 'load_case' not in d:
                continue
            assert d['archive_sha256']==sha(p.with_suffix('.zip'))
            with ZipFile(p.with_suffix('.zip')) as archive:
                assert archive.testzip() is None
            references[p.name]=sha(p)
    for sign in ('Plus','Minus'):
        p=reports/f'Coupled6DRecoveredPeaksMy{sign}_2026-12-01.json'
        shoulders=json.loads(p.read_bytes())['checked']
        assert shoulders and all(len(s['resolutions'])==2 and all(r['complete'] for r in s['resolutions'])
                                 for s in shoulders.values())
        references[p.name]=sha(p)
    archive_path=reports/'Coupled6DConcreteRegression_2026-12-01.zip'
    with ZipFile(archive_path,'w') as archive:
        for name,f in sorted(files.items()):
            archive.writestr(ZipInfo(name),f.read_bytes(),compress_type=ZIP_DEFLATED)
    with ZipFile(archive_path) as archive:
        assert archive.testzip() is None and all(archive.read(k)==v.read_bytes() for k,v in files.items())
    summary=dict(workbook_sha256=source,catalog_sha256=sha(run['CATALOG']),reports=references,cases=all_cases,
                 public_NM=public_result['cases']['NM'],public_workbook_sha256=public_result['workbook_sha256'],
                 archive_sha256=sha(archive_path))
    archive_path.with_suffix('.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print({k:'FAIL' if v['failures'] else 'PASS' for k,v in all_cases.items()})


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('groups',nargs='+',type=Path)
    parser.add_argument('--public',required=True,type=Path)
    args=parser.parse_args()
    record(args.groups,args.public)
