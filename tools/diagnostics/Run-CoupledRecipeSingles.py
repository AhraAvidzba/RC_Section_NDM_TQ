"""ДЛЯ ТЕСТОВ. Двенадцать одиночных нагрузок на каждом контрольном сечении в двух режимах ASD."""

import argparse
from hashlib import sha256
import json
import os
from pathlib import Path
import re
from runpy import run_path
import shutil
import subprocess


HERE = Path(__file__).resolve().parent
SINGLE = run_path(str(HERE/'Test-CoupledRecipeSingles.py'))
MATRIX = SINGLE['MATRIX']['MATRIX']
ROOT = Path('D:/CodexScratch/RC_Section_NDM_TQ')
GEOMETRIES = MATRIX['GEOMETRIES']


def check_registry():
    """Не пропускает новый рецепт при расширении реестра."""
    source = (HERE.parents[1]/'src/Excel/CSectionTypeRegistry.cls').read_text(encoding='utf-8-sig')
    registered = set(re.findall(r'^\s*RegisterRecipe\s+"([^"]+)"',source,re.M))
    assert registered == {'Rectangles',*(key for key in GEOMETRIES if key not in ('Rectangle','CompositeRectangles'))}
    assert list(SINGLE['COMPONENTS']) == list(MATRIX['COMPONENTS'])


def cases(selected, modes, components):
    for geometry in selected:
        for mode in modes:
            for component in components:
                mask,value = SINGLE['COMPONENTS'][component]
                for sign, k in SINGLE['SIGNS'].items():
                    yield dict(geometry=geometry,mode=mode,component=component,mask=mask,sign=sign,
                               load=k*value,budget=240 if mode=='full' else 120)


def run_case(engine, driver, source, digest, folder, request):
    """Фиксирует точные исходные и предельные усилия. Не принимает плоскую проверку за связанную."""
    name = request['component']+request['sign']
    mode = request['mode']
    folder.mkdir(parents=True,exist_ok=True)
    target = folder/name
    cmd = [engine,'-NoProfile','-File',str(driver),'-Source',str(source),'-Folder',str(target),
           '-GeometryFixture',request['geometry'],'-Mask',str(request['mask']),'-SoleComponentLoad',str(request['load']),
           '-ForcePointTarget','100','-SearchSeconds',str(request['budget']),'-MatrixCase','-UseExactYieldRatio',
           '-MaxLambda','1024']
    if mode=='full':
        cmd.append('-Full')
    with (folder/(name+'.log')).open('xb') as log:
        proc = subprocess.run(cmd,stdout=log,stderr=subprocess.STDOUT,check=False,
                              env=dict(os.environ,TEMP=str(folder),TMP=str(folder)),
                              creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
    record = dict(**request,confirmed=False,status='HarnessError',return_code=proc.returncode)
    try:
        raw = json.loads((target/'InputToResults.json').read_bytes())
        row = raw['strength'][2]
        assert raw['source'].lower()==digest and raw['mask']==request['mask'] and raw['geometryFixture']==request['geometry']
        assert raw['loadsAtPoint']==raw['loads']==[request['load'] if 1<<i==request['mask'] else 0. for i in range(6)]
        assert raw['offset']==[0.,0.] and raw['directStatus']==row[29]=='OK'
        assert raw['searchSeconds']==request['budget'] and raw['full']==(mode=='full')
        assert raw['dropPercent']==(None if mode=='full' else 5.)
        record.update(reason=row[34],direct=row[29],method=row[36],points=raw['actualForcePointCount'])
        if row[51] in ('TimeOut','NumFail'):
            assert all(v in (None,'') for v in [*row[37:44],row[50]])
            record['status']=row[51]
        else:
            assert proc.returncode==0
            saved = SINGLE['capture'](target,request['geometry'],request['mask'],request['load'],mode)
            assert (target/'TestAcceptedBranch.bin').is_file()
            record.update(confirmed=True,status='OK',factor=row[37],ultimate=row[38:44],
                          criterion=saved['criterion'],seconds=saved['seconds'],workbook_sha256=saved['workbook_sha256'])
    except (ValueError,AssertionError,KeyError,IndexError,TypeError,OSError) as exc:
        record['error']=str(exc) or 'Не пройдена сверка сохранённой книги и протокола.'
    MATRIX['write_json'](folder/(name+'.json'),record)
    print(request['geometry'],mode,name,record['status'],record.get('factor'),flush=True)
    return record


def run(args):
    check_registry()
    modes = ('full','peak') if args.mode=='both' else (args.mode,)
    for group in (args.geometry,args.components):
        if not group or len(group)!=len(set(group)):
            raise ValueError('Не допускаются повторяющиеся случаи.')
    queue = list(cases(args.geometry,modes,args.components))
    if args.describe:
        print(json.dumps(dict(count=len(queue),tests=queue),ensure_ascii=False))
        return 0
    if not args.workbook or not args.out:
        raise ValueError('Требуются --workbook и --out.')
    source = args.workbook.resolve(strict=True)
    out = args.out.resolve()
    if not all(path.is_relative_to(ROOT.resolve(strict=True)) for path in (source,out)):
        raise ValueError('Тестовые книги и результаты сохраняются в каталоге проекта на D.')
    build = json.loads(source.with_name('CodeUpdate.json').read_bytes())
    digest = sha256(source.read_bytes()).hexdigest()
    assert build['Compiled'] and not build['ProductionChanged'] and build['WorkbookSHA256'].lower()==digest
    assert set(build['Modules'])=={'CCoupledFieldPeakSearch','CBatchSectionCalculator'}
    engine = shutil.which('powershell.exe')
    if not engine:
        raise RuntimeError('Для запуска Excel необходим Windows PowerShell.')
    out.mkdir(parents=True,exist_ok=False)
    driver = out/MATRIX['DRIVER'].name
    shutil.copyfile(MATRIX['DRIVER'],driver)
    MATRIX['write_json'](out/'Inputs.json',dict(source_sha256=digest,driver_sha256=sha256(driver.read_bytes()).hexdigest(),
                                                queue=queue,points=100,route='ASD test copy'))
    completed = []
    for request in queue:
        row = run_case(engine,driver,source,digest,out/request['geometry']/request['mode'],request)
        completed.append(row)
        MATRIX['write_json'](out/'Latest.json',completed)
    assert sha256(source.read_bytes()).hexdigest()==digest
    return int(any(not row['confirmed'] for row in completed))


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook',type=Path)
    parser.add_argument('--out',type=Path)
    parser.add_argument('--mode',choices=('full','peak','both'),default='both')
    parser.add_argument('--geometry',nargs='+',choices=GEOMETRIES,default=list(GEOMETRIES))
    parser.add_argument('--components',nargs='+',choices=SINGLE['COMPONENTS'],default=list(SINGLE['COMPONENTS']))
    parser.add_argument('--describe',action='store_true')
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    raise SystemExit(run(parser.parse_args()))
