"""Холодный регрессионный набор для указанной книги Excel. Код возврата 1 означает хотя бы один неуспех."""
import argparse
from datetime import datetime
import hashlib
import json
import math
import os
from pathlib import Path
import shutil
import struct
import subprocess
from uuid import uuid4


ROOT = Path(__file__).resolve().parents[2]
CATALOG = ROOT/'tests/fixtures/ConcreteCapacityPaths.json'
MODULES = ('CConcreteCapacityHistoryTest.cls','modTestConcreteCapacityPaths.bas')
SCALED = {1:(0,), 2:(1,), 3:(2,), 4:(3,), 5:(4,), 6:(5,), 7:tuple(range(6)), 8:(1,2), 9:(0,1,2)}


def digest(path):
    with path.open('rb') as stream:
        return hashlib.file_digest(stream,'sha256').hexdigest()


def run_ps(script,args,cwd,log):
    env=dict(os.environ,TEMP=str(cwd/'Temp'),TMP=str(cwd/'Temp'),
             PSModulePath=str(Path(os.environ['SystemRoot'])/'System32/WindowsPowerShell/v1.0/Modules'))
    with log.open('wb') as stream:
        result=subprocess.run(['powershell.exe','-NoProfile','-ExecutionPolicy','Bypass','-File',str(script),*map(str,args)],
                              cwd=cwd,env=env,stdout=stream,stderr=subprocess.STDOUT,creationflags=subprocess.CREATE_NO_WINDOW)
    if result.returncode:
        raise RuntimeError(f'Код {result.returncode} при выполнении {script.name}. Протокол {log}')


def prepare(work,source,deformation_controller=None,newton_solver=None,test_modules_dir=None, extra_components=()):
    for folder in ('Temp','src','tests','docs/regression','workbook/output'):
        (work/folder).mkdir(parents=True,exist_ok=True)
    shutil.copytree(ROOT/'tools/build_workbook',work/'tools/build_workbook',
                    ignore=shutil.ignore_patterns('__pycache__','*.xlsm'))
    book=work/'docs/regression/Test.xlsm'
    shutil.copyfile(source,book)
    shutil.copyfile(source,work/'workbook/output/RC_Section_NDM.xlsm')
    test_modules_dir = test_modules_dir or ROOT/'tests'
    for name in MODULES:
        shutil.copyfile(test_modules_dir/name,work/'tests'/name)
    modules=[Path(name).stem for name in MODULES]
    if deformation_controller is not None:
        components={'CCoupledDeformationContinuation':deformation_controller,
                    'CCoupledSearchAccuracy':ROOT/'src/Solver/CCoupledSearchAccuracy.cls'}
        for component,path in components.items():
            shutil.copyfile(path,work/'src'/(component+'.cls'))
            modules.append(component)
    if newton_solver is not None:
        shutil.copyfile(newton_solver,work/'src/CCoupledNewtonSolver.cls')
        modules.append('CCoupledNewtonSolver')
    for path in extra_components:
        shutil.copyfile(path,work/'src'/path.name)
        modules.append(path.stem)
    compile_script=work/'Compile.ps1'
    names=','.join(f"'{name}'" for name in modules)
    compile_script.write_text(f"""$ErrorActionPreference='Stop'
& './tools/build_workbook/Update-PrivateWorkbookCode.ps1' -WorkbookPath 'docs/regression/Test.xlsm' -ModuleNames @({names})
""",encoding='utf-8-sig')
    run_ps(compile_script,[],work,work/'Compile.log')
    update=json.loads((book.parent/'CodeUpdate.json').read_bytes())
    if not update['Compiled'] or update['WorkbookSHA256'].lower()!=digest(book):
        raise RuntimeError('Контрольная копия не прошла проверку компиляции.')
    return book


def evaluate(record,case,tolerance):
    failures=[]
    def check(ok,message):
        if not ok:
            failures.append(message)
    check(record['has_ultimate'] and record['lambda']>0 and record['status'] in ('OK','FAIL'),
          'Запрошенный предел не подтверждён.')
    if not record['has_ultimate']:
        return failures
    expected=case['baseline']
    if expected is not None:
        check(abs(record['lambda']/expected-1)<=tolerance,'Предельная нагрузка вышла за эталонный диапазон.')
    if 'peak' in case:
        # Максимум может совпасть с материальной конечной точкой. Способ его упаковки не меняет механизм.
        terminal_material_maximum = ('material' in case and record['terminal_equilibrium_recorded']
            and record['terminal_kind']==case['material'] and .99<=record['material_use']<=1.000000001
            and math.isclose(record['terminal_lambda'],record['lambda'],rel_tol=1.e-12,abs_tol=1.e-12))
        check((record['peak']>0)==case['peak'] or (not case['peak'] and terminal_material_maximum),
              'Изменился определяющий механизм несущей способности.')
    drop=case.get('drop_percent',0)
    if record['peak']>0:
        check(abs(record['peak']-record['lambda'])<=1.e-10,'Возвращённая нагрузка отличается от подтверждённого пика.')
    if drop:
        check(record['readback_drop_percent']==drop,'Процент спада не прочитан с Config.')
    stop=case.get('stop')
    if stop=='drop' or (stop=='either' and record['comment'].startswith('Первый пик: спад')):
        check(record['terminal_equilibrium_recorded'] and record['terminal_lambda']>=0
              and 100*(1-record['terminal_lambda']/record['lambda'])>=drop,
              'Нет принятой точки с заданным падением нагрузки.')
        check(0<record['material_use']<.99 and 'Первый пик: спад' in record['comment'],
              'Остановка по спаду не подтверждена до достижения пределов материала.')
    elif 'material' in case:
        if not record['peak']:
            check(record['material_flag'] and record['limit_kind']==case['material'],'Материальный предел не указан в результате.')
        check(record['terminal_kind']==case['material'] and .99<=record['material_use']<=1.000000001,
              'В принятой истории не подтверждена требуемая предельная деформация.')
    else:
        check(record['peak']>0 or record['material_flag'],'Причина подтверждения предела отсутствует.')
        check(.99<=record['material_use']<=1.000000001,'Принятая история не дошла до предельной деформации.')
    check(record['prior_max_use']<=1.000000001,'Принятая история содержит более раннее превышение предела материала.')
    if 'limits' in case:
        check(record['readback']==case['limits'],'Прочитанные пределы расходятся со значениями на Config.')
    if 'bar_sign' in case:
        compression,tension,_=case['limits']
        usage=case['bar_sign']*record['signed_bar_strain']/(tension if case['bar_sign']>0 else compression)
        check(.99<=usage<=1.000000001 and abs(usage-record['longitudinal_use'])<1.e-8 and record['hoop_use']<.99,
              'Ветвь и деформация продольной арматуры не подтверждены повтором.')
    elif 'material' in case:
        check(max(record['longitudinal_use'],record['hoop_use'])<1. if case['material']==2 else record['hoop_use']>=.99,
              'Использование арматуры не соответствует ожидаемому механизму.')
    area,length=record['area'],record['length']
    if area<=0 or length<=0:
        failures.append('Нет НДС с интегральными усилиями для предельной нагрузки.')
        return failures
    scales=[area,area*length,area*length,area*length,area,area]
    if 'component_mask' in case:
        selected=[index for index in range(6) if case['component_mask'] & (1 << index)]
    else:
        selected=SCALED[case['path']]
    target=[n*record['lambda'] if i in selected else n for i,n in enumerate(case['loads'])]
    check(all(abs(a-b)<=1.e-8*max(1.,abs(a)) for a,b in zip(target,record['load_point'],strict=True)),
          'Предельные усилия в точке приложения не соответствуют выбранному пути.')
    x,y=case.get('reference_mm',(0,0))
    target[1]+=y*target[0]
    target[2]+=x*target[0]
    target[3]+=x*target[5]-y*target[4]
    check(all(abs(a-b)<=1.e-8*max(1.,abs(a)) for a,b in zip(target,record['target'],strict=True)),
          'Траектория в осях расчёта не соответствует переносу усилий.')
    errors=[abs(a-b)/s for a,b,s in zip(record['actual'],target,scales,strict=True)]
    record['max_resultant_residual_MPa']=max(errors)
    allowed=.0001+.001*max(abs(v)/s for v,s in zip(target,scales,strict=True))
    check(max(errors)<=allowed,'Расхождение интегральных усилий превышает силовой допуск.')
    if expected is None and not failures and 'component_mask' not in case:
        failures.append('Физические проверки прошли. Для численной регрессии требуется независимый эталон нагрузки.')
    return failures


def run_case(work,book,key,case,tolerance):
    folder=work/key
    folder.mkdir()
    inputs=struct.pack('<6dii5d',*case['loads'],case['path'],case['order'],8.,case.get('spacing_mm',37.5),
                       case.get('drop_percent',0),*case.get('reference_mm',(0,0)))
    full_seconds=case.get('full_seconds',240)
    if full_seconds != 240:
        if not (key=='PureQx225' and case['order']==15 and case['path']==5 and not case.get('drop_percent') and full_seconds==300):
            raise ValueError('Лимит 300 с согласован для полного контрольного Qx225.')
        inputs+=struct.pack('<d',full_seconds)
    (folder/'Input.bin').write_bytes(inputs)
    if case.get('user_force_points', False):
        (folder/'UserForcePoints.flag').touch()
    if 'lambda_percent' in case:
        (folder/'LambdaAccuracy.bin').write_bytes(struct.pack('<d',case['lambda_percent']/100.))
    if 'limits' in case:
        (folder/'Limits.bin').write_bytes(struct.pack('<3d',*case['limits']))
    if 'reference_steel_MPa' in case:
        (folder/'ReferenceSteel.bin').write_bytes(struct.pack('<3d',*case['reference_steel_MPa']))
    macro='modTestComponentLoadPaths.TestRunComponentCapacityPath' if 'component_mask' in case else 'modTestConcreteCapacityPaths.TestRunConcreteCapacityPath'
    run_ps(work/'tools/build_workbook/Run-Audit03Watchdog.ps1',[
        '-SourceWorkbook',book,'-ReportPath',f'{key}/Probe.txt','-Macro',macro,
        '-MacroArgument1',folder,'-TimeoutSeconds',str(full_seconds+50)],work,folder/'Runner.log')
    if not json.loads((folder/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']:
        raise RuntimeError('Не подтверждено завершение тестового процесса Excel.')
    values=struct.unpack('<33d',(folder/'Result.bin').read_bytes())
    if not all(map(math.isfinite,values)):
        raise ValueError('Неконечное число в результате VBA.')
    status=(folder/'Status.txt').read_text('utf-16').splitlines()
    record=dict(zip(('has_ultimate','lambda','peak','limit_kind','material_flag','seconds','area','length'),values[:8]))
    record.update(status=status[0],comment=status[1],target=values[8:14],actual=values[14:20],
                  material_use=values[20],longitudinal_use=values[21],hoop_use=values[22],terminal_kind=values[23],
                  prior_max_use=values[24],terminal_lambda=values[25],load_point=values[26:32],readback_drop_percent=values[32])
    trace_path=folder/'LoadTrace.bin'
    record['terminal_equilibrium_recorded']=False
    if trace_path.is_file():
        data=trace_path.read_bytes()
        count,=struct.unpack_from('<i',data)
        if count>0 and len(data)==4+16*count:
            record['terminal_equilibrium_recorded']=struct.unpack_from('<2d',data,len(data)-16)==(1.,record['terminal_lambda'])
    if 'limits' in case:
        compression,tension,concrete,bar,rsc,rs,es=struct.unpack('<7d',(folder/'ReadBack.bin').read_bytes())
        record.update(readback=[compression,tension,concrete],signed_bar_strain=bar,steel_MPa=[rsc,rs,es])
    record['failures']=evaluate(record,case,tolerance)
    if 'reference_steel_MPa' in case:
        if not all(math.isclose(a,b,rel_tol=1.e-12) for a,b in zip(record['steel_MPa'],case['reference_steel_MPa'],strict=True)):
            record['failures'].append('Фактические прочности или модуль продольной стали отличаются от численного эталона.')
    return record


def main():
    catalog=json.loads(CATALOG.read_bytes())
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook',type=Path,default=ROOT/'workbook/output/RC_Section_NDM.xlsm')
    parser.add_argument('--scratch',type=Path,default=Path('D:/CodexScratch/RC_Section_NDM_TQ/CapacityRegression'))
    parser.add_argument('--case',dest='cases',nargs='+',choices=catalog['cases'])
    parser.add_argument('--config-only',action='store_true',help='Проверить настройки и шесть признаков пути в сохранённой книге.')
    parser.add_argument('--order',type=int,choices=(5,10,15),help='Проверочный порядок квадратуры для явно выбранных случаев.')
    parser.add_argument('--user-force-points',action='store_true',help='Передать число силовых точек через тот же вход, что и Config.')
    parser.add_argument('--deformation-controller',type=Path,help='Класс для сравнительного опыта в изолированной копии книги.')
    parser.add_argument('--drop-percent',type=float,help='Порог спада для проверки двух конкурирующих критериев остановки.')
    parser.add_argument('--lambda-percent',type=float,help='Единая относительная точность нагрузки для выбранных случаев или всей матрицы, в процентах.')
    args=parser.parse_args()
    if args.drop_percent is not None and not 0<args.drop_percent<100:
        parser.error('--drop-percent должен быть больше 0 и меньше 100.')
    if args.lambda_percent is not None and not 0<=args.lambda_percent<100:
        parser.error('--lambda-percent должен быть от 0 включительно до 100.')
    if any('lambda_percent' in case for case in catalog['cases'].values()):
        parser.error('Точность нагрузки задаётся для всей серии. Удалите индивидуальный lambda_percent из каталога случаев.')
    if (args.order or args.deformation_controller or args.drop_percent or args.user_force_points) and not args.cases:
        parser.error('Для сравнительного опыта явно перечислите --case.')
    source=args.workbook.resolve(strict=True)
    args.scratch.mkdir(parents=True,exist_ok=True)
    work=(args.scratch/(datetime.now().strftime('%Y%m%d-%H%M%S-')+uuid4().hex[:8])).resolve()
    work.mkdir()
    results=dict(workbook=str(source),workbook_sha256=digest(source),catalog_sha256=digest(CATALOG),
                 validation_script_sha256=digest(Path(__file__)),module_sha256={n:digest(ROOT/'tests'/n) for n in MODULES},
                 force_quadrature_order=args.order,user_force_points=args.user_force_points,drop_percent=args.drop_percent,
                 lambda_percent=args.lambda_percent,cases={})
    book=prepare(work,source,args.deformation_controller)
    if args.deformation_controller:
        results['deformation_controller_sha256']=digest(work/'src/CCoupledDeformationContinuation.cls')
        results['search_accuracy_sha256']=digest(work/'src/CCoupledSearchAccuracy.cls')
    results['instrumented_sha256']=digest(book)
    if args.config_only:
        run_ps(work/'tools/build_workbook/Run-Audit03Watchdog.ps1',[
            '-SourceWorkbook',book,'-ReportPath','Config.txt','-Macro','modTestConcreteCapacityPaths.TestRunCapacityCriteriaConfig',
            '-TimeoutSeconds','75'],work,work/'ConfigRunner.log')
        report=work/'Config.txt'
        if not json.loads(report.with_suffix('.txt.ProcessClosure.json').read_bytes())['Passed']:
            raise RuntimeError('Не подтверждено завершение процесса проверки Config.')
        print(report,flush=True)
        if not args.cases:
            return 0
    for key in dict.fromkeys(args.cases or catalog['cases']):
        case=dict(catalog['cases'][key])
        if args.lambda_percent is not None:
            case['lambda_percent']=args.lambda_percent
        if args.order is not None:
            case['order']=args.order
        if args.user_force_points:
            case['user_force_points']=True
        if args.drop_percent is not None:
            if 'limits' not in case:
                parser.error('Для опыта со спадом выберите случай с пределами материалов из Config.')
            # Эталон полного режима не описывает более раннюю остановку на спаде.
            case.update(drop_percent=args.drop_percent,stop='either',baseline=None)
            case.pop('peak',None)
        try:
            record=run_case(work,book,key,case,catalog['relative_capacity_tolerance'])
        except (OSError,ValueError,RuntimeError,struct.error) as error:
            record={'failures':[str(error)]}
        results['cases'][key]=record
        print(key,'FAIL' if record['failures'] else 'PASS',record.get('lambda'),record['failures'],flush=True)
        (work/'Results.json').write_text(json.dumps(results,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    if results['workbook_sha256']!=digest(source):
        raise RuntimeError('Исходная книга изменилась во время проверки.')
    print(work/'Results.json')
    return int(any(r['failures'] for r in results['cases'].values()))


if __name__=='__main__':
    raise SystemExit(main())
