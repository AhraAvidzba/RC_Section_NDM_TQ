"""Проверяет в Excel историю равновесий и независимо повторяет фактически принятые VBA поля с OpenSees."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import shutil
import struct
import numpy as np


HERE = Path(__file__).resolve().parent
API = run_path(str(HERE/'Test-CoupledASDStepIntegration.py'))
SUITE = run_path(str(HERE/'Run-CoupledComponentPaths.py'))
REG = SUITE['REGRESSION']


def TestRunPath(data, geometry, work, book, name, records, increments, parts):
    folder = work/name
    folder.mkdir()
    for file in ('Input.bin', 'Limits.bin', 'ReferenceSteel.bin', 'LambdaAccuracy.bin'):
        shutil.copyfile(data/'Input'/file, folder/file)
    if records.shape[1] != 62 or increments.shape[1] != 61:
        raise ValueError('Неверные размеры записей прогноза.')
    (folder/'OrdinaryPath.bin').write_bytes(struct.pack('<4i', 60,len(records),len(increments),parts)
                                             +records.astype('<f8').tobytes()+increments.astype('<f8').tobytes())
    REG['run_ps'](work/'tools/build_workbook/Run-Audit03Watchdog.ps1', [
        '-SourceWorkbook',book,'-ReportPath',f'{name}/Probe.txt','-Macro','modTestComponentLoadPaths.TestRunComponentCapacityPath',
        '-MacroArgument1',folder,'-TimeoutSeconds','290'],work,folder/'Runner.log')
    return TestVerifyPath(data, geometry, folder, records, increments, parts)


def TestVerifyPath(data, geometry, folder, records, increments, parts, *, autonomous_tail=False):
    """Повторяет фактические состояния VBA, в том числе при досрочном материальном завершении."""
    if not json.loads((folder/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']:
        raise RuntimeError('Не подтверждено завершение процесса Excel.')
    dtype = [('fraction','<f8'),('factor','<f8'),('concrete','<f8'),('steel','<f8'),('iterations','<i4'),
             ('forces','<f8',(6,)),('field','<f8',(60,))]
    packet = folder/'OrdinaryStates.bin'
    if packet.stat().st_size % np.dtype(dtype).itemsize:
        raise ValueError('Неполная запись состояния VBA.')
    rows = np.fromfile(packet,dtype=dtype)
    status = (folder/'OrdinaryStatus.txt').read_text('utf-16').splitlines()
    if len(rows) != int(status[0]):
        raise ValueError('Число записанных равновесий не совпало с протоколом Excel.')
    m, _, _ = API['model_from_case'](data/'Input',geometry)
    m.TestReset(0)
    native = API['REPLAY']['CONTROL']['TestCreateNativeContext'](m,0,folder)
    offset = m.offset.copy()
    errors = []
    terminal = None
    localized = folder/'TerminalFromGuide.bin'
    try:
        for i,row in enumerate(rows):
            field, factor = row['field'], row['factor']
            m.offset = row['fraction']*offset
            _, weak, tol, cu, su, _, signed = m.TestEvaluate(field,factor,signed_forces=True)
            _, external, forces, _ = native.EvaluateTest(field,factor,m.offset,m.direction,np.zeros(60),0.,0.)
            force_error = np.max(abs((forces-row['forces'])/m.force_scales))
            equilibrium = max(*weak,*external,*abs(signed))/tol
            if not (equilibrium<=1.+1.e-7 and max(cu,su)<=1. and max(abs(cu-row['concrete']),abs(su-row['steel']))<1.e-7
                    and force_error<1.e-7):
                raise ValueError(f'На шаге {i+1} разошлась независимая проверка равновесия или материалов.')
            if i<len(records):
                if tuple(records[i,:2]) != (row['fraction'],factor):
                    raise ValueError(f'На шаге {i+1} изменилась заданная нагрузка.')
            if (not len(increments) and i == len(records)-1) or (localized.is_file() and i == len(rows)-1):
                if i < 1 or not .99<=cu<=1. or row['fraction']!=1.:
                    raise ValueError('Конечное равновесие не достигло границы расчётного сжатия бетона.')
                prior = dict(factor=rows[i-1]['factor'],compression_use=rows[i-1]['concrete'])
                check = run_path(str(HERE/'Test-CoupledMyMinimaxCompression.py'))['TestTerminalSensitivity']
                terminal = check(m,field,factor,cu,prior)
                tag = (terminal['station']+1)*len(m.coords)+terminal['point']
                native_x = native.ops.NDTest('GetResponse',tag,'equivalentTotalStrain')[1]
                terminal.update(native_x=native_x,previous_peak=float(max(rows[:i]['factor'][rows[:i]['fraction']==1.])))
                if not (terminal['local_accuracy_passed'] and abs(native_x-terminal['stored'])<1.e-10
                        and factor >= terminal['previous_peak']):
                    raise ValueError('Не подтверждена величина конечной нагрузки на проверяемом пути.')
                if localized.is_file():
                    point,station,lam,concrete,steel,uncertainty,remainder,allowance,peak=struct.unpack('<ii7d',localized.read_bytes())
                    if not ((point,station)==(terminal['point'],terminal['station'])
                            and max(abs(lam-factor),abs(concrete-cu),abs(steel-su),abs(peak-terminal['previous_peak']))<1.e-8
                            and abs(remainder-terminal['remainder_lambda'])<1.e-7 and uncertainty>=0.
                            and allowance==.02*lam and uncertainty+remainder<=allowance):
                        raise ValueError('Запись локализации VBA расходится с фактически достигнутым состоянием.')
                    terminal.update(vba_uncertainty=uncertainty,vba_remaining_lambda=remainder)
            errors.append((equilibrium,force_error))
            native.ResponseTest(field,True)
            m.TestResponse(field,True)
    finally:
        native.CloseTest()
    total = len(records)+len(increments)*parts
    result = dict(accepted=len(rows),requested=total,seeded_records=len(records),guide_increments=len(increments),
                  parts_per_guide=parts,completed=(len(rows)==total or (localized.is_file() and terminal is not None)),
                  all_requested_steps=len(rows)==total,seconds=float(status[1].replace(',','.')),
                  iterations=int(rows['iterations'].sum()),verified=len(errors),excel_closed=True,
                  largest_relative_residual=max((e[0] for e in errors),default=None),
                  largest_force_error_MPa=max((e[1] for e in errors),default=None),terminal=terminal)
    if autonomous_tail:
        result['planned_guided_states'] = result.pop('requested')
        result.pop('all_requested_steps')
        result['guided_endpoint_reached'] = len(rows) >= total
        result['autonomous_states'] = max(0, len(rows) - total)
        result['completed'] = terminal is not None
    if len(rows):
        result.update(last_lambda=float(rows[-1]['factor']),last_concrete=float(rows[-1]['concrete']),
                      max_lambda=float(max(rows['factor'])),last_steel=float(rows[-1]['steel']))
    (folder/'Verification.json').write_text(json.dumps(result,indent=2,allow_nan=False)+'\n',encoding='utf-8')
    print(folder.name,result,flush=True)
    return result


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--data',required=True,type=Path,help='Распакованный контрольный пример с Input и OrdinaryPath.npz.')
    p.add_argument('--geometry',required=True,type=Path,help='Общие операторы и материальный контракт в каталоге Fixture.')
    p.add_argument('--work',required=True,type=Path,help='Новый каталог испытательной книги.')
    p.add_argument('--workbook',type=Path,default=HERE.parents[1]/'workbook/output/RC_Section_NDM.xlsm')
    a = p.parse_args()
    data, geometry, work = a.data.resolve(strict=True), a.geometry.resolve(strict=True), a.work.resolve()
    work.mkdir(exist_ok=False)
    book = REG['prepare'](work,a.workbook.resolve(strict=True),extra_components=(SUITE['MASK_MODULE'],))
    with np.load(data/'OrdinaryPath.npz',allow_pickle=False) as pack:
        records, coarse, prefix = pack['records'], pack['increments'], int(pack['prefix'])
    result = TestRunPath(data,geometry,work,book,'FixedLoads',records,np.empty((0,61)),1)
    if not result['completed']:
        raise RuntimeError('Excel не воспроизвёл весь контрольный путь. Сохранены принятые состояния.')
    TestRunPath(data,geometry,work,book,'GuideOnly',records[:prefix],coarse,4)


if __name__ == '__main__':
    main()
