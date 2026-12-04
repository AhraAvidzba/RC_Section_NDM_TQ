"""Проверяет штатный результат Mx+T, равновесие при λ=1, обе стороны пика и материальное окончание."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZipFile

import numpy as np
from scipy.optimize import least_squares


HERE = Path(__file__).resolve().parent
COLD = run_path(str(HERE/'Test-CoupledASDMxTColdTurn.py'))
REPLAY = COLD['REPLAY']
API = REPLAY['API']


def verify_design(model, fields, trace, peak_index, output):
    """Решает заданное сочетание от того же левого состояния и сверяет слабые уравнения, усилия и материалы с OpenSees."""
    for right in range(1, peak_index + 1):
        if trace[right-1, 0] == trace[right, 0] == 1. and trace[right-1, 1] < 1. <= trace[right, 1]:
            break
    else:
        raise ValueError('Исходное сочетание отсутствует на восходящем участке перед пиком.')
    model.fields, model.trace = fields, trace
    model.TestReset(right)
    lo, hi = trace[right-1:right+1, 1]
    guess = fields[right-1]+(fields[right]-fields[right-1])*(1.-lo)/(hi-lo)
    scale = model.scale[:len(guess)]

    def residual(step):
        weak, _, _, _, _, _, forces = model.TestEvaluate(guess + scale*step, 1., signed_forces=True)
        return np.r_[weak, forces]

    shift = np.zeros(len(guess))
    solution = least_squares(residual, shift, jac='3-point', x_scale='jac', max_nfev=24)
    field = guess + scale*solution.x
    _, errors, threshold, concrete, steel, _ = model.TestEvaluate(field, 1.)
    native = API['REPLAY']['CONTROL']['TestCreateNativeContext'](model, right, output)
    try:
        _, native_errors, forces, _ = native.EvaluateTest(field, 1., model.offset, model.direction, shift, 0., 0.)
        force_errors = (forces-model.offset-model.direction)/model.force_scales
        ratio = float(max(*errors, *native_errors, *abs(force_errors))/threshold)
        if not np.isfinite([ratio, concrete, steel]).all() or ratio > 1. or max(concrete, steel) > 1.:
            raise ValueError('Равновесие или состояние материалов при заданной нагрузке не подтверждены.')
        return dict(left_index=right, bracket=[float(lo), float(hi)], residual_ratio=ratio, concrete=concrete, steel=steel,
                    actual_resultants=forces.tolist(), target_resultants=(model.offset+model.direction).tolist(), field=field.tolist())
    finally:
        native.CloseTest()


def run(source, work):
    """Сравнивает независимую оценку и возвращённую Excel несущую при тех же входах и общем допуске."""
    work.mkdir(exist_ok=False)
    reference = work/'Reference'
    with ZipFile(COLD['FIXTURES']/'CoupledASDMxTPostPeakExcel_20261203.zip') as archive:
        for prefix in ('Fixture/', 'Original/'):
            COLD['extract'](archive, reference, prefix)
    paired = work/'Paired'
    with ZipFile(COLD['FIXTURES']/'CoupledASDMxTResidualPeak_20261204.zip') as archive:
        for prefix in ('Cold/', 'Audit/'):
            COLD['extract'](archive, paired, prefix)
    summary = json.loads((source/'full-10.json').read_bytes())
    case = source/'full-10'
    shape = reference/'Fixture'
    closure = json.loads((case/'Probe.txt.ProcessClosure.json').read_bytes())
    if not closure['Passed'] or not closure['ChildHasExited']:
        raise ValueError('Отсутствует подтверждение завершения контрольного Excel.')
    for name in ('Input.bin', 'Limits.bin', 'LambdaAccuracy.bin', 'ReferenceSteel.bin'):
        if (case/name).read_bytes() != (paired/'Cold'/name).read_bytes():
            raise ValueError(f'Вход {name} расходится с контрольным опытом на двух разбиениях.')
    model, fields, trace = API['model_from_case'](case, shape)
    accuracy, = struct.unpack('<d', (case/'LambdaAccuracy.bin').read_bytes())
    peak_index = int(np.argmax(np.where(trace[:, 0] == 1., trace[:, 1], -np.inf)))
    if not 0 < peak_index < len(trace)-1:
        raise ValueError('В возвращённой истории нет обоих плеч определяющего пика.')
    design = work/'Design'
    design.mkdir()
    at_design = verify_design(model, fields, trace, peak_index, design)
    history = work/'History'
    history.mkdir()
    replay = REPLAY['verify_sequence'](model, fields, trace, accuracy, 0, history)
    curvature = COLD['PEAK']['audit'](reference/'Original', shape, case)
    peak = replay['peak']['lambda']
    if peak != curvature['peak_lambda'] or not curvature['left'] < peak > curvature['right']:
        raise ValueError('Не подтверждён внутренний максимум.')
    local_error = max(row['systems']['weak']['lambda_error_bound_at_residual_norm'] for row in curvature['controls']['compression'])
    pair = json.loads((paired/'Audit/Comparison.json').read_bytes())
    coarse = pair['variants']['Two']
    estimate = abs(peak-coarse['peak'])+coarse['independent_peak_error']+local_error
    limit = min(peak,coarse['peak'])*accuracy
    same = all((case/n).read_bytes()==(paired/'Cold'/n).read_bytes() for n in ('History.bin','LoadTrace.bin'))
    terminal = replay['terminal']
    physical = (terminal is not None and terminal['index']==len(fields) and terminal['factor']<peak and estimate<=limit)
    returned = (summary['status']=='OK' and summary['has_ultimate'] and not summary['failures'] and
                summary['lambda']==summary['peak']==peak and physical and summary['terminal_lambda']==terminal['factor'])
    result = dict(status=summary['status'], confirmed=bool(returned), physical_history=bool(physical), same_as_paired_history=same,
                  peak=peak, states=len(trace), terminal=terminal, peak_error=estimate, allowance=limit, design=at_design)
    (work/'Verification.json').write_text(json.dumps(result, indent=2, allow_nan=False)+'\n','utf-8')
    return result


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    source = parser.add_mutually_exclusive_group()
    source.add_argument('--run', type=Path, help='Каталог завершённого вызова штатного SolveCapacity.')
    source.add_argument('--excel', type=Path, help='Исходная книга для холодного запуска с сохранёнными классами.')
    parser.add_argument('--out', required=True, type=Path)
    args=parser.parse_args()
    output=args.out.resolve()
    if args.run:
        instance=args.run.resolve(strict=True)
    else:
        output.mkdir(exist_ok=False)
        package=output/'Archive'
        with ZipFile(COLD['FIXTURES']/'CoupledASDPublicSpatialPeak_20261204.zip') as archive:
            COLD['extract'](archive,package, 'Components/' if args.excel else 'Run/')
            COLD['extract'](archive,package,'Package.json')
            if args.excel:
                COLD['extract'](archive,package,'Harness/')
        instance=package/'Run'
        if args.excel:
            suite=run_path(str(HERE/'Run-CoupledComponentPaths.py'))
            regression=suite['REGRESSION']
            workbook=args.excel.resolve(strict=True)
            if regression['digest'](workbook)!=json.loads((package/'Package.json').read_bytes())['base_sha256']:
                raise ValueError('Исходная книга отличается от версии, указанной в протоколе опыта.')
            instance=output/'Excel'
            instance.mkdir()
            compiled=regression['prepare'](instance,workbook,test_modules_dir=package/'Harness',
                                           extra_components=(*sorted((package/'Components').glob('*.cls')),package/'Harness'/suite['MASK_MODULE'].name))
            template=json.loads(regression['CATALOG'].read_bytes())['cases']['PathAll6']
            suite['run_mask'](instance,compiled,template,10,'full')
        output=output/'Verified'
    report=run(instance,output)
    print(json.dumps({key:value for key,value in report.items() if key not in ('terminal','design')}, indent=2))
    raise SystemExit(0 if report['confirmed'] else 1)
