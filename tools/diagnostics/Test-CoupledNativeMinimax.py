"""ДЛЯ ТЕСТОВ. Сверка собственных линейных и нелинейных поправок Excel на зафиксированной истории ASD."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import shutil
import struct

import numpy as np


TOOLS = Path(__file__).resolve().parent
ROOT = TOOLS.parents[1]
EXCEL = run_path(str(TOOLS/'Run-CoupledCapacityRegression.py'))
CONTROL = run_path(str(TOOLS/'Test-CoupledMyMinimaxCompression.py'))


TRACE = """
' ДЛЯ ТЕСТОВ. Содержимое одного состояния перед нелинейной пробой; запись только в частной контрольной книге.
Private Sub TestDumpMinimax(ByVal iteration As Long, ByRef coordinates() As Double, ByRef matrix() As Double, _
        ByRef residual() As Double, ByRef correction() As Double, ByVal strainStep As Double, _
        ByVal radius As Double, ByVal predicted As Double, ByVal score As Double)
    If Len(modTestConcreteCapacityPaths.TestMinimaxFolder) = 0 Then Exit Sub
    Dim channel As Integer, rows As Long, cols As Long, i As Long, j As Long, unit() As Double
    Dim basisColumn() As Double, field() As Double, factor As Double, value As Double
    ReadEquationField coordinates, field, factor
    rows = UBound(residual): cols = UBound(correction)
    channel = FreeFile: Open modTestConcreteCapacityPaths.TestMinimaxFolder & "\\Matrix" & Format$(iteration, "000") & ".bin" For Binary Access Write As #channel
    Put #channel, , rows: Put #channel, , cols: Put #channel, , mDegreeCount
    Put #channel, , factor: Put #channel, , radius: Put #channel, , predicted: Put #channel, , score
    For i = 1 To mDegreeCount: Put #channel, , field(i): Next i
    For i = 1 To rows: Put #channel, , residual(i): Next i
    For j = 1 To cols
        For i = 1 To rows: Put #channel, , matrix(j, i): Next i
    Next j
    ReDim unit(1 To cols)
    For j = 1 To cols
        unit(j) = 1#: mMinimaxBasis.Expand unit, strainStep, basisColumn: unit(j) = 0#
        For i = 1 To UBound(basisColumn)
            value = basisColumn(i) * mHybridScales(i): Put #channel, , value
        Next i
        Put #channel, , correction(j)
    Next j
    Close #channel
End Sub
"""


def build(work, source, trace):
    """Подменяет только перечисленные компоненты частной книги и сохраняет подтверждение компиляции."""
    src = ROOT/'src/Solver'
    modules = [src/'CCoupledMinimaxStep.cls', src/'CCoupledMinimaxBasis.cls',src/'CCoupledSteelCorrection.cls',
               ROOT/'src/Materials/modCoupledConcreteTensor.bas',ROOT/'src/Materials/CCoupledConcreteResponse.cls']
    newton = src/'CCoupledNewtonSolver.cls'
    tests = ROOT/'tests'
    if trace:
        private = work/'Instrumented'
        private.mkdir(parents=True)
        shutil.copyfile(tests/EXCEL['MODULES'][0],private/EXCEL['MODULES'][0])
        driver = (tests/EXCEL['MODULES'][1]).read_text(encoding='utf-8-sig')
        driver = driver.replace('Option Explicit', 'Option Explicit\nPublic TestMinimaxFolder As String', 1)
        marker = '    If seedLambda <= 0# Then seedLambda = currentLambda'
        assert driver.count(marker) == 1
        driver = driver.replace(marker, '    TestMinimaxFolder = folder\n'+marker)
        (private/EXCEL['MODULES'][1]).write_text(driver, encoding='utf-8')
        code = newton.read_text(encoding='utf-8-sig')
        marker = '        mMinimaxBasis.Expand delta, strainStep, correction'
        assert code.count(marker) == 1
        code = code.replace(marker, '        TestDumpMinimax iteration, solution, reduced, residual, delta, strainStep, radius, predicted, score\n'+marker)
        newton = private/newton.name
        newton.write_text(code+TRACE, encoding='utf-8')
        tests = private
    return EXCEL['prepare'](work, source, src/'CCoupledDeformationContinuation.cls', newton, tests, modules)


def run_first(work, case, data):
    """Восстанавливает все поля Excel, сохраняет исправленный шаг и протокол закрытия тестового процесса."""
    case.mkdir()
    for name in ('SpatialArc.bin','Input.bin','Limits.bin','ASDStrainControl.bin'):
        shutil.copyfile(data/name,case/name)
    (case/'BoundedCompression.flag').touch()
    EXCEL['run_ps'](work/'tools/build_workbook/Run-Audit03Watchdog.ps1',[
        '-SourceWorkbook','docs/regression/Test.xlsm','-ReportPath',case.name+'/Run.txt',
        '-Macro','modTestConcreteCapacityPaths.TestRunConcreteCapacityPath','-MacroArgument1',case,
        '-TimeoutSeconds','160'],work,case/'Runner.log')
    assert json.loads((case/'Run.txt.ProcessClosure.json').read_bytes())['Passed']
    return np.fromfile(case/'ASDStrainResult.bin','<f8')[:8].tolist()


def read_matrix(path):
    data=path.read_bytes()
    rows,cols,physical=struct.unpack_from('<3i',data)
    values=np.frombuffer(data,'<f8',offset=12)
    factor,radius,predicted,score=values[:4]
    split=4+physical
    field=values[4:split]
    residual=values[split:split+rows]
    split+=rows
    matrix=values[split:split+rows*cols].reshape(cols,rows).T
    chart=values[split+rows*cols:].reshape(cols,physical+2)
    return field,factor,radius,predicted,score,residual,matrix,chart[:,:-1].T,chart[:,-1]


def compare_steel_corner(model, field, chart, difference, tolerance):
    """Разлагает разность касательных по переходам стали между упругим и пластическим наклонами."""
    axes=model.axis[model.nc:]
    axial=np.einsum('spc,pc->sp',(model.op@field)[:,model.nc:],axes)
    stress=model.E*(axial-model.plastic)-model.back
    slope_change=model.E-model.E*model.H/(model.E+model.H)
    terms=[]
    labels=[]
    for side in (-1,0,1):
        weak=model.w if side==0 else side*model.v/.002
        for bar,axis in enumerate(axes):
            point=bar+model.nc
            tension=stress[side+1,bar]-model.fyt[0,bar]
            compression=stress[side+1,bar]+model.fyc[0,bar]
            margin=tension if abs(tension)<=abs(compression) else compression
            if abs(margin)>1.e-7: continue
            left=(weak[point].T@axis)[:56]
            right=(axis@model.op[side+1,point])@chart[:-1]
            term=np.outer(left,right)*slope_change/tolerance
            if not np.any(term): continue
            terms.append(term.ravel())
            labels.append(dict(station=side,point=point+1,margin_MPa=float(margin)))
    if not terms: return dict(terms=[],unexplained_norm=float(np.linalg.norm(difference)))
    columns=np.array(terms).T
    factors=np.linalg.lstsq(columns,difference.ravel(),rcond=None)[0]
    for label,value in zip(labels,factors,strict=True): label['slope_change_fraction']=float(value)
    return dict(terms=labels,unexplained_norm=float(np.linalg.norm(difference.ravel()-columns@factors)),
                original_norm=float(np.linalg.norm(difference)))


def compare(reference, case, out):
    out.mkdir()
    model=CONTROL['SHEAR']['TestModel'](out,reference/'Cold')
    prefix=CONTROL['TestPrefix'](reference,'cold')
    for field,fraction,factor,_ in prefix: model.TestResponse(field,True)
    point,side,target=struct.unpack('<iid',(case/'ASDStrainControl.bin').read_bytes())
    step=target-model.state[2][1,side+1,point-1]
    basis=CONTROL['CORNER']['TestEquilibriumTangent'](model,CONTROL['CORNER']['TestMetric'](model)).basis
    solver=CONTROL['TestMinimax'](model,basis,field,factor,target,step,point=(side+1,point-1))
    expected_chart=np.zeros((61,57))
    expected_chart[:60,:56]=solver.chart
    expected_chart[-1,-1]=1.
    rows=[]
    for path in sorted(case.glob('Matrix*.bin')):
        f,lam,radius,predicted,score,r,J,chart,dx=read_matrix(path)
        expected,info=solver.TestEvaluate(f,lam)
        # Обе касательные приводятся к фактическому физическому базису VBA. Ориентация базиса не предполагается.
        transform=np.linalg.lstsq(expected_chart,chart,rcond=None)[0]
        assert np.linalg.norm(expected_chart@transform-chart) < 1.e-7*np.linalg.norm(chart)
        exact_J=solver.TestJacobian(f)@transform
        trial=chart@dx
        trial_r,trial_info=solver.TestEvaluate(f+trial[:-1],lam+trial[-1])
        record=dict(iteration=path.stem,factor=lam,radius=radius,score=score,reference_score=info['score'],
                    residual_difference=float(max(abs(r-expected))),linear_vba=predicted,
                    predicted_reference=float(max(abs(expected+exact_J@dx))),nonlinear_reference=float(max(abs(trial_r))),
                    weak_matrix_relative=float(np.linalg.norm(J[:-3]-exact_J[:-3])/np.linalg.norm(exact_J[:-3])),
                    shear_matrix_relative=float(np.linalg.norm(J[-3:-1]-exact_J[-3:-1])/np.linalg.norm(exact_J[-3:-1])),
                    control_matrix_relative=float(np.linalg.norm(J[-1]-exact_J[-1])/np.linalg.norm(exact_J[-1])),
                    worst_reference_row=int(np.argmax(abs(trial_r)))+1)
        if not rows:
            corner=compare_steel_corner(model,f,chart,J[:-3]-exact_J[:-3],solver.tolerance)
            (out/'CornerAudit.json').write_text(json.dumps(corner,indent=2,allow_nan=False),encoding='utf-8')
        rows.append(record)
    if not rows: raise ValueError('Отсутствуют матрицы реальных итераций Excel.')
    (out/'Comparison.json').write_text(json.dumps(rows,indent=2,allow_nan=False),encoding='utf-8')
    print(rows[0],rows[-1],flush=True)


def audit_cold(case, out):
    """Проверяет полную историю самостоятельного My и чувствительность конечной нагрузки по нативному ASD."""
    catalog=json.loads(EXCEL['CATALOG'].read_bytes())
    settings=catalog['cases']['PathMy']
    raw=(case/'Input.bin').read_bytes()
    assert struct.unpack_from('<6dii',raw)==(*settings['loads'],settings['path'],settings['order'])
    assert json.loads((case/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
    records=CONTROL['REPLAY']['TestColdFields'](case)
    check=CONTROL['REPLAY']['TestReplay'](out,case,records)
    data=np.fromfile(case/'Result.bin','<f8')
    assert len(data)==33 and records[-1][2]==data[25]
    percent=np.fromfile(case/'LambdaAccuracy.bin','<f8')[0] if (case/'LambdaAccuracy.bin').exists() else .02
    result=dict(check=check,published=bool(data[0]),seconds=float(data[5]),relative_tolerance=float(percent))
    if data[0]:
        limits=np.fromfile(case/'ReadBack.bin','<f8')
        assert np.allclose(limits[:3],settings['limits'],rtol=0.,atol=1.e-14)
        assert np.allclose(limits[4:7],[350.,400.,200000.],rtol=1.e-12)
        assert data[2]==0. and data[3]==2. and data[1]==data[25] and records[-1][1]==1.
        use=check['final']['compression_use']
        assert .99<=use<=1. and abs(data[20]-use)<1.e-9
        assert np.max(abs(np.asarray(check['final']['resultant_N_Nmm'])-data[14:20]))<.01
        model=CONTROL['SHEAR']['TestModel'](out,case)
        for field,fraction,factor,_ in records[:-1]: model.TestResponse(field,True)
        prior=dict(factor=records[-2][2],compression_use=float(model.state[2][1,:,:model.nc].max()/limits[2]))
        field,_,factor,_=records[-1]
        sensitivity=CONTROL['TestTerminalSensitivity'](model,field,factor,use,prior,percent)
        assert sensitivity['local_accuracy_passed']
        assert factor+sensitivity['combined_lambda_estimate']>=check['maximum_lambda']
        result['endpoint']=sensitivity
        error=abs(data[1]/settings['baseline']-1.)
        assert error<=catalog['relative_capacity_tolerance']
        result['relative_reference_difference']=float(error)
    (out/'Audit.json').write_text(json.dumps(result,indent=2,allow_nan=False),encoding='utf-8')
    print(case.name,check['count'],check['maximum_lambda'],check['final']['compression_use'],flush=True)


def compare_cold(first, second, out):
    """На одинаковых физических входах находит первое различие принятых полей и нагрузок."""
    for folder in (first, second):
        if not (folder/'Input.bin').is_file():
            raise ValueError(f'Нет фактического задания нагрузки и сетки: {folder}')
    for name in ('Input.bin', 'Limits.bin', 'ReferenceSteel.bin'):
        left, right = first/name, second/name
        if left.exists() != right.exists() or (left.exists() and left.read_bytes() != right.read_bytes()):
            raise ValueError(f'Входные данные двух расчётов различны: {name}')
    runs = []
    for folder in (first, second):
        readings = np.fromfile(folder/'ReadBack.bin', '<f8')
        # Четвёртая величина — достигнутая деформация стержня, остальные — фактические входы книги.
        if readings.size != 7:
            raise ValueError(f'Неполный контроль материалов: {folder}')
        fields = CONTROL['REPLAY']['TestColdFields'](folder)
        if not fields:
            raise ValueError(f'Нет принятых равновесий: {folder}')
        runs.append((readings[[0, 1, 2, 4, 5, 6]], fields))
    if not np.array_equal(runs[0][0], runs[1][0]):
        raise ValueError('Фактически использованные пределы и материалы различаются.')
    left, right = runs[0][1], runs[1][1]
    common = 0
    for a, b in zip(left, right):
        if a[0].tobytes() != b[0].tobytes() or a[1:3] != b[1:3]:
            break
        common += 1
    comparison = dict(counts=[len(left), len(right)], common_states=common,
                      identical=common == len(left) == len(right),
                      last_common_lambda=float(left[common-1][2]) if common else None,
                      next_lambda=[float(rows[common][2]) if common < len(rows) else None for rows in (left, right)])
    out.mkdir(parents=True, exist_ok=True)
    (out/'Comparison.json').write_text(json.dumps(comparison, indent=2, allow_nan=False), encoding='utf-8')
    print(comparison, flush=True)


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook',type=Path)
    parser.add_argument('--out',type=Path,required=True)
    parser.add_argument('--audit-cold',type=Path,help='Проверить поля и результат холодного прогона без открытия Excel.')
    parser.add_argument('--compare-cold', type=Path, nargs=2, metavar=('FIRST', 'SECOND'),
                        help='Сравнить принятые истории двух холодных расчётов при одинаковых материальных и силовых входах.')
    parser.add_argument('--reference',type=Path,help='Каталог с полной историей Excel в Cold.')
    parser.add_argument('--step-case',type=Path,help='Входные данные одного шага из этого префикса.')
    args=parser.parse_args()
    work=args.out.resolve()
    if args.compare_cold:
        compare_cold(*args.compare_cold, work)
        return
    if args.audit_cold:
        audit_cold(args.audit_cold,work)
        return
    if not (args.workbook and args.reference and args.step_case):
        parser.error('Для проверки отдельного шага требуются --workbook, --reference и --step-case.')
    work.mkdir(parents=True,exist_ok=False)
    build(work,args.workbook.resolve(strict=True),True)
    print(run_first(work,work/'First',args.step_case),flush=True)
    compare(args.reference,work/'First',work/'Audit')


if __name__=='__main__': main()
