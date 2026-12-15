"""ДЛЯ ТЕСТОВ. Сверяет один материальный шаг и его дробление на неизменном поле с нативным OpenSees."""
import argparse
import csv
import hashlib
from pathlib import Path
from runpy import run_path
import struct

import numpy as np


HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE/'Test-CoupledCompressionMeshAgreement.py'))


class SubstepKernel:
    """Интегрирует заданный линейный путь деформации от последнего принятого состояния."""

    def __init__(self, kernel, divisions):
        if not isinstance(divisions, int) or divisions < 1:
            raise ValueError('Укажите положительное целое число подшагов.')
        self.kernel = kernel
        self.divisions = divisions

    def __getattr__(self, key):
        return getattr(self.kernel, key)

    def SingleTest(self, strain, history):
        initial = history[0]
        movement = strain - initial
        current = history
        for i in range(1, self.divisions):
            _, current = self.kernel.SingleTest(initial + (i/self.divisions)*movement, current)
        return self.kernel.SingleTest(strain, current)


def model_from_case(case, fixture):
    fields = REPLAY['read_matrix'](case/'History.bin',60,True)
    trace = REPLAY['read_matrix'](case/'LoadTrace.bin',2,False)
    if len(fields) != len(trace):
        raise ValueError('Число полей и нагрузок расходится.')
    limit = struct.unpack('<3d',(case/'Limits.bin').read_bytes())[-1]
    model = REPLAY['CONTROL']['TestFrozenASDReference'](fixture,history=(fields,trace),compression_limit=limit)
    REPLAY['READER']['TestApplyInputPath'](model,case)
    REPLAY['READER']['TestApplySteelReadback'](model,case)
    return model, fields, trace


def choose_steps(model, fields, trace):
    """Сравниваем худшую нулевую пробу и вершину сохранённой траектории после приложения постоянной части."""
    model.TestReset(0)
    offset = model.offset.copy()
    candidates = []
    for i, (field, (fraction,factor)) in enumerate(zip(fields,trace,strict=True)):
        model.offset = fraction*offset
        _,before,tolerance,*_ = model.TestEvaluate(field,factor)
        model.TestResponse(field,True)
        _,after,*_ = model.TestEvaluate(field,factor)
        if max(before)>tolerance:
            raise ValueError(f'Исходная история не прошла проверку на шаге {i+1}.')
        if i and fraction==1. and trace[i-1,0]==1.:
            candidates.append((i+1,factor,max(after)/tolerance))
    model.offset = offset
    return sorted({max(candidates,key=lambda x:x[1])[0], max(candidates,key=lambda x:x[2])[0]})


def measure(model, fields, trace, number, divisions, destination):
    if number < 2 or number > len(trace) or trace[number-1,0]!=1.:
        raise ValueError('Требуется полное фиксированное нагружение и предыдущее поле.')
    first, last = fields[number-2:number]
    factor = trace[number-1,1]
    model.TestReset(number-1)
    native = REPLAY['CONTROL']['TestCreateNativeContext'](model,number-1,destination)
    kernel = model.kernel
    try:
        model.kernel = SubstepKernel(kernel,divisions)
        for j in range(1,divisions):
            native.ResponseTest(first+(j/divisions)*(last-first),True)
        stress, _, _ = model.TestResponse(last)
        native_stress = native.ResponseTest(last)
        _, incoming, tolerance, cu, su, _ = model.TestEvaluate(last,factor)
        _, external, forces, _ = native.EvaluateTest(last,factor,model.offset,model.direction,np.zeros(60),0.,0.)
        error = float(np.max(np.abs(stress-native_stress)))
        native_residual_tolerance = max(1.e-8, 1.e-4*float(tolerance))  # Общая сверка: 1e-4 от силового допуска и прежний абсолютный порог; физическая приёмка не меняется.
        native_before_error = float(np.max(abs(external[:3]-incoming)))
        if error>1.e-6 or external[-1]!=0. or native_before_error>native_residual_tolerance:
            raise ValueError(f'Расхождение независимых реализаций шага {number} при делении {divisions}.')
        model.TestResponse(last,True)
        native.ResponseTest(last,True)
        # Ровно одна новая нулевая проба одной и той же истории в обеих реализациях.
        model.kernel = kernel
        zero_stress = model.TestResponse(last)[0]
        _, after, _, _, _, _ = model.TestEvaluate(last,factor)
        _, check, zero_forces, _ = native.EvaluateTest(last,factor,model.offset,model.direction,np.zeros(60),0.,0.)
        native_after_error = float(np.max(abs(check[:3]-after)))
        if check[-1]!=0. or native_after_error>native_residual_tolerance or np.max(np.abs(zero_stress-native.ResponseTest(last)))>1.e-6:
            raise ValueError('Нулевая проба расходится с нативным материалом.')
        change = zero_stress-stress
        middle = np.einsum('pcd,pc->d',model.w,change[1])
        derivative = np.einsum('pcd,pc->d',model.v,(change[2]-change[0])/.002)
        weak_before = max(incoming)/tolerance
        weak_after = max(after)/tolerance
        return dict(state=number,divisions=divisions,load=float(factor),incoming_ratio=float(weak_before),
                    next_zero_ratio=float(weak_after),max_stress_drift_MPa=float(np.max(abs(change))),
                    middle_residual_drift_MPa=float(np.max(abs(middle[:56]))),
                    axial_gradient_drift_MPa=float(np.max(abs(derivative[:56]))),
                    normalized_resultant_drift=float(np.max(abs((zero_forces-forces)/model.force_scales))/tolerance),
                    native_stress_error_MPa=error,concrete_use=float(cu),steel_use=float(su),
                    native_before_residual_error_MPa=native_before_error,native_after_residual_error_MPa=native_after_error,
                    native_residual_comparison_tolerance_MPa=native_residual_tolerance,
                    fields_sha256=hashlib.sha256(fields[:number].tobytes()).hexdigest())
    finally:
        model.kernel = kernel
        native.CloseTest()


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--matrix',required=True,type=Path)
    p.add_argument('--fixture',required=True,type=Path)
    p.add_argument('--masks',type=int,nargs='+',required=True)
    p.add_argument('--divisions',type=int,nargs='+',default=[1,2,4,8,16])
    p.add_argument('--out',type=Path,required=True)
    args=p.parse_args()
    args.out.mkdir(exist_ok=False,parents=True)
    records=[]
    for mask in args.masks:
        model,fields,trace=model_from_case(args.matrix/f'full-{mask:02d}',args.fixture)
        for number in choose_steps(model,fields,trace):
            for count in args.divisions:
                row=measure(model,fields,trace,number,count,args.out/f'Mask{mask}-State{number}-Div{count}')
                records.append(dict(mask=mask,**row))
        print(mask,len(records),flush=True)
    with (args.out/'Results.csv').open('x',encoding='utf-8',newline='') as stream:
        writer=csv.DictWriter(stream,fieldnames=records[0].keys()); writer.writeheader(); writer.writerows(records)


if __name__=='__main__':
    main()
