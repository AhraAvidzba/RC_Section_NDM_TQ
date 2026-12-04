"""Сравнивает слабое равновесие, интегралы шести усилий и чувствительность в вершине фактической истории Excel."""
import argparse
import json
from pathlib import Path
from runpy import run_path

import numpy as np
from scipy.optimize import linprog


HERE = Path(__file__).resolve().parent
API = run_path(str(HERE/"Test-CoupledASDStepIntegration.py"))
NAMES = ("N", "Mx", "My", "T", "Qx", "Qy")


def resultant_operators(model):
    """Коэффициенты преобразования независимых напряжений средней станции в приведённые усилия."""
    weight = model.coords[:, 2]
    operators = np.zeros((6, len(weight), 6))
    operators[0, :, 2] = weight
    operators[1, :, 2] = weight*model.y
    operators[2, :, 2] = weight*model.x
    operators[3, :, 5] = weight*model.x
    operators[3, :, 4] = -weight*model.y
    operators[4, :, 4] = weight
    operators[5, :, 5] = weight
    return operators/model.force_scales[:, None, None]


def identities(model, field, factor):
    """Ищет тождества по отдельным коэффициентам поля, напряжений, производных и заданной нагрузки."""
    scale = model.scale[:60]
    weak = np.column_stack((model.g*scale, model.w.reshape(-1, 60).T,
                            model.v.reshape(-1, 60).T/.002, -model.L*model.force_scales))
    actual = np.zeros((6, weak.shape[1]))
    actual[:, 60:60+model.w.size//60] = resultant_operators(model).reshape(6, -1)
    actual[:, -6:] = -np.eye(6)
    coeff, _, rank, _ = np.linalg.lstsq(weak.T, actual.T, rcond=1.e-13)
    residual = actual-coeff.T@weak
    virtual, _, _, _, _, _, signed = model.TestEvaluate(field, factor, signed_forces=True)
    virtual = virtual/np.r_[np.ones(56), np.full(4, model.kernel.E)]
    check = coeff.T@virtual-signed
    return dict(rank=int(rank), largest_identity_error_at_peak_MPa=float(max(abs(check))),
                row_amplification=dict(zip(NAMES, np.sum(np.abs(coeff),axis=0).tolist())), residual_relative={
        name:float(np.linalg.norm(row)/np.linalg.norm(target))
        for name, row, target in zip(NAMES, residual, actual, strict=True)})


def uncertainty(matrix, residual, components, mechanical_rows=60):
    """Минимальная совместимая невязка и проекция на множитель для линеаризации при неизменной предыстории."""
    selected = np.r_[np.arange(mechanical_rows), 60+np.array(components, dtype=int), len(residual)-1]
    jac = matrix[selected]
    base = residual[selected]
    columns = np.maximum(1.e-12, np.max(np.abs(jac), axis=0))
    normalized = jac/columns
    constraints = np.column_stack((np.vstack((normalized, -normalized)), -np.ones(2*len(jac))))
    optimum = linprog(np.r_[np.zeros(matrix.shape[1]), 1.], A_ub=constraints, b_ub=np.r_[-base, base],
                      bounds=[(None, None)]*matrix.shape[1]+[(0., None)], method="highs")
    if not optimum.success:
        raise ValueError(optimum.message)
    correction = optimum.x[:-1]/columns
    result = dict(linear_minimum_MPa=float(optimum.fun), predicted_lambda_change=float(correction[-1]),
                  linear_residual_MPa=float(np.max(np.abs(base+jac@correction))))
    if not len(components):
        direction = np.zeros(jac.shape[1])
        direction[-1] = 1.
        adjoint = np.linalg.solve(jac.T, direction)
        result["lambda_error_bound_at_residual_norm"] = float(max(.0001, max(abs(residual)))*sum(abs(adjoint)))
        result["projected_absolute_residual"] = float(abs(adjoint)@abs(base))
    if len(components) == 6:
        # Четыре линейные связи и выбранная плоскость имеют собственные фактически проверяемые невязки.
        # Для напряжений используется один общий фактический максимум, включая все интегралы усилий.
        bounds = np.full(len(base), max(.0001, max(abs(residual))))
        bounds[56:60] = np.maximum(.0001, abs(base[56:60]))
        bounds[-1] = max(.0001, abs(base[-1]))
        unit = np.zeros(jac.shape[1])
        unit[-1] = 1.
        dual = linprog(np.r_[bounds, bounds], A_eq=np.column_stack((normalized.T, -normalized.T)),
                       b_eq=unit/columns, bounds=(0.,None), method="highs")
        primal = linprog(-unit/columns, A_ub=np.vstack((normalized,-normalized)), b_ub=np.r_[bounds,bounds],
                         bounds=(None,None), method="highs")
        if not (dual.success and primal.success) or abs(dual.fun+primal.fun) > 1.e-6*max(1.,abs(dual.fun)):
            raise ValueError("Разошлись прямая и сопряжённая оценки чувствительности множителя.")
        result["linear_lambda_uncertainty_MPa_bounds"] = float(dual.fun)
        result["lambda_error_primal_dual_difference"] = float(abs(dual.fun+primal.fun))
    return result


def audit(case, fixture, excel_case, common_secant_index=None):
    model, reference_fields, reference_trace = API["model_from_case"](case, fixture)
    read = API["REPLAY"]["read_matrix"]
    fields = read(excel_case/"History.bin", 60, True)
    trace = read(excel_case/"LoadTrace.bin", 2, False)
    if len(fields) != len(trace) or any((case/name).read_bytes() != (excel_case/name).read_bytes()
                                        for name in ("Input.bin","Limits.bin","ReferenceSteel.bin","LambdaAccuracy.bin")):
        raise ValueError("Различаются данные сечения либо числа полей и нагрузок.")
    eligible = np.flatnonzero(trace[:, 0] == 1.)
    peak = int(eligible[np.argmax(trace[eligible, 1])])
    if peak < 2 or peak+1 >= len(fields) or not trace[peak-1, 1] < trace[peak, 1] > trace[peak+1, 1]:
        raise ValueError("Запись не содержит двух плеч по сторонам максимума.")
    model.fields, model.trace = fields, trace
    model.TestReset(peak)
    field, factor = fields[peak], trace[peak, 1]
    secant_end = peak if common_secant_index is None else common_secant_index
    if not 2 <= secant_end <= peak:
        raise ValueError("Общая секущая должна заканчиваться до проверяемой вершины.")
    if common_secant_index is not None:
        if not (np.array_equal(fields[:secant_end], reference_fields[:secant_end])
                and np.array_equal(trace[:secant_end], reference_trace[:secant_end])):
            raise ValueError("Общая секущая требует точного совпадения принятой истории с исходным путём.")
    movement = fields[secant_end-1]-fields[secant_end-2]
    plane = model.scope["metric"]@movement
    norm_squared = plane@movement
    if not norm_squared > 0.:
        raise ValueError("Вырожденная секущая принятой истории.")
    plane /= np.sqrt(norm_squared)
    station, point = np.unravel_index(model.TestResponse(field)[1][2][1, :, :model.nc].argmax(), (3,model.nc))
    target = model.TestRawCompression(field)[station,point]
    _, original, tol, concrete, steel, _, forces = model.TestEvaluate(field, factor, signed_forces=True)
    if max(original) > tol or max(concrete, steel) > 1:
        raise ValueError("Исходное равновесие вершины не прошло проверку.")
    result = dict(peak_index=peak+1, peak_lambda=factor, left=trace[peak-1,1],right=trace[peak+1,1],
                  secant_end_state=secant_end,
                  physical_stress_tolerance_MPa=tol, weak_gauge_resultant_errors_MPa=original.tolist(),
                  force_residual_MPa=dict(zip(NAMES, forces.tolist())), identities=identities(model, field, factor), controls={})
    gram = model.scope["metric"]
    k = run_path(str(HERE/"Test-CoupledShearReturn.py"))["TestTangent"](model,field)
    column = (model.L@model.direction)*np.r_[np.ones(56), np.full(4,model.kernel.E)]
    tangent = np.linalg.solve(k*model.scale[:60],column)*model.scale[:60]
    tangent /= np.sqrt(tangent@gram@tangent)
    result["secant_tangent_abs_cosine"] = float(abs(plane@tangent))
    for mode in ("secant", "compression", "tangent"):
        def residual(u, load):
            mechanical, *_, signed = model.TestEvaluate(u, load, signed_forces=True)
            if mode == "compression":
                control = model.TestRawCompression(u)[station,point]-target
            else:
                projection = plane if mode == "secant" else gram@tangent
                control = projection@(u-field)
            return np.r_[mechanical, signed, model.kernel.E*control]

        base = residual(field, factor)
        runs = []
        for step in (1.e-6, 5.e-7):
            columns = []
            for delta in np.diag(step*model.scale[:60]):
                columns.append((residual(field+delta,factor)-residual(field-delta,factor))/(2*step))
            load = (residual(field,factor+.001)-residual(field,factor-.001))/.002
            jacobian = np.column_stack((*columns,load))
            runs.append(dict(difference_step=step, systems={
                name:uncertainty(jacobian, base, indices) for name,indices in (
                    ("weak",()), ("weak_and_Qx",(4,)), ("weak_and_Qy",(5,)), ("all",range(6))) }))
        result["controls"][mode] = runs
    _, trial, _ = model.TestResponse(field)
    held = float(model.state[2][1,station,point])
    reached = float(trial[2][1,station,point])
    model.TestResponse(field, True)
    after = float(model.TestResponse(fields[peak+1])[1][2][1,station,point])
    result["compression_coordinate"] = dict(station=int(station)-1,point=int(point)+1,previous=held,
        peak=reached,following=after,raw_at_peak=float(target),
        advancing_at_peak=bool(held < reached and abs(target-reached) < 1.e-10),
        advancing_on_both_shoulders=bool(held < reached < after))
    return result


if __name__ == "__main__":
    args = argparse.ArgumentParser(description=__doc__)
    for key in ("case", "fixture", "excel-case", "out"):
        args.add_argument("--"+key, type=Path, required=True)
    args.add_argument("--common-secant-index", type=int,
                      help="Номер последнего состояния общей секущей, начиная с 1.")
    params = args.parse_args()
    report = audit(params.case, params.fixture, params.excel_case, params.common_secant_index)
    with params.out.open("x", encoding="utf-8") as file:
        json.dump(report,file,indent=2,allow_nan=False)
    print(json.dumps(report,ensure_ascii=False),flush=True)
