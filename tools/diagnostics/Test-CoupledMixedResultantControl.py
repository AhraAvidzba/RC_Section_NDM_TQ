"""Испытывает совместную коррекцию слабого и интегрального равновесия от сохранённой предыстории."""
import argparse
import json
from pathlib import Path
from runpy import run_path
from time import monotonic

import numpy as np
from scipy.optimize import least_squares, linprog
from scipy.linalg import null_space


HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE / "Test-CoupledASDStepIntegration.py"))
TANGENT = run_path(str(HERE / "Test-CoupledShearReturn.py"))["TestTangent"]


class EquilibriumTargetReached(Exception):
    """ДЛЯ ТЕСТОВ. Прерывает уточнение поправки при достигнутой целевой невязке."""


def correct(model, initial, factor, radius, deadline, plane=None, load_scale=None, strain_step=2.e-10,
            *, target_ratio=.5, stop_at_target=False, minimax_first=False, reuse_trial=False):
    """Решает оба набора уравнений и доводит невязку до указанной доли силового допуска."""
    scale = model.scale[:60]
    zero = np.zeros(60)
    best = [float("inf"), zero]
    last_trial = None
    transform = None
    if plane is not None:
        scaled = plane * scale
        transform = scale[:, None] * null_space((scaled / np.linalg.norm(scaled))[None])
        external = np.r_[-(model.L @ model.direction) * np.r_[np.ones(56), np.full(4, 30000.)],
                         -model.direction / model.force_scales]

    def physical(q):
        if transform is None:
            return initial + scale*q, factor
        return initial + transform @ q[:-1], factor + load_scale*q[-1]

    def trial(q):
        # Корректор не фиксирует историю. Кэш ограничен точной координатой текущей пробы.
        nonlocal last_trial
        if reuse_trial and last_trial is not None and np.array_equal(q, last_trial[0]):
            return last_trial[1], last_trial[2]
        field, value = physical(q)
        weak, _, tolerance, _, _, _, forces = model.TestEvaluate(field, value, signed_forces=True)
        vector = np.r_[weak, forces] / tolerance
        if reuse_trial:
            last_trial = q.copy(), vector, tolerance
        return vector, tolerance

    def residual(q):
        if monotonic() >= deadline:
            raise TimeoutError
        vector, _ = trial(q)
        ratio = np.linalg.norm(vector, np.inf)
        if ratio < best[0]:
            best[:] = [ratio, q.copy()]
        if stop_at_target and ratio <= target_ratio:
            raise EquilibriumTargetReached
        return vector.copy() if reuse_trial else vector

    def tangent(q):
        if monotonic() >= deadline:
            raise TimeoutError
        field, value = physical(q)
        matrix = TANGENT(model, field, strain_step=strain_step, all_resultants=True)
        tolerance = trial(q)[1] if reuse_trial else model.TestEvaluate(field, value)[2]
        if transform is None:
            return matrix * (scale/tolerance)
        loads = (model.L @ (model.offset + value*model.direction))[:56]
        controlling = int(np.argmax(abs(loads)))
        dtol = .001*np.sign(loads[controlling])*(model.L @ model.direction)[controlling]
        column = (external - residual(q)*dtol)*load_scale
        return np.column_stack((matrix @ transform, column))/tolerance

    stages = []

    def minimize_maximum(attempts):
        nonlocal radius
        for _ in range(attempts):
            if best[0] <= target_ratio:
                break
            before, q = best
            vector = residual(q)
            matrix = tangent(q)
            inequalities = np.vstack((matrix, -matrix))
            solution = linprog(np.r_[zero, 1.], A_ub=np.c_[inequalities, -np.ones(len(inequalities))],
                               b_ub=np.r_[-vector, vector], bounds=[(-radius, radius)]*60 + [(0., None)],
                               method="highs")
            if not solution.success:
                break
            for fraction in (1., .5, .25, .125, .0625):
                residual(q + fraction*solution.x[:-1])
                if best[0] < before:
                    break
            stages.append(float(best[0]))
            if best[0] >= before or fraction < .5:
                radius *= .5

    try:
        stages.append(float(max(abs(residual(zero)))))
        if minimax_first:
            minimize_maximum(3)
        if best[0] > target_ratio:
            least_squares(residual, best[1], jac=tangent, method="trf", x_scale="jac", max_nfev=32,
                          ftol=1.e-9, xtol=1.e-9, gtol=1.e-9)
            stages.append(float(best[0]))
        minimize_maximum(12)
    except EquilibriumTargetReached:
        stages.append(float(best[0]))
    except TimeoutError:
        pass
    return *physical(best[1]), stages


def run(source, output, increment, seconds, resume=None, arc=False, strain_step=2.e-10, from_peak=False, first_fraction=1.):
    model, base_fields, base_trace = REPLAY["model_from_case"](source/"full-56", source/"Fixture")
    if from_peak:
        eligible = np.flatnonzero(base_trace[:, 0] == 1.)
        peak = int(eligible[np.argmax(base_trace[eligible, 1])])
        if peak < 2 or not np.all(base_trace[peak-2:peak+1, 0] == 1.):
            raise ValueError("Для повтора нужны два предыдущих состояния при полностью приложенной постоянной нагрузке.")
        prefix = peak-1
        history = np.column_stack((base_fields[prefix:peak+1], base_trace[prefix:peak+1, 1]))
    else:
        prefix = len(base_trace)
        history = np.load(source/"Branches/Load/Accepted.npy", allow_pickle=False)
    if resume:
        extra = np.load(resume/"Accepted.npy", allow_pickle=False)
        prior = json.loads((resume/"Proof.json").read_bytes())
        if not len(extra) or prior["baseline"] != history[-1, -1] or prior["accepted"] != len(extra):
            raise ValueError("Исходное продолжение не соответствует истории.")
        history = np.vstack((history, extra))
    model.TestReset(prefix)
    for row in history:
        model.TestResponse(row[:-1], True)
    previous, current = history[-2:]
    gram = model.scope["metric"]

    def norm(field):
        return np.sqrt(max(0., field @ gram @ field))

    output.mkdir(parents=True, exist_ok=False)
    native = REPLAY["REPLAY"]["CONTROL"]["TestCreateNativeContext"](model, prefix, output)
    records, accepted = [], []
    started = monotonic()
    first_width = norm(current[:-1]-previous[:-1]) if arc else increment
    step = first_width * first_fraction
    try:
        for row in history:
            native.ResponseTest(row[:-1], True)
        for _ in range(80):
            if monotonic()-started >= seconds or step < first_width/32.:
                break
            direction = current[:-1] - previous[:-1]
            width = norm(direction) if arc else current[-1] - previous[-1]
            delta = direction * (step/width)
            factor = current[-1] + (current[-1] - previous[-1])*(step/width)
            prediction = current[:-1] + delta
            radius = np.clip(np.linalg.norm(delta/model.scale[:60], np.inf), .001, 1.)
            plane = gram @ direction / width if arc else None
            load_scale = max(abs(factor-current[-1]), .01) / radius
            field, factor, stages = correct(model, prediction, factor, radius, min(started+seconds, monotonic()+12.),
                                            plane, load_scale, strain_step)
            _, errors, tolerance, concrete, steel, _ = model.TestEvaluate(field, factor)
            _, external, forces, _ = native.EvaluateTest(field, factor, model.offset, model.direction, np.zeros(60), 0., 0.)
            global_error = max(abs((forces - model.offset - factor*model.direction) / model.force_scales))
            residual_ratio = max(*errors, *external, global_error)/tolerance
            correction = norm(field - prediction) / norm(delta)
            plane_error = abs(plane @ (field - prediction)) / step if arc else 0.
            passed = bool(np.isfinite([residual_ratio, correction, concrete, steel]).all()
                          and residual_ratio <= 1. and correction <= 1. and max(concrete, steel) <= 1.
                          and plane_error <= 1.e-6 and 0. < factor < 100.)
            records.append(dict(step=step, factor=factor, stages=stages, ratio=residual_ratio,
                                correction=correction, plane_error=plane_error, concrete=concrete, steel=steel, accepted=passed))
            if passed:
                model.TestResponse(field, True)
                native.ResponseTest(field, True)
                previous, current = current, np.r_[field, factor]
                accepted.append(current.copy())
                if max(concrete, steel) >= .99:
                    break
                step = min(2.*first_width, 1.5*step)
            else:
                step *= .5
    finally:
        native.CloseTest()
    np.save(output/"Accepted.npy", np.array(accepted).reshape(-1, 61))
    result = dict(baseline=float(history[-1, -1]), prefix=prefix + len(history) if from_peak else len(base_trace),
                  from_peak=from_peak, first_fraction=first_fraction,
                  maximum=max([float(history[-1, -1])] + [float(s[-1]) for s in accepted]),
                  final=float(current[-1]), arc=arc, strain_step=strain_step, accepted=len(accepted),
                  seconds=monotonic()-started, records=records)
    (output/"Proof.json").write_text(json.dumps(result, indent=2, allow_nan=False), "utf-8")
    print({k:v for k,v in result.items() if k != "records"})


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True, help="Каталог повтора Test-CoupledMixedCompressionTail.")
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--increment", type=float, default=.20)
    parser.add_argument("--seconds", type=float, default=120.)
    parser.add_argument("--resume", type=Path, help="Дополнительные состояния контроля усилий на той же нагрузочной истории.")
    parser.add_argument("--arc", action="store_true", help="Управлять проекцией поля на секущую ветви.")
    parser.add_argument("--tangent-step", type=float, default=2.e-10,
                        help="Амплитуда локальной вариации деформации исключительно для вычисления производной.")
    parser.add_argument("--from-peak", action="store_true", help="Возобновить непосредственно из максимума исходной истории Excel.")
    parser.add_argument("--first-fraction", type=float, default=1., help="Доля входящего шага при возобновлении.")
    args = parser.parse_args()
    if not (0. < args.seconds <= 240. and 0. < args.increment < 5. and 0. < args.tangent_step < 1.e-5):
        parser.error("Проверьте бюджет времени, приращение λ и шаг вычисления производной.")
    if not 0. < args.first_fraction <= 1. or (args.from_peak and args.resume):
        parser.error("Укажите положительную долю первого шага до 1 и один источник предыстории.")
    run(args.source, args.out, args.increment, args.seconds, args.resume, args.arc, args.tangent_step,
        args.from_peak, args.first_fraction)
