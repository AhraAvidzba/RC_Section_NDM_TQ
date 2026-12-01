"""ДЛЯ ТЕСТОВ. Короткое пространственное продолжение двух сохранённых равновесий NMTQ."""

import argparse
import ctypes
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
import time


ROOT = Path(__file__).resolve().parents[2]
REPORTS = ROOT / "docs" / "reports"
BOUND = 1.e-6
MODULUS = 30000.


class PerformanceInfo(ctypes.Structure):
    _fields_ = ([("cb", ctypes.c_ulong)] +
                [(key, ctypes.c_size_t) for key in
                 "commit limit peak total available cache kernel paged nonpaged pagesize".split()] +
                [(key, ctypes.c_ulong) for key in "handles processes threads".split()])


def memory():
    counters = PerformanceInfo()
    counters.cb = ctypes.sizeof(counters)
    if not ctypes.windll.psapi.GetPerformanceInfo(ctypes.byref(counters), counters.cb):
        raise ctypes.WinError()
    return dict(physical_MiB=counters.available * counters.pagesize / 2**20,
                free_commit_GiB=(counters.limit - counters.commit) * counters.pagesize / 2**30)


def has_reserve(values):
    return values["physical_MiB"] >= 7012 and values["free_commit_GiB"] >= 9.5


def write_json(path, data):
    temporary = path.with_suffix(".writing.json")
    temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2, allow_nan=False) + "\n",
                         encoding="utf-8")
    temporary.replace(path)


def supervise(args):
    initial = memory()
    if not has_reserve(initial):
        raise RuntimeError(f"Недостаточный запас памяти перед запуском: {initial}")
    if args.output.exists() or args.output.with_suffix(".npz").exists():
        raise FileExistsError(args.output)
    write_json(args.output, dict(records=[], status="starting", capacity_confirmed=False))
    environment = dict(os.environ, OPENBLAS_NUM_THREADS="1", OMP_NUM_THREADS="1",
                       PYTHONDONTWRITEBYTECODE="1")
    started = time.monotonic()
    process = subprocess.Popen([sys.executable, "-B", __file__, *sys.argv[1:], "--worker"],
                               env=environment, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                               creationflags=subprocess.CREATE_NO_WINDOW)
    reason = "worker_finished"
    minimum = initial.copy()
    while process.poll() is None:
        sample = memory()
        minimum = {key: min(minimum[key], sample[key]) for key in minimum}
        if not has_reserve(sample) or time.monotonic() - started >= 59.:
            reason = "memory_reserve" if not has_reserve(sample) else "process_deadline"
            process.kill()
            break
        time.sleep(.15)
    process.wait()
    data = json.loads(args.output.read_bytes())
    data["process"] = dict(exit_code=process.returncode, elapsed_s=time.monotonic()-started,
                           reason=reason, minimum_system_reserve=minimum, hard_limit_s=60)
    write_json(args.output, data)
    print(json.dumps({key: data.get(key) for key in ["status", "target_bracket", "process"]}))
    if process.returncode:
        raise SystemExit(1)


def worker(args):
    started = time.monotonic()
    deadline = started + 54.
    def stage(name):
        write_json(args.output, dict(records=[], status=name, seconds=time.monotonic()-started,
                                     capacity_confirmed=False))

    stage("importing")
    import numpy as np
    from scipy.optimize import root

    tools = ROOT / "tmp" / "material-consistency"
    create_context = run_path(str(tools / "Frozen-TestASDVariablePointContext.py"))["TestVariablePointContext"]
    jacobian = run_path(str(tools / "Native-TestASDForceContext.py"))["TestNativeJacobian"]
    native = args.case / "Native"
    operator_file = native / "SourceOperators.csv"
    snapshots = np.load(native / "PeakSnapshots.npz", allow_pickle=False)
    solutions = np.load(native / "Solutions.npz", allow_pickle=False)
    archived = json.loads((native / "Results.json").read_bytes())["records"]
    load = np.asarray(struct.unpack("<i6di", (args.case / "Input/CapacityLoad.bin").read_bytes())[1:7])
    prefix = snapshots["case01_prefix"].reshape(-1, 60)
    assert len(prefix) == 12 and all(row["strict_equilibrium"] for row in archived[:2])
    goal_row = snapshots["case03_projection"]
    goal = float(snapshots["case03_info"][8])
    assert not goal_row[56:].any() and snapshots["case03_info"][7] == 0.
    stage("creating_native_context")
    ctx = create_context(args.case, 289, operator_file)
    ctx.ops.logFile(os.devnull, "-noEcho")
    weights = ctx.weights / (3. * ctx.weights.sum())
    factors = np.sqrt(weights[:, None] * np.array([1., 1., 1., .5, .5, .5]))
    measure = (ctx.op[:, :, :, :56] * factors[None, :, :, None]).reshape(-1, 56)
    metric = measure.T @ measure
    ctx.TestForcePointCount = 289
    assert ctx.test_steel_contract["post_yield_tangent_MPa"] == 100.
    load_column = -(ctx.L @ load) * np.r_[np.ones(56), np.full(4, MODULUS)]
    scales = np.r_[1.e-3 / abs(ctx.op).max(axis=(0, 1, 2))[:56], np.ones(5)]
    report = dict(case=str(args.case), input_sha256={
        str(path.relative_to(args.case)): hashlib.sha256(path.read_bytes()).hexdigest()
        for path in [operator_file, native/"PeakSnapshots.npz", native/"Solutions.npz",
                     args.case/"Input/MaterialContract.json", args.case/"Input/SteelContract.json",
                     args.case/"Input/CapacityLoad.bin"]},
        original_target=goal, strict_tolerance_MPa=BOUND, initial_prefix=len(prefix),
        concrete_points=289, steel_points=20, stations=3, steel_Et_MPa=100,
        dense_boundary_verified=False, capacity_confirmed=False, records=[], target_bracket=None)
    states, records, accepted = {}, report["records"], []

    def save(status):
        report["status"] = status
        temporary = args.output.with_suffix(".writing.npz")
        np.savez_compressed(temporary, **states)
        temporary.replace(args.output.with_suffix(".npz"))
        write_json(args.output, report)

    def observe(state, projection, target):
        return ctx.EvaluateTest(state[:60], float(state[-1]), np.zeros(6), load, projection, target, 0.)

    def material_limits(state):
        strain = np.einsum("spcd,d->spc", ctx.op, state[:60])
        steel = np.einsum("spc,pc->sp", strain[:, 289:], ctx.axis[289:])
        usage = abs(steel) / np.where(ctx.long[None, :], np.where(steel >= 0., .025, .018), .02)
        compression = max(ctx.ops.NDTest("GetResponse", side*309+point+1, "equivalentTotalStrain")[1]
                          for side in range(3) for point in range(289))
        return float(usage.max()), float(compression / .0035)

    def record(state, response, origin, archived_limits=None, check_failed_material=False, **extra):
        weak, errors, actual, _ = response
        strict = bool(max(float(abs(weak).max()), float(max(errors))) <= BOUND)
        if archived_limits is not None:
            steel, compression = archived_limits
        elif strict or check_failed_material:
            steel, compression = material_limits(state)
        else:
            steel, compression = None, None
        admissible = bool(steel is not None and state[-1] > 0 and max(steel, compression) <= 1.)
        coord = float(goal_row @ state[:60])
        row = dict(origin=origin, lambda_value=float(state[-1]), original_coordinate=coord,
                   original_coordinate_gap=coord-goal, errors_MPa=errors.tolist(),
                   steel_utilization=steel, compression_utilization=compression,
                   strict_equilibrium=strict, material_admissible=admissible, **extra)
        records.append(row)
        ident = f"probe{len(records):02d}"
        states[ident+"_state"] = state.copy()
        states[ident+"_resultants"] = actual.copy()
        if origin.endswith("target"):
            row["actual_resultants_N_Nmm"] = actual.tolist()
            row["target_resultants_N_Nmm"] = (state[-1]*load).tolist()
        return strict and admissible

    def check_time():
        if time.monotonic() >= deadline:
            raise TimeoutError

    def solve(seed, projection, target, max_calls=56):
        last, cache, calls = None, None, 0

        def residual(q):
            nonlocal last, cache, calls
            check_time()
            last = q.copy()
            cache = observe(q * scales, projection, target)
            calls += 1
            return cache[0]

        def tangent(q):
            if last is None or not np.array_equal(last, q):
                residual(q)
            matrix = np.zeros((61, 61))
            matrix[:60, :60] = jacobian(ctx, (q * scales)[:60])
            matrix[:60, -1] = load_column
            matrix[-1, :56] = MODULUS * projection[:56]
            return matrix * scales[None, :]

        answer = root(residual, seed / scales, jac=tangent, method="hybr",
                      options=dict(xtol=1.e-10, maxfev=max_calls, factor=.1))
        residual(answer.x)
        return answer.x * scales, cache, calls

    try:
        for index, field in enumerate(prefix):
            check_time()
            stage(f"restoring_field_{index+1}")
            ctx.ResponseTest(field, True)
        for index in (1, 2):
            name, key = f"point{index:02d}", f"case{index:02d}"
            state = np.r_[solutions[name+"_field"], solutions[name+"_lambda"]]
            response = observe(state, snapshots[key+"_projection"], float(snapshots[key+"_info"][8]))
            source = archived[index-1]
            np.testing.assert_allclose(response[1], source["errors_MPa"], rtol=0., atol=1.e-10)
            limits = (source["maximum_steel_utilization"], source["maximum_compression_utilization"])
            if not record(state, response, "restored", limits, material_limits_source="1934 native record"):
                raise ValueError(f"Не воспроизведено равновесие {index}")
            ctx.ResponseTest(state[:60], True)
            accepted.append(state)
            save("replaying")
        if args.fixed_prefix_seed is not None:
            seed_source = json.loads(args.fixed_prefix_seed.read_bytes())
            assert seed_source["input_sha256"] == report["input_sha256"]
            last_row = seed_source["records"][-1]
            assert last_row["origin"] == "original_target" and last_row["accepted"]
            with np.load(args.fixed_prefix_seed.with_suffix(".npz"), allow_pickle=False) as history:
                seed = history[f"probe{len(seed_source['records']):02d}_state"]
            assert len(accepted) == 2 and len(prefix) == 12
            report["fixed_history_length"] = len(prefix)+len(accepted)
            report["seed_source_sha256"] = hashlib.sha256(args.fixed_prefix_seed.read_bytes()).hexdigest()
            report["seed_lambda"] = float(seed[-1])
            report["seed_errors_on_original_history_MPa"] = observe(seed, goal_row, goal)[1].tolist()
            save("fixed_prefix_solving")
            candidate, response, calls = solve(seed, goal_row, goal, max_calls=240)
            valid = record(candidate, response, "fixed_prefix_target", check_failed_material=True, calls=calls)
            records[-1]["accepted"] = valid
            return save("strict_original_prefix_target" if valid else "original_prefix_target_unresolved")
        if args.resume is not None:
            prior = json.loads(args.resume.read_bytes())
            assert prior["input_sha256"] == report["input_sha256"] and prior["original_target"] == goal
            report["resume_sha256"] = hashlib.sha256(args.resume.read_bytes()).hexdigest()
            with np.load(args.resume.with_suffix(".npz"), allow_pickle=False) as history:
                for index, row in enumerate(prior["records"]):
                    if row["origin"] != "spatial" or not row["accepted"]:
                        continue
                    key = f"probe{index+1:02d}"
                    state, projection = history[key+"_state"], history[key+"_control"]
                    previous = accepted[-1]
                    if args.locate and row["original_coordinate_gap"] >= 0.:
                        left_coordinate = float(goal_row @ previous[:60])
                        right_coordinate = float(goal_row @ state[:60])
                        assert left_coordinate < goal <= right_coordinate
                        weight = (goal-left_coordinate)/(right_coordinate-left_coordinate)
                        seed = previous + weight*(state-previous)
                        candidate, response, calls = solve(seed, goal_row, goal)
                        valid = record(candidate, response, "original_target", calls=calls)
                        distance = float(np.linalg.norm(measure @ (state[:56]-previous[:56])))
                        left_distance = float(np.linalg.norm(measure @ (candidate[:56]-previous[:56])))
                        right_distance = float(np.linalg.norm(measure @ (candidate[:56]-state[:56])))
                        local = max(left_distance, right_distance) <= distance
                        records[-1].update(accepted=bool(valid and local),
                                           distance_to_left=left_distance, distance_to_right=right_distance,
                                           bracket_tensor_distance=distance)
                        report["target_bracket"] = prior["target_bracket"]
                        if valid and local:
                            return save("strict_equilibrium_at_original_target")
                        return save("original_target_unresolved")
                    target = float(projection @ previous[:60] + row["requested_advance"])
                    response = observe(state, projection, target)
                    np.testing.assert_allclose(response[1], row["errors_MPa"], atol=1.e-9, rtol=0.)
                    np.testing.assert_allclose(response[2], history[key+"_resultants"], atol=1.e-6, rtol=1.e-14)
                    assert row["material_admissible"] and row["strict_equilibrium"] and max(response[1]) <= BOUND
                    records.append(dict(row, replay_verified=True))
                    ident = f"probe{len(records):02d}"
                    states[ident+"_state"] = state
                    states[ident+"_resultants"] = response[2]
                    states[ident+"_control"] = projection
                    ctx.ResponseTest(state[:60], True)
                    accepted.append(state)
                    save("restoring_accepted_spatial_steps")
        if args.locate:
            raise ValueError("Для локализации требуется сохранённая скобка исходной цели")
        fraction = 1.
        for attempt in range(1, 9):
            check_time()
            previous, current = accepted[-2:]
            movement = current[:56] - previous[:56]
            spacing = float(np.sqrt(movement @ metric @ movement))
            if spacing <= 0.:
                raise ValueError("Нулевая длина секущей")
            projection = np.r_[metric @ movement / spacing, np.zeros(4)]
            increment = fraction * spacing
            target = float(projection @ current[:60] + increment)
            state, response, calls = solve(current+fraction*(current-previous), projection, target)
            advance = float(projection @ (state[:60]-current[:60]))
            distance = np.linalg.norm(measure @ (state[:56]-current[:56]))
            valid = record(state, response, "spatial", attempt=attempt, calls=calls,
                           oriented_advance=advance, tensor_distance=float(distance),
                           requested_advance=increment, previous_secant_multiplier=fraction)
            local = 0 < advance and distance <= 3 * increment
            records[-1]["accepted"] = bool(valid and local)
            states[f"probe{len(records):02d}_control"] = projection
            if not valid or not local:
                save("shortening")
                if fraction <= .25:
                    return save("no_strict_local_step")
                fraction *= .5
                continue
            old_coordinate = float(goal_row @ current[:60])
            coordinate = float(goal_row @ state[:60])
            ctx.ResponseTest(state[:60], True)
            accepted.append(state)
            if (old_coordinate-goal)*(coordinate-goal) <= 0.:
                report["target_bracket"] = dict(coordinates=[old_coordinate, coordinate],
                                                lambdas=[float(current[-1]), float(state[-1])])
                return save("target_bracketed_by_accepted_equilibria")
            if len(accepted) >= 5:
                last_coordinates = [float(goal_row @ item[:60]) for item in accepted[-3:]]
                if last_coordinates[0] < last_coordinates[1] and last_coordinates[2] < last_coordinates[1]:
                    return save("original_coordinate_turned_before_target")
            save("continuing")
            fraction = 1.
        save("attempt_limit")
    except TimeoutError:
        save("time_budget")
    finally:
        ctx.CloseTest()
        snapshots.close()
        solutions.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--resume", type=Path, help="Сохранённый отчёт с принятыми пространственными шагами")
    parser.add_argument("--locate", action="store_true", help="Решить исходную координату из левого состояния скобки")
    parser.add_argument("--fixed-prefix-seed", type=Path, help="Сохранённое решение для старта Ньютона только из префикса 12+2")
    parser.add_argument("--worker", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args()
    args.output = args.output.resolve()
    if args.output.parent != REPORTS or args.output.suffix != ".json":
        parser.error("Результат должен находиться в docs/reports и иметь расширение .json")
    if args.fixed_prefix_seed and (args.resume or args.locate):
        parser.error("Контроль из 12+2 принимает только исходное приближение")
    if args.worker:
        try:
            worker(args)
        except Exception as exc:
            data = json.loads(args.output.read_bytes())
            data.update(status="worker_error", error=repr(exc))
            write_json(args.output, data)
            raise
    else:
        supervise(args)
