"""ДЛЯ ТЕСТОВ. Продолжение секционного равновесия при фиксированной истории материала."""
import argparse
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
COMMON = run_path(str(Path(__file__).with_name("Test-CoupledSpatialContinuation.py")))
BOUND = 1.e-6
E = 30000.


def monitor(args):
    source = COMMON["memory"]()
    if not COMMON["has_reserve"](source):
        raise RuntimeError(f"Недостаточный запас памяти: {source}")
    if args.output.exists() or args.output.with_suffix(".npz").exists():
        raise FileExistsError(args.output)
    COMMON["write_json"](args.output, dict(status="starting", records=[]))
    clock = time.monotonic()
    env = dict(os.environ, OPENBLAS_NUM_THREADS="1", OMP_NUM_THREADS="1", PYTHONDONTWRITEBYTECODE="1")
    p = subprocess.Popen([sys.executable, "-B", __file__, *sys.argv[1:], "--worker"],
                         env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                         creationflags=subprocess.CREATE_NO_WINDOW)
    reason = "completed_worker"
    while p.poll() is None:
        sample = COMMON["memory"]()
        source = {key: min(value, sample[key]) for key, value in source.items()}
        if not COMMON["has_reserve"](sample) or time.monotonic()-clock >= 59.:
            p.kill()
            reason = "memory_reserve" if not COMMON["has_reserve"](sample) else "process_deadline"
            break
        time.sleep(.15)
    p.wait()
    data = json.loads(args.output.read_bytes())
    data["process"] = dict(elapsed_s=time.monotonic()-clock, reason=reason, exit_code=p.returncode,
                           minimum_system_reserve=source, hard_limit_s=60)
    COMMON["write_json"](args.output, data)
    print(data["status"], reason, len(data["records"]))
    if p.returncode:
        raise SystemExit(1)


def run(args):
    end = time.monotonic() + 53.
    import numpy as np
    from scipy.optimize import root

    tools = ROOT / "tmp" / "material-consistency"
    make = run_path(str(tools/"Frozen-TestASDVariablePointContext.py"))["TestVariablePointContext"]
    jac = run_path(str(tools/"Native-TestASDForceContext.py"))["TestNativeJacobian"]
    source = args.case/"Native"
    ops_file = source/"SourceOperators.csv"
    load = np.asarray(struct.unpack("<i6di", (args.case/"Input/CapacityLoad.bin").read_bytes())[1:7])
    with np.load(source/"PeakSnapshots.npz", allow_pickle=False) as data:
        prefix = data["case01_prefix"].reshape(-1, 60)
        p1, p2, goal_row = [data[f"case{i:02d}_projection"] for i in [1, 2, 3]]
        first_u, second_u, goal = [float(data[f"case{i:02d}_info"][8]) for i in [1, 2, 3]]
        assert all(data[f"case{i:02d}_info"][7] == 0. for i in [1, 2, 3])
    with np.load(source/"Solutions.npz", allow_pickle=False) as data:
        a, b = [np.r_[data[f"point{i:02d}_field"], data[f"point{i:02d}_lambda"]] for i in (1, 2)]
    assert len(prefix) == 12 and not goal_row[56:].any() and np.array_equal(p2, goal_row)
    ctx = make(args.case, 289, ops_file)
    ctx.TestForcePointCount = 289
    ctx.ops.logFile(os.devnull, "-noEcho")
    assert ctx.test_steel_contract["post_yield_tangent_MPa"] == 100.
    weights = ctx.weights/(3.*ctx.weights.sum())
    w = np.sqrt(weights[:, None]*np.array([1., 1., 1., .5, .5, .5]))
    measure = (ctx.op[:, :, :, :56]*w[None, :, :, None]).reshape(-1, 56)
    gram = measure.T @ measure
    scales = np.r_[1.e-3/abs(ctx.op).max(axis=(0, 1, 2))[:56], np.ones(5)]
    load_column = -(ctx.L @ load)*np.r_[np.ones(56), np.full(4, E)]
    zero = np.zeros(6)
    report = dict(records=[], status="restoring", method="fixed_material_history", commits_after_prefix14=0,
                  initial_history_length=14, strict_MPa=BOUND, goal=goal, fraction=args.fraction,
                  target_case="case03", dense_boundary_verified=False, capacity_confirmed=False,
                  input_sha256={k: hashlib.sha256(path.read_bytes()).hexdigest() for k, path in
                  [("operators",ops_file),("snapshots",source/"PeakSnapshots.npz"),("strict12",source/"Solutions.npz"),
                   ("concrete",args.case/"Input/MaterialContract.json"),("steel",args.case/"Input/SteelContract.json"),
                   ("load",args.case/"Input/CapacityLoad.bin")]})
    states = {}
    material_scans = 0

    def save(status):
        report["status"] = status
        temporary = args.output.with_suffix(".writing.npz")
        np.savez_compressed(temporary, **states)
        temporary.replace(args.output.with_suffix(".npz"))
        COMMON["write_json"](args.output, report)

    def evaluate(state, row, target):
        return ctx.EvaluateTest(state[:60], float(state[-1]), zero, load, row, target, 0.)

    def length(move):
        return float(np.linalg.norm(measure @ move[:56]))

    def project(move):
        return np.r_[gram @ move[:56]/length(move), np.zeros(4)]

    def solve(seed, row, target):
        x_last = response = None
        calls = 0

        def residual(q):
            nonlocal x_last, response, calls
            if time.monotonic() >= end:
                raise TimeoutError
            response = evaluate(q*scales, row, target)
            calls += 1
            x_last = q.copy()
            return response[0]

        def tangent(q):
            if x_last is None or not np.array_equal(x_last, q):
                residual(q)
            matrix = np.zeros((61, 61))
            matrix[:60, :60] = jac(ctx, (q*scales)[:60])
            matrix[:60, -1] = load_column
            matrix[-1, :56] = E*row[:56]
            return matrix*scales

        sol = root(residual, seed/scales, jac=tangent, method="hybr",
                   options=dict(xtol=1.e-10, maxfev=100, factor=.1))
        residual(sol.x)
        return sol.x*scales, response, calls

    def store(kind, state, response, calls, geometrically_valid, **extra):
        nonlocal material_scans
        residual, errors, actual, _ = response
        strict = bool(max(max(errors), max(abs(residual))) <= BOUND)
        acceptable = False
        steel = concrete = None
        if strict and geometrically_valid:
            material_scans += 1
            strain = np.einsum("spcd,d->spc", ctx.op, state[:60])
            eps = np.einsum("spc,pc->sp", strain[:,289:], ctx.axis[289:])
            steel = float((abs(eps)/np.where(ctx.long[None,:],np.where(eps>=0.,.025,.018),.02)).max())
            concrete = max(ctx.ops.NDTest("GetResponse",side*309+point+1,"equivalentTotalStrain")[1]
                           for side in range(3) for point in range(289))/.0035
            acceptable = state[-1] > 0 and max(steel, concrete) <= 1.
        original_u = float(goal_row @ state[:60])
        report["records"].append(dict(kind=kind, calls=calls, lambda_value=float(state[-1]),
             original_coordinate=original_u, goal_gap=original_u-goal, errors_MPa=errors.tolist(),
             strict=bool(strict), numerical_guide_accepted=bool(acceptable), steel_utilization=steel,
             compression_utilization=concrete, local_geometry=bool(geometrically_valid), **extra))
        key = f"probe{len(report['records']):03d}"
        states[key+"_state"], states[key+"_resultants"] = state, actual
        save(kind)
        return acceptable

    def finish_segment(left, right, incoming):
        direction = right-left
        distance = length(direction)
        ratio = (goal-goal_row @ left[:60]) / (goal_row @ direction[:60])
        candidate, response, calls = solve(left+ratio*direction, goal_row, goal)
        left_dist, right_dist = length(candidate-left), length(candidate-right)
        direct = float(project(direction) @ (candidate-left)[:60])
        physical_advance = float(project(incoming) @ (candidate-b)[:60])
        accepted = store("exact_target", candidate, response, calls,
                         0. < direct <= distance and max(left_dist, right_dist) <= distance and physical_advance>0.,
                         advance_in_bracket=direct, left_distance=left_dist, right_distance=right_dist,
                         bracket_length=distance, incoming_advance_from_committed=physical_advance,
                         tensor_length_from_committed=length(candidate-b), actual_resultants=response[2].tolist(),
                         target_resultants=(candidate[-1]*load).tolist())
        save("strict_target_from_fixed_history" if accepted else "target_unresolved")

    try:
        for field in prefix:
            ctx.ResponseTest(field, True)
        for field, row, control in [(a, p1, first_u), (b, p2, second_u)]:
            response = evaluate(field, row, control)
            assert max(response[1]) <= BOUND
            ctx.ResponseTest(field[:60], True)
        incoming = b-a
        nominal = length(incoming)
        report["incoming_tensor_length"] = nominal
        before = evaluate(b, p2, second_u)
        report["postcommit_at_same_field_errors_MPa"] = before[1].tolist()
        report["postcommit_at_same_field_resultants"] = before[2].tolist()
        save("rebalancing_anchor")
        if args.resume:
            history = json.loads(args.resume.read_bytes())
            assert history["input_sha256"] == report["input_sha256"] and history["fraction"] == args.fraction
            guides = []
            with np.load(args.resume.with_suffix(".npz"), allow_pickle=False) as pack:
                for i, row in enumerate(history["records"], 1):
                    key = f"probe{i:03d}"
                    state = pack[key+"_state"]
                    states[key+"_state"] = state
                    states[key+"_resultants"] = pack[key+"_resultants"]
                    if row["numerical_guide_accepted"]:
                        check = evaluate(state, goal_row, float(goal_row @ state[:60]))
                        np.testing.assert_allclose(check[2], states[key+"_resultants"], atol=1.e-6, rtol=1.e-13)
                        assert max(check[1]) <= BOUND
                        guides.append(state)
            report["records"] = history["records"]
            report["parent_sha256"] = hashlib.sha256(args.resume.read_bytes()).hexdigest()
            assert guides
            for left, right in zip(guides, guides[1:]):
                if (goal_row @ left[:60]-goal)*(goal_row @ right[:60]-goal) <= 0.:
                    return finish_segment(left, right, incoming)
        else:
            anchor, response, calls = solve(b, p2, second_u)
            move = anchor-b
            anchor_length = length(move)
            if not store("anchor", anchor, response, calls, anchor_length <= 3.*nominal,
                         correction_length=anchor_length, ratio_to_incoming=anchor_length/nominal,
                         signed_correction=float(project(incoming) @ move[:60])):
                return save("anchor_unresolved")
            guides = [anchor]
        step = args.fraction*nominal
        for attempt in range(18):
            if material_scans >= 2:
                return save("verified_guide_checkpoint")
            current = guides[-1]
            reference = guides[-1]-guides[-2] if len(guides) > 1 else incoming
            projection = project(reference)
            coordinate = float(projection @ current[:60] + step)
            seed = current + reference*(step/length(reference))
            state, response, calls = solve(seed, projection, coordinate)
            move = state-current
            distance = length(move)
            signed = float(projection @ move[:60])
            local = 0. < signed and distance <= 3.*step
            accepted = store("spatial", state, response, calls, local,
                             signed_tensor_advance=signed, tensor_distance=distance,
                             requested_advance=step, turn_cosine=signed/distance if distance else None)
            if not accepted:
                step *= .5
                if step < nominal/64.:
                    return save("no_local_oriented_step")
                continue
            left_u, right_u = float(goal_row @ current[:60]), float(goal_row @ state[:60])
            if (left_u-goal)*(right_u-goal) <= 0.:
                return finish_segment(current, state, incoming)
            guides.append(state)
            step = min(1.35*step, args.fraction*nominal)
        save("attempt_limit")
    except TimeoutError:
        save("time_budget")
    finally:
        ctx.CloseTest()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--fraction", type=float, default=.65)
    parser.add_argument("--resume", type=Path)
    parser.add_argument("--worker", action="store_true", help=argparse.SUPPRESS)
    opts = parser.parse_args()
    opts.output = opts.output.resolve()
    if opts.output.parent != REPORTS or opts.output.suffix != ".json" or not 0 < opts.fraction <= 1.:
        parser.error("Требуются файл .json в docs/reports и шаг (0,1] от входящей секущей")
    if opts.worker:
        try:
            run(opts)
        except Exception as exc:
            data = json.loads(opts.output.read_bytes())
            data.update(status="worker_error", error=repr(exc))
            COMMON["write_json"](opts.output, data)
            raise
    else:
        monitor(opts)
