"""ДЛЯ ТЕСТОВ. Влияние дробления приращения и повторного commit на пластическую модель ASD."""

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import ctypes
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import struct
import subprocess
import sys
from time import perf_counter
import traceback


def TestFreeMemory():
    """Проверяет доступную RAM и общий остаток commit с резервом второго небольшого процесса."""
    sizes = ("CommitTotal", "CommitLimit", "CommitPeak", "PhysicalTotal", "PhysicalAvailable",
             "SystemCache", "KernelTotal", "KernelPaged", "KernelNonpaged", "PageSize")
    class TestPerformance(ctypes.Structure):
        _fields_ = ([("cb", ctypes.c_ulong)] + [(s, ctypes.c_size_t) for s in sizes]
                    + [(s, ctypes.c_ulong) for s in ("HandleCount", "ProcessCount", "ThreadCount")])
    memory = TestPerformance()
    memory.cb = ctypes.sizeof(memory)
    if not ctypes.windll.psapi.GetPerformanceInfo(ctypes.byref(memory), memory.cb):
        raise OSError("Не удалось получить общие показатели памяти")
    ram = memory.PhysicalAvailable * memory.PageSize
    headroom = (memory.CommitLimit - memory.CommitTotal) * memory.PageSize
    if ram < 7012 * 1024**2 or headroom < 9.5 * 1024**3:
        raise MemoryError("Недостаточно памяти с учётом второго проверочного процесса")
    return dict(physical_available_bytes=ram, commit_available_bytes=headroom)


def TestMaterialPoint(contract, strain):
    """Изолирует один материальный узел при неизменных собственных направлениях со штатными таблицами ASD."""
    import numpy as np
    import openseespy.opensees as ops
    assert ops.version() == "3.8.0"
    args = [contract["concrete_E_MPa"], contract["poisson"]]
    for branch, nodes in contract["uniaxial_tables"].items():
        for column, quantity in enumerate(("e", "s", "d")):
            args.extend(["-" + branch + quantity, *(node[column] for node in nodes)])
    ops.wipe()
    try:
        ops.model("basic", "-ndm", 3, "-ndf", 3)
        ops.nDMaterial("ASDConcrete3D", 1, *args, "-tangent")
        def TestRead():
            ops.NDTest("SetStrain", 1, *strain)
            stress = np.asarray(ops.NDTest("GetStress", 1))
            measures = np.asarray(ops.NDTest("GetResponse", 1, "equivalentTotalStrain"))
            return np.r_[stress, measures]
        initial = TestRead()
        assert np.array_equal(initial, TestRead())
        records = [initial.tolist()]
        for _ in range(3):
            ops.NDTest("CommitState", 1)
            records.append(TestRead().tolist())
    finally:
        ops.wipe()
    return dict(strain=strain, repeated_trial_exact=True, records=records,
                columns=["sigma_xx", "sigma_yy", "sigma_zz", "tau_xy", "tau_yz", "tau_xz", "Xt", "Xc"])


def TestReadSection(context, field, factor, load, control, target):
    """Восстанавливает все уравнения сечения, независимые шесть усилий и обе меры бетона."""
    import numpy as np
    from itertools import product
    residual, errors, forces, net = context.EvaluateTest(field, factor, np.zeros(6), load, control, target, 0.)
    concrete_count = len(context.coords) - len(context.long)
    measures = np.asarray([context.ops.NDTest("GetResponse", s * len(context.coords) + p + 1,
                                              "equivalentTotalStrain")
                           for s, p in product(range(3), range(concrete_count))]).reshape((3, concrete_count, 2))
    for a in (residual, errors, forces, net, measures):
        assert np.isfinite(a).all()
    return residual, errors, forces, net, measures


def TestChanges(before, after, scales):
    """Различает локальное изменение, влияние на слабые уравнения и по отдельности на шесть усилий."""
    import numpy as np
    dr = after[0] - before[0]
    df = after[2] - before[2]
    ds = abs(after[3] - before[3])
    dq = abs(after[4] - before[4])
    pos = np.unravel_index(ds.argmax(), ds.shape)
    return dict(max_weak_change_MPa=float(max(abs(dr[:56]))),
                max_gauge_change_MPa=float(max(abs(dr[56:60]))), control_change_MPa=float(dr[60]),
                force_changes_kN_kNm=(df / np.array([1.e3, 1.e6, 1.e6, 1.e6, 1.e3, 1.e3])).tolist(),
                max_force_change_scaled_MPa=float(max(abs(df / scales))),
                max_point_net_stress_change_MPa=float(ds[pos]),
                max_point_station=int(pos[0]) - 1, max_point_index_1based=int(pos[1]) + 1,
                max_point_component=("xx", "yy", "zz", "xy", "xz", "yz")[pos[2]],
                max_concrete_Xt_change=float(dq[:, :, 0].max()), max_concrete_Xc_change=float(dq[:, :, 1].max()),
                resulting_four_errors_MPa=after[1].tolist())


def TestSnapshot(case, bundle, strict, label, load, constructor, mode, count, destination):
    """Воспроизводит один путь целиком и возвращает шесть усилий и обе меры во всех бетонных точках."""
    import numpy as np
    key = "case03" if label == "captured_third" else "case02"
    info, control = bundle[key + "_info"], bundle[key + "_projection"]
    if label == "captured_third":
        prefix = bundle[key + "_prefix"].reshape((-1, 60))
        field, factor = bundle[key + "_field"], float(info[3])
    else:
        prefix = np.vstack((bundle["case01_prefix"].reshape((-1, 60)), strict["point01_field"]))
        field, factor = strict["point02_field"], float(strict["point02_lambda"][0])
    assert len(prefix) == int(info[14]) and info[7] == 0.
    def TestContext():
        ctx = constructor(case, 289, case / "Native/SourceOperators.csv")
        for state in prefix:
            ctx.ResponseTest(state, True)
        return ctx
    def TestRead(ctx):
        return TestReadSection(ctx, field, factor, load, control, info[8])
    ctx = TestContext()
    try:
        if mode == "zero":
            for _ in range(count):
                ctx.ResponseTest(field, True)
        elif mode == "split":
            for step in range(1, count):
                ctx.ResponseTest(prefix[-1] + (step / count) * (field - prefix[-1]), True)
        else:
            assert mode == "direct" and count == 0
        response = TestRead(ctx)
        if mode == "direct":
            repeated = TestRead(ctx)
            assert all(np.array_equal(a, b) for a, b in zip(response, repeated))
            if label == "strict_second":
                assert max(response[1]) <= 1.e-6
        np.savez_compressed(destination, residual=response[0], errors=response[1], forces=response[2],
                            stress=response[3], coordinates=response[4], scales=ctx.force_scales,
                            prefix_size=len(prefix), original_factor=factor, ordinary_bound=info[4])
    finally:
        ctx.CloseTest()


def TestWrite(path, result):
    """Сохраняет уже измеренную часть опыта до следующего этапа."""
    tmp = path.with_suffix(".writing.json")
    tmp.write_text(json.dumps(result, indent=2, allow_nan=False, ensure_ascii=False) + "\n", encoding="utf-8")
    tmp.replace(path)


def TestInputs(case):
    """Проверяет входные файлы и последовательность принятых точек эталонной серии."""
    import numpy as np
    proof = json.loads((case / "Preparation.json").read_bytes())
    for name in ("Native/PeakSnapshots.npz", "Input/MaterialContract.json", "Input/SteelContract.json",
                 "Input/CapacityLoad.bin", "Native/SourceOperators.csv"):
        assert hashlib.sha256((case / name).read_bytes()).hexdigest().upper() == proof["inputs"][name.replace("/", "\\")]
    strict_info = json.loads((case / "Native/Results.json").read_bytes())
    assert [r["strict_equilibrium"] for r in strict_info["records"]] == [True, True, False]
    binary_load = struct.unpack("<i6di", (case / "Input/CapacityLoad.bin").read_bytes())
    load = np.asarray(binary_load[1:7])
    material = json.loads((case / "Input/MaterialContract.json").read_bytes())
    return proof, load, material


def TestWorker(args):
    """Ограничивает накопление служебного потока XML одним путём в одном процессе OpenSees."""
    import numpy as np
    _, load, _ = TestInputs(args.case)
    make = run_path(str(args.helpers / "Frozen-TestASDVariablePointContext.py"))["TestVariablePointContext"]
    with np.load(args.case / "Native/PeakSnapshots.npz") as bundle, np.load(args.case / "Native/Solutions.npz") as strict:
        TestSnapshot(args.case, bundle, strict, args.label, load, make, args.mode, args.count, args.output)


def TestRunWorker(args, folder, label, mode, count):
    """Ставит собственному процессу предел 60 секунд и сохраняет причины завершения и хеш снимка."""
    memory = TestFreeMemory()
    output = folder / f"{label}_{mode}_{count}.npz"
    started = perf_counter()
    command = [sys.executable, "-B", str(Path(__file__).resolve()), "--worker", "--case", str(args.case.resolve()),
               "--helpers", str(args.helpers.resolve()), "--output", str(output),
               "--mode", mode, "--count", str(count), "--label", label]
    with subprocess.Popen(command, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)) as worker:
        try:
            code = worker.wait(timeout=60)
        except subprocess.TimeoutExpired:
            worker.kill()
            worker.wait()
            code = -1
    return dict(label=label, mode=mode, count=count, seconds=perf_counter() - started, worker_pid=worker.pid,
                exit_code=code, maximum_seconds=60, memory_before=memory, path=output.name,
                sha256=hashlib.sha256(output.read_bytes()).hexdigest() if code == 0 else None)


def TestCollect(folder, label, receipts):
    """Вычисляет изменения только для проверенных снимков одного префикса и одинакового конечного поля."""
    import numpy as np
    def TestRead(receipt):
        path = folder / receipt["path"]
        assert receipt["sha256"] == hashlib.sha256(path.read_bytes()).hexdigest()
        with np.load(path) as a:
            arrays = tuple(a[s] for s in ("residual", "errors", "forces", "stress", "coordinates"))
            return arrays, a["scales"], (int(a["prefix_size"]), float(a["original_factor"]), float(a["ordinary_bound"]))
    data = {(r["mode"], r["count"]): TestRead(r) for r in receipts if r["label"] == label}
    before, scales, info = data["direct", 0]
    zeros, partitions = [], []
    for (mode, count), (after, other_scales, other_info) in sorted(data.items()):
        assert np.array_equal(scales, other_scales) and info == other_info
        if mode == "direct":
            continue
        changes = TestChanges(before, after, scales)
        changes["count"] = count
        (zeros if mode == "zero" else partitions).append(changes)
    return dict(case=label, prefix_length=info[0], original_factor=info[1], original_errors_MPa=before[1].tolist(),
                ordinary_MPa_bound_at_recorded_VBA_shoulder=info[2], repeated_trial_exact=True,
                original_resultants_kN_kNm=(before[2] / np.array([1.e3, 1.e6, 1.e6, 1.e6, 1.e3, 1.e3])).tolist(),
                unchanged_field_commits=zeros, straight_field_subdivision=partitions)


def TestMain():
    """Ограничивает отдельный процесс, пишет только маленький отчёт в рабочую папку."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", type=Path, required=True)
    parser.add_argument("--helpers", type=Path, default=Path("tmp/material-consistency"))
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--worker", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--label", choices=["strict_second", "captured_third"], help=argparse.SUPPRESS)
    parser.add_argument("--mode", choices=["direct", "zero", "split"], help=argparse.SUPPRESS)
    parser.add_argument("--count", type=int, help=argparse.SUPPRESS)
    args = parser.parse_args()
    output = args.output.resolve()
    if args.worker:
        try:
            TestWorker(args)
        except Exception:
            output.with_suffix(".error.txt").write_text(traceback.format_exc(), encoding="utf-8")
            raise
        return
    if output.exists():
        raise FileExistsError(output)
    started = perf_counter()
    proof, _, contract = TestInputs(args.case)
    folder = Path("tmp/material-consistency") / (output.stem + "_snapshots")
    folder = folder.resolve()
    folder.mkdir()
    points = {name: TestMaterialPoint(contract, strain) for name, strain in (
        ("elastic", [2.e-6, 4.e-7, -3.6e-6, 0., 0., 0.]), ("mixed", [2.e-4, 4.e-5, -3.6e-4, 0., 0., 0.]))}
    result = dict(primary_model="ASDConcrete3D OpenSees 3.8.0", monotone_working_steel_tangent_MPa=100,
                  source_input_sha256=proof["inputs"], point_tests=points, workers=[], section_tests=[],
                  component_order=["N", "Mx", "My", "T", "Qx", "Qy"], concrete_points=289, steel_points=20,
                  intermediate_fields="Prescribed kinematics along the chord. Intermediate equilibrium was not imposed.",
                  capacity_confirmed=False, status="running")
    TestWrite(output, result)
    labels = ("strict_second", "captured_third")
    tasks = [(label, mode, count) for label in labels for mode, counts in (("direct", [0]), ("zero", [1, 2, 3]),
             ("split", [2, 4, 8])) for count in counts]
    with ThreadPoolExecutor(max_workers=2) as pool:
        jobs = [pool.submit(TestRunWorker, args, folder, *item) for item in tasks]
        for job in as_completed(jobs):
            receipt = job.result()
            result["workers"].append(receipt)
            TestWrite(output, result)
    assert all(r["exit_code"] == 0 for r in result["workers"]), "Есть незавершённые снимки"
    result["workers"].sort(key=lambda r: (r["label"], r["mode"], r["count"]))
    result["section_tests"] = [TestCollect(folder, label, result["workers"]) for label in labels]
    result.update(status="completed", seconds=perf_counter() - started)
    TestWrite(output, result)
    for row in result["section_tests"]:
        print(row["case"], row["unchanged_field_commits"][0]["max_weak_change_MPa"],
              row["straight_field_subdivision"][0]["max_weak_change_MPa"])


if __name__ == "__main__":
    TestMain()
