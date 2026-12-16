"""ДЛЯ ТЕСТОВ. Продолжение против направления разгрузки по известному префиксу, без знания будущего пика."""
import argparse
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
BRIDGE = run_path(str(HERE / "Test-CoupledASDUnloadingBridge.py"))
AUDIT = BRIDGE["AUDIT"]
DIRECTORY = BRIDGE["DIRECTORY"]
MIRROR = DIRECTORY / "CoupledASDFastMirrorPair_20261216.zip"
CASES = (("DeferredPairFast60", 49), ("StepPair16Fast60", 52), ("StepPair16Fast62", 38))


def TestVBA(mirror, old, direct):
    """Сравнивает принятые состояния, включая правое плечо и выведенный префикс до максимума."""
    for mask in (32, 62):
        for index in (1, 2, 3):
            current = AUDIT["TestRead"](mirror, f"MirrorPairFast{mask}", index)
            previous = AUDIT["TestRead"](old, f"DeferredPairFast{mask}", index)
            assert all(a.tobytes() == b.tobytes() for a, b in zip(current, previous))
    for mask, label, index, anchor in ((60, "DeferredPairFast60", 1, 49), (62, "StepPair16Fast62", 2, 38)):
        name = f"MirrorFineFast{mask}"
        fields, trace = AUDIT["TestRead"](mirror, name, index)
        rejected, original = AUDIT["TestRead"](old if mask == 60 else direct, label, 2)
        assert np.array_equal(fields[:anchor], rejected[:anchor]) and np.array_equal(trace[:anchor], original[:anchor])
        assert original[anchor, 1] < original[anchor - 1, 1] < trace[anchor, 1] < trace[-1, 1]
        proof = json.loads(mirror.read(name + "/NativeProof.json"))
        assert proof["status"] == "TimeOut" and not proof["capacity_confirmed"]
        assert proof["unresolved_output"]["ultimate_and_state_outputs_empty"]
        entries = [s.split() for s in mirror.read(name + "/TestSteps.tsv").decode("ascii").splitlines()]
        assert any(s[0] == "R" and int(s[2]) == anchor and abs(float(s[7]) - original[anchor, 1]) < 1.e-10
                   for s in entries)
        if mask == 60:
            pair, loads = AUDIT["TestRead"](mirror, "MirrorPairFast60", 2)
            assert len(pair) < len(fields) and np.array_equal(pair, fields[:len(pair)])
            assert np.array_equal(loads, trace[:len(pair)])


def TestSolve(model, metric, anchor):
    """Сохраняет одну ориентацию при всех последующих шагах, заново решает поле и множитель."""
    from scipy.optimize import root
    model.TestReset(anchor)
    x = model.fields[anchor - 1].copy()
    y = model.trace[anchor - 1, 1]
    opposite = x - model.fields[anchor]
    load_change = y - model.trace[anchor, 1]
    length = np.linalg.norm(metric @ opposite)
    axis = opposite / length
    row = (metric @ axis) @ metric
    step = length * .5
    points = []
    # Экспериментальная сетка шагов одинакова для всех трёх траекторий.
    for _ in range(60):
        def equations(v):
            trial = x + v[:60] * model.scale[:60]
            residual = model.TestEvaluate(trial, y + v[-1])[0]
            return np.r_[residual, 30000. * (row @ (trial - x) - step)]
        seed = np.r_[step * axis / model.scale[:60], load_change * step / length]
        result = root(equations, seed, method="hybr", options={"xtol": 1.e-7, "maxfev": 300, "diag": np.ones(61)})
        trial = x + result.x[:60] * model.scale[:60]
        factor = y + result.x[-1]
        _, error, tol, concrete, steel, state = model.TestEvaluate(trial, factor)
        if not np.isfinite([*trial, factor, *error, tol, concrete, steel]).all():
            raise ValueError("Недопустимая проба обратного направления.")
        projection = abs(row @ (trial - x) - step) / step
        active = (state[2] > model.state[2])[:, :, model.coords[:, 2] > 0.]
        if max(error) > tol or projection >= .001 or max(concrete, steel) >= 1. or factor <= 0. or not active.any():
            step *= .5
            if step < .01 * length:
                break
            continue
        points.append([*trial, factor])
        model.TestResponse(trial, True)
        x, y = trial, factor
        if factor < .95 * max(p[-1] for p in points) or max(concrete, steel) > .99:
            break
        step = min(2. * length, 1.25 * step)
    return np.array(points).reshape(-1, 61)


def TestReplay(mirror, inputs, label, anchor, solve, directory):
    """Решает или читает опыт. Нативно воспроизводит каждое состояние с нулевой историей в начале опыта."""
    with ZipFile(BRIDGE["SOURCE"]) as source:
        model, metric, _, _ = BRIDGE["TestFixture"](source, directory)
        for key in ("Operators", "Points", "Steel-Rebar", "Steel-A240"):
            suffix = "/Independent/Inputs/" + key + ".bin"
            assert source.read(BRIDGE["CASE"] + suffix) == inputs.read(label + suffix)
    fields, trace = AUDIT["TestRead"](inputs, label, 2)
    parameters = np.frombuffer(inputs.read(label + "/Independent/Inputs/Parameters.bin"), "<f8")
    model.offset = parameters[-12:-6].copy()
    model.direction = parameters[-6:].copy()
    assert trace[anchor - 1, 0] == trace[anchor, 0] == 1. and trace[anchor, 1] < trace[anchor - 1, 1]
    # Будущие поля исходного опыта исключены. Последняя доступная проба служит только для выбора направления.
    model.fields, model.trace = fields[:anchor + 1], trace[:anchor + 1]
    stored = np.load(BytesIO(mirror.read(f"Reference/AutoASDTest{label}.npy")), allow_pickle=False)
    data = TestSolve(model, metric, anchor) if solve else stored
    assert data.shape[1] == 61 and len(data) and np.isfinite(data).all()
    joined = np.vstack((fields[:anchor], data[:, :60]))
    loads = np.vstack((trace[:anchor], np.column_stack((np.ones(len(data)), data[:, 60]))))
    direction = metric @ (fields[anchor - 1] - fields[anchor])
    progress = np.diff(joined[anchor - 1:] @ metric.T, axis=0) @ direction
    assert (progress > 0.).all()
    proof = BRIDGE["REFERENCE"]["verify_sequence"](model, joined, loads, .02, 0, directory / "Native",
                                                   componentwise_terminal=True)
    assert proof["verified_states"] == len(joined) and proof["maximum_residual_ratio"] <= 1.
    maximum = float(max(loads[anchor - 1:, 1]))
    return dict(case=label, anchor=anchor, initial=float(trace[anchor - 1, 1]), steps=len(data),
                verified=len(joined), peak=maximum, last=float(loads[-1, 1]),
                observed_drop=float(1. - loads[-1, 1] / maximum), ratio=proof["maximum_residual_ratio"])


def TestAudit(solve):
    """Проверяет неизменность источников и все три опыта по двум входным траекториям."""
    assert sha256(MIRROR.read_bytes()).hexdigest() == "cdbaf1bc611eb0ec0a39efbf2661e99ba310277b1ae1089013da2eb330d4821d"
    assert sha256(BRIDGE["SOURCE"].read_bytes()).hexdigest() == "4e9f315977ec40b783810672ec9018c1f04d850f4ca35798d38a296c067a9294"
    with ZipFile(MIRROR) as mirror, ZipFile(DIRECTORY / "CoupledASDDeferredFastPairs_20261216.zip") as old, \
            ZipFile(DIRECTORY / "CoupledASDDirectPeakPairs_20261216.zip") as direct:
        TestVBA(mirror, old, direct)
        for label, anchor in CASES:
            with TemporaryDirectory(prefix="ASD-reversal-") as directory:
                inputs = old if label.startswith("Deferred") else direct
                record = TestReplay(mirror, inputs, label, anchor, solve, Path(directory))
                print(json.dumps(record, allow_nan=False), flush=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--solve", action="store_true", help="Заново решить траектории перед проверкой в OpenSees")
    TestAudit(parser.parse_args().solve)
