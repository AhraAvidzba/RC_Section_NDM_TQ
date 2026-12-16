"""ДЛЯ ТЕСТОВ. Отличает обратимую разгрузку от реального спада на продолжении ASD."""
from hashlib import sha256
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import argparse
import json
import numpy as np


TOOLS = Path(__file__).resolve().parent
UNIFIED = run_path(str(TOOLS / "Test-CoupledASDUnifiedUser100.py"))
BRIDGE = run_path(str(TOOLS / "Test-CoupledASDUnloadingBridge.py"))
BARS = run_path(str(TOOLS / "Test-CoupledASDPeakReversal.py"))
DIRECTORY = BRIDGE["DIRECTORY"]
ARCHIVE = DIRECTORY / "CoupledASDForwardTurn_20261216.zip"
PREFIX = 33


def TestHistory(archive, root, mode, name="TestFirstPass"):
    """Распаковывает долю постоянной части, λ и все 60 координат одного принятого состояния."""
    raw = archive.read(f"{root}/Cases/{mode}-22-1/{name}.bin")
    rows = np.frombuffer(raw, "<f8", offset=4).reshape(int.from_bytes(raw[:4], "little"), 62)
    assert np.isfinite(rows).all() and (rows[:, 0] <= 1.).all()
    assert np.all(rows[rows[:, 0] < 1., 1] == 0.)
    return rows


def TestPrefix(archive, metric):
    """Отделяет расхождение при выборе направления от расхождения до шага 33."""
    old = TestHistory(archive, "SinglePass", "full")
    new = TestHistory(archive, "ForwardTrace", "full")
    for root, full, count in (("SinglePass", old, 34), ("ForwardTrace", new, 39)):
        peak = TestHistory(archive, root, "peak")
        assert len(peak) == count and np.array_equal(peak, full[:count])
        for mode, rows in (("peak", peak), ("full", full)):
            record = json.loads(archive.read(f"{root}/Cases/{mode}-22-1/Entry.json"))
            assert record["confirmed"] and record["factor"] == rows[:, 1].max()
    assert len(old) == 48 and len(new) == 46 and np.array_equal(old[:PREFIX], new[:PREFIX])
    assert old[PREFIX, 1] < old[PREFIX - 1, 1] < new[PREFIX, 1]
    direct = TestHistory(archive, "ForwardTrace", "peak", "TestDirect")
    assert np.array_equal(direct, TestHistory(archive, "ForwardTrace", "full", "TestDirect"))
    target, = np.flatnonzero(new[:, 1] == 1.)
    assert target == 15 and len(direct) == 8 and tuple(direct[-1, :2]) == (1., 1.)
    assert np.array_equal(direct[:4], new[:4])
    error = np.linalg.norm(metric @ (direct[-1, 2:] - new[target, 2:]))
    assert error <= 1.e-9 * np.linalg.norm(metric @ direct[-1, 2:])
    for label, rows in (("before", old), ("after", new)):
        delta = np.diff(rows[:, 2:] @ metric.T, axis=0)
        a, b = delta[PREFIX - 2:PREFIX]
        cosine = a @ b / (np.linalg.norm(a) * np.linalg.norm(b))
        assert cosine < -.87 if label == "before" else cosine > .97
        print(label, "cosine", cosine, "step ratio", np.linalg.norm(b) / np.linalg.norm(a))
    print("direct vs capacity at lambda=1, field norm of difference", error)
    return old, new, direct


def TestMaterial(model, rows, read, index):
    """Сверяет рост координат с упругой частью фактических диаграмм и отдельно проверяет сталь."""
    data = json.loads((DIRECTORY / "CoupledASDPeakMaterial_20261216.json").read_bytes())
    curves = data["concrete"]["uniaxial_tables"]
    limits = np.array([curves[k][1][0] for k in ("T", "C")])
    for key in ("T", "C"):
        strain, stress, damage = curves[key][1]
        assert abs(stress - data["concrete"]["concrete_E_MPa"] * strain) < 1.e-10 and damage == 0.
    operators = BARS["TestOperators"](read("Operators"))
    bars = BARS["TestBars"](data["axes_by_id"], read("Steel-Rebar"), read("Steel-A240"))
    fields = rows[:, 2:].copy()
    model.fields, model.trace = fields, rows[:, :2].copy()
    model.TestReset(index)
    active = model.coords[:, 2] > 0.
    before = model.state[2][:, :, active].copy()
    model.TestResponse(fields[index], True)
    after = model.state[2][:, :, active]
    for field in fields[:index]:
        bars.stress(operators @ field)
    plastic = bars.accumulated.copy()
    bars.stress(operators @ fields[index])
    assert np.array_equal(plastic, bars.accumulated)
    reached = np.array([np.max(a[a > b + 1.e-12], initial=0.) for a, b in zip(after, before)])
    print("new maxima in T, C at step", index + 1, reached)
    return np.any(reached > limits)


def TestForward(model, metric, history):
    """Независимый локальный опыт с фиксированной проекцией на последнюю секущую и шагом в четверть её длины."""
    from scipy.optimize import root
    fields, trace = history[:, 2:].copy(), history[:, :2].copy()
    model.fields, model.trace = fields, trace
    model.TestReset(PREFIX)
    origin = fields[PREFIX - 1]
    # Формируем конец контрольного интервала до деления, как в первоначальном опыте с 32 шагами.
    end = history[PREFIX - 1] + 8. * (history[PREFIX - 1] - history[PREFIX - 2])
    delta = end[2:] - origin
    chord = metric @ delta
    length = np.linalg.norm(chord)
    row = chord @ metric / length
    step = length / 32.
    x, factor = origin.copy(), trace[PREFIX - 1, 1]
    seed = np.r_[delta / model.scale[:60], end[1] - factor] / 32.
    states = []
    for j in range(1, 29):
        def equations(v):
            trial = x + v[:60] * model.scale[:60]
            return np.r_[model.TestEvaluate(trial, factor + v[-1])[0], 30000. * (row @ (trial - origin) - step * j)]

        result = root(equations, seed, method="hybr", options={"xtol": 1.e-7, "maxfev": 360, "diag": np.ones(61)})
        trial = x + result.x[:60] * model.scale[:60]
        found = factor + result.x[-1]
        _, weak, tol, concrete, steel, _, forces = model.TestEvaluate(trial, found, signed_forces=True)
        assert np.isfinite([*trial, *weak, *forces, tol, concrete, steel, found]).all()
        assert max(np.max(weak), np.max(abs(forces))) <= tol, (j, found, result.message, max(weak)/tol)
        assert abs(row @ (trial - origin) - step * j) <= .001 * step
        assert found > 0. and max(concrete, steel) <= 1.
        states.append(np.r_[1., found, trial])
        model.TestResponse(trial, True)
        x, factor = trial, found
    assert 8.20 < max(x[1] for x in states) < 8.23
    assert states[-1][1] < max(x[1] for x in states)
    return np.vstack((history[:PREFIX], states))


def TestDesignLoad(model, history):
    """Решает соседние силовые задачи и подставляет их точные равновесия под исходную шестёрку."""
    from scipy.optimize import root
    fields, trace = history[:, 2:].copy(), history[:, :2].copy()
    model.fields, model.trace = fields, trace
    for factor in (.98, 1., 1.02):
        index = 15 if factor <= 1. else 16
        model.TestReset(index)
        start = fields[index - 1]
        fraction = (factor - trace[index - 1, 1]) / (trace[index, 1] - trace[index - 1, 1])
        guess = start + fraction * (fields[index] - start)

        def equations(dx):
            return model.TestEvaluate(guess + dx * model.scale[:60], factor)[0]

        result = root(equations, np.zeros(60), method="hybr", options={"xtol": 1.e-7, "maxfev": 300, "diag": np.ones(60)})
        field = guess + result.x * model.scale[:60]
        for target in (factor, 1.):
            _, weak, tol, concrete, steel, _, forces = model.TestEvaluate(field, target, signed_forces=True)
            ratio = max(np.max(weak), np.max(abs(forces))) / tol
            assert np.isfinite(ratio) and max(concrete, steel) < 1.
            if factor == target:
                assert ratio <= 1.
            else:
                assert 5.29 < ratio < 5.31
                print("state at", factor, "under requested loads, residual ratio", ratio)


def TestStarts(archive, metric, reference):
    """Фиксирует влияние разбиения до λ = 1 на оценку длины следующего шага."""
    short = TestHistory(archive, "LinkedStart", "peak")
    assert np.array_equal(short, TestHistory(archive, "LinkedStart", "full"))
    assert np.array_equal(short[:8], TestHistory(archive, "LinkedStart", "peak", "TestDirect"))
    steps = []
    for history in (reference, short):
        first = np.flatnonzero(history[:, 0] == 1.)[0]
        last, = np.flatnonzero(history[:, 1] == 2.)
        increments = np.diff(history[first:last + 1, 2:] @ metric.T, axis=0)
        lengths = np.linalg.norm(increments, axis=1)
        steps.append(2. * max(np.median(lengths[-16:]), np.median(lengths[-4:])))
    assert abs(steps[1] / steps[0] - 2.25) < 1.e-6
    peak = np.maximum.accumulate(short[:, 1])
    decline = 1. - np.min(short[8:, 1] / peak[8:])
    assert .03 < decline < .031
    for mode in ("peak", "full"):
        aligned = TestHistory(archive, "AlignedStart", mode)
        assert np.array_equal(aligned, TestHistory(archive, "ForwardTrace", mode))
        assert np.array_equal(aligned[:16], TestHistory(archive, "AlignedStart", mode, "TestDirect"))
    print("short history, ratio of next steps", steps[1] / steps[0], "largest drop", decline)


def TestTurn(archive, native, solve):
    """Повторяет обе ветви с нулевой историей и контролирует шесть усилий в точке приложения."""
    with TemporaryDirectory() as td, ZipFile(BRIDGE["SOURCE"]) as source:
        def read(name):
            return source.read(BRIDGE["CASE"] + "/Independent/Inputs/" + name + ".bin")

        metric = BRIDGE["AUDIT"]["TestStrainMetric"](read("Points"), read("Operators"))
        old, new, direct = TestPrefix(archive, metric)
        TestStarts(archive, metric, new)
        if not native and not solve:
            return
        model, _, _, _ = BRIDGE["TestFixture"](source, Path(td))
        model.offset = np.array([-100000., 2.e6, -1.5e6, 865000., 0., -9000.])
        model.direction = np.array([0., -8.e6, 3.e6, 240000., 12000., 0.])
        assert not TestMaterial(model, old, read, PREFIX)
        assert TestMaterial(model, new, read, PREFIX)
        assert TestMaterial(model, new, read, 37)
        paths = {"old": old, "new": new, "direct": direct, "peak": new[:39],
                 "combined": np.vstack((direct, new[16:])), "short": TestHistory(archive, "LinkedStart", "full")}
        if solve:
            TestDesignLoad(model, new)
            paths["forward"] = TestForward(model, metric, old)
        for label, rows in paths.items():
            proof = BRIDGE["REFERENCE"]["verify_sequence"](
                model, rows[:, 2:].copy(), rows[:, :2].copy(), .02, 0, Path(td) / label,
                componentwise_terminal=True)
            assert proof["verified_states"] == len(rows) and proof["maximum_residual_ratio"] <= 1.
            assert proof["peak"]["lambda"] == rows[:, 1].max()
            assert (proof["terminal"] is not None) == (label in ("old", "new", "combined", "short"))
            print(label, len(rows), "peak", proof["peak"]["lambda"], "maximum residual ratio", proof["maximum_residual_ratio"])


def TestRun(native=False, solve=False):
    """Проверяет изменение только затронутого пика и две независимые истории из тестового Excel."""
    assert sha256(ARCHIVE.read_bytes()).hexdigest() == "9bc8f211d6cb2d4876907b1d1e1bf127d1f4ff1a76ea9c7af6ec2f441433b69f"
    first, _, refined = UNIFIED["TestRun"]()
    with ZipFile(ARCHIVE) as archive:
        UNIFIED["COMMON"]["TestManifest"](archive)
        book = "53b36722b3f0bce3f1c0ede98de01d8b8ccd4f00b3aa5c9e7dee4651b5d5c818"
        traced = "95e9b512b326e25b3c3ce2df3d8d3e717cce1cd4ce9642115ffe0344baa4617c"
        for root, digest in (("Forward", book), ("ForwardTrace", traced)):
            verified = json.loads(archive.read(root + "/Build/Verified.json"))
            assert verified["build"]["WorkbookSHA256"].lower() == digest
            assert verified["all_314_decoded_stored_and_live_modules_verified"]
            assert verified["saved_code_matches_projection_sources"] and verified["defined_names_unchanged"]
            assert len(verified["worksheet_layout_checks"]) == 5
        current = {i: UNIFIED["TestCase"](archive, i, False, "Forward", book) for i in first}
        assert [i for i in first if current[i]["factor"] != first[i]["factor"]] == [22]
        assert [i for i in first if current[i]["reason"] != first[i]["reason"]] == []
        for i in current:
            report = archive.read(f"Forward/Cases/peak-{i:02d}-1/RC_Section_NDM_execution_report.txt").decode("utf-16")
            assert ("Обратимая разгрузка." in report) == (i == 22)
        for full in (False, True):
            outcome = UNIFIED["TestCase"](archive, 22, full, "Forward", book)
            saved = UNIFIED["TestCase"](archive, 22, full, "ForwardTrace", traced)
            assert outcome["factor"] == saved["factor"]
        aligned = "f210595de7f8c6a481333e10b4191b5399c55372bf252bb2eb8e86048f784d16"
        for root, digest, factor in (("UnifiedTimeCheck", UNIFIED["WORKBOOK"], first[22]["factor"]),
                                     ("ForwardTimeCheck", book, current[22]["factor"]),
                                     ("AlignedStartTimeCheck", aligned, current[22]["factor"])):
            check = UNIFIED["TestCase"](archive, 22, False, root, digest)
            assert check["factor"] == factor
            print(root, check["factor"], check["seconds"])
        for i in (22, 63):
            for full in (False, True):
                check = UNIFIED["TestCase"](archive, i, full, "AlignedStart", aligned)
                expected = 10.216469882498675 if i == 22 and full else current[i]["factor"]
                assert check["factor"] == expected
        linked = json.loads(archive.read("LinkedStart/First/Latest.json"))
        for row in linked:
            folder = "LinkedStart/Cases/" + row["folder"] + "/"
            audit = json.loads(archive.read(folder + "Audit.json"))
            assert audit["verified_components"] == 314 and audit["entry"] == row
            if row["confirmed"]:
                assert row["seconds"] <= row["budget"] and row["status"] == "OK"
            else:
                assert row["factor"] is None and row["status"] in ("TimeOut", "NumFail")
                assert not any(c in audit["results"] for c in ("AL49", "AY49"))
        timeout = json.loads(archive.read("LinkedStart/Cases/full-32-1/Entry.json"))
        assert timeout["status"] == "TimeOut" and timeout["factor"] is None
        pairs = [100. * (current[i]["factor"] / before["factor"] - 1.) for i, before in refined.items()
                 if before["confirmed"] and "спад" in before["reason"] and "спад" in current[i]["reason"]]
        assert len(pairs) == 17 and max(map(abs, pairs)) <= 3.
        print("after direction check", len(current), "paired drops", len(pairs), "deviation (%)", min(pairs), max(pairs))
        TestTurn(archive, native, solve)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--native", action="store_true", help="Повторить расчёт материалов в OpenSees.")
    parser.add_argument("--solve", action="store_true", help="Дополнительно продолжить ветвь через SciPy и проверить λ = 1.")
    args = parser.parse_args()
    TestRun(args.native, args.solve)
