"""ДЛЯ ТЕСТОВ. Независимые равновесия между двумя полями VBA после обнаружения разгрузки."""
import argparse
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


TOOLS = Path(__file__).resolve().parent
AUDIT = run_path(str(TOOLS / "Test-CoupledASDPeakStepAudit.py"))
REFERENCE = run_path(str(TOOLS / "Test-CoupledASDPostPeakHistory.py"))
DIRECTORY = AUDIT["DIRECTORY"]
SOURCE = DIRECTORY / "CoupledASDFastReversal_20261216.zip"
BASE = DIRECTORY / "CoupledASDRawCompressionMx_20261202.zip"
CASE = "ReturnFineFast60"
PREFIX = 49


def TestFixture(archive, folder):
    """Фиксирует одни операторы, отступы усилий, классы стали и принятый префикс VBA для всех разбиений."""
    assert sha256(BASE.read_bytes()).hexdigest() == "a717e31eefcc2cb6fe83d935fa26883269847047283043fe07973cefa9575601"
    with ZipFile(BASE) as old:
        for name in old.namelist():
            if name in ("Full/Fixture/Scope.npz", "Full/Fixture/MaterialContract.json") or (
                    name.startswith("Full/Fixture/NativeAudit/") and name.endswith(".py")):
                destination = folder / name.removeprefix("Full/Fixture/")
                destination.parent.mkdir(exist_ok=True, parents=True)
                destination.write_bytes(old.read(name))
    (folder / "Reference").mkdir()
    (folder / "Reference/Operators.csv").write_bytes(archive.read("Reference/Operators.csv"))
    fields, trace = AUDIT["TestRead"](archive, CASE, 1)
    with ZipFile(DIRECTORY / "CoupledASDDeferredFastPairs_20261216.zip") as previous:
        other, factors = AUDIT["TestRead"](previous, "DeferredPairFast60", 2)
        assert np.array_equal(other[:PREFIX], fields[:PREFIX])
        assert np.array_equal(factors[:PREFIX], trace[:PREFIX])
        assert factors[PREFIX, 1] < trace[PREFIX - 1, 1] < trace[PREFIX, 1]
    create = REFERENCE["API"]["REPLAY"]["CONTROL"]["TestFrozenASDReference"]
    model = create(folder, concrete_count=164, compression_limit=.001, history=(fields, trace))
    def read(name):
        return archive.read(CASE + "/Independent/Inputs/" + name + ".bin")
    parameters = np.frombuffer(read("Parameters"), "<f8")
    assert parameters[16] == model.compression_limit and parameters[4] == .02
    model.offset = parameters[-12:-6].copy()
    model.direction = parameters[-6:].copy()
    assert np.array_equal(model.direction, [0., 0., 3.e6, 1.105e6, 12000., -9000.])
    assert np.array_equal(model.offset, [-100000., -6.e6, -1.5e6, 0., 0., 0.])
    steel = np.frombuffer(read("Steel-Rebar"), "<f8").reshape(-1, 2)
    model.fyc[:, model.long] = abs(steel[1, 1])
    model.fyt[:, model.long] = steel[3, 1]
    metric = AUDIT["TestStrainMetric"](read("Points"), read("Operators"))
    return model, metric, fields, trace


def TestSolve(model, fields, trace, row, length, count):
    """Решает 60 уравнений равновесия и одно уравнение проекции. Внутренние пробы не меняют историю."""
    from scipy.optimize import root
    model.fields, model.trace = fields, trace
    model.TestReset(PREFIX)
    x = fields[PREFIX - 1].copy()
    y = trace[PREFIX - 1, 1]
    step = length / count
    seed = np.r_[(fields[PREFIX] - x) / model.scale[:60], trace[PREFIX, 1] - y] / count
    points = []
    for i in range(1, count + 1):
        def equations(v):
            trial = x + v[:60] * model.scale[:60]
            residual = model.TestEvaluate(trial, y + v[-1])[0]
            return np.r_[residual, 30000. * (row @ (trial - fields[PREFIX - 1]) - i * step)]
        result = root(equations, seed, method="hybr", options={"xtol": 1.e-7, "maxfev": 360, "diag": np.ones(61)})
        trial = x + result.x[:60] * model.scale[:60]
        factor = y + result.x[-1]
        _, error, tol, concrete, steel, _ = model.TestEvaluate(trial, factor)
        projection = abs(row @ (trial - fields[PREFIX - 1]) - i * step) / step
        if not np.isfinite([*trial, factor, *error, tol, projection, concrete, steel]).all():
            raise ValueError("Численная проба содержит недопустимое значение.")
        if max(error) > tol or projection > .001 or max(concrete, steel) > 1. or factor < 0.:
            break
        points.append([*trial, factor])
        model.TestResponse(trial, True)
        x, y = trial, factor
    return np.array(points).reshape(-1, 61)


def TestAudit(solve):
    """Повторяет каждую последовательность с нуля в OpenSees, проверяет все шаги и пропущенные части."""
    assert sha256(SOURCE.read_bytes()).hexdigest() == "4e9f315977ec40b783810672ec9018c1f04d850f4ca35798d38a296c067a9294"
    with ZipFile(SOURCE) as archive, TemporaryDirectory(prefix="ASD60-") as directory:
        folder = Path(directory)
        run_path(str(TOOLS / "Test-CoupledASDPeakReversal.py"))["TestCheck"](
            json.loads(archive.read("Reference/Reversals.json")))
        model, metric, fields, trace = TestFixture(archive, folder)
        chord = metric @ (fields[PREFIX] - fields[PREFIX - 1])
        length = np.linalg.norm(chord)
        row = chord @ metric / length
        ratio = length / np.linalg.norm(metric @ (fields[PREFIX - 1] - fields[PREFIX - 2]))
        assert 163. < ratio < 164.
        for count in (2, 4, 8, 16, 32, 64, 128):
            saved = np.load(BytesIO(archive.read(f"Reference/ChordASDTest{count}.npy")), allow_pickle=False)
            assert saved.shape == ({64: 22, 128: 52}.get(count, count), 61) and np.isfinite(saved).all()
            model.offset = np.array([-100000., -6.e6, -1.5e6, 0., 0., 0.])
            data = TestSolve(model, fields, trace, row, length, count) if solve else saved
            if len(data) == 0:
                raise ValueError("Не получено ни одного равновесия для независимой проверки.")
            progress = (data[:, :60] - fields[PREFIX - 1]) @ row / (length / count)
            assert max(abs(progress - np.arange(1, len(data) + 1))) <= .001
            joined = np.vstack((fields[:PREFIX], data[:, :60]))
            loads = np.vstack((trace[:PREFIX], np.column_stack((np.ones(len(data)), data[:, 60]))))
            proof = REFERENCE["verify_sequence"](model, joined, loads, .02, 0, folder / f"Native{count}",
                                                 componentwise_terminal=True)
            assert proof["verified_states"] == len(joined) and proof["maximum_residual_ratio"] <= 1.
            peaks = np.maximum.accumulate(loads[PREFIX - 1:, 1])
            drop = 1. - loads[PREFIX - 1:, 1] / peaks
            record = dict(segments=count, solved=len(data), complete=len(data) == count,
                          archived_solved=len(saved), verified=len(joined), peak=float(peaks[-1]),
                          last=float(data[-1, -1]), max_drop=float(drop.max()),
                          max_ratio=float(proof["maximum_residual_ratio"]))
            print(json.dumps(record, allow_nan=False), flush=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--solve", action="store_true", help="Заново решить уравнения перед проверкой в OpenSees")
    TestAudit(parser.parse_args().solve)
