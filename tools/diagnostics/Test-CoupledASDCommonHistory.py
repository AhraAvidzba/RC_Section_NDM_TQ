"""ДЛЯ ТЕСТОВ. Сверка шага полной ветви и первого наблюдённого спада на одинаковом прямоугольнике."""
from hashlib import sha256
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import argparse
import json
import numpy as np


DIRECTORY = Path(__file__).resolve().parents[2] / "tests/fixtures"
COMMON = DIRECTORY / "CoupledASDCommonHistory_20261216.zip"
FULL = DIRECTORY / "CoupledASDSecantTiming_20261216.zip"
MASKS = (16, 20, 24, 32, 40, 44, 48, 50, 52, 54, 60, 62)


def TestManifest(archive):
    """Исключает книги Excel и проверяет каждую закреплённую запись."""
    manifest = json.loads(archive.read("Manifest.json"))
    assert set(manifest) == set(archive.namelist()) - {"Manifest.json"}
    assert len(archive.namelist()) == len(manifest) + 1
    for name, digest in manifest.items():
        assert not Path(name).suffix.lower().startswith(".xl")
        assert sha256(archive.read(name)).hexdigest() == digest


def TestHistory(archive, full, mask):
    """Отделяет начальную силовую часть и фиксирует первую принятую точку с наблюдённым спадом."""
    folder = f"SinglePass/Cases/peak-{mask:02d}-1/"
    raw = archive.read(folder + "TestFirstPass.bin")
    n = int.from_bytes(raw[:4], "little")
    state = np.frombuffer(raw, "<f8", offset=4).reshape(n, 62)
    assert np.isfinite(state).all()
    trace, fields = state[:, :2].copy(), state[:, 2:].copy()
    fraction, factor = trace.T
    assert (np.diff(fraction) >= 0.).all() and fraction[-1] == 1.
    assert (factor[fraction < 1.] == 0.).all()
    maximum = np.maximum.accumulate(factor)
    below = np.flatnonzero((fraction == 1.) & (maximum > 0.) & (factor <= .95 * maximum))
    assert below.tolist() == ([] if mask == 44 else [n - 1])
    if mask in (16, 20, 32, 44, 48, 50):
        prefix = f"DeferredSecantFull{mask}/Branches/Branch0001."
        for name, values in (("LoadTrace", trace), ("History", fields)):
            data = full.read(prefix + name + ".bin")
            assert values.tobytes() == data[4:4 + values.nbytes]
            assert (len(data) == 4 + values.nbytes) == (mask == 44)
    row = json.loads(archive.read(folder + "Entry.json"))
    assert row["confirmed"] and row["seconds"] <= 120 and row["actual_points"] == [100]
    # Первая диагностическая сборка при неопределённом спаде могла начинать повтор от нуля.
    assert (row["factor"] != maximum[-1]) == (mask in (16, 32, 50))
    return fields, trace


def TestNative(mask, fields, trace):
    """Повторяет сохранённые поля в независимом материальном ядре по трём станциям."""
    api = run_path(str(Path(__file__).with_name("Test-CoupledASDUnloadingBridge.py")))
    with TemporaryDirectory() as td, ZipFile(api["SOURCE"]) as source:
        model, _, _, _ = api["TestFixture"](source, Path(td))
        loads = np.array([-100000., -8.e6, 3.e6, 1.e6, 12000., -9000.])
        selected = np.array([bool(mask & (1 << i)) for i in range(6)])
        model.offset = np.where(selected, 0., loads)
        model.direction = np.where(selected, loads, 0.)
        for part in (model.offset, model.direction):
            part[1] -= 20. * part[0]
            part[2] += 15. * part[0]
            part[3] += 15. * part[5] + 20. * part[4]
        peak = int(np.argmax(trace[:, 1]))
        if peak + 1 < len(fields):
            # Снижение отделяется от полностью обратимой разгрузки уже на первом шаге после пика.
            model.fields, model.trace = fields, trace
            model.TestReset(peak + 1)
            active = model.coords[:, 2] > 0.
            before = model.state[2][:, :, active].copy()
            model.TestResponse(fields[peak + 1], True)
            assert np.any(model.state[2][:, :, active] > before + 1.e-12)
        proof = api["REFERENCE"]["verify_sequence"](model, fields, trace, .02, 0, Path(td) / "Native",
                                                   componentwise_terminal=True)
        assert proof["verified_states"] == len(fields) and proof["maximum_residual_ratio"] <= 1.
        assert proof["peak"]["lambda"] == trace[:, 1].max()
        assert (proof["terminal"] is not None) == (mask == 44)
        return proof["maximum_residual_ratio"]


def TestRun(native):
    assert sha256(COMMON.read_bytes()).hexdigest() == "314a134d259833f2b3c7b8f1e0b5224e2e53d301b0b636f42560b0851f39196f"
    assert sha256(FULL.read_bytes()).hexdigest() == "83c7c38051073f966ef8862d331698b3fdeea0ed4a190370bb1620f6cfae2185"
    samples, errors = [], []
    with ZipFile(COMMON) as archive, ZipFile(FULL) as full:
        TestManifest(archive)
        for mask in MASKS:
            fields, trace = TestHistory(archive, full, mask)
            if native:
                errors.append(TestNative(mask, fields, trace))
            samples.append(len(fields))
            print(mask, len(fields), trace[:, 1].max(), trace[-1, 1], flush=True)
    print("states", sum(samples), "maximum residual ratio", max(errors) if errors else "not checked")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--native", action="store_true", help="Повторить каждое поле с OpenSees ASDConcrete3D.")
    TestRun(parser.parse_args().native)
