"""ДЛЯ ТЕСТОВ. Сверяет два критерия останова на первой общей траектории User100 всех 63 масок."""
from argparse import ArgumentParser
from hashlib import sha256
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


def TestMatrixCase(archive, api, mask, mode, attempt=1):
    """Проверяет флаги, направление передачи усилий и максимум, опубликованный при данном статусе."""
    prefix = f"{mode}-{mask:02}-{attempt}/"
    audit = json.loads(archive.read(prefix + "Audit.json"))
    row, cells, entry = audit["results"], audit["config"], audit["entry"]
    assert audit["verified_components"] == 314
    assert audit["source"] == "598603b148203266d694fc472d506e98710971e759cc239699b02423dcea9e7c"
    assert (entry["mask"], entry["mode"], entry["attempt"]) == (mask, mode, attempt)
    assert cells["B161"] == "User" and cells["B162"] == 100 and entry["actual_points"] == [100]
    assert cells["B13"] == 15 and cells["B14"] == -20 and cells["I149"] == .001
    assert cells["I151"] == (240 if mode == "full" else 120)
    assert cells.get("I150") == (None if mode == "full" else 5.)
    flags = np.array([bool(mask & (1 << i)) for i in range(6)])
    assert [cells.get(c + "71", 0) for c in "QRSTUV"] == flags.tolist()
    loads = np.array([cells[c + "71"] for c in "IJKNOP"])
    np.testing.assert_array_equal(loads * np.array([1.e3, 1.e6, 1.e6, 1.e6, 1.e3, 1.e3]), api["LOADS"])
    direct = api["TestFields"](archive.read(prefix + "TestDirect.bin"))
    history = api["TestFields"](archive.read(prefix + "TestFirstPass.bin"))
    assert len(direct) == 12 and np.array_equal(direct, history[:len(direct)])
    assert np.array_equal(direct[:, 0], direct[:, 1]) and (np.diff(direct[:, 1]) > 0.).all()
    assert direct[-1, 1] == 1. and (history[len(direct):, 0] == 1.).all() and np.isfinite(history).all()
    assert row["AD49"] == "OK"
    if mode == "full" and mask == 32:
        assert row["AZ49"] == "TimeOut" and not entry["confirmed"]
        assert not any("A" + c + "49" in row for c in "LMNOPQRY")
        assert "80.010474" in row["AI49"]
    else:
        assert row["AZ49"] == "OK" and entry["confirmed"] and entry["seconds"] <= cells["I151"]
        peak = history[:, 1].max()
        assert peak == entry["factor"]
        np.testing.assert_allclose([row["AL49"], row["AY49"]], peak, rtol=1.e-13)
        np.testing.assert_allclose([row["A" + c + "49"] for c in "MNOPQR"],
                                   loads * np.where(flags, peak, 1.), rtol=1.e-13, atol=1.e-9)
    return history


def TestReplay(api, mask, history):
    """Пересчитывает принятые состояния с ASDConcrete3D. Внешний материал получает сохранённое поле."""
    bridge = api["BRIDGE"]
    flags = np.array([bool(mask & (1 << i)) for i in range(6)])
    with TemporaryDirectory() as td, ZipFile(bridge["SOURCE"]) as source:
        model, _, _, _ = bridge["TestFixture"](source, Path(td))
        model.compression_limit = .001
        model.offset = api["TestTransfer"](api["LOADS"] * ~flags)
        model.direction = api["TestTransfer"](api["LOADS"] * flags)
        proof = bridge["REFERENCE"]["verify_sequence"](
            model, history[:, 2:].copy(), history[:, :2].copy(), .02, 0, Path(td) / "Native", componentwise_terminal=True)
        assert proof["verified_states"] == len(history) and proof["maximum_residual_ratio"] <= 1.
        assert proof["maximum_verified_history"]["lambda"] == history[:, 1].max()
        return proof["maximum_residual_ratio"]


def TestRampMatrix(native):
    """Сравнивает все общие участки вплоть до остановки и сверяет две незавершённые попытки Qy."""
    root = Path(__file__).resolve().parents[2]
    fixture = root / "tests/fixtures/CoupledASDRampFirstMatrix_20261216.zip"
    assert sha256(fixture.read_bytes()).hexdigest() == "2b84565c8f6ec7fc4baebcd21617f0e3b8b85260e57144c649ec9edb55803c14"
    api = run_path(str(root / "tools/diagnostics/Test-CoupledASDDesignRamp.py"))
    target = None
    stopped, count, worst = 0, 0, 0.
    with ZipFile(fixture) as archive:
        for mask in range(1, 64):
            full = TestMatrixCase(archive, api, mask, "full")
            peak = TestMatrixCase(archive, api, mask, "peak")
            if target is None:
                target = full[:12]
            assert np.array_equal(target, full[:12])
            assert np.array_equal(peak, full[:len(peak)]), mask
            if len(peak) < len(full):
                assert peak[-1, 1] <= .95 * peak[:, 1].max()
                stopped += 1
            if mask == 32:
                assert np.array_equal(full, TestMatrixCase(archive, api, mask, "full", 2))
            count += len(full)
            if native:
                residual = TestReplay(api, mask, full)
                worst = max(worst, residual)
                print(mask, len(full), residual, flush=True)
    assert count == 2460 and stopped == 24
    print("full 62/63, peak 63/63, shorter", stopped, "states", count, "worst", worst if native else "not replayed")


if __name__ == "__main__":
    parser = ArgumentParser()
    parser.add_argument("--native", action="store_true", help="Повторить каждое поле на материале OpenSees")
    TestRampMatrix(parser.parse_args().native)
