"""ДЛЯ ТЕСТОВ. Сверяет в Excel раннее и обычное достижение материальной границы с общей историей до единицы."""
from hashlib import sha256
import json
from pathlib import Path
import re
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


def TestEarlyCase(archive, api, name):
    """Проверяет знаки, перенос, шесть достигнутых усилий и все принятые состояния с материалом OpenSees."""
    bridge = api["BRIDGE"]
    record = json.loads(archive.read(name + "/TestRamp.json"))
    row = record["strength"][2]
    states = api["TestFields"](archive.read(name + "/TestFirstPass.bin"))
    reached = name == "Below16"
    status = "OK" if reached else "FAIL"
    mask = record["mask"] if reached else 63
    assert row[29] == row[51] == status
    assert row[35] == ("λ*(Mx+My+Qx)" if reached else "λ*All6")
    assert row[37] == states[:, 1].max()
    assert record["offset"] == [15., -20.]
    assert record["searchSeconds"] == (240 if record["full"] else 120)
    assert record["dropPercent"] == (None if record["full"] else 5.)
    if reached:
        direct = api["TestFields"](archive.read(name + "/TestDirect.bin"))
        assert direct[-1, 1] == 1. and np.array_equal(states[:len(direct)], direct)
        assert np.array_equal(direct[:, 1], direct[:, 0])
        assert (states[len(direct):, 0] == 1.).all()
    else:
        assert (states[:, 0] == 1.).all() and (states[:, 1] < 1.).all()
        assert name + "/TestDirect.bin" not in archive.namelist()
    assert (np.diff(states[:, 1]) > 0.).all()
    unit = np.array([1.e3, 1.e6, 1.e6, 1.e6, 1.e3, 1.e3])
    flags = np.array([bool(mask & (1 << i)) for i in range(6)])
    loads = api["LOADS"] * record["testFactor"]
    np.testing.assert_array_equal(loads / unit, record["loads"])
    expected = loads * np.where(flags, row[37], 1.) / unit
    np.testing.assert_allclose(row[38:44], expected, atol=1.e-9, rtol=1.e-13)
    with TemporaryDirectory() as td, ZipFile(bridge["SOURCE"]) as source:
        model, _, _, _ = bridge["TestFixture"](source, Path(td))
        model.compression_limit = record["compressionLimit"]
        model.offset = api["TestTransfer"](loads * ~flags)
        model.direction = api["TestTransfer"](loads * flags)
        proof = bridge["REFERENCE"]["verify_sequence"](
            model, states[:, 2:].copy(), states[:, :2].copy(), .02, 0, Path(td) / "Native", componentwise_terminal=True)
        assert proof["verified_states"] == len(states) and proof["maximum_residual_ratio"] <= 1.
        assert proof["maximum_verified_history"]["lambda"] == row[37]
    data = archive.read(name + "/RC_Section_NDM_execution_report.txt")
    text = data.decode("utf-16" if data[0] == 255 else "utf-8-sig")
    match = re.search(r"Интервал: \[([\d.]+), ([\d.]+)\], отношения деформаций к пределам: ([\d.]+) и ([\d.]+)\.", text)
    lo, hi, low, high = map(float, match.groups())
    assert lo == row[37] and 0. < hi - lo <= .02 * lo and low <= 1. < high
    assert abs(proof["maximum_verified_history"]["concrete"] - low) < 1.e-8
    assert (lo >= 1.) == reached and (hi < 1.) != reached
    print(name, "states", len(states), "interval", lo, hi, "use", low, high, "residual", proof["maximum_residual_ratio"])


def TestEarlyDesign():
    """Воспроизводит исходное расхождение статусов и сравнивает два назначения пути при раннем пределе."""
    root = Path(__file__).resolve().parents[2]
    path = root / "tests/fixtures/CoupledASDEarlyDesign_20261216.zip"
    assert sha256(path.read_bytes()).hexdigest() == "86ca3fbbbc7b005368f61f5940ef76ef0688960663cfe87171d23588ab447e1b"
    api = run_path(str(root / "tools/diagnostics/Test-CoupledASDDesignRamp.py"))
    with ZipFile(path) as archive:
        baseline = json.loads(archive.read("Baseline/InputToResults.json"))["strength"][2]
        assert baseline[29] == "FAIL" and baseline[51] == "NumFail" and baseline[37] is None
        assert archive.read("Mx/TestFirstPass.bin") == archive.read("QFast/TestFirstPass.bin")
        for name in ("Mx", "QFast", "High24", "Below16"):
            TestEarlyCase(archive, api, name)


if __name__ == "__main__":
    TestEarlyDesign()
