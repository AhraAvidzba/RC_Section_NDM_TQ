"""ДЛЯ ТЕСТОВ. Отдельное и совместное НДС, восстановление силовой цели, срок и порядок прогнозов."""
from hashlib import sha256
import json
from pathlib import Path
import re
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


def TestHistory(archive, api, name):
    """Проверяет поля в порядке принятия, независимо пересчитывая материал и равновесие."""
    folder = name + "/"
    result = json.loads(archive.read(folder + "InputToResults.json"))
    audit = json.loads(archive.read(folder + "Audit.json"))
    assert audit["verified_components"] == 314
    assert result["source"].lower() == audit["source"]
    cfg = audit["config"]
    row = result["strength"][2]
    assert cfg["B161"] == "User" and cfg["B162"] == 100
    assert cfg["J43"] == ("No" if row[51] == "N/A" else "Yes")
    assert result["full"] and result["dropPercent"] is None
    assert (row[29], row[51]) == (audit["results"]["AD49"], audit["results"]["AZ49"])
    assert [cfg.get(c + "71", 0) for c in "QRSTUV"] == [(result["mask"] >> i) & 1 for i in range(6)]
    if row[51] in ("TimeOut", "N/A"):
        assert all(x is None for x in row[37:44]) and row[50] is None
    if row[29] != "OK":
        assert folder + "TestDirect.bin" not in archive.namelist()
        assert all(x is None for x in row[14:25])
    if folder + "TestFirstPass.bin" not in archive.namelist():
        return row, None
    history = api["TestFields"](archive.read(folder + "TestFirstPass.bin"))
    target = api["TestFields"](archive.read(folder + "TestDirect.bin"))
    assert np.array_equal(target, history[:len(target)])
    assert np.array_equal(target[:, 0], target[:, 1]) and target[-1, 1] == 1.
    assert (history[len(target):, 0] == 1.).all()
    loads = np.array([cfg[c + "71"] for c in "IJKNOP"])
    flags = np.array([bool(result["mask"] & (1 << i)) for i in range(6)])
    if row[51] == "OK":
        assert row[37] == history[:, 1].max()
        np.testing.assert_allclose(row[38:44], loads * np.where(flags, row[37], 1.), rtol=1.e-13, atol=1.e-9)
    else:
        assert row[51] == "TimeOut"
        achieved = float(re.search(r"Достигнуто λ = ([\d]+[.][\d]+)", row[34])[1])
        assert abs(achieved - history[:, 1].max()) <= 5.01e-7
    loads *= np.array([1.e3, 1.e6, 1.e6, 1.e6, 1.e3, 1.e3])
    bridge = api["BRIDGE"]
    with TemporaryDirectory() as td, ZipFile(bridge["SOURCE"]) as source:
        model, _, _, _ = bridge["TestFixture"](source, Path(td))
        model.compression_limit = cfg["I149"]
        model.offset = api["TestTransfer"](loads * ~flags)
        model.direction = api["TestTransfer"](loads * flags)
        proof = bridge["REFERENCE"]["verify_sequence"](
            model, history[:, 2:].copy(), history[:, :2].copy(), .02, 0, Path(td) / "Native", componentwise_terminal=True)
        assert proof["verified_states"] == len(history) and proof["maximum_residual_ratio"] <= 1.
        assert proof["maximum_verified_history"]["lambda"] == history[:, 1].max()
    print(name, len(history), row[51], history[:, 1].max(), proof["maximum_residual_ratio"], flush=True)
    return row, history


def TestTargets():
    """Сравнивает все степени свободы при смене маски и профиля, включая два отказа силового прогноза."""
    root = Path(__file__).resolve().parents[2]
    fixture = root / "tests/fixtures/CoupledASDRampTargets_20261216.zip"
    assert sha256(fixture.read_bytes()).hexdigest() == "ed555478f4e954d24a56623610e23d84f331659b3c52c8facb0472334251d15e"
    api = run_path(str(root / "tools/diagnostics/Test-CoupledASDDesignRamp.py"))
    with ZipFile(fixture) as archive:
        cases = {k.split("/")[0]: TestHistory(archive, api, k.split("/")[0])
                 for k in archive.namelist() if k.endswith("/Audit.json")}
        assert len(cases) == 14
        for direct, joint in (("Target16", "TargetJoined16"), ("TargetAlt", "TargetJoined16"),
                              ("StallDirect", "StallPaired")):
            assert archive.read(direct + "/TestDirect.bin") == archive.read(joint + "/TestDirect.bin")
            assert cases[direct][0][14:30] == cases[joint][0][14:30]
            assert cases[direct][0][51] == "N/A" and cases[joint][0][51] == "OK"
        for name in ("StallDirect", "StallPaired"):
            assert archive.read(name + "/TestStall.txt").splitlines() == [b"Force forecast rejected"] * 2
            assert "восстановлено по полю" in archive.read(name + "/RC_Section_NDM_execution_report.txt").decode("utf-16")
        previous, recovered = cases["TargetJoined16"][1], cases["StallPaired"][1]
        assert np.array_equal(previous[:10], recovered[:10]) and previous[10, 1] != recovered[10, 1]
        assert previous[11, 1] == recovered[11, 1] == 1.
        assert abs(previous[-1, 1] / recovered[-1, 1] - 1.) < .02
        assert cases["TargetOver"][0][29] == "FAIL"
        before, after = cases["TargetTimedBefore"][0], cases["TargetTimedAfter"][0]
        assert (before[29], before[51], before[35]) == ("TimeOut", "TimeOut", "λ*All6")
        assert (after[29], after[51], after[35]) == ("OK", "TimeOut", "λ*Qy")
        assert cases["StepBalancedMxQxQy"][0][51] == "TimeOut"
        assert np.array_equal(cases["StepMxQxQy"][1], cases["StepOrderedMxQxQy"][1])
        with ZipFile(root / "tests/fixtures/CoupledASDStepOrder_20261216.zip") as prior:
            for name, old in (("StepOrderedQy", "QyBalance"), ("StepOrderedMxTQx", "CombinedBalance")):
                assert archive.read(name + "/TestFirstPass.bin") == prior.read(old + "/TestFirstPass.bin")
        print("Verified 14 workbooks, direct history, forced recovery, deadlines and fallback order")


if __name__ == "__main__":
    TestTargets()
