"""ДЛЯ ТЕСТОВ. Сверяет полные траектории ASD с двумя очередностями проб после отказа касательного прогноза."""
from hashlib import sha256
import json
from pathlib import Path
import re
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


def TestRecordedStep(archive, name, mask, api):
    """Проверяет общее НДС, выбранные усилия, равновесие, статус и эквивалентное сжатие ASD."""
    result = json.loads(archive.read(name + "/InputToResults.json"))
    assert result["full"] and result["mask"] == mask and result["dropPercent"] is None
    assert result["compressionLimit"] == .001 and result["searchSeconds"] == 240
    assert result["integrationMode"] == "User" and result["forcePointTarget"] == 100
    row = result["strength"][2]
    fields = api["TestFields"](archive.read(name + "/TestFirstPass.bin"))
    direct = api["TestFields"](archive.read(name + "/TestDirect.bin"))
    assert row[29] == "OK" and np.array_equal(fields[:len(direct)], direct)
    assert len(direct) == 12 and direct[-1, 1] == 1.
    assert np.array_equal(direct[:, 0], direct[:, 1]) and (fields[len(direct):, 0] == 1.).all()
    bridge = api["BRIDGE"]
    flags = np.array([bool(mask & (1 << i)) for i in range(6)])
    with TemporaryDirectory() as td, ZipFile(bridge["SOURCE"]) as source:
        model, _, _, _ = bridge["TestFixture"](source, Path(td))
        model.compression_limit = result["compressionLimit"]
        model.offset = api["TestTransfer"](api["LOADS"] * ~flags)
        model.direction = api["TestTransfer"](api["LOADS"] * flags)
        proof = bridge["REFERENCE"]["verify_sequence"](
            model, fields[:, 2:].copy(), fields[:, :2].copy(), .02, 0, Path(td) / "Native", componentwise_terminal=True)
        assert proof["verified_states"] == len(fields) and proof["maximum_residual_ratio"] <= 1.
    peak = proof["maximum_verified_history"]
    assert fields[:, 1].max() == peak["lambda"]
    if name in ("Qy", "QyTrace"):
        assert row[51] == "TimeOut" and all(x is None for x in row[37:44])
        assert proof["terminal"] is None and peak["concrete"] < .99
    else:
        assert row[51] == "OK" and peak["lambda"] == row[37] == proof["terminal"]["factor"]
        expected = api["LOADS"] * np.where(flags, row[37], 1.) / np.array([1.e3, 1.e6, 1.e6, 1.e6, 1.e3, 1.e3])
        np.testing.assert_allclose(row[38:44], expected, atol=1.e-9, rtol=1.e-13)
        raw = archive.read(name + "/RC_Section_NDM_execution_report.txt")
        text = raw.decode("utf-16" if raw[0] == 255 else "utf-8-sig")
        match = re.search(r"Материал 2, точка (\d+), станция (-?\d+), использование ([0-9.]+)", text)
        point, station, use = match.groups()
        event = proof["terminal"]["sensitivity"]
        assert (event["point"], event["station"]) == (int(point), int(station))
        assert event["local_accuracy_passed"] and .99 <= float(use) <= 1.
        assert abs(float(use) - peak["concrete"]) < 1.e-10 and abs(event["native_x"] - float(use) * .001) < 1.e-10
        if name == "Chart":
            assert (int(point), int(station), len(fields)) == (145, 1, 39)
            assert round(row[37], 3) == 10.213 and peak["steel"] < .10
    print(name, len(fields), row[51], peak["lambda"], peak["concrete"], proof["maximum_residual_ratio"], flush=True)
    return fields


def TestTransition(archive, name):
    """Выделяет попытки перехода из 45-го состояния на одном и том же принятом префиксе."""
    lines = archive.read(name + "/TestSteps.txt").decode("cp1251").splitlines()
    trials = [line.replace(",", ".").split("|") for line in lines if line.startswith("45|")]
    assert trials[0][3] == "start" and trials[-1][1:4] == ["2", "3", "accepted"]
    return sum(t[3] == "rejected" for t in trials), float(trials[-1][4]) - float(trials[0][4])


def TestStepOrder():
    """Проверяет две ветви, которые используют резервный прогноз, и пример из диаграммы Excel."""
    root = Path(__file__).resolve().parents[2]
    fixture = root / "tests/fixtures/CoupledASDStepOrder_20261216.zip"
    assert sha256(fixture.read_bytes()).hexdigest() == "d75a8bb9d36a5cbb4debd9a573f977a9c91aec7cc2cbbffb3e304b4ba978abea"
    api = run_path(str(root / "tools/diagnostics/Test-CoupledASDDesignRamp.py"))
    with ZipFile(fixture) as archive:
        cases = {"Chart": 22, "Qy": 32, "QyTrace": 32, "QyBalance": 32, "Combined": 26, "CombinedBalance": 26}
        histories = {name: TestRecordedStep(archive, name, mask, api) for name, mask in cases.items()}
        for name in ("Qy", "QyTrace"):
            assert np.array_equal(histories[name], histories["QyBalance"][:len(histories[name])])
        assert np.array_equal(histories["Combined"][:42], histories["CombinedBalance"][:42])
        assert abs(histories["CombinedBalance"][-1, 1] / histories["Combined"][-1, 1] - 1.) <= .02
        for name, count in (("QyTrace", 17), ("QyBalance", 7)):
            rejected, seconds = TestTransition(archive, name)
            assert rejected == count
            print(name, "rejected", rejected, "transition_seconds", seconds)


if __name__ == "__main__":
    TestStepOrder()
