"""ДЛЯ ТЕСТОВ. Проверка сохранённых книг ASD с единым продолжением поля и разными критериями остановки."""
from hashlib import sha256
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile
import json
import re
import numpy as np


COMMON = run_path(str(Path(__file__).with_name("Test-CoupledASDCommonHistory.py")))
DIRECTORY = COMMON["DIRECTORY"]
WORKBOOK = "91d78ed9b6f7b2146c3b3219a12debdc5164d039e66c9a542f2fed261351d8c6"
FULL = (1, 2, 4, 7, 8, 24, 40, 44, 54, 63)
LOADS = (-100., -8., 3., 1., 12., -9.)
NUMBER = r"([0-9]+(?:\.[0-9]+)?(?:[Ee][+-]?[0-9]+)?)"


def TestCase(archive, mask, full, root="Unified", workbook=WORKBOOK, attempt=1):
    """Проверяет вход, шесть усилий в исходной точке, причину завершения и общий счётчик."""
    folder = f"{root}/Cases/{'full' if full else 'peak'}-{mask:02d}-{attempt}/"

    def TestRead(name):
        return json.loads(archive.read(folder + name + ".json"))

    row, audit, run = map(TestRead, ("Entry", "Audit", "InputToResults"))
    assert audit["source"].lower() == run["source"].lower() == workbook
    assert audit["entry"] == row and audit["verified_components"] == 314
    assert run["mask"] == row["mask"] == mask and run["full"] == full
    assert row["attempt"] == attempt
    assert run["integrationMode"] == "User" and run["forcePointTarget"] == 100
    assert run["hoopSpacing"] == 37.5 and run["compressionLimit"] == .001
    assert run["dropPercent"] == (None if full else 5.)
    assert row["confirmed"] and row["actual_points"] == [100] and row["return_code"] == 0
    assert 0. < row["seconds"] <= row["budget"] == run["searchSeconds"] == (240 if full else 120)
    config, results = audit["config"], audit["results"]
    assert (config["B13"], config["B14"], config["I13"]) == (15., -20., "Tension")
    assert tuple(config[k + "71"] for k in "IJKNOP") == LOADS
    flags = [int(config.get(k + "71", 0)) for k in "QRSTUV"]
    assert flags == [(mask >> i) & 1 for i in range(6)]
    assert results["AD49"] == row["direct_status"] == results["AZ49"] == row["status"] == "OK"
    name = row["path"]
    label = {6: "Mxy", 7: "NMxy", 63: "All6"}.get(mask, f"({name})" if "+" in name else name)
    assert results["AI49"] == row["reason"] and results["AJ49"] == "λ*" + label
    factor = row["factor"]
    assert results["AL49"] == results["AY49"] == factor > 0.
    efforts = [results["A" + k + "49"] for k in "MNOPQR"]
    assert efforts == row["efforts"]
    for load, scaled, value in zip(LOADS, flags, efforts):
        assert abs(value - load * (factor if scaled else 1.)) < 1.e-9
    report = archive.read(folder + "RC_Section_NDM_execution_report.txt").decode("utf-16")
    assert "повтор ASD" not in report
    seconds, = re.findall("Поиск подтверждён за " + NUMBER + " с от начала", report)
    assert abs(float(seconds) - row["seconds"]) < 1.e-9
    if "спад" in row["reason"]:
        assert not full
        pattern = ("После пика " + NUMBER + " достигнуто " + NUMBER +
                   r"\. Неопределённости равновесий " + NUMBER + " и " + NUMBER + r"\.")
        pair, = re.findall(pattern, report)
        peak, tail, upper, lower = map(float, pair)
        assert abs(peak - factor) < 1.e-9 and 0. <= upper < peak and lower >= 0.
        assert tail + lower <= .95 * (peak - upper) + 1.e-10
    else:
        usage, = re.findall(r"Материал 2, точка \d+, станция -?\d+, использование " + NUMBER, report)
        assert .99 <= float(usage) <= 1.
    return row


def TestRun():
    """Сравнивает принятые максимумы с пилотной историей и прежним расчётом с уточнением."""
    path = DIRECTORY / "CoupledASDUnifiedUser100_20261216.zip"
    old = DIRECTORY / "CoupledASDDeferredAll63User100_20261216.zip"
    assert sha256(path.read_bytes()).hexdigest() == "85cfadd99f70480fd2010b51bb392f99cc875630b015abe33893e2e274c25094"
    assert sha256(old.read_bytes()).hexdigest() == "338a2eec616ad943c3c2f06e85b7ab188a4540b4dd10a039097bb6fb4c5206d0"
    with ZipFile(path) as archive, ZipFile(COMMON["COMMON"]) as pilot, ZipFile(old) as previous:
        COMMON["TestManifest"](archive)
        COMMON["TestManifest"](pilot)
        proof = json.loads(archive.read("Unified/Build/Verified.json"))
        assert proof["build"]["WorkbookSHA256"].lower() == WORKBOOK
        assert proof["all_314_decoded_stored_and_live_modules_verified"] and proof["defined_names_unchanged"]
        assert proof["saved_code_matches_projection_sources"] and len(proof["worksheet_layout_checks"]) == 5
        quick = {i: TestCase(archive, i, False) for i in range(1, 64)}
        full = {i: TestCase(archive, i, True) for i in FULL}
        for mask in COMMON["MASKS"]:
            data = pilot.read(f"SinglePass/Cases/peak-{mask:02d}-1/TestFirstPass.bin")
            states = np.frombuffer(data, "<f8", offset=4).reshape(int.from_bytes(data[:4], "little"), 62)
            assert quick[mask]["factor"] == states[states[:, 0] == 1., 1].max()
        for i in FULL:
            if "спад" not in quick[i]["reason"]:
                assert quick[i]["factor"] == full[i]["factor"]
            else:
                assert quick[i]["factor"] <= full[i]["factor"]
        baseline = {i: json.loads(previous.read(f"Series/peak-{i:02d}-1.json")) for i in quick}
        pairs = {i: 100. * (quick[i]["factor"] / before["factor"] - 1.) for i, before in baseline.items()
                 if before["confirmed"] and "спад" in before["reason"] and "спад" in quick[i]["reason"]}
        assert len(pairs) == 17 and sum(abs(x) <= 3. for x in pairs.values()) == 16
        assert min(pairs, key=pairs.get) == 22 and max(pairs, key=pairs.get) == 48
        assert sum(r["confirmed"] for r in baseline.values()) == 55
        print("Excel", len(quick), "full", len(full), "same peaks as pilot", len(COMMON["MASKS"]),
              "drop stops", sum("спад" in r["reason"] for r in quick.values()))
        print("paired drops", len(pairs), "observed deviations (%)", min(pairs.values()), max(pairs.values()))
        return quick, full, baseline


if __name__ == "__main__":
    TestRun()
