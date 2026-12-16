"""ДЛЯ ТЕСТОВ. Сравнение полного продолжения и остановки по спаду для всех 63 масок после проверки разгрузки."""
from hashlib import sha256
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile
import json


UNIFIED = run_path(str(Path(__file__).with_name("Test-CoupledASDUnifiedUser100.py")))
DIRECTORY = UNIFIED["DIRECTORY"]
WORKBOOK = "53b36722b3f0bce3f1c0ede98de01d8b8ccd4f00b3aa5c9e7dee4651b5d5c818"
FULL = DIRECTORY / "CoupledASDForwardFull_20261216.zip"
QUICK = DIRECTORY / "CoupledASDForwardTurn_20261216.zip"
PREVIOUS = DIRECTORY / "CoupledASDDeferredAll63User100_20261216.zip"


def TestStop(archive, mask, attempt):
    """Тайм-аут не подтверждает максимум даже на нисходящей ветви."""
    base = f"Forward/Cases/full-{mask:02d}-{attempt}/"
    row = json.loads(archive.read(base + "Entry.json"))
    audit = json.loads(archive.read(base + "Audit.json"))
    run = json.loads(archive.read(base + "InputToResults.json"))
    assert audit["entry"] == row and audit["source"] == WORKBOOK and audit["verified_components"] == 314
    assert row["attempt"] == attempt and row["mask"] == mask and row["direct_status"] == "OK"
    assert row["status"] == audit["results"]["AZ49"] == "TimeOut" and not row["confirmed"]
    assert row["reason"].startswith("TimeOut") and "предел" in row["reason"]
    assert row["factor"] is None and all(x is None for x in row["efforts"])
    assert not any("A" + col + "49" in audit["results"] for col in "LMNOPQRY")
    assert run["full"] and run["dropPercent"] is None and run["searchSeconds"] == row["budget"] == 240
    print("TimeOut", mask, attempt, row["reason"])


def TestSeries(archive, quick, previous):
    """Различает совпадение силы на пике и условие прекращения нагружения."""
    rows = {22: UNIFIED["TestCase"](quick, 22, True, "Forward", WORKBOOK)}
    first = {i: UNIFIED["TestCase"](quick, i, False, "Forward", WORKBOOK) for i in range(1, 64)}
    for group in ("FullHeavy", "FullOther"):
        setup = json.loads(archive.read(f"Forward/{group}/Inputs.json"))
        latest = json.loads(archive.read(f"Forward/{group}/Latest.json"))
        assert setup["source_sha256"] == WORKBOOK and setup["modes"] == ["full"]
        assert [x["mask"] for x in latest] == setup["masks"]
        for item in latest:
            i, attempt = item["mask"], item["attempt"]
            assert i not in rows
            for j in range(1, attempt):
                TestStop(archive, i, j)
            rows[i] = UNIFIED["TestCase"](archive, i, True, "Forward", WORKBOOK, attempt)
            assert rows[i] == item
    assert set(rows) == set(first) == set(range(1, 64))
    previous_rows = {i: json.loads(previous.read(f"Series/full-{i:02d}-1.json")) for i in rows}
    deviations = {}
    for i, row in rows.items():
        assert row["confirmed"] and previous_rows[i]["confirmed"]
        if "спад" in first[i]["reason"]:
            assert first[i]["factor"] <= row["factor"]
        else:
            assert first[i]["factor"] == row["factor"]
        group = quick if i == 22 else archive
        report = group.read("Forward/Cases/" + row["folder"] + "/RC_Section_NDM_execution_report.txt").decode("utf-16")
        assert "Материал 2" in report and "предел 0.001" in report
        deviations[i] = 100. * (row["factor"] / previous_rows[i]["factor"] - 1.)
    print("full", len(rows), "first attempts", sum(row["attempt"] == 1 for row in rows.values()),
          "quick", len(first), "early drop", sum("спад" in row["reason"] for row in first.values()))
    print("full changes (%)", {i: round(v, 7) for i, v in deviations.items() if v != 0.})
    assert max(map(abs, deviations.values())) < 3.
    return first, rows


def TestRun():
    """Повторяет проверку по сохранённой проекции реальных книг, без повторного запуска Excel."""
    assert sha256(QUICK.read_bytes()).hexdigest() == "9bc8f211d6cb2d4876907b1d1e1bf127d1f4ff1a76ea9c7af6ec2f441433b69f"
    assert sha256(PREVIOUS.read_bytes()).hexdigest() == "338a2eec616ad943c3c2f06e85b7ab188a4540b4dd10a039097bb6fb4c5206d0"
    assert sha256(FULL.read_bytes()).hexdigest() == "c13beb052155a18ea8dc041721aeb393ff1a0a9b7503ab24567b70c8daa57f60"
    with ZipFile(FULL) as archive, ZipFile(QUICK) as quick, ZipFile(PREVIOUS) as previous:
        for book in (quick, archive):
            UNIFIED["COMMON"]["TestManifest"](book)
            proof = json.loads(book.read("Forward/Build/Verified.json"))
            assert proof["build"]["WorkbookSHA256"].lower() == WORKBOOK
            assert proof["all_314_decoded_stored_and_live_modules_verified"]
        return TestSeries(archive, quick, previous)


if __name__ == "__main__":
    TestRun()
