"""ДЛЯ ТЕСТОВ. Сверка осей реальных диаграмм Excel с полем трёх станций и принятыми состояниями."""
from hashlib import sha256
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile
import json
import xml.etree.ElementTree as ET
import numpy as np


API = run_path(str(Path(__file__).with_name("Test-CoupledASDDesignRamp.py")))
BRIDGE = API["BRIDGE"]
DIRECTORY = BRIDGE["DIRECTORY"]
ARCHIVE = DIRECTORY / "CoupledASDLoadChartAxis_20261216.zip"


def TestMetric():
    """Восстанавливает интеграл тензорной нормы независимо от экспортированной VBA координаты."""
    with ZipFile(BRIDGE["SOURCE"]) as source:
        def TestRead(name):
            return source.read(BRIDGE["CASE"] + "/Independent/Inputs/" + name + ".bin")

        return BRIDGE["AUDIT"]["TestStrainMetric"](TestRead("Points"), TestRead("Operators"))


def TestCoordinates(fields, metric):
    """Начинает в нулевом поле. Каждый принятый шаг добавляет неотрицательную длину."""
    changes = np.diff(fields[:, 2:], axis=0, prepend=np.zeros((1, 60)))
    return 1000. * np.cumsum(np.linalg.norm(changes @ metric.T, axis=1))


def TestChart(archive, reference, key, mode, samples, metric):
    """Сверяет сохранённые ряды с COM до и после двух переключений. Маркеры сверяются отдельно."""
    prefix = f"{key}/Cases/{mode}-22-1/"
    config = json.loads(archive.read(key + "/AxisConfig.json"))
    assert config["Key"] == "Coupled.LoadChartAxis" and config["Default"] == "Strain"
    assert config["Address"] == "$A$3:$E$163" and config["List"].split(config["Separator"]) == ["Strain", "Point"]
    proof = json.loads(archive.read(key + "/Verified.json"))
    assert proof["only_system_range_extended"] and proof["all_314_decoded_stored_and_live_modules_verified"]
    assert len(proof["actual_live_hashes"]) == 314 and len(proof["worksheet_layout_checks"]) == 5
    book = proof["build"]["WorkbookSHA256"].lower()
    row = API["FORWARD"]["UNIFIED"]["TestCase"](archive, 22, mode == "full", key, book)
    first, point, last = samples
    assert [s["Choice"] for s in samples] == ["Default", "Point", "Strain"]
    assert first["Title"] == last["Title"] == "Накопленное изменение поля деформаций, ‰"
    assert point["Title"] == "Номер принятой точки ветви"
    assert first["Series"] == last["Series"]
    assert all(x["Limit"] == row["factor"] and x["Validation"] == config["List"] for x in samples)
    saved = ET.fromstring(archive.read(prefix + "Chart.xml"))
    assert first["Title"] in "".join(saved.itertext())
    for xml, line, alt in zip(saved.findall(".//{*}ser"), first["Series"], point["Series"], strict=True):
        assert line["Y"] == alt["Y"] and line["Name"] == alt["Name"]
        assert not line["Smooth"] and not alt["Smooth"]
        for axis in ("X", "Y"):
            coords = [float(v.text) for v in xml.findall("{*}" + axis.lower() + "Val//{*}v")]
            np.testing.assert_allclose(coords, line[axis], rtol=2.e-14, atol=1.e-14)
    shared = key == "RampPilotAxis"
    parent = "RampPilot" if shared else "ForwardTrace"
    path = f"{parent}/Cases/{mode}-22-1/"
    fields = {}
    for file in ("TestDirect.bin", "TestFirstPass.bin"):
        raw = reference.read(path + file)
        if shared:
            assert raw == archive.read(prefix + file)
        fields[file] = API["TestFields"](raw)
    direct, load = fields.values()
    assert load[:, 1].max() == row["factor"]
    assert first["Series"][-1]["Y"] == [row["factor"]]
    if mode == "peak":
        assert load[-1, 1] < .95 * row["factor"]
    if shared:
        source = [(load, np.arange(len(load))), (load, [len(direct) - 1]), (load, [load[:, 1].argmax()])]
    else:
        source = []
        for history, index in ((direct, len(direct) - 1), (load, load[:, 1].argmax())):
            source.extend([(history, np.flatnonzero(history[:, 1] == 0.)),
                           (history, np.flatnonzero(history[:, 0] == 1.)), (history, [index])])
    error = 0.
    for (history, idx), line, alt in zip(source, first["Series"], point["Series"], strict=True):
        expected = TestCoordinates(history, metric)[idx]
        np.testing.assert_allclose(line["X"], expected, rtol=1.e-12, atol=1.e-14)
        np.testing.assert_array_equal(alt["X"], np.asarray(idx) + 1)
        error = max(error, float(np.max(np.abs(np.array(line["X"]) - expected))))
    print(key, mode, "peak", row["factor"], "states", len(load), "max axis error (permille)", error)


def TestRun():
    """Проверяет обе истории, обе остановки, оба носителя и чтение записей без координат поля."""
    assert sha256(ARCHIVE.read_bytes()).hexdigest() == "58d154a5f98048d0d24e4747fe768eb9851463851311e5b7f3356c426a954ff7"
    metric = TestMetric()
    with ZipFile(ARCHIVE) as archive:
        API["FORWARD"]["UNIFIED"]["COMMON"]["TestManifest"](archive)
        cases = json.loads(archive.read("AxisChecks/Checks.json"))
        assert len(cases) == 12
        for key, name in (("ForwardAxis", "CoupledASDForwardTurn"), ("RampPilotAxis", "CoupledASDDesignRamp")):
            with ZipFile(DIRECTORY / f"{name}_20261216.zip") as reference:
                for mode in ("full", "peak"):
                    subset = [r for r in cases if r["Group"] == key and r["Mode"] == mode]
                    TestChart(archive, reference, key, mode, subset, metric)
        file_rows = json.loads(archive.read("AxisFileChecks/Checks.json"))
        excel_rows = [r for r in cases if r["Group"] == "ForwardAxis" and r["Mode"] == "peak"]
        assert len(file_rows) == 3 and len(archive.read("AxisFileChecks/SnapshotSHA256.txt").decode("utf-8-sig").strip()) == 64
        for saved, live in zip(file_rows, excel_rows, strict=True):
            for name in ("Limit", "Choice", "Series", "Title"):
                assert saved[name] == live[name]
        old = json.loads(archive.read("AxisFallbackChecks/Checks.json"))
        assert old["Title"] == "Номер принятой точки ветви" and old["Points"] == list(range(4, 47))


if __name__ == "__main__":
    TestRun()
