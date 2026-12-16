"""ДЛЯ ТЕСТОВ. Сверяет два этапа нагружения и оба критерия на исходном прямоугольнике ASD."""
from hashlib import sha256
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import json
import numpy as np
import xml.etree.ElementTree as ET


FORWARD = run_path(str(Path(__file__).with_name("Test-CoupledASDForwardTurn.py")))
BRIDGE = FORWARD["BRIDGE"]
LOADS = np.array([-100000., -8.e6, 3.e6, 1.e6, 12000., -9000.])


def TestTransfer(values):
    """Переносит сначала отмеченные, затем фиксированные усилия без вызова кода книги."""
    n, mx, my, torsion, qx, qy = values
    return np.array([n, mx - 20. * n, my + 15. * n, torsion + 15. * qy + 20. * qx, qx, qy])


def TestFields(data):
    """Читает все коэффициенты сплайнов без округления и сортировки."""
    result = np.frombuffer(data, "<f8", offset=4).reshape(int.from_bytes(data[:4], "little"), 62)
    assert np.isfinite(result).all()
    return result


def TestChart(data, rows, goal, peak):
    """Сверяет линии и маркеры с бинарными контрольными полями книги, включая спуск после максимума."""
    chart = ET.fromstring(data)
    series = chart.findall(".//{*}ser")
    assert len(series) == 3, [s.findtext("{*}tx/{*}v") for s in series]
    assert [s.findtext("{*}tx/{*}v") for s in series] == ["Нагружение", "Заданное НДС (λ = 1)", "Подтверждённый максимум"]
    assert "Множитель нагрузки λ" in "".join(chart.itertext())
    for line, indices in zip(series, (np.arange(len(rows)), [goal], [peak]), strict=True):
        for axis, ref in [("xVal", np.array(indices) + 1), ("yVal", rows[indices, 1])]:
            values = [float(node.text) for node in line.findall("{*}" + axis + "//{*}v")]
            np.testing.assert_allclose(values, ref, rtol=2.e-14, atol=1.e-14)


def TestRamp(read, mask, mode, native):
    """Контролирует пропорциональную часть и отсутствие переключения обратно при разгрузке."""
    direct = TestFields(read("TestDirect.bin"))
    rows = TestFields(read("TestFirstPass.bin"))
    assert np.array_equal(direct, rows[:len(direct)])
    goal = len(direct) - 1
    assert np.all(direct[:, 0] == direct[:, 1]) and (np.diff(direct[:, 1]) > 0.).all()
    assert direct[goal, 1] == 1. and (rows[goal:, 0] == 1.).all()
    assert np.all(rows[goal + 1:, 1] >= 0.) and rows[goal + 1, 1] > 1.
    peak = goal + int(rows[goal:, 1].argmax())
    entry = json.loads(read("Entry.json"))
    assert entry["confirmed"] and rows[peak, 1] == entry["factor"]
    assert entry["direct_status"] == "OK" and entry["status"] == "OK" and entry["mask"] == mask
    assert entry["seconds"] <= entry["budget"] == (240 if mode == "full" else 120)
    TestChart(read("Chart.xml"), rows, goal, peak)
    flags = np.array([bool(mask & (1 << i)) for i in range(6)])
    offset, direction = TestTransfer(LOADS * ~flags), TestTransfer(LOADS * flags)
    assert np.array_equal(offset + direction, TestTransfer(LOADS))
    target = rows[:, :1] * offset + rows[:, 1:2] * direction
    assert np.allclose(target[:goal+1], direct[:, 1:2] * TestTransfer(LOADS), rtol=1.e-14, atol=1.e-8)
    expected = LOADS * np.where(flags, rows[peak, 1], 1.) / [1000., 1.e6, 1.e6, 1.e6, 1000., 1000.]
    np.testing.assert_allclose(entry["efforts"], expected, rtol=1.e-13, atol=1.e-10)
    if "спад" in entry["reason"]:
        assert mode == "peak" and rows[-1, 1] <= .95 * rows[peak, 1]
    print(mask, mode, "target", goal+1, "states", len(rows), "peak", rows[peak, 1], "last", rows[-1, 1], flush=True)
    if native:
        with TemporaryDirectory() as td, ZipFile(BRIDGE["SOURCE"]) as source:
            model, _, _, _ = BRIDGE["TestFixture"](source, Path(td))
            model.offset, model.direction = offset, direction
            proof = BRIDGE["REFERENCE"]["verify_sequence"](
                model, rows[:, 2:].copy(), rows[:, :2].copy(), .02, 0, Path(td) / "Native",
                componentwise_terminal=True)
            assert proof["verified_states"] == len(rows) and proof["maximum_residual_ratio"] <= 1.
            assert proof["peak"]["lambda"] == entry["factor"]
            assert (proof["terminal"] is None) == ("спад" in entry["reason"])
            print("native", mask, mode, proof["maximum_residual_ratio"], flush=True)
    return direct, rows

def TestSeries(archive, reference, native=False):
    """Проверяет неизменность всего НДС до единицы при смене флажков, длины истории и заданного критерия."""
    initial = None
    tests = FORWARD["UNIFIED"]
    baseline, complete = reference
    for root, digest in (("LivePrefix", "c1b6fe03366836db5c65b55d2a351e4fe4ee76affb387071a3ad7247323fca6e"),
                         ("RampPilot", "b9fc285c562a8cff206b3a498869c9cdce00c876575205762fd3be21fb4bee45")):
        proof = json.loads(archive.read(root + "/Build/Verified.json"))
        assert proof["build"]["WorkbookSHA256"].lower() == digest
        assert proof["all_314_decoded_stored_and_live_modules_verified"]
        assert proof["saved_code_matches_projection_sources"] and len(proof["worksheet_layout_checks"]) == 5
        assert proof["defined_names_unchanged"]
        series = json.loads(archive.read(root + "/First/Latest.json"))
        masks = (22, 63, 7, 44, 1, 16) if root == "LivePrefix" else (22, 63, 7, 2, 44)
        assert [(r["mask"], r["mode"]) for r in series] == [(i, m) for i in masks for m in ("full", "peak")]
        count, largest = 0, 0.
        for mask in masks:
            histories = {}
            for mode in ("full", "peak"):
                base = (complete if mode == "full" else baseline)[mask]
                record = next(r for r in series if r["mode"] == mode and r["mask"] == mask)
                sample = tests["TestCase"](archive, mask, mode == "full", root, digest, record["attempt"])
                assert sample == record and sample["reason"] == base["reason"]
                folder = root + "/Cases/" + record["folder"] + "/"
                report = archive.read(folder + "RC_Section_NDM_execution_report.txt").decode("utf-16")
                assert report.count("Прямое НДС на общей ветви при lambda = 1.") == 1
                if root == "LivePrefix":
                    assert sample["factor"] == base["factor"]
                    continue

                def TestRead(name):
                    return archive.read(folder + name)

                direct, history = TestRamp(TestRead, mask, mode, native)
                if initial is None:
                    initial = direct
                assert np.array_equal(initial, direct)
                histories[mode] = history
                largest = max(largest, abs(sample["factor"] / base["factor"] - 1.))
                count += len(history)
            if histories:
                full, fast = histories["full"], histories["peak"]
                assert np.array_equal(fast, full[:len(fast)])
                if mask == 22:
                    assert len(fast) == 33 and len(full) == 39
                    assert np.max(fast[:, 1]) < full[-1, 1] and fast[-1, 1] < .95 * np.max(fast[:, 1])
                else:
                    assert np.array_equal(full, fast)
        print(root, "cases", len(series), "recorded states", count, "max relative change", largest)
    return initial


def TestRun(native=False):
    """Использует одни и те же отпечатки контрольных книг для проверки обоих критериев."""
    reference = run_path(str(Path(__file__).with_name("Test-CoupledASDForwardFull.py")))["TestRun"]()
    path = BRIDGE["DIRECTORY"] / "CoupledASDDesignRamp_20261216.zip"
    assert sha256(path.read_bytes()).hexdigest() == "66babb8f077077d0ee7ad5dd11b931b844a9724533cba374c777cdb6c1b79c8e"
    with ZipFile(path) as archive:
        FORWARD["UNIFIED"]["COMMON"]["TestManifest"](archive)
        TestSeries(archive, reference, native)


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--native", action="store_true", help="Повторить каждое поле с материалом OpenSees.")
    TestRun(parser.parse_args().native)
