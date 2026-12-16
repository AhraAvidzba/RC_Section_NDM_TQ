"""ДЛЯ ТЕСТОВ. Сверка 63 масок по значениям из сохранённых книг Excel и прошлой серии."""
from collections import Counter
from hashlib import sha256
import json
from math import isclose, isfinite
from pathlib import Path
import re
from zipfile import ZipFile


DIRECTORY = Path(__file__).resolve().parents[2] / "tests" / "fixtures"
BUILD = "da3b1e0d4a943f86ed41072f9c3a8285796b10592c54249fef9038a915474832"
COMPONENTS = ("N", "Mx", "My", "T", "Qx", "Qy")


def TestWorkbook(proof):
    """Проверяет соответствие диапазонов Config и Results с учётом точки приложения нагрузки."""
    row = proof["entry"]
    config, output = proof["config"], proof["results"]
    assert proof["source"].lower() == BUILD and proof["verified_components"] == 314
    assert (config["I6"], config["I7"], config["I13"]) == ("kN", "kN*m", "Tension")
    assert (config["B13"], config["B14"]) == (15., -20.)
    assert (config["B161"], config["B162"]) == ("User", 100.)
    assert config["I149"] == .001 and config["I151"] == row["budget"]
    assert config.get("I150") == (None if row["mode"] == "full" else 5.)
    assert row["budget"] == (240 if row["mode"] == "full" else 120)
    flags = [config.get(col + "71", 0.) for col in "QRSTUV"]
    assert all(v in (0., 1.) for v in flags)
    mask = sum(1 << i for i, flag in enumerate(flags) if flag)
    assert 1 <= mask <= 63 and mask == row["mask"]
    path = "+".join(c for c, scaled in zip(COMPONENTS, flags) if scaled)
    assert path == row["path"]
    short = {6: "Mxy", 7: "NMxy", 63: "All6"}.get(mask, f"({path})" if "+" in path else path)
    assert output["AJ49"] == "λ*" + short
    assert output["AD49"] == row["direct_status"] == "OK"
    assert output["AZ49"] == row["status"] and output["AI49"] == row["reason"]
    loads = [config[col + "71"] for col in "IJKNOP"]
    assert loads == [-100., -8., 3., 1., 12., -9.]
    if not row["confirmed"]:
        assert row["status"] in ("TimeOut", "NumFail") and row["factor"] is None
        assert all("A" + col + "49" not in output for col in "LMNOPQRY")
        assert "не подтверждён" in row["reason"]
        return 0.
    assert row["status"] == "OK" and 0. < row["seconds"] <= row["budget"]
    factor = output["AL49"]
    assert factor > 0. and isfinite(factor) and factor == row["factor"] == output["AY49"]
    assert len(row["efforts"]) == 6 and row["actual_points"] == [100]
    error = 0.
    for col, value, flag, reported in zip("MNOPQR", loads, flags, row["efforts"]):
        expected = value * factor if flag else value
        actual = output["A" + col + "49"]
        assert isclose(actual, expected, rel_tol=1.e-13, abs_tol=1.e-11) and actual == reported
        error = max(error, abs(actual - expected))
    return error


def TestCompare(proofs):
    """Сравнивает все первые запуски с последними проверенными результатами предыдущей версии."""
    old = DIRECTORY / "CoupledASDConstraintRestartAll63User100_20261216.zip"
    assert sha256(old.read_bytes()).hexdigest() == "02ad1fddffbb7e413208d6e779b991e9189c37b0125fda47b63fc70a523af794"
    with ZipFile(old) as archive:
        prior = json.loads(archive.read("Series/Verification.json"))["tests"]
    previous = {(r["mode"], r["mask"]): r for r in prior}
    assert len(previous) == 126
    assert len(proofs) == len({p["entry"]["folder"] for p in proofs})
    error = max(TestWorkbook(p) for p in proofs)
    lookup = {p["entry"]["folder"]: p["entry"] for p in proofs}
    summary = dict(checked=len(proofs), maximum_output_difference=error)
    for mode in ("full", "peak"):
        first = [lookup[f"{mode}-{mask:02d}-1"] for mask in range(1, 64)]
        repetitions = [r for r in lookup.values() if r["mode"] == mode and r["attempt"] == 2]
        assert all(lookup[f"{mode}-{r['mask']:02d}-1"]["status"] == "TimeOut" for r in repetitions)
        changed, newly_confirmed, lost, open_masks = {}, [], [], []
        for row in first:
            mask = row["mask"]
            old = previous[mode, mask]
            if not row["confirmed"]:
                open_masks.append(mask)
                if old["confirmed"]:
                    lost.append(mask)
            elif not old["confirmed"]:
                newly_confirmed.append(mask)
            elif old["factor"] != row["factor"] or old["efforts"] != row["efforts"]:
                changed[mask] = 100. * (row["factor"] / old["factor"] - 1.)
        assert not lost
        if mode == "full":
            assert not open_masks and newly_confirmed == [20, 44, 50] and list(changed) == [18]
            assert .66 < changed[18] < .68
        else:
            assert open_masks == [24, 32, 40, 44, 50, 52, 60, 62] and not changed and not newly_confirmed
        summary[mode] = dict(first=Counter(r["status"] for r in first), open_first=open_masks,
                             recovered=newly_confirmed, changed_percent=changed,
                             repeat=Counter(r["status"] for r in repetitions))
    return summary


def TestCaseRecord(row, read):
    """Проверяет геометрию, отчёт и данные VBA независимо от общего комментария на Results."""
    report = json.loads(read("InputToResults.json"))
    assert report["mask"] == row["mask"] and report["full"] == (row["mode"] == "full")
    assert report["dropPercent"] == (None if report["full"] else 5.)
    assert (report["compressionLimit"], report["hoopSpacing"]) == (.001, 37.5)
    assert (report["integrationMode"], report["forcePointTarget"]) == ("User", 100)
    assert report["searchSeconds"] == row["budget"] and report["source"].lower() == BUILD
    strength = report["strength"][2]
    assert (strength[29], strength[34], strength[51]) == ("OK", row["reason"], row["status"])
    assert strength[37:44] == [row["factor"], *row["efforts"]] and strength[50] == row["factor"]

    geometry = json.loads(read("GeometryReadback.json"))
    concrete = [item for item in geometry if item[2] == "Concrete"]
    bars = [item for item in geometry if item[2] == "Rebar"]
    assert len(concrete) == 100 and len(bars) == 4
    assert {(c[3], c[4]) for c in concrete} == {(15 + 30*i, 25 + 50*j) for i in range(10) for j in range(10)}
    assert all(c[7:9] == [30., 50.] and isclose(c[5], .0015) for c in concrete)
    assert {(b[3], b[4], b[9]) for b in bars} == {(x, y, 20.) for x in (48., 252.) for y in (48., 452.)}

    log = read("RC_Section_NDM_execution_report.txt").decode("utf-16")
    if not row["confirmed"]:
        assert row["status"] in log and "не подтверждён" in log
        return row["status"]
    if "предел деформации бетона при сжатии." in log.lower():
        uses = [float(v) for v in re.findall(
            r"(?:Материал 2, точка \d+, станция -?\d+, использование |использование сжатия |"
            r"фактическое отношение деформации к пределу=)([0-9.E+-]+)", log)]
        assert uses and all(.99 <= v <= 1. for v in uses), row["folder"]
        return "concrete_compression"
    drops = re.findall(r"Первый пик(?:; подтверждён|:) спад ([0-9.]+)%", log)
    assert not report["full"] and drops and all(float(v) >= 5. for v in drops)
    return "peak_drop"


def TestStopComparison(proofs, read):
    """Сравнивает λ по одинаковым и различающимся критериям остановки первой попытки."""
    criteria, first = {}, {}
    for proof in proofs:
        row = proof["entry"]
        folder = row["folder"]
        end = TestCaseRecord(row, lambda name: read(folder + "/" + name))
        if row["attempt"] == 1:
            criteria[row["mode"], row["mask"]] = end
            first[row["mode"], row["mask"]] = row["factor"]
    assert Counter(criteria["full", i] for i in range(1, 64)) == {"concrete_compression": 63}
    counts = Counter(criteria["peak", i] for i in range(1, 64))
    assert counts == {"concrete_compression": 38, "peak_drop": 17, "TimeOut": 8}
    result = {}
    for end in ("concrete_compression", "peak_drop"):
        delta = {i: 100. * (first["peak", i] / first["full", i] - 1.) for i in range(1, 64)
                 if criteria["peak", i] == end}
        result[end] = dict(count=len(delta), min_percent=min(delta.values()), max_percent=max(delta.values()),
                           largest_difference_mask=max(delta, key=lambda i: abs(delta[i])))
    return result


def TestArchive():
    """Проверяет архив после завершения отдельных повторов с сохранением обоих исходов."""
    source = DIRECTORY / "CoupledASDDeferredAll63User100_20261216.zip"
    with ZipFile(source) as archive:
        manifest = json.loads(archive.read("Manifest.json"))
        assert len(manifest) == len(archive.namelist()) - 1 == len({r["path"] for r in manifest})
        for entry in manifest:
            name = entry["path"]
            assert Path(name).suffix.lower() in (".py", ".ps1", ".json", ".log", ".txt")
            data = archive.read(name)
            assert sha256(data).hexdigest() == entry["sha256"] and len(data) == entry["bytes"]
        summary = json.loads(archive.read("Series/Verification.json"))
        proofs = [json.loads(archive.read(name)) for name in archive.namelist() if name.startswith("Audit/")]
        assert len(proofs) == summary["saved_workbooks_checked"] == 134
        for proof in proofs:
            row = proof["entry"]
            assert row == json.loads(archive.read(f"Series/{row['folder']}.json"))
        results = TestCompare(proofs)
        results["first_comparison"] = TestStopComparison(proofs, lambda name: archive.read("Series/" + name))
        assert len(summary["tests"]) == 126
        for row in summary["tests"]:
            expected = 2 if row["mask"] in results[row["mode"]]["open_first"] else 1
            assert row["attempt"] == expected and row == json.loads(archive.read(f"Series/{row['folder']}.json"))
        return results


if __name__ == "__main__":
    print(json.dumps(TestArchive(), indent=2))
