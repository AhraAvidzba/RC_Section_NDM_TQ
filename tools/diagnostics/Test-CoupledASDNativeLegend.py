"""ДЛЯ ТЕСТОВ. Сверяет сохранённые в Excel ряды, подписи ромбов и отсутствие вставленных точек."""
import json
from pathlib import Path
from zipfile import ZipFile

import numpy as np


def TestNativeLegend():
    """Проверяет обе оси после записи и повторного чтения. Старые ряды служат независимым контролем координат."""
    path = Path(__file__).resolve().parents[2] / "tests/fixtures/CoupledASDNativeLegend_20261216.zip"
    with ZipFile(path) as evidence:
        views = json.loads(evidence.read("Checks.json"))
        baseline = json.loads(evidence.read("Before.json"))
        build = json.loads(evidence.read("NativeLegendBuildVerified20261216.json"))
        assert build["all_314_decoded_stored_and_live_modules_verified"]
        assert len(build["worksheet_layout_checks"]) == 5
    groups = {"RampPilotAxis", "RampPilotAxisFast", "ForwardAxis", "ForwardAxisFile", "RampPilotEarlyMx", "RampPilotEarlyBelow16"}
    assert len(views) == 12
    assert {(c["Group"], c["Choice"]) for c in views} == {(g, x) for g in groups for x in ("Strain", "Point")}
    for current in views:
        group, axis, lines = current["Group"], current["Choice"], current["Series"]
        if group.startswith("RampPilotEarly"):
            expected = 7 if group.endswith("Mx") else 15
            assert len(lines[0]["X"]) == expected
        else:
            previous = next(c for c in baseline if c["SHA"] == current["SHA"] and c["Choice"] == axis)
            for before, after in zip(previous["Series"], lines, strict=True):
                for key in ("X", "Y"):
                    np.testing.assert_array_equal(before[key], after[key])
        for series in lines:
            assert series["Count"] == len(series["Y"]) == len(series["X"])
            if series["Line"]:
                assert series["Smooth"] and series["Style"] == 8
                continue
            assert not series["Smooth"] and series["Style"] == 2 and series["Size"] == 11 and series["Count"] == 1
            x, y = series["X"][0], series["Y"][0]
            text = "Заданное НДС (λ = 1)" if y == 1 else f"Максимум (λ = {y:.3f})".replace(".", ",")
            assert series["Name"] == text, (group, series["Name"], text)
            assert any(line["Line"] and (x, y) in zip(line["X"], line["Y"]) for line in lines)
        if group == "RampPilotAxis":
            assert lines[0]["Count"] == 39 and lines[-1]["Y"] == [10.212727872284864]
        if group == "RampPilotAxisFast":
            peak = max(lines[0]["Y"])
            assert lines[0]["Count"] == 33 and lines[-1]["Y"] == [peak]
            assert lines[0]["Y"][-1] < .95 * peak
        print(group, axis, lines[-1]["Name"])


if __name__ == "__main__":
    TestNativeLegend()
