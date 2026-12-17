"""ДЛЯ ТЕСТОВ. Сверяет два расчёта одной геометрии при повороте или отражении нагрузки."""

import argparse
import json
import math
from pathlib import Path
from runpy import run_path
from xml.etree import ElementTree as ET
from zipfile import ZipFile


CHECK = run_path(str(Path(__file__).with_name("Test-CoupledASDWorksheetCriteria.py")))


def read_sheet(package, index, strings, columns, rows=None):
    """Читает только заданные столбцы проверочной книги."""
    sheet = ET.fromstring(package.read(f"xl/worksheets/sheet{index}.xml"))
    for row in sheet.find("{*}sheetData"):
        number = int(row.get("r"))
        if rows is not None and number not in rows:
            continue
        cells = {}
        for cell in row.findall("{*}c"):
            column = cell.get("r").rstrip("0123456789")
            if column not in columns:
                continue
            value = cell.findtext("{*}v")
            if value is None:
                continue
            kind = cell.get("t", "n")
            if kind == "s":
                value = strings[int(value)]
            elif kind == "n":
                value = float(value)
            cells[column] = value
        yield number, cells


def read_geometry(book, loads, offset, mask):
    with ZipFile(book) as package:
        strings = ["".join(entry.itertext()) for entry in ET.fromstring(package.read("xl/sharedStrings.xml"))]
        sheets = ET.fromstring(package.read("xl/workbook.xml")).find("{*}sheets")
        assert sheets[0].get("name") == "Config" and sheets[4].get("name") == "Results"
        config = dict(read_sheet(package, 1, strings, set("BIJKNOPQRSTUV"), {13, 14, 71}))
        assert [config[13]["B"], config[14]["B"]] == offset
        assert [config[71][col] for col in "IJKNOP"] == loads
        assert [config[71].get(col, 0) for col in "QRSTUV"] == [(mask >> i) & 1 for i in range(6)]
        bars, points = [], []
        for row, cells in read_sheet(package, 5, strings, {"C", "D", "E", "J", "CM", "CO", "CP"}):
            if row > 156 and cells.get("C") == "Rebar":
                bars.append((cells["D"], cells["E"], cells["J"]))
            if cells.get("CM") == "COUPLED_FORCE_POINT":
                points.append((cells["CO"], cells["CP"]))
        return bars, points


def count_pairs(points, circle):
    """Учитывает координаты и, для арматуры, совпадение диаметров."""
    transformed = [(-y, x, *extra) if circle else (-x, y, *extra) for x, y, *extra in points]
    return sum(min(math.dist(p, q) for q in points) < 1.e-6 for p in transformed)


def mirror_counts(points):
    """Считает совпадения относительно каждой оси независимо от поворота нагрузки."""
    return [sum(min(math.dist((sx * x, sy * y), q) for q in points) < 1.e-6 for x, y in points)
            for sx, sy in ((-1, 1), (1, -1))]


def check_case(folder, circle, transformed, *, hollow_mask=32):
    """Сверяет отражение Qy и поворот All6, а также контрольный путь Qx без поворота."""
    assert hollow_mask in (16, 32) and (hollow_mask != 16 or not (circle or transformed))
    raw = json.loads((folder / "InputToResults.json").read_bytes())
    row = raw["strength"][2]
    book = folder / "Route.xlsm"
    mask = 63 if circle else hollow_mask
    loads, offset = [-100., -8., 3., 1., 12., -9.], [15., -20.]
    if transformed:
        if circle:
            loads, offset = [-100., 3., 8., 1., 9., 12.], [20., 15.]
        else:
            loads, offset = [-100., -8., -3., -1., -12., -9.], [-15., -20.]
    assert raw["loadsAtPoint"] == loads and raw["offset"] == offset and raw["mask"] == mask
    assert raw["recipe"] == ("Circle" if circle else "HollowRectangle")
    assert raw["full"] and raw["directStatus"] == row[51] == "OK", (folder, row[1])
    assert raw["integrationMode"] == "User" and raw["searchSeconds"] == 240
    bars, points = read_geometry(book, loads, offset, mask)
    assert len(bars) == (8 if circle else 28) and count_pairs(bars, circle) == len(bars)
    if circle:
        assert all(abs(math.hypot(x, y) - 200.) < 1.e-6 and diameter == 22. for x, y, diameter in bars)
    assert len(points) == raw["actualForcePointCount"] == len(set(points))
    assert .8 * raw["forcePointTarget"] <= len(points) <= 1.2 * raw["forcePointTarget"]
    factor = row[37]
    ultimate = [load * (factor if mask & (1 << i) else 1.) for i, load in enumerate(loads)]
    assert all(abs(a - b) < 1.e-9 for a, b in zip(row[38:44], ultimate, strict=True))
    curve, design, peak = CHECK["test_read_chart"](book)
    assert design in curve and design[1] == 1. and peak in curve and peak[1] == max(y for _, y in curve)
    assert math.isclose(peak[1], factor, rel_tol=1.e-13)
    data = (folder / "RC_Section_NDM_execution_report.txt").read_bytes()
    report = data.decode("utf-16" if data.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig")
    criterion = CHECK["test_termination"](dict(reason=row[34], mode="full"), report, curve, factor)
    area = math.pi * 250.**2 if circle else 500.*800. - 200.*500. - (4. - math.pi) * (60.**2 - 30.**2)
    equilibrium = CHECK["test_saved_equilibrium"](book, loads, ultimate, area, offset, area_rel_tol=1.e-8)
    return dict(source=raw["source"], loads=loads, offset=offset, mask=mask, target=raw["forcePointTarget"],
                points=points, bars=bars, point_pairs=count_pairs(points, circle), mirrors=mirror_counts(points),
                peak=factor, ultimate=ultimate,
                criterion=criterion, equilibrium=equilibrium, curve=curve)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("geometry", choices=("Circle", "HollowRectangle"))
    parser.add_argument("original", type=Path)
    parser.add_argument("transformed", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--require-mirrors", action="store_true", help="Проверить оба зеркальных соответствия всех узлов.")
    args = parser.parse_args()
    circle = args.geometry == "Circle"
    original = check_case(args.original, circle, False)
    transformed = check_case(args.transformed, circle, True)
    for field in ("source", "bars", "target", "points"):
        assert original[field] == transformed[field], field
    if args.require_mirrors:
        assert original["mirrors"] == [len(original["points"])] * 2, original["mirrors"]
    error = 100. * (transformed["peak"] / original["peak"] - 1.)
    result = dict(geometry=args.geometry, original=original, transformed=transformed, difference_percent=error)
    args.output.write_text(json.dumps(result, indent=2, allow_nan=False) + "\n", encoding="utf-8")
    print(args.geometry, len(original["points"]), original["peak"], transformed["peak"], error)


if __name__ == "__main__":
    main()
