"""Проверяет входы одного прямоугольника при запуске через Config и напрямую через VBA."""
import argparse
import hashlib
import json
import math
import struct
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile


FIXTURES = Path(__file__).resolve().parents[2] / "tests" / "fixtures"
COMPONENTS = ("N", "Mx", "My", "T", "Qx", "Qy")
PARAMETERS = ("initial", "maximum", "absolute", "iterations", "relative", "Gt", "Gc", "length",
              "yieldRatio", "peak", "poisson", "Eb", "fc", "ft", "drop", "seconds",
              *(prefix + name for prefix in ("offset_", "direction_") for name in COMPONENTS))


def binary_table(data, width):
    rows = list(struct.iter_unpack("<" + "d" * width, data))
    if not rows or any(not math.isfinite(value) for row in rows for value in row):
        raise ValueError("Таблица содержит неконечное число или не содержит данных.")
    return rows


def compare_inputs(archive, route):
    def pair(file, other=None):
        return archive.read("Inputs/Fixture/" + file), archive.read("Inputs/" + route + "/" + (other or file))

    p, q = (struct.unpack("<28d", data) for data in pair("Parameters.bin"))
    if not all(map(math.isfinite, (*p, *q))):
        raise ValueError("Нечисловые параметры нагружения или материала.")
    changed = {key: (a, b) for key, a, b in zip(PARAMETERS, p, q, strict=True) if a != b}
    for fixture_name, sheet_name in (("Steel-A400.bin", "Steel-Rebar.bin"), ("Steel-A240.bin", "Steel-A240.bin")):
        a, b = pair(fixture_name, sheet_name)
        if a != b or len(binary_table(a, 2)) != 5:
            raise ValueError("Различаются диаграммы продольной или поперечной арматуры.")

    a, b = pair("Points.bin")
    if a[:8] != b[:8]:
        raise ValueError("Различается число точек.")
    concrete, total = struct.unpack_from("<ii", a)
    if not 0 < concrete < total or len(a) != 8 + 24 * total or len(b) != len(a):
        raise ValueError("Некорректная запись квадратуры.")
    coords = list(zip(binary_table(a[8:], 3), binary_table(b[8:], 3), strict=True))
    position = max(abs(x[i] - y[i]) for x, y in coords for i in (0, 1))
    if any(x[2] != y[2] for x, y in coords):
        raise ValueError("Изменились веса точек интегрирования.")
    a, b = pair("Operators.bin")
    degrees, rows = struct.unpack_from("<ii", a)
    if a[:8] != b[:8] or degrees <= 0 or rows != 9 * total or len(a) != 8 + degrees * rows * 8 or len(b) != len(a):
        raise ValueError("Различаются размеры операторов.")
    error = max(abs(x[0] - y[0]) for x, y in zip(binary_table(a[8:], 1), binary_table(b[8:], 1), strict=True))
    if position > 1e-12 or error > 1e-13:
        raise ValueError("Геометрия или операторы сравниваемых точек вышли за точность записи.")
    return dict(changed=changed, points=total, concrete=concrete, position=position, operator=error)


def replay_sheet(archive, output, factor):
    api = run_path(str(Path(__file__).with_name("Test-CoupledASDEndpointMaximum.py")))
    scratch = output.resolve()
    scratch.mkdir(parents=True, exist_ok=False)
    cold = api["COLD"]
    for package, prefix in (("CoupledASDMxTPostPeakExcel_20261203.zip", "Fixture/"),
                            ("CoupledASDMaterialEndpointMaximum_20261204.zip", "full-50/")):
        with ZipFile(FIXTURES / package) as source:
            cold["extract"](source, scratch, prefix)
    history = scratch / "History"
    history.mkdir()
    for name in ("History.bin", "LoadTrace.bin"):
        (history / name).write_bytes(archive.read("SheetHistory/" + name))
    independent = scratch / "Independent"
    independent.mkdir()
    result = api["verify"](scratch / "full-50", scratch / "Fixture", history, .02, independent)
    if result["at_endpoint"] or result["states"] != 126 or result["critical_point"] != 70 or result["station"] != -1:
        raise ValueError("Независимый повтор дал другое предельное состояние.")
    if abs(result["peak"] - factor) > 1e-6 or not 0 < result["terminal"] < result["peak"]:
        raise ValueError("Пик или заключительное равновесие не воспроизведены.")
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--replay", type=Path, help="Проверить поля Excel материалом OpenSees, указав новый каталог отчёта.")
    args = parser.parse_args()
    with ZipFile(FIXTURES / "CoupledASDColdMaterialMaximum_20261204.zip") as old:
        direct = json.loads(old.read("ColdComparison/Comparison.json"))["cold"]
        if not json.loads(old.read("HistoryAudit-full-50/Proof.json"))["native_all_states_passed"]:
            raise ValueError("Отсутствует независимая проверка прямого расчёта.")
    with ZipFile(FIXTURES / "CoupledASDExactConfig_20261204.zip") as archive:
        checksums = json.loads(archive.read("Checksums.json"))
        if set(checksums) != set(archive.namelist()) - {"Checksums.json"}:
            raise ValueError("Неполная опись архива.")
        for name, reference in checksums.items():
            if hashlib.sha256(archive.read(name)).hexdigest() != reference:
                raise ValueError(name)
        older = compare_inputs(archive, "LegacySheet")
        new = compare_inputs(archive, "ExactSheet")
        if older["changed"] != {"yieldRatio": (16 / 30, 0.533333333333333)} or new["changed"]:
            raise ValueError("Изменился состав различающихся чисел или не восстановлена точность Config.")
        sheet = json.loads(archive.read("ResearchSheet/InputToResults.json"))
        row = sheet["strength"][2]
        factor = row[37]
        if sheet["mask"] != 50 or not sheet["full"] or row[36] != "CoupledDeformationControl" or row[51] != "OK":
            raise ValueError("Лист не вернул предшествующую материальному окончанию вершину.")
        if abs(factor - direct["peak"]) > 1e-6 or direct["terminal"] >= direct["peak"]:
            raise ValueError("Множитель отличается от проверенного прямого решения.")
        requested = (-100., -8., 3., 1., 12., -9.)
        for index, value in enumerate(requested):
            expected = value * factor if 50 & (1 << index) else value
            if abs(row[38 + index] - expected) > 1e-9:
                raise ValueError("Не воспроизведено усилие " + COMPONENTS[index])
        report = archive.read("ResearchSheet/RC_Section_NDM_execution_report.txt").decode("utf-16")
        if f"состояний {direct['states']}." not in report or "Точка бетона 70, станция -1" not in report:
            raise ValueError("Не совпадают число состояний или место предельного сжатия.")
        summary = dict(old=older, corrected=new, direct_peak=direct["peak"], sheet_peak=factor)
        if args.replay:
            summary["independent"] = replay_sheet(archive, args.replay, factor)
    print(json.dumps(summary, indent=2, allow_nan=False))


if __name__ == "__main__":
    main()
