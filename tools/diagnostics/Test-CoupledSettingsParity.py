"""ДЛЯ ТЕСТОВ. Сверяет сохранённые XLSM, каталоги и архивные проверки настроек связанного расчёта."""

import argparse
import hashlib
import json
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import get_column_letter, range_boundaries


ROOT = Path(__file__).resolve().parents[2]
SCRATCH = Path("D:/CodexScratch/RC_Section_NDM_TQ")
GATE = "Gate1932ASDPeakLinearization_20261130"
INTEGRATION = "Gate1743ASDIntegrationMode_20261129"
BOUNDARY = "Feature1658ASDBoundaryTarget_20261129"
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
ROWS = {
    "Coupled.BoundaryPointTarget": ("64", "шт"),
    "Capacity.StopAfterFirstPeak": ("No", "-"),
    "Capacity.PeakDropPercent": ("5", "%"),
    "Capacity.CoupledRelativeTolerancePercent": ("2", "%"),
    "Coupled.IntegrationMode": ("User", "-"),
    "Coupled.ForcePointTarget": ("225", "шт"),
}
LISTS = {"B158": ("Capacity.StopAfterFirstPeak", "Yes,No"),
         "B161": ("Coupled.IntegrationMode", "User,Auto")}


def TestStrings(node):
    """Читает простой или составной текст, пропуская фонетические аннотации."""
    return "".join(part.text or "" for part in node.findall(NS + "t") + node.findall(f"{NS}r/{NS}t"))


def TestValidationCells(sheet):
    """Приводит сгруппированные sqref к адресам, сохраняя буквальный разделитель списка."""
    result = {}
    for rule in sheet.iter(NS + "dataValidation"):
        signature = tuple(rule.get(k, default) for k, default in (
            ("type", "none"), ("operator", "between"), ("allowBlank", "0"),
            ("showDropDown", "0"), ("showErrorMessage", "0"), ("errorStyle", "stop")
        )) + tuple(rule.findtext(NS + part, "") for part in ("formula1", "formula2"))
        for area in rule.attrib["sqref"].split():
            left, top, right, bottom = range_boundaries(area)
            for row in range(top, bottom + 1):
                for col in range(left, right + 1):
                    address = f"{get_column_letter(col)}{row}"
                    if address in result:
                        raise ValueError(f"Две проверки данных в {address}")
                    result[address] = signature
    return result


def TestReadBook(path):
    """Читает значения и формулы напрямую из ZIP. Общую формулу разворачивает по адресу зависимой ячейки."""
    cells, rules, links = {}, {}, {}
    with ZipFile(path) as book:
        wb = ET.fromstring(book.read("xl/workbook.xml"))
        rels = {r.attrib["Id"]: r.attrib["Target"] for r in ET.fromstring(book.read("xl/_rels/workbook.xml.rels"))}
        strings = [TestStrings(si) for si in ET.fromstring(book.read("xl/sharedStrings.xml"))] if "xl/sharedStrings.xml" in book.namelist() else []
        names = {(n.get("localSheetId", ""), n.attrib["name"]): n.text for n in wb.iter(NS + "definedName")}
        for tab in wb.iter(NS + "sheet"):
            title = tab.attrib["name"]
            target = rels[tab.attrib[RID]]
            sheet = ET.fromstring(book.read(posixpath.normpath(posixpath.join("xl", target)).lstrip("/")))
            values, shared = {}, {}
            for cell in sheet.findall(f"{NS}sheetData/{NS}row/{NS}c"):
                addr, kind = cell.attrib["r"], cell.get("t", "n")
                formula, value = cell.find(NS + "f"), cell.findtext(NS + "v")
                if formula is not None:
                    expr = formula.text
                    if formula.get("t") == "shared":
                        index = formula.attrib["si"]
                        if expr is not None:
                            shared[index] = Translator("=" + expr, origin=addr)
                        expr = shared[index].translate_formula(addr)[1:]
                    attrs = () if formula.get("t", "normal") in ("shared", "normal") else tuple(sorted(formula.attrib.items()))
                    values[addr] = ("formula", expr, attrs)
                elif kind == "inlineStr":
                    values[addr] = ("text", TestStrings(cell.find(NS + "is")))
                elif value is not None:
                    values[addr] = ("text", strings[int(value)]) if kind == "s" else (kind, value)
            cells[title] = values
            if title in ("Config", "Сечения"):
                rules[title] = TestValidationCells(sheet)
            if title == "Config":
                links = {link.attrib["ref"]: link.get("location") for link in sheet.iter(NS + "hyperlink")}
    return cells, names, rules, links


def TestDifferences(before, after):
    """Указывает все адреса существующих значений или правил, потерянных при переносе."""
    return sorted(key for key in before if before[key] != after.get(key))


def TestSchema(book, catalog_dir):
    """Независимо проверяет строки Excel по координатам, каталог по ключам и паспорт раскладки по имени."""
    cells, names, rules, links = book
    config = cells["Config"]
    catalog = (catalog_dir / "SettingsCatalog.ps1").read_text(encoding="utf-8-sig")
    layout = json.loads((catalog_dir / "WorkbookLayout.json").read_text(encoding="utf-8-sig"))
    bounds = next(n for n in layout["Names"] if n["Name"] == "rngSystemSettings")
    extent = names["", "rngSystemSettings"]
    keys, catalog_keys, help_targets, duplicates = [], [], {}, []
    for row, (key, (default, unit)) in enumerate(ROWS.items(), 157):
        if sum(value == ("text", key) for value in config.values()) > 1:
            duplicates.append(key)
        expected = [("text", key), ("n" if default.isdecimal() else "text", default), ("text", unit)]
        if [config.get(f"{col}{row}") for col in "ABC"] == expected:
            keys.append(key)
        row_text = re.search(r'@\(\s*"' + re.escape(key) + r'"\s*,\s*"([^"]*)"\s*,\s*"([^"]*)"\s*,\s*"([^"]+)"\s*\)', catalog)
        if row_text and row_text.groups()[:2] == (default, unit) and config.get(f"D{row}") == ("text", row_text[3]):
            catalog_keys.append(key)
        target = (links.get(f"E{row}") or "").replace("'", "")
        guide_cell = target.removeprefix("Справка!")
        value = cells["Справка"].get(guide_cell, ("", ""))
        if target.startswith("Справка!") and value[0] == "text" and key in value[1]:
            help_targets[key] = guide_cell
    lists = {}
    for addr, (key, options) in LISTS.items():
        rule = rules["Config"].get(addr)
        compiled = re.search(r'"' + re.escape(key) + r'"\s*=\s*@\(([^)]*)\)', catalog)
        lists[addr] = {
            "formula1": rule[-2] if rule else None,
            "direct_list": bool(rule and rule[0] == "list" and rule[3:6] == ("0", "1", "stop") and rule[-2] == f'"{options}"'),
            "catalog_matches": bool(compiled and re.findall(r'"([^"]+)"', compiled[1]) == options.split(",")),
        }
    return {
        "rngSystemSettings": extent, "layout_matches": (bounds["RefersTo"] == "=" + extent and
            bounds["Address"] == extent.split("!")[1] and bounds["Rows"] == range_boundaries(bounds["Address"])[3] - 2 and bounds["Columns"] == 5),
        "worksheet_defaults": keys, "duplicate_keys": duplicates, "catalog_defaults": catalog_keys,
        "help_targets": help_targets, "validation": lists,
    }


def TestSourceContracts(sources):
    """Проверяет места фактического чтения и передачи значений в известных исходниках VBA."""
    reader, batch, analysis = [path.read_text(encoding="utf-8-sig") for path in sources]
    def body(text, kind, name):
        match = re.search(rf"(?ims)^\s*(?:public|friend|private) {kind} {name}\b.*?^end {kind}\b", text)
        return match[0] if match else ""
    integration = body(reader, "Sub", "ReadCoupledIntegration")
    policy = body(batch, "Function", "TryConfigureCoupledCapacityPolicy")
    numerics = body(batch, "Function", "TryConfigureCoupledNumerics")
    control = body(analysis, "Sub", "ConfigureNumericalControl")
    load = body(reader, "Sub", "AppendSettingsRange")
    logical_lines = re.sub(r" _\s*\n\s*", " ", load)
    deferred = re.search(r'(?im)If left\$\(keyValue, 5\) = "Plot\."[^\n]*Then[^\n]*\n\s*AppendDeferredInputValue', logical_lines)
    return {
        "six_values_deferred": bool(deferred and all(f'"{key}"' in deferred[0] for key in ROWS)),
        "auto_skips_manual_target": bool(re.search(r'GetRequiredChoice\("Coupled.IntegrationMode".+?If useAutomatic Then Exit Sub\s+userForcePointTarget = GetRequiredLong\("Coupled.ForcePointTarget"\)', integration, re.S)),
        "user_checks_25_to_100000": "userForcePointTarget < 25 Or userForcePointTarget > 100000" in integration,
        "stop_no_skips_drop": bool(re.search(r'GetRequiredBoolean\(STOP_KEY\)\s+If stopAfterPeak Then\s+dropPercent = .*?GetRequiredDouble\(DROP_KEY\).*?End If', policy, re.S)),
        "peak_drop_open_interval": "dropPercent <= 0# Or dropPercent >= 100#" in policy,
        "relative_percent_to_fraction": "relativePercent / 100#" in policy,
        "boundary_checks_4_to_100000": 'GetRequiredLong(BOUNDARY_KEY)' in numerics and "boundaryTarget < 4 Or boundaryTarget > 100000" in numerics,
        "boundary_to_both_quadratures": ("ConfigureNumericalControl boundaryTarget, automaticIntegration, userForcePointTarget" in numerics and
            "userForcePointTarget, boundaryPointTarget" in control and "mDiscretization.integrationGuide, boundaryPointTarget" in control),
    }


def TestArchiveSuite(path, expected, markers=()):
    """Отличает результат прежнего запуска от повторного исполнения и проверяет хеш книги того запуска."""
    log = path.read_text(encoding="utf-8-sig")
    count = re.search(rf"(?m)^{expected}: passed=(\d+); failed=0$", log)
    source = re.search(r"(?m)^SOURCE: (.+)$", log)
    digest = re.search(r"(?m)^SOURCE_SHA256: ([0-9A-F]{64})$", log)
    if not (count and source and digest and "SOURCE_UNCHANGED: True" in log and all(marker in log.splitlines() for marker in markers)):
        raise ValueError(f"Неполный протокол {path}")
    actual = hashlib.sha256(Path(source[1]).read_bytes()).hexdigest().upper()
    if actual != digest[1]:
        raise ValueError(f"Хеш исходной книги протокола {path} изменился")
    return {"log": str(path), "passed": int(count[1]), "source_sha256": actual, "verified_log_entries": markers}


def TestMain():
    """Генерирует отчёт сравнения. Код 1 означает расхождение заявленного образца или потерю исходных данных."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--public", type=Path, default=ROOT / "workbook/output/RC_Section_NDM.xlsm")
    parser.add_argument("--scratch", type=Path, default=SCRATCH)
    parser.add_argument("--report", type=Path, help="Сохранить JSON в указанный файл. По умолчанию вывести в stdout.")
    args = parser.parse_args()
    gate, integration = args.scratch / GATE, args.scratch / INTEGRATION
    candidate = gate / "docs/regression/Diagnostic.xlsm"
    original, sample = TestReadBook(args.public), TestReadBook(candidate)
    original_schema = TestSchema(original, ROOT / "tools/build_workbook")
    sample_schema = TestSchema(sample, gate / "tools/build_workbook")
    counts, changed, added, validations = {}, {}, {}, {}
    for sheet, cells in original[0].items():
        counts[sheet] = len(cells)
        changed[sheet] = TestDifferences(cells, sample[0][sheet])
        added[sheet] = sorted(sample[0][sheet].keys() - cells.keys())
    for sheet, rules in original[2].items():
        validations[sheet] = TestDifferences(rules, sample[2][sheet])
    named_changes = {f"{scope}/{name}": [original[1].get((scope, name)), sample[1].get((scope, name))]
                     for scope, name in sorted(original[1].keys() | sample[1].keys())
                     if original[1].get((scope, name)) != sample[1].get((scope, name))}
    allowed_names = {
        "/rngSystemSettings": ["Config!$A$3:$E$154", "Config!$A$3:$E$162"],
        "2/_xlnm.Print_Area": [None, "Справка!$A$1:$F$1925"],
        "3/_xlnm._FilterDatabase": ["Расчет!$F$13:$H$16", None],
        "3/_FilterDatabase": [None, "Расчет!$F$13:$H$16"],
    }
    original_links_changed = TestDifferences(original[3], sample[3])
    expected_additions = {
        "Config": {"A156"} | {f"{col}{row}" for col in "ABCDE" for row in range(157, 163)},
        "Справка": {f"A{row}" for row in range(1908, 1926)},
    }
    unexpected_additions = {name: sorted(set(addresses) - expected_additions.get(name, set()))
                            for name, addresses in added.items()}
    sources = [integration / "src/CSystemSettingsReader.cls", integration / "src/CBatchSectionCalculator.cls", gate / "src/CCoupledSectionAnalysis.cls"]
    current_sources = [ROOT / "src/Excel/CSystemSettingsReader.cls", ROOT / "src/Batch/CBatchSectionCalculator.cls",
                       next((ROOT / "src").rglob("CCoupledSectionAnalysis.cls"))]
    contracts = TestSourceContracts(sources)
    suites = {
        "integration": TestArchiveSuite(integration / "Unit/Native/BoundedProbe.txt", "TOTAL_INTEGRATION_MODES",
                                       ("PASS: Auto не читает ошибочное ручное значение", "PASS: Активная ошибка ручной цели отклоняется до решения")),
        "first_peak": TestArchiveSuite(gate / "Policy/Native/BoundedProbe.txt", "TOTAL_PEAK_DROP_ACCURACY"),
        "boundary": TestArchiveSuite(args.scratch / BOUNDARY / "Unit/BoundaryPointTarget.txt", "TOTAL_BOUNDARY_POINT_TARGET",
                                    ("PASS boundary target keeps exact force coordinates and weights 64",
                                     "PASS outer corners with opening retained", "PASS opening cardinal points retained",
                                     "PASS mandatory geometry may exceed requested count")),
    }
    ui_proof = integration / "Native/NativeUIUnverified.json"
    ui_record = json.loads(ui_proof.read_text(encoding="utf-8-sig"))
    gate_proof = json.loads((gate / "SourceProof.json").read_text(encoding="utf-8-sig"))
    okay = (not any(changed.values()) and not any(validations.values()) and all(contracts.values())
            and sample_schema["rngSystemSettings"] == "Config!$A$3:$E$162" and sample_schema["layout_matches"]
            and sample_schema["worksheet_defaults"] == sample_schema["catalog_defaults"] == list(ROWS)
            and not sample_schema["duplicate_keys"] and len(sample_schema["help_targets"]) == len(ROWS)
            and all(item["direct_list"] and item["catalog_matches"] for item in sample_schema["validation"].values())
            and original_schema["layout_matches"] and not original_links_changed and not any(unexpected_additions.values())
            and all(allowed_names.get(name) == pair for name, pair in named_changes.items())
            and sample[1].get(("3", "_FilterDatabase"), sample[1].get(("3", "_xlnm._FilterDatabase"))) == "Расчет!$F$13:$H$16")
    report = {
        "scope": "Сопоставление сохранённых файлов перед переносом. Архивные численные проверки не выполнялись повторно.",
        "preparation_checks_match": okay,
        "workbooks": {key: {"path": str(path), "sha256": hashlib.sha256(path.read_bytes()).hexdigest()}
                      for key, path in (("public", args.public), ("gate1932", candidate))},
        "preservation": {"original_nonempty_cells": counts, "changed_or_lost": changed,
                         "additional_cell_counts": {name: len(addresses) for name, addresses in added.items()},
                         "unexpected_additions": unexpected_additions, "existing_config_links_changed": original_links_changed,
                         "existing_input_validations_changed": validations, "defined_name_differences": named_changes},
        "public_schema": original_schema, "gate1932_schema": sample_schema,
        "current_repository_source": TestSourceContracts(current_sources),
        "archive_source": {"files": [str(path) for path in sources], "checks": contracts},
        "historical_native_suites": suites,
        "dropdown_ui": {"source": str(ui_proof), "archived_User_Auto_selection_verified": ui_record["User_and_Auto_native_selection_verified"],
                        "gate1932_reports_pending": gate_proof["native_dropdown_UI_still_pending"], "public_test_run": False},
        "pending": ["Нативный выбор каждого Yes/No и User/Auto в сохранённой и повторно открытой рабочей книге, принятие выбранного и отказ при склеенном или постороннем значении.",
                    "Штатный запуск с пользовательскими данными и проверка применимых и пропускаемых полей в поставляемой книге."],
    }
    text = json.dumps(report, ensure_ascii=False, indent=2) + "\n"
    if args.report:
        if args.report.suffix.lower() != ".json":
            parser.error("--report требует путь к JSON")
        args.report.write_text(text, encoding="utf-8")
    else:
        print(text, end="")
    return 0 if okay else 1


if __name__ == "__main__":
    sys.exit(TestMain())
