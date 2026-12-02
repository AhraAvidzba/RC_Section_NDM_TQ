"""Prepare or verify the cell ledger for the 10-to-15-column load table migration.

The ledger is read-only. Excel applies it on a separate formatted workbook.
The explicit --restore-builtin-names option finalizes local print/filter names
in the staging copy after Excel has closed it.
"""
import argparse
from collections import Counter
from hashlib import sha256
import json
import os
from pathlib import Path
import posixpath
import re
import tempfile
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries


LOADS = "rngLoadCombinations"
DURATION = "rngStabilityDurationLoads"
BITS = ("N", "Mx", "My", "T", "Qx", "Qy")
LEGACY_MASKS = {"": 63, "auto": 63, "all6": 63, "nload": 1, "n": 1, "mx": 2,
                "my": 4, "mxy": 6, "nmxy": 7, "all": 7, "t": 8, "qx": 16, "qy": 32}
PATH_SPELLINGS = dict(LEGACY_MASKS)
for legacy_key, legacy_mask in LEGACY_MASKS.items():
    if legacy_key not in ("", "auto"):
        PATH_SPELLINGS["lambda" + legacy_key] = legacy_mask
        PATH_SPELLINGS["lambda*" + legacy_key] = legacy_mask


def named_tables(book, sheet):
    tables = {}
    for key, definition in book.defined_names.items():
        for owner, area in definition.destinations:
            if owner == sheet:
                tables[key] = range_boundaries(area)
    return tables


def path_mask(value):
    if value is not None and not isinstance(value, str):
        raise ValueError(f"Unknown legacy path {value!r}")
    plain = (value or "").lower().strip().replace(" ", "").replace("λ", "lambda")
    if plain not in PATH_SPELLINGS:
        raise ValueError(f"Unknown legacy path {value!r}")
    return PATH_SPELLINGS[plain]


def formula_flag(expression, bit):
    # Keep formula-driven legacy choices live. MATCH without a match produces
    # an Excel error so an unknown dynamic path cannot silently mean all six.
    inner = expression.lstrip("=")
    normalized = f'SUBSTITUTE(LOWER(SUBSTITUTE(({inner})," ","")),"λ","lambda")'
    literal = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({normalized},"~","~~"),"*","~*"),"?","~?")'
    keys = ",".join(f'"{key}"' for key in PATH_SPELLINGS)
    flags = ",".join(str((mask >> bit) & 1) for mask in PATH_SPELLINGS.values())
    return f'=INDEX({{{flags}}},1,MATCH({literal},{{{keys}}},0))'


def content(cell):
    if cell.value is None:
        return "blank", None
    if cell.data_type in ("s", "inlineStr", "f", "b", "n"):
        return ("s" if cell.data_type == "inlineStr" else cell.data_type), cell.value
    raise ValueError(f"Unsupported Excel value at {cell.parent.title}!{cell.coordinate}: {cell.value!r}")


def note(cell):
    return None if cell.comment is None else (cell.comment.author, cell.comment.text)


def editable(cell):
    color = cell.fill.fgColor
    return color.type == "rgb" and color.rgb[-6:].upper() == "FFF2E6"


def translate(formula, sheet, moved):
    """Keep A1 references to moved legacy cells attached to the same input."""
    operand = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)")
    tokens = Tokenizer(formula).items
    for token in tokens:
        if token.type != "OPERAND" or token.subtype != "RANGE":
            continue
        prefix, sep, area = token.value.rpartition("!")
        if (prefix.strip("'") if sep else sheet).casefold() != "config":
            continue
        match = [operand.fullmatch(part) for part in area.split(":")]
        if not all(match) or len(match) > 2:
            continue
        cells = [(int(m[4]), column_index_from_string(m[2])) for m in match]
        start, end = cells[0], cells[-1]
        if not any(start[0] <= r <= end[0] and start[1] <= c <= end[1] for r, c in moved):
            continue
        shifts = set()
        for r in range(start[0], end[0]+1):
            for c in range(start[1], end[1]+1):
                mapped = moved.get((r, c), (r, c))
                if mapped is None:
                    raise ValueError(f"Direct text LoadPath reference needs explicit migration: {formula}")
                shifts.add((mapped[0]-r, mapped[1]-c))
        if len(shifts) != 1:
            raise ValueError(f"A formula spans rearranged columns: {formula}")
        dr, dc = shifts.pop()
        refs = [m[1]+get_column_letter(c+dc)+m[3]+str(r+dr) for m, (r, c) in zip(match, cells)]
        token.value = prefix + sep + ":".join(refs)
    return "=" + "".join(token.value for token in tokens)


def audit(source_path, target_path):
    old = load_workbook(source_path)
    new = load_workbook(target_path)
    changes, counts, masks = [], Counter(), Counter()
    digest = sha256()
    if old.sheetnames != new.sheetnames:
        raise ValueError(f"Worksheet list changed: {old.sheetnames} -> {new.sheetnames}")
    if old.defined_names.keys() - new.defined_names.keys():
        raise ValueError("A source workbook name is missing in the destination")
    old_tables = named_tables(old, "Config")
    new_tables = named_tables(new, "Config")
    moved = {}
    for key, (x0, y0, x1, y1) in old_tables.items():
        nx, ny, _, _ = new_tables[key]
        for r in range(y0, y1+1):
            for c in range(x0, x1+1):
                dc = c-x0
                dest = (ny+r-y0, nx+dc)
                if key == LOADS:
                    dest = None if dc == 5 else (dest[0], dest[1]-int(dc > 5))
                if dest != (r, c):
                    moved[r, c] = dest

    def compare(block, before, after, *, override=None, compare_note=True):
        desired = content(before) if override is None else override
        if desired[0] == "f":
            desired = ("f", translate(desired[1], before.parent.title, moved))
        actual = content(after)
        check_note = compare_note and note(before) is not None
        info = (block, after.parent.title, after.coordinate, desired, note(before) if check_note else None)
        digest.update((json.dumps(info, ensure_ascii=False) + "\n").encode())
        counts[block] += 1
        if desired[0] == "f":
            counts["formulas"] += 1
        if check_note:
            counts["notes"] += 1
        same_value = desired == actual
        if override == ("n", 0) and actual == ("blank", None):
            same_value = True
        if same_value and (not check_note or note(before) == note(after)):
            return
        changes.append(dict(sheet=after.parent.title, address=after.coordinate,
                            sourceSheet=before.parent.title, sourceAddress=before.coordinate,
                            kind=desired[0], value=desired[1], copyValue=not same_value,
                            copyNote=check_note and note(before) != note(after)))

    # These sheets contain the original section recipes, direct load entry, and any
    # stored Results. Their original coordinates and named anchors must still agree.
    for sheet in ("Сечения", "Расчет", "Results"):
        a, b = old[sheet], new[sheet]
        if named_tables(old, sheet) != named_tables(new, sheet):
            raise ValueError(f"Source data geometry or result anchors changed on {sheet}")
        for row, col in sorted(a._cells.keys() | b._cells.keys()):
            origin, dest = a.cell(row, col), b.cell(row, col)
            if any((origin.value is not None, dest.value is not None, origin.comment, dest.comment)):
                compare(sheet, origin, dest)

    a, b = old["Config"], new["Config"]
    left, top, right, bottom = old_tables[LOADS]
    new_left, new_top, new_right, new_bottom = new_tables[LOADS]
    if (right-left, new_right-new_left, bottom-top) != (9, 14, new_bottom-new_top):
        raise ValueError("Expected equally long 10-column source and 15-column target load tables")
    if a.cell(top, left+5).value != "LoadPath":
        raise ValueError("Source LoadPath column could not be identified")
    if [b.cell(new_top, new_left+i).value for i in range(9, 15)] != ["λ"+bit for bit in BITS]:
        raise ValueError("Target headers or flag order differ from the 6-component contract")
    if DURATION not in old_tables or DURATION not in new_tables:
        raise ValueError("Duration-load table not found")
    migrated = set()
    for row in range(top, bottom+1):
        for index in range(10):
            origin = a.cell(row, left+index)
            migrated.add(origin.coordinate)
            if index == 5:
                if row == top:
                    continue
                dynamic = origin.data_type == "f"
                mask = None if dynamic else path_mask(origin.value)
                masks["formula" if dynamic else str(mask)] += 1
                for bit_number in range(6):
                    dest = b.cell(new_top+row-top, new_left+9+bit_number)
                    flag = ("f", formula_flag(origin.value, bit_number)) if dynamic else ("n", (mask >> bit_number) & 1)
                    compare(LOADS, origin, dest, override=flag, compare_note=bit_number == 0)
                continue
            dest = b.cell(new_top+row-top, new_left+index-int(index > 5))
            if row > top or origin.comment:
                compare(LOADS, origin, dest)

    # Older books stored the material limits directly. New books link those fields
    # to the editable master cells in the capacity block. Preserve the actual input.
    limits = {"I22", "J22", "I23", "J23", "I33", "J33", "I131", "I132"}
    sys_left, sys_top, _, sys_bottom = old_tables["rngSystemSettings"]
    values = {a.cell(r, sys_left).value: a.cell(r, sys_left+1) for r in range(sys_top, sys_bottom+1)}
    toggle = values["Capacity.StopAfterFirstPeak"]
    drop = values["Capacity.PeakDropPercent"]
    criteria_left, criteria_top, _, _ = new_tables["rngCapacityCriteria"]
    peak_input = b.cell(criteria_top+5, criteria_left+1)
    if b[drop.coordinate].value != f'=IF(${peak_input.column_letter}${peak_input.row}="","",${peak_input.column_letter}${peak_input.row})':
        raise ValueError("The centralized peak-drop criterion could not be verified")
    if toggle.data_type == "f":
        if drop.data_type == "f":
            drop_expr = drop.value[1:]
        elif drop.data_type == "n" and drop.value is not None:
            drop_expr = str(drop.value)
        else:
            raise ValueError("Dynamic peak-mode switch requires a numeric/formula drop value")
        peak_value = ("f", f'=IF(({toggle.value[1:]})="Yes",({drop_expr}),"")')
    elif str(toggle.value).strip().lower() == "no":
        peak_value = ("blank", None)
    elif str(toggle.value).strip().lower() == "yes":
        peak_value = content(drop)
        if peak_value[0] != "f" and not (peak_value[0] == "n" and 0 < peak_value[1] < 100):
            raise ValueError(f"Invalid active peak-drop value: {peak_value}")
    else:
        raise ValueError(f"Unknown legacy peak-mode switch: {toggle.value!r}")
    compare("rngCapacityCriteria", drop, peak_input, override=peak_value)
    for cell in (toggle, drop):
        if cell.comment:
            compare("rngCapacityCriteria", cell, b[cell.coordinate], override=content(b[cell.coordinate]))
        migrated.add(cell.coordinate)
    for key, (left, top, right, bottom) in old_tables.items():
        if key == LOADS:
            continue
        new_left, new_top, new_right, new_bottom = new_tables[key]
        if (right-left, bottom-top) != (new_right-new_left, new_bottom-new_top):
            raise ValueError(f"Unmapped range resize: {key}")
        for row in range(top, bottom+1):
            for col in range(left, right+1):
                origin = a.cell(row, col)
                if origin.coordinate in migrated:
                    continue
                if not (editable(origin) or origin.comment or (key == DURATION and row > top)):
                    continue
                dest = b.cell(new_top+row-top, new_left+col-left)
                if origin.coordinate in limits and dest.data_type == "f":
                    link = re.fullmatch(r'=IF\((\$[A-Z]+\$\d+)="","",\1\)', dest.value, re.I)
                    if not link:
                        raise ValueError(f"Unknown capacity input link at {dest.coordinate}: {dest.value}")
                    dest = b[link[1].replace("$", "")]
                compare(key, origin, dest)
                migrated.add(origin.coordinate)
    for origin in list(a._cells.values()):
        if origin.coordinate not in migrated and (editable(origin) or origin.comment):
            compare("otherConfig", origin, b[origin.coordinate])
            migrated.add(origin.coordinate)
    layout_changes = []
    title_cells = {(top-1, left) for left, top, _, _ in old_tables.values()}
    for (r, c), origin in a._cells.items():
        if origin.coordinate in migrated or origin.value is None:
            continue
        mapped = moved.get((r, c), (r, c))
        if mapped is None:
            continue
        dest = b.cell(*mapped)
        in_table = any(x0 <= c <= x1 and y0 <= r <= y1 for x0, y0, x1, y1 in old_tables.values())
        if not in_table and (r, c) not in title_cells:
            # Preserve ad-hoc user entries outside standard input blocks.
            if dest.value is not None and content(origin) != content(dest):
                raise ValueError(f"Unmapped Config entry conflicts with the new layout at {origin.coordinate}")
            compare("otherConfig", origin, dest)
        elif content(origin) != content(dest):
            layout_changes.append({"from": origin.coordinate, "to": dest.coordinate,
                                   "old": origin.value, "new": dest.value})
    with ZipFile(source_path) as first, ZipFile(target_path) as second:
        def part_hashes(package, prefix):
            return sorted(sha256(package.read(n)).hexdigest() for n in package.namelist() if n.startswith(prefix))
        # A rebuilt help page may contain additional pictures. Preserve each
        # distinct original asset, including the pictures of the section types.
        if set(part_hashes(first, "xl/media/")) - set(part_hashes(second, "xl/media/")):
            raise ValueError("An original workbook image is missing or changed.")
        for prefix in ("xl/embeddings/", "xl/externalLinks/"):
            if part_hashes(first, prefix) != part_hashes(second, prefix):
                raise ValueError(f"Unmapped pictures, embedded objects or linked inputs: {prefix}")
        # A new Excel COM build gives unchanged shapes new creation GUIDs.
        # All geometry, anchors, shape texts, picture links and macros must survive.
        def drawing_hashes(package):
            fingerprints = {}
            # Compare the live drawing behind each sheet's relationship. The
            # formatted Calculation sheet retains a second, unused native part.
            for idx, sheet in enumerate(old.sheetnames, 1):
                rels = f"xl/worksheets/_rels/sheet{idx}.xml.rels"
                if sheet == "Справка" or rels not in package.namelist():
                    continue
                for rel in ElementTree.fromstring(package.read(rels)):
                    if not rel.attrib["Type"].endswith("/drawing"):
                        continue
                    name = posixpath.normpath(posixpath.join("xl/worksheets", rel.attrib["Target"]))
                    drawing = ElementTree.fromstring(package.read(name))
                    for elem in drawing.iter():
                        if elem.tag.endswith("}creationId"):
                            elem.attrib.pop("id", None)
                    fingerprints[sheet] = sha256(ElementTree.tostring(drawing)).hexdigest()
            return fingerprints
        if drawing_hashes(first) != drawing_hashes(second):
            raise ValueError("Source and destination have different drawing contents or geometry.")
        native_project = sha256(second.read("xl/vbaProject.bin")).hexdigest()

    return {"sourceSha256": sha256(source_path.read_bytes()).hexdigest(),
            "targetSha256": sha256(target_path.read_bytes()).hexdigest(),
            "targetVBASha256": native_project, "ledgerSha256": digest.hexdigest(),
            "checked": counts, "legacyPathMasks": masks,
            "legacyPeakSettings": {"enabled": toggle.value, "storedPercent": drop.value},
            "otherConfigDifferences": layout_changes, "changes": changes}


def restore_builtin_names(formatted, candidate):
    """Excel COM may drop the OOXML prefix of local built-in names on save."""
    part = "xl/workbook.xml"
    def named_scopes(document):
        return {(e.get("localSheetId"), e.get("name")): e.text
                for e in ElementTree.fromstring(document).findall(".//{*}definedName")
                if e.get("localSheetId") is not None}
    with ZipFile(formatted) as reference, ZipFile(candidate) as package:
        expected = named_scopes(reference.read(part))
        original = package.read(part)
        actual = named_scopes(original)
        revised = original
        for (scope, name), area in expected.items():
            if not name.startswith("_xlnm.") or actual.get((scope, name)) == area:
                continue
            short = name.removeprefix("_xlnm.")
            if actual.get((scope, short)) != area:
                raise ValueError(f"Scope or address of {name} has changed at local sheet {scope}")
            # Only replace the name attribute of a sheet-local definedName.
            tag = re.compile(rb'<definedName\b[^>]*>')
            def qualified(match):
                elem = match[0]
                if f'localSheetId="{scope}"'.encode() not in elem:
                    return elem
                return elem.replace(f' name="{short}"'.encode(), f' name="{name}"'.encode())
            revised = tag.sub(qualified, revised)
        if named_scopes(revised) != expected:
            raise ValueError("Saved workbook differs in its scoped defined names.")
        if revised == original:
            return
        with tempfile.NamedTemporaryFile(dir=candidate.parent, suffix=".xlsm", delete=False) as output:
            temporary = Path(output.name)
        try:
            with ZipFile(temporary, "w") as updated:
                for entry in package.infolist():
                    updated.writestr(entry, revised if entry.filename == part else package.read(entry))
            package.close()
            os.replace(temporary, candidate)
        finally:
            temporary.unlink(missing_ok=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("target", type=Path)
    parser.add_argument("report", type=Path, nargs="?")
    parser.add_argument("--restore-builtin-names", action="store_true")
    args = parser.parse_args()
    if args.restore_builtin_names:
        restore_builtin_names(args.source, args.target)
        raise SystemExit(0)
    if args.report is None:
        parser.error("Provide the verification report path")
    result = audit(args.source, args.target)
    args.report.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8-sig")
    print(f"Inputs checked. Legacy rows: {sum(result['legacyPathMasks'].values())}. "
          f"Cells requiring migration: {len(result['changes'])}. Report: {args.report}")
