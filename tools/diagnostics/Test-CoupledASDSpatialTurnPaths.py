"""Проверяет восстановление пространственной ветви ASD для путей с поперечными силами на одном контрольном сечении."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
COLD = run_path(str(HERE/"Test-CoupledASDMxTColdTurn.py"))
FIXTURES = COLD["FIXTURES"]
MASKS = (16, 32, 56, 58)


def verify_normal_capacity(work, evidence, book, with_worksheet):
    """Запускает штатный поиск по флагу Qx без перехвата или замены результата тестовым наблюдателем."""
    suite = run_path(str(HERE/"Run-CoupledComponentPaths.py"))
    reg = suite["REGRESSION"]
    record = json.loads((evidence/"Normal/docs/regression/CodeUpdate.json").read_bytes())
    if reg["digest"](book) != record["ProductionSHA256"].lower():
        raise ValueError("Для воспроизведения рабочего пути нужна исходная книга из протокола этой серии.")
    stage = work/"Normal"
    stage.mkdir()
    components = tuple(sorted((evidence/"Normal/Components").glob("*.cls")))
    prepared = reg["prepare"](stage, book, extra_components=(*components, suite["MASK_MODULE"]))
    data = json.loads(reg["CATALOG"].read_bytes())["cases"]["PathAll6"]
    row = suite["run_mask"](stage, prepared, data, 16, "full")
    if row["status"] != "OK" or row["failures"]:
        detail = row.get("comment") or " ".join(row["failures"])
        raise ValueError(f"Штатный поиск Qx завершился со статусом {row['status']}. {detail}")
    original = evidence/"full-16/Original"
    audit = stage/"Independent"
    audit.mkdir()
    prefix, _ = struct.unpack("<id", (evidence/"full-16/Excel/ColdTransition.bin").read_bytes())
    proof = COLD["REPLAY"]["verify"](original, evidence/"Fixture", prefix, None, audit, stage/"full-16")
    if not proof["terminal"] or abs(proof["terminal"]["factor"]-row["lambda"]) > 1.e-9 or proof["peak"]["index"] != proof["terminal"]["index"]:
        raise ValueError("Независимый повтор не подтвердил, что материальное окончание определило максимальную нагрузку.")
    (audit/"Verified.json").write_text(json.dumps(proof, indent=2, allow_nan=False)+"\n", "utf-8")
    if with_worksheet:
        reg["run_ps"](HERE/"Test-CoupledWorksheetPeak.ps1",
                      ["-Source",prepared,"-Folder",stage/"Sheet16","-Mask",16,"-Full",
                       "-CompressionLimit","0.001","-LegacySteelLimits"],stage,stage/"Worksheet.log")


def verify(work, mask, case, original, geometry):
    states, found, point, top, end, seconds = struct.unpack("<iii3d", (case/"WarmResult.bin").read_bytes())
    prefix, switched_at = struct.unpack("<id", (case/"ColdTransition.bin").read_bytes())
    if struct.unpack_from("<i", (case/"Input.bin").read_bytes(), 48)[0] != 64+mask:
        raise ValueError(f"Маска {mask} расходится с путём, записанным в Excel.")
    closure = json.loads((case/"Probe.txt.ProcessClosure.json").read_bytes())
    if not closure["Passed"] or not closure["ChildHasExited"]:
        raise ValueError(f"Маска {mask}. Завершение Excel не подтверждено.")
    if not 0 < switched_at <= seconds or not 4 <= prefix < states:
        raise ValueError(f"Маска {mask}. Не подтверждён переход на новой части принятой истории.")
    audit = work/f"Audit-{mask:02d}"
    audit.mkdir()
    proof = COLD["REPLAY"]["verify"](original, geometry, prefix, None, audit, case)
    if proof["verified_states"] != states or abs(proof["peak"]["lambda"]-top) > 1.e-9:
        raise ValueError(f"Маска {mask}. Невоспроизводимое число состояний или максимум.")
    terminal = proof["terminal"]
    if bool(found) != bool(terminal) or (found and (point != terminal["sensitivity"]["point"] or abs(end-terminal["factor"]) > 1.e-9)):
        raise ValueError(f"Маска {mask}. Не воспроизведено показание материального критерия.")
    distinct_peak = bool(found and proof["peak"]["index"] < terminal["index"] and top > end)
    (audit/"Verified.json").write_text(json.dumps(proof, indent=2, allow_nan=False)+"\n", "utf-8")
    return dict(mask=mask, switch=prefix, states=states, seconds=seconds, peak=top, material_lambda=end if found else None,
                compression_use=terminal["utilization"] if found else None, earlier_peak_requires_check=distinct_peak)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True, help="Новый каталог результатов.")
    parser.add_argument("--excel", type=Path, help="Дополнительно запустить выбранный путь с нуля в книге Excel.")
    parser.add_argument("--mask", type=int, choices=MASKS, default=16)
    parser.add_argument("--normal-book", type=Path, help="Повторить Qx через штатный решатель на проверяемой сборке.")
    parser.add_argument("--worksheet", action="store_true", help="При --normal-book дополнительно сформировать сечение и проверить Results.")
    args = parser.parse_args()
    if args.worksheet and args.normal_book is None:
        parser.error("--worksheet требует --normal-book")
    work = args.out.resolve()
    work.mkdir(exist_ok=False)
    evidence = work/"Evidence"
    with ZipFile(FIXTURES/"CoupledASDSpatialTurnPaths_20261203.zip") as archive:
        COLD["extract"](archive, evidence)
    with ZipFile(FIXTURES/"CoupledASDMxTPostPeakExcel_20261203.zip") as archive:
        COLD["extract"](archive, evidence, "Fixture/")
    if args.excel:
        with ZipFile(FIXTURES/"CoupledASDMxTColdTurn_20261203.zip") as archive:
            for prefix in ("TestComponents/", "Whole/"):
                COLD["extract"](archive, evidence, prefix)
    results = []
    for mask in MASKS:
        ref = evidence/f"full-{mask:02d}"
        case = ref/"Excel"
        if args.excel and args.mask == mask:
            case = COLD["run_excel"](work, args.excel.resolve(strict=True), evidence, ref, "Whole", mask)
        results.append(verify(work, mask, case, ref/"Original", evidence/"Fixture"))
    (work/"Results.json").write_text(json.dumps(results, indent=2, allow_nan=False)+"\n", "utf-8")
    print(json.dumps(results, indent=2, ensure_ascii=False), flush=True)
    if args.normal_book:
        verify_normal_capacity(work, evidence, args.normal_book.resolve(strict=True), args.worksheet)
