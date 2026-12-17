"""Проверяет полный предел Mx+Qx+Qy через лист Results и независимо восстанавливает историю этого пути."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import subprocess
import sys
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[2]
SUITE = run_path(str(ROOT / "tools/diagnostics/Run-CoupledComponentPaths.py"))
REG = SUITE["REGRESSION"]


def prepare(work, source, reconstruct):
    """По запросу воспроизводит исходный кандидат из проверенных компонентов и книги указанной ревизии."""
    components = [SUITE["MASK_MODULE"]]
    if reconstruct:
        archive = ROOT / "tests/fixtures/CoupledASDGuidedCapacityResults_20261203.zip"
        private = work / "Components"
        private.mkdir()
        with ZipFile(archive) as evidence:
            receipt = json.loads(evidence.read("Package.json"))
            if REG["digest"](source) != receipt["base_sha256"]:
                raise ValueError("Для реконструкции требуется книга с контрольной суммой из Package.json.")
            for name, checksum in receipt["source_sha256"].items():
                data = evidence.read(f"Components/{name}.cls")
                if hashlib.sha256(data).hexdigest() != checksum:
                    raise ValueError(f"Контрольная сумма компонента {name} не совпадает с протоколом сборки.")
                path = private / f"{name}.cls"
                path.write_bytes(data)
                components.append(path)
    return REG["prepare"](work, source, extra_components=components)


def run(work, source, reconstruct):
    """Сверяет фактические усилия листа, полное материальное окончание и точность нагрузки на независимо восстановленном НДС."""
    work.mkdir(exist_ok=False)
    book = prepare(work, source, reconstruct)
    case = json.loads(REG["CATALOG"].read_bytes())["cases"]["PathAll6"]
    row = SUITE["run_mask"](work, book, case, 50, "full")
    if row["status"] != "OK" or row["failures"] or abs(row["lambda"]/12.19817715764196 - 1.) > .02:
        raise ValueError(f"Решатель не подтвердил эталонный полный предел. {row.get('comment')} {row['failures']}")
    subprocess.run([sys.executable, "-B", "-X", "utf8", str(ROOT/"tools/diagnostics/Test-CoupledColdCompressionCertificate.py"),
                    "--run", str(work), "--mask", "50", "--verify-terminal-compression"], check=True)
    if row["seconds"] > 240:
        raise ValueError("Поиск вышел за предел 240 с.")
    worksheet = work / "Worksheet"
    REG["run_ps"](ROOT/"tools/diagnostics/Test-CoupledWorksheetPeak.ps1",
                  ["-Source", book if reconstruct else source, "-Folder", worksheet, "-Mask", 50, "-Full",
                   "-CompressionLimit", "0.001", "-LegacySteelLimits"], work, work/"Worksheet.log")
    report = json.loads((worksheet/"InputToResults.json").read_text("utf-8-sig"))
    factor = report["strength"][2][37]
    if abs(factor/row["lambda"] - 1.) > .02:
        raise ValueError("Множитель на листе Results расходится с независимо проверенным пределом более чем на 2%.")
    print(f"Полный предел в решателе {row['lambda']:.8f}, на листе Results {factor:.8f}.", flush=True)


if __name__ == "__main__":
    arguments = argparse.ArgumentParser(description=__doc__)
    arguments.add_argument("--workbook", type=Path, default=ROOT/"workbook/output/RC_Section_NDM.xlsm")
    arguments.add_argument("--work", type=Path, required=True, help="Новый каталог испытаний.")
    arguments.add_argument("--reconstruct", action="store_true", help="Собрать сохранённый кандидат из книги предыдущей ревизии.")
    args = arguments.parse_args()
    run(args.work.resolve(), args.workbook.resolve(strict=True), args.reconstruct)
