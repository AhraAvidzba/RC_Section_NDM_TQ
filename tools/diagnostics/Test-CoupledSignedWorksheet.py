"""Сверяет сохранённый Results чистого кручения с прямой регрессией того же ядра и проверяет шесть одиночных НДС."""
import argparse
import json
from pathlib import Path
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[2]
FIXTURES = ROOT/"tests/fixtures"


def compare(reports, singles, source):
    direct = reports["Direct"]
    if direct["source"].lower() != source or not direct["directSingles"] or len(direct["loads"]) != 6:
        raise ValueError("Шесть одиночных сочетаний должны быть рассчитаны через лист проверяемой книги.")
    for axis, name in enumerate(("N","Mx","My","T","Qx","Qy")):
        row, load = direct["batch"][axis], direct["loads"][axis]
        if ([i for i,f in enumerate(load) if f] != [axis] or row[0] != "Single"+name or row[5] != "OK"):
            raise ValueError(f"Исходные нагрузки или статус одиночного НДС отличаются для {name}.")
    values = {}
    for key, name, sign in (("T_positive", "Positive", 1), ("T_negative", "Negative", -1)):
        signature = reports[name]
        row = signature["strength"][2]
        reference = singles["cases"][key]["result"]
        moment = row[41]
        if (signature["source"].lower() != source or signature["mask"] != 8 or not signature["full"]
                or signature["compressionLimit"] != .0035 or signature["forcePointTarget"] != 100
                or signature["loads"] != [0,0,0,sign*10,0,0] or row[35] != "λ*T"
                or row[36] not in ("CoupledContinuation", "CoupledDeformationControl") or row[51] != "OK"
                or any(row[38+i] != 0. for i in (0,1,2,4,5)) or not reference["has_ultimate"] or reference["failures"]):
            raise ValueError(f"Штатная запись Results или состояние ядра не проходит проверку для {name}.")
        # Сравнение выдачи двух маршрутов на одних входах; здесь проверяем четыре знака после запятой в кН·м.
        if abs(row[37]-reference["lambda"]) > 1.e-5 or abs(moment-reference["target"][3]*1.e-6) > 1.e-4:
            raise ValueError(f"Различается найденная несущая способность чистого кручения для {name}.")
        values[name] = dict(moment_kNm=moment, sheet_seconds=signature["duration"], kernel_seconds=reference["seconds"])
    return values


def check_shear_and_comments(singles, source):
    """Сверяет предельные Q и причины окончания в отдельной сборке с тем же численным ядром."""
    with ZipFile(FIXTURES/"CoupledASDStopComments_20261204.zip") as archive:
        manifest = json.loads(archive.read("Release/Package.json"))
        if manifest["base_sha256"] != source or set(manifest["sources"]) != {"CStrengthResult.cls","CStrengthSummaryWriter.cls"}:
            raise ValueError("Для проверки вывода нужна сборка с прежним решателем.")
        values = {}
        for axis, key in enumerate(("Qx","Qy"), start=4):
            report = json.loads(archive.read(key+"/InputToResults.json"))
            row = report["strength"][2]
            reference = singles["cases"]["Pure"+key+"225"]["result"]
            if (report["source"].lower() != source or not report["full"] or report["mask"] != 1 << axis
                    or [i for i,f in enumerate(report["loads"]) if f] != [axis]
                    or report["loads"][axis] != 100 or report["forcePointTarget"] != 225 or report["hoopSpacing"] != 150
                    or report["compressionLimit"] != .0035 or row[51] != "OK" or not reference["has_ultimate"]
                    or reference["failures"] or abs(row[38+axis]-reference["target"][axis]/1000.) > 1.e-6
                    or "хомута" not in row[1]):
                raise ValueError(f"Не совпала прочность или причина остановки для чистой {key}.")
            values[key] = dict(force_kN=row[38+axis], sheet_seconds=report["duration"])
        for key in ("Concrete","Peak","TimeOut","NumFail"):
            report = json.loads(archive.read(key+"/InputToResults.json"))
            row = report["strength"][2]
            if report["source"].lower() != manifest["candidate_sha256"]:
                raise ValueError("Отчёт другой версии книги.")
            if key in ("TimeOut","NumFail"):
                passed = row[51]==key and all(row[j] in (None,"") for j in (37,38,39,40,41,42,43,50))
                if key=="NumFail":
                    passed = passed and row[1].startswith("NumFail") and any(k in row[1] for k in ("нисходящ","спада","пика"))
                else:
                    passed = passed and row[1].startswith("Лимит 5 с") and "Достигнуто λ" in row[1]
            elif key=="Peak":
                passed = row[51]=="OK" and row[37]>0. and row[1].startswith("Первый пик") and "порог 5%" in row[1]
            else:
                passed = row[51]=="OK" and row[1]=="Предел деформации бетона при сжатии."
            if not passed or "Исходная строка" in row[1]:
                raise ValueError(f"Не подтверждён краткий комментарий и соответствующие поля для {key}.")
            values[key] = row[1]
    return values


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--direct", type=Path)
    parser.add_argument("--positive", type=Path)
    parser.add_argument("--negative", type=Path)
    parser.add_argument("--singles", type=Path, help="Results.json полной одиночной серии этой сборки.")
    parser.add_argument("--book-hash", help="SHA-256 исходной книги при сравнении новых запусков.")
    args = parser.parse_args()
    paths = (args.direct,args.positive,args.negative,args.singles,args.book_hash)
    if all(paths):
        reports = {key:json.loads(file.read_bytes()) for key,file in zip(("Direct","Positive","Negative"),paths[:3],strict=True)}
        singles = json.loads(args.singles.read_bytes())
        source = args.book_hash.lower()
    elif any(paths):
        parser.error("Для нового опыта укажите три записи листа, серию ядра и SHA-256 исходной книги.")
    else:
        with ZipFile(FIXTURES/"CoupledASDPrecisePeakRelease_20261204.zip") as archive:
            singles = json.loads(archive.read("Signed/Results.json"))
            source = json.loads(archive.read("Workbook/Package.json"))["candidate_sha256"]
        with ZipFile(FIXTURES/"CoupledASDSignedWorksheet_20261204.zip") as archive:
            reports = {name:json.loads(archive.read(name+"/InputToResults.json")) for name in ("Direct","Positive","Negative")}
    result = compare(reports, singles, source)
    if not any(paths):
        result.update(check_shear_and_comments(singles, source))
    print(json.dumps(result, indent=2, ensure_ascii=False))
