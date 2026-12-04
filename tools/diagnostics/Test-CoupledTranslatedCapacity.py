"""Проверяет независимость полного пути от жёсткого переноса сечения и точки приложения сил."""
import argparse
import json
import re
import struct
from pathlib import Path


def verify(original, translated, worksheet, preparation, mask):
    key = f"full-{mask:02d}"
    first, second = [json.loads((folder / f"{key}.json").read_bytes()) for folder in (original, translated)]
    if first["inputs"] != second["inputs"] or first["status"] != second["status"]:
        raise ValueError("Исходные нагрузки, критерии или внешний статус изменились при переносе.")
    for folder in (original, translated):
        test = folder / key
        owner = json.loads((test / "Probe.txt.Ownership.json").read_bytes())
        receipt = json.loads((folder / "docs/regression/CodeUpdate.json").read_bytes())
        closed = json.loads((test / "Probe.txt.ProcessClosure.json").read_bytes())
        if not receipt["Compiled"] or not closed["Passed"] or owner["SourceSHA256"] != receipt["WorkbookSHA256"]:
            raise ValueError("Отсутствует подтверждение сборки или завершения её теста Excel.")
    for name in ("History.bin", "LoadTrace.bin", "Input.bin", "Limits.bin",
                 "LambdaAccuracy.bin", "ReferenceSteel.bin", "ReadBack.bin"):
        if (original / key / name).read_bytes() != (translated / key / name).read_bytes():
            raise ValueError(f"{name}: жёсткий перенос изменил исходные данные или численную историю.")
    for name, sheet_name in (("Parameters.bin", "Parameters.bin"), ("Operators.bin", "Operators.bin"),
                             ("Steel-A400.bin", "Steel-Rebar.bin"), ("Steel-A240.bin", "Steel-A240.bin")):
        if (preparation / "Fixture" / name).read_bytes() != (preparation / "Worksheet" / sheet_name).read_bytes():
            raise ValueError(f"{name}: штатный ввод через Config изменил численные операторы или материалы.")
    trace = (original / key / "LoadTrace.bin").read_bytes()
    history = (original / key / "History.bin").read_bytes()
    states, = struct.unpack_from("<i", trace)
    degrees, = struct.unpack_from("<i", history)
    if states < 2 or degrees <= 0 or len(trace) != 4 + 16 * states or len(history) != 4 + degrees * 8 * states:
        raise ValueError("Размер сохранённой траектории не соответствует количеству состояний.")
    output = json.loads((worksheet / "InputToResults.json").read_bytes())["strength"][2]
    if output[51] != first["status"] or first["has_ultimate"] != second["has_ultimate"]:
        raise ValueError("Разный результат подтверждения предела.")
    if first["has_ultimate"]:
        if first["lambda"] != second["lambda"] or abs(float(output[37]) / first["lambda"] - 1.) > 1.e-12:
            raise ValueError("Изменился подтверждённый множитель нагрузки.")
        factor = first["lambda"]
    else:
        if first["status"] != "TimeOut" or any(value is not None for value in output[37:44]):
            raise ValueError("Для контрольной остановки по времени ожидаются пустые предельные усилия.")
        factor = first["confirmed_lower_lambda"]
        if factor != second["confirmed_lower_lambda"] or factor <= 0.:
            raise ValueError("Изменился максимальный достигнутый равновесный множитель.")
        for folder in (original, translated):
            stored, = struct.unpack("<d", (folder / key / "ConfirmedLower.bin").read_bytes())
            if stored != factor:
                raise ValueError("Достигнутая нагрузка отличается от сохранённой равновесной границы.")
        report_file = worksheet / "RC_Section_NDM_execution_report.txt"
        report_bytes = report_file.read_bytes()
        encoding = "utf-16" if report_bytes.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig"
        report = report_bytes.decode(encoding)
        observed = re.findall(r"наибольший допустимый lambda:\s*([0-9.,Ee+\-]+)", report, re.I)
        if not any(abs(float(value.replace(",", ".").rstrip(".")) / factor - 1.) <= 1.e-12 for value in observed):
            raise ValueError("Штатный протокол книги не подтвердил ту же равновесную границу.")
    return dict(status=first["status"], states=states, factor=factor, confirmed=bool(first["has_ultimate"]))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("original", "translated", "worksheet", "preparation"):
        parser.add_argument("--" + name, type=Path, required=True)
    parser.add_argument("--mask", type=int, required=True, choices=range(1, 64), metavar="1..63")
    args = parser.parse_args()
    result = verify(args.original, args.translated, args.worksheet, args.preparation, args.mask)
    print(json.dumps(result, ensure_ascii=False))
