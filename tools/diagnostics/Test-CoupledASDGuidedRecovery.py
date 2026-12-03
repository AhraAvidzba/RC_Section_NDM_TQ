"""ДЛЯ ТЕСТОВ. Сквозной поиск по шести отметкам в одной книге с общими часами и внешней проверкой фактической истории."""
import argparse
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import shutil
import struct
import subprocess
import sys
from zipfile import ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
API = run_path(str(HERE / "Test-CoupledASDOrdinaryPath.py"))
SUITE = API["SUITE"]
REG = API["REG"]
SOURCE_FILES = {
    "CCoupledNewtonSolver.cls": "src/Solver",
    "CCoupledConcreteResponse.cls": "src/Materials",
    "CCoupledReinforcedResponse.cls": "src/Materials",
    "modTestConcreteCapacityPaths.bas": "tests",
    "CConcreteCapacityHistoryTest.cls": "tests",
}
REFERENCE_REVISION = "311745f61304563043c9f23c978f65c04588cbc4"


def TestPrepare(work, patch, reference_hash):
    """Применяет испытательные изменения к частным копиям исходников, включая новый класс материальной координаты."""
    private = work / "PrivateSources"
    private.mkdir()
    workbook = ROOT / "workbook/output/RC_Section_NDM.xlsm"
    use_reference = hashlib.sha256(workbook.read_bytes()).hexdigest() != reference_hash
    def reference_bytes(path):
        return subprocess.check_output(["git", "show", f"{REFERENCE_REVISION}:{path.as_posix()}"], cwd=ROOT)
    if use_reference:
        workbook = work / "Reference.xlsm"
        workbook.write_bytes(reference_bytes(Path("workbook/output/RC_Section_NDM.xlsm")))
        if hashlib.sha256(workbook.read_bytes()).hexdigest() != reference_hash:
            raise ValueError("Исходная книга исторического опыта отличается от описанной в архиве.")
    for name, folder in SOURCE_FILES.items():
        path = Path(folder) / name
        data = reference_bytes(path) if use_reference else (ROOT / path).read_bytes()
        (private / name).write_bytes(data.replace(b"\r\n", b"\n"))
    for check in (["--check"], []):
        subprocess.run(["git", "apply", "--no-index", "--whitespace=nowarn", *check, str(patch)], cwd=private,
                       env={**os.environ, "GIT_CEILING_DIRECTORIES":str(work)}, check=True)
    extras = tuple(private / name for name in ("CCoupledConcreteResponse.cls", "CCoupledReinforcedResponse.cls",
                                                 "CTestASDMaterialArc.cls"))
    return REG["prepare"](work, workbook,
                          newton_solver=private / "CCoupledNewtonSolver.cls",
                          test_modules_dir=private, extra_components=(*extras, SUITE["MASK_MODULE"]))


def TestVerify(folder, geometry):
    """Сверяет полученный в том же вызове начальный участок, переданные прогнозы и конечную историю в обычном законе ASD."""
    closure = folder / "Probe.txt.ProcessClosure.json"
    if not json.loads(closure.read_bytes())["Passed"]:
        raise ValueError("Закрытие Excel не подтверждено.")
    fine = folder / "Ordinary"
    if not (fine / "OrdinaryStatus.txt").is_file():
        return None
    packet = (fine / "OrdinaryPath.bin").read_bytes()
    width, prefix, count, parts = struct.unpack_from("<4i", packet)
    if width != 60 or min(prefix, count, parts) < 1:
        raise ValueError("Некорректная запись направляющей контрольного сечения.")
    records = np.frombuffer(packet, "<f8", count=prefix*(width+2), offset=16).reshape(prefix, width+2)
    increments = np.frombuffer(packet, "<f8", offset=16+records.nbytes).reshape(count, width+1)
    _, cold, trace = API["API"]["model_from_case"](folder, geometry)
    eligible = np.flatnonzero(trace[:, 0] == 1.)
    if prefix != 1 + eligible[np.argmax(trace[eligible, 1])]:
        raise ValueError("Префикс не соответствует максимуму исходной истории.")
    np.testing.assert_array_equal(records, np.c_[trace[:prefix], cold[:prefix]])
    layout = np.dtype([("step", "<f8"), ("arc", "<f8"), ("load", "<f8"), ("uses", "<f8", (2,)),
                       ("iters", "<i4"), ("forces", "<f8", (6,)), ("field", "<f8", (width,))])
    coarse = np.fromfile(folder / "Coarse/NativeGuideStates.bin", dtype=layout)
    expected = np.diff(np.vstack((records[-1, 1:], np.c_[coarse["load"], coarse["field"]])), axis=0)
    np.testing.assert_array_equal(increments, expected)
    data = folder / "AuditInput"
    inputs = data / "Input"
    inputs.mkdir(parents=True, exist_ok=True)
    for name in ("Input", "Limits", "ReferenceSteel", "ReadBack", "History", "LoadTrace", "LambdaAccuracy"):
        shutil.copyfile(folder / (name+".bin"), inputs / (name+".bin"))
    shutil.copyfile(closure, fine / closure.name)
    return API["TestVerifyPath"](data, geometry, fine, records, increments, parts, autonomous_tail=True)


def TestRun(work, book, mask, geometry, expected):
    """Исходный статус и результат дополнительного прохода сохраняются раздельно."""
    template = json.loads(REG["CATALOG"].read_bytes())["cases"]["PathAll6"]
    row = SUITE["run_mask"](work, book, template, mask, "full")
    if row["status"] == "HarnessError":
        raise RuntimeError(row["failures"])
    folder = work / f"full-{mask:02d}"
    command = [sys.executable, "-B", "-X", "utf8", str(HERE / "Test-CoupledColdCompressionCertificate.py"),
               "--run", str(work), "--mask", str(mask)]
    if row["status"] == "TimeOut":
        command.append("--verify-returned-timeout")
    with (work / f"full-{mask:02d}-Native.log").open("wb") as stream:
        subprocess.run(command, cwd=ROOT, stdout=stream, stderr=subprocess.STDOUT, check=True)
    cold = json.loads((work / f"HistoryAudit-full-{mask:02d}/Proof.json").read_bytes())
    if not cold["native_all_states_passed"] or cold["vba_has_ultimate"] != row["has_ultimate"]:
        raise ValueError("Независимая проверка исходного пути разошлась со статусом Excel.")
    proof = TestVerify(folder, geometry)
    result = {"mask": mask, "cold_status": row["status"], "cold_solver_seconds": row["seconds"],
              "run_wall_seconds": row["wall_seconds"], "cold_verified_states": cold["states"], "ordinary": proof}
    if (folder / "SharedPass.txt").is_file():
        result["stages"] = (folder / "SharedPass.txt").read_text("utf-16").splitlines()
    factor = row["lambda"] if row["has_ultimate"] else None
    if proof and proof["terminal"]:
        factor = proof["last_lambda"]
    result["verified_capacity"] = factor
    failures = []
    if expected is not None:
        elapsed = proof["seconds"] if proof and proof["terminal"] else row["seconds"]
        if factor is None or abs(factor / expected["lambda"] - 1.) > expected["relative_tolerance"]:
            failures.append("Не воспроизведён подтверждённый предел в эталонном диапазоне.")
        if elapsed > expected["maximum_seconds"]:
            failures.append("Превышено допустимое время поиска предела.")
    result["regression_errors"] = failures
    (folder / "GuidedRecovery.json").write_text(json.dumps(result, indent=2, allow_nan=False)+"\n", encoding="utf-8")
    if failures:
        raise ValueError(" ".join(failures))
    print(mask, row["status"], factor, flush=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--archive", required=True, type=Path)
    parser.add_argument("--geometry", required=True, type=Path)
    parser.add_argument("--work", required=True, type=Path)
    parser.add_argument("--masks", default=[50], nargs="+", type=int, choices=range(1, 64))
    parser.add_argument("--trial-first", action="store_true", help="Сначала решать очередной шаг обычного закона перед прогнозом ограничения.")
    args = parser.parse_args()
    out = args.work.resolve()
    out.mkdir(exist_ok=False)
    patch = out / "GuidedRecovery.patch"
    with ZipFile(args.archive) as source:
        member = "TrialFirst.patch" if args.trial_first else "GuidedRecovery.patch"
        patch.write_bytes(source.read("Reproduction/"+member))
        expected = json.loads(source.read("Regression.json"))
        reference_hash = json.loads(source.read("Manifest.json"))["production_sha256"]
    workbook = TestPrepare(out, patch, reference_hash)
    for selected in args.masks:
        TestRun(out, workbook, selected, args.geometry.resolve(strict=True), expected.get(str(selected)))
