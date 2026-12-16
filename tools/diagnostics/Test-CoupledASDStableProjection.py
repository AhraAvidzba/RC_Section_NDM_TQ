"""ДЛЯ ТЕСТОВ. Сверка физической длины поля с заданной проекцией после отклонения разгрузки."""
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile

import numpy as np


AUDIT = run_path(str(Path(__file__).with_name("Test-CoupledASDPeakStepAudit.py")))
DIRECTORY = AUDIT["DIRECTORY"]


def TestDirection(current, prior, reference, name, branch, source, share):
    """Вычисляет направление заново по общей истории и ранее обнаруженной разгрузочной пробе."""
    fields, trace = AUDIT["TestRead"](current, name, branch)
    previous, old = AUDIT["TestRead"](prior, source, 2)
    entries = [s.split() for s in current.read(name + "/TestSteps.tsv").decode("ascii").splitlines()]
    steps = [e for e in entries if e[0] == "P" and float(e[1]) == share]
    rejects = [e for e in entries if e[0] == "R" and float(e[1]) == share]
    assert steps and rejects
    a = int(rejects[0][2])
    assert np.array_equal(previous[:a], fields[:a]) and np.array_equal(old[:a], trace[:a])
    assert abs(float(rejects[0][7]) - old[a, 1]) < 1.e-10 and old[a, 1] < old[a-1, 1]
    metric = AUDIT["TestStrainMetric"](*[current.read(name + "/Independent/Inputs/" + part + ".bin")
                                         for part in ("Points", "Operators")])
    axis = metric @ (previous[a-1] - previous[a])
    length = np.linalg.norm(axis)
    axis /= length
    updates = {int(e[2]) for e in entries if e[0] == "U" and float(e[1]) == share}
    errors, ratios = [], []
    target = .5 * length
    for i, record in enumerate(steps):
        j = int(record[2])
        assert j == a + i and float(record[11]) == 1.
        assert abs(float(record[7]) - trace[j, 1]) < 1.e-10
        h = float(record[8])
        assert h > 0. and abs(h / target - 1.) < 1.e-10
        delta = metric @ (fields[j] - fields[j-1])
        errors.append(abs(delta @ axis / h - 1.))
        ratios.append(np.linalg.norm(delta) / h)
        if name.startswith("TurnAxis"):
            assert (ratios[-1] > 2.) == (j in updates)
            if j in updates:
                axis = delta / np.linalg.norm(delta)
        else:
            assert not updates
        target = min(2. * length, 1.25 * h)
        if i+1 < len(steps):
            target /= 2. ** int(steps[i+1][4])
    assert max(errors) < .001
    external = np.load(BytesIO(reference.read(f"Reference/AutoASDTest{source}.npy")), allow_pickle=False)
    initial = float(trace[a-1, 1])
    return dict(name=name, branch=branch, anchor=a, accepted=len(steps), turns=len(updates), origin=initial,
                max_relative_projection_error=float(max(errors)), max_length_ratio=float(max(ratios)),
                first=float(trace[a, 1]), peak=float(max(trace[:, 1])), last=float(trace[-1, 1]),
                reference_first=float(external[0, -1]), reference_max=float(max(external[:, -1])))


def TestAudit():
    """Проверяет оба уровня, не суммируя найденные участки разных траекторий."""
    with ZipFile(DIRECTORY / "CoupledASDFastStablePair_20261216.zip") as current, \
            ZipFile(DIRECTORY / "CoupledASDDeferredFastPairs_20261216.zip") as old, \
            ZipFile(DIRECTORY / "CoupledASDDirectPeakPairs_20261216.zip") as direct, \
            ZipFile(DIRECTORY / "CoupledASDFastMirrorPair_20261216.zip") as reference:
        manifest = json.loads(current.read("manifest.json"))
        assert manifest["excel_workbooks"] == 0
        assert len(manifest["files"]) == len(current.namelist()) - 1
        for item in manifest["files"]:
            data = current.read(item["name"])
            assert len(data) == item["size"] and sha256(data).hexdigest() == item["sha256"]
        summary = json.loads(current.read("Summary.json"))
        counts = 0
        for name, result in summary["cases"].items():
            proof = json.loads(current.read(name + "/NativeProof.json"))
            assert proof["live_components"] == 314 and proof["status"] == result["status"]
            for key, branch in proof["branches"].items():
                q, loads = AUDIT["TestRead"](current, name, int(key[6:]))
                assert branch["maximum_residual_ratio"] <= 1. and len(q) == branch["verified_states"]
                assert branch["peak"]["lambda"] == max(loads[:, 1])
                counts += len(q)
            if result["status"] == "TimeOut":
                assert result["factor"] is None and not proof["capacity_confirmed"]
                assert proof["unresolved_output"]["ultimate_and_state_outputs_empty"]
        assert counts == summary["native_states_including_repeated_prefixes"]
        for index in (1, 2, 3):
            previous = AUDIT["TestRead"](reference, "MirrorPairFast62", index)
            changed = AUDIT["TestRead"](current, "StablePairFast62", index)
            assert all(a.tobytes() == b.tobytes() for a, b in zip(previous, changed))
        long_run = AUDIT["TestRead"](current, "StableFineFast60", 1)
        short_run = AUDIT["TestRead"](current, "StablePairFast60", 2)
        assert len(long_run[1]) > len(short_run[1])
        assert all(np.array_equal(a[:len(b)], b) for a, b in zip(long_run, short_run))
        return [TestDirection(current, archive, reference, *case) for archive, *case in (
            (old, "StableFineFast60", 1, "DeferredPairFast60", .0625),
            (direct, "StableFineFast60", 2, "StepPair16Fast60", .03125),
            (direct, "StableFineFast62", 2, "StepPair16Fast62", .03125),
            (old, "StablePairFast60", 2, "DeferredPairFast60", .0625),
            (old, "TurnAxisPairFast60", 2, "DeferredPairFast60", .0625),
            (direct, "TurnAxisFineFast62", 2, "StepPair16Fast62", .03125))]


if __name__ == "__main__":
    print(json.dumps(TestAudit(), indent=2))
