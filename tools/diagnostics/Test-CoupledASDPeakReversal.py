"""ДЛЯ ТЕСТОВ. Обратная материальная проба на решённых траекториях ASD без изменения истории VBA."""
import argparse
from hashlib import sha256
import json
from pathlib import Path
from runpy import run_path
import subprocess
import sys
from zipfile import ZipFile

import numpy as np


AUDIT = run_path(str(Path(__file__).with_name("Test-CoupledASDPeakStepAudit.py")))
DIRECTORY = AUDIT["DIRECTORY"]
ARCHIVES = {"DirectPeakPairs": "6af26f2f8bb382b7532bbb9f9317fcaad32be190c5e1a08ae3dd78aa2507a227",
            "DeferredFastPairs": "833a6f7b573a2b2397ee2bf26c10ab9bd5b7e4dcb5b9e0d1c315b66428ce0b0a"}


def TestOperators(raw):
    """Три станции в порядке xx, yy, zz, xy, xz, yz. Хранятся инженерные сдвиги."""
    op = np.frombuffer(raw, "<f8", offset=8).reshape(184, 9, 61)[:, :, :60]
    middle = np.stack([op[:, 0], op[:, 1], .5 * (op[:, 3] + op[:, 4]), op[:, 2],
                       .5 * (op[:, 5] + op[:, 6]), .5 * (op[:, 7] + op[:, 8])], axis=1)
    slope = np.zeros_like(middle)
    for k, i in ((2, 3), (4, 5), (5, 7)):
        slope[:, k] = .5 * (op[:, i + 1] - op[:, i])
    return np.array([middle + side * .001 * slope for side in (-1, 0, 1)])


class TestBars:
    """Одномерная сталь с кинематическим упрочнением, раздельными пределами сжатия и растяжения."""

    def __init__(self, axes, long, transverse):
        self.axes = np.array([axes[str(i)] for i in range(165, 185)])
        assert np.all(np.sum(self.axes ** 2, axis=1) == 1.)
        curves = np.array([np.frombuffer(raw, "<f8").reshape(5, 2) for raw in [long] * 4 + [transverse] * 16])
        assert (curves[:, 2] == 0.).all()
        slopes = np.diff(curves[:, :, 1]) / np.diff(curves[:, :, 0])
        assert np.allclose(slopes[:, 0], slopes[:, 3]) and np.allclose(slopes[:, 1], slopes[:, 2])
        self.elastic = slopes[:, 2]
        self.hardening = slopes[:, 3] / (1. - slopes[:, 3] / self.elastic)
        self.lower, self.upper = curves[:, 1, 1], curves[:, 3, 1]
        self.plastic = np.zeros((3, 20))
        self.accumulated = np.zeros_like(self.plastic)

    def stress(self, strain):
        eps = np.einsum("spc,pc->sp", strain[:, 164:], self.axes)
        trial = self.elastic * (eps - self.plastic)
        relative = trial - self.hardening * self.plastic
        change = (relative - np.clip(relative, self.lower, self.upper)) / (self.elastic + self.hardening)
        self.plastic += change
        self.accumulated += abs(change)
        return trial - self.elastic * change


def TestConcrete(ops, law):
    """Каждая станция и каждая точка получают собственный экземпляр материала OpenSees."""
    command = [law["concrete_E_MPa"], law["poisson"]]
    for name, rows in law["uniaxial_tables"].items():
        for j, label in enumerate("esd"):
            command.extend(["-" + name + label, *(row[j] for row in rows)])
    ops.wipe()
    ops.model("basic", "-ndm", 3, "-ndf", 3)
    for tag in range(1, 553):
        ops.nDMaterial("ASDConcrete3D", tag, *command, "-tangent")


def TestStress(ops, strain):
    result = np.empty((552, 6))
    for tag, (xx, yy, zz, xy, xz, yz) in enumerate(strain.reshape(-1, 6), 1):
        ops.NDTest("SetStrain", tag, xx, yy, zz, xy, yz, xz)
        a, b, c, d, e, f = ops.NDTest("GetStress", tag)
        result[tag - 1] = a, b, c, d, f, e
        ops.NDTest("CommitState", tag)
    return result.reshape(3, 184, 6)


def TestDamage(ops):
    return np.array([ops.NDTest("GetResponse", i, "damage") for i in range(1, 553)]).reshape(3, 184, 2)


def TestReverse(archive_name, case, number):
    import openseespy.opensees as ops
    source = DIRECTORY / f"CoupledASD{archive_name}_20261216.zip"
    assert sha256(source.read_bytes()).hexdigest() == ARCHIVES[archive_name]
    material = json.loads((DIRECTORY / "CoupledASDPeakMaterial_20261216.json").read_bytes())
    assert material["source_material_sha256"] == "59f5e82189ff8b425f1b95033463df254ac50d200eb478668f1ec397ffc24b8c"
    assert [r["row"] for r in material["external"]] == [1, 2, 3, 4, 55, 54]
    inverse_scales = np.array([r["value"] for r in material["external"]])
    with ZipFile(source) as archive:
        fields, trace = AUDIT["TestRead"](archive, case, number)
        evidence = json.loads(archive.read(case + "/NativeProof.json"))["branches"][f"Branch{number:04d}"]
        assert evidence["maximum_residual_ratio"] <= 1. and len(fields) == evidence["verified_states"]
        def read(name):
            return archive.read(case + "/Independent/Inputs/" + name + ".bin")
        points, operators = read("Points"), read("Operators")
        bars = TestBars(material["axes_by_id"], read("Steel-Rebar"), read("Steel-A240"))
        parameters = np.frombuffer(read("Parameters"), "<f8")
    assert list(parameters[10:12]) == [material["concrete"]["poisson"], material["concrete"]["concrete_E_MPa"]]
    coords = np.frombuffer(points, "<f8", offset=8).reshape(184, 3)
    weights = coords[:, 2]
    assert (weights[:100] > 0.).all() and (weights[100:164] == 0.).all() and (weights[164:] > 0.).all()
    metric = AUDIT["TestStrainMetric"](points, operators)
    peak = int(np.argmax(trace[:, 1]))
    assert 0 < peak < len(fields) - 1 and (trace[peak:, 0] == 1.).all()
    assert trace[peak, 1] == evidence["peak"]["lambda"]
    increments = np.diff(fields @ metric.T, axis=0)
    before, after = increments[peak - 1:peak + 1]
    cosine = before @ after / (np.linalg.norm(before) * np.linalg.norm(after))
    operators = TestOperators(operators)
    TestConcrete(ops, material["concrete"])
    saved = []
    x, y = (coords[:, :2] - np.average(coords[:164, :2], axis=0, weights=weights[:164])).T
    residual = np.zeros(6)
    directions = []
    ratio = 0.
    turn_damage = None
    for i, field in enumerate(fields):
        strain = operators @ field
        stress, steel = TestStress(ops, strain), bars.stress(strain)
        net = stress[1].copy()
        net[164:] = steel[1, :, None] * bars.axes - net[164:]
        zz = net[:, 2]
        actual = np.array([weights @ zz, (weights * y) @ zz, (weights * x) @ zz,
                           weights @ (x * net[:, 5] - y * net[:, 4]), weights @ net[:, 4], weights @ net[:, 5]])
        target = trace[i, 0] * parameters[-12:-6] + trace[i, 1] * parameters[-6:]
        residual = np.maximum(residual, abs(actual - target))
        tolerance = .0001 + .001 * np.max(abs(target * inverse_scales))
        ratio = max(ratio, np.max(abs((actual - target) * inverse_scales)) / tolerance)
        if i == peak:
            damage0, plastic0 = TestDamage(ops), bars.accumulated.copy()
        if i >= peak and i < len(fields) - 1:
            left, right = increments[i - 1:i + 1]
            if left @ right < 0. and trace[i + 1, 1] < trace[i, 1]:
                directions.append(i + 1)
                turn_damage = damage0 if i == peak else TestDamage(ops)
        if i >= peak:
            saved.append((stress, steel))
    damage_end = TestDamage(ops)
    damage = damage_end - damage0
    assert ratio <= 1.
    after_turn = None if turn_damage is None else float((damage_end - turn_damage).max())
    plastic = bars.accumulated - plastic0
    assert np.min(damage) >= -1.e-13
    # Это только локальная материальная проба. Новые равновесия при возврате не ищутся.
    error, steel_error = np.zeros((3, 184)), np.zeros((3, 20))
    for i in range(len(fields) - 2, peak - 1, -1):
        strain = operators @ fields[i]
        ref, ref_steel = saved[i - peak]
        error = np.maximum(error, abs(TestStress(ops, strain) - ref).max(axis=2))
        steel_error = np.maximum(steel_error, abs(bars.stress(strain) - ref_steel))
    assert np.isfinite(error).all() and np.isfinite(residual).all() and np.isfinite(steel_error).all()
    ops.wipe()
    groups = {}
    for key, block in (("force", slice(0, 100)), ("edge", slice(100, 164)), ("displaced", slice(164, 184))):
        diff = damage[:, block]
        groups[key] = dict(changed=(diff > 1.e-12).sum(axis=(0, 1)).tolist(),
                           max_damage=diff.max(axis=(0, 1)).tolist(), return_MPa=float(error[:, block].max()))
    return dict(case=case, branch=number, version=ops.version(), peak=peak + 1, states=len(fields),
                factor=float(trace[peak, 1]), drop=float(1. - trace[-1, 1] / trace[peak, 1]),
                cosine=float(cosine), backward_after=directions, groups=groups, steel_plastic=float(plastic.max()),
                max_abs_residual_N_Nmm=residual.tolist(), max_force_ratio=float(ratio),
                max_damage_after_last_turn=after_turn,
                steel_return_MPa=float(steel_error.max()))


def TestRun(cases):
    # Изолируем протокол нативного материала и полностью обнуляем его историю между опытами.
    for archive, name, number in cases:
        child = subprocess.run([sys.executable, "-B", __file__, "--case", archive, name, str(number)],
                               stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True, encoding="utf-8",
                               errors="replace")
        if child.returncode:
            raise RuntimeError(f"{name}/{number} OpenSees exit {child.returncode} {child.stdout[-1800:]}")
        yield json.loads(child.stdout)


def TestCheck(rows):
    """Фиксирует проверяемые контрпримеры. Пороги сравнения не входят в расчёт сечения."""
    assert len(rows) == 14 and sum(r["states"] for r in rows) == 938
    assert all(0. <= r["max_force_ratio"] <= 1. for r in rows)
    assert all(r["steel_plastic"] == 0. and r["steel_return_MPa"] == 0. for r in rows)
    unchanged = {(r["case"], r["branch"]) for r in rows
                 if all(g["max_damage"] == [0., 0.] for g in r["groups"].values())}
    assert unchanged == {("DeferredPairFast60", 2), ("StepPair16Fast60", 2), ("StepPair16Fast62", 2)}
    for row in rows:
        if (row["case"], row["branch"]) in unchanged:
            assert row["drop"] > .05 and row["cosine"] < 0.
            assert max(g["return_MPa"] for g in row["groups"].values()) < .0003
    late = next(r for r in rows if r["case"] == "StepPair32Fast60")
    assert late["backward_after"] == [late["peak"] + 1] and late["max_damage_after_last_turn"] == 0.
    shear = next(r for r in rows if r["case"] == "DeferredPairFast32" and r["branch"] == 1)
    assert shear["backward_after"] == [69] and shear["max_damage_after_last_turn"] > 0.


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", nargs=3)
    args = parser.parse_args()
    if args.case:
        try:
            print(json.dumps(TestReverse(*args.case[:2], int(args.case[2])), allow_nan=False))
        except Exception:
            import traceback
            traceback.print_exc(file=sys.stdout)
            raise
    else:
        cases = [("DeferredFastPairs", "DeferredPairFast" + str(mask), branch)
                 for mask in (32, 50, 52, 60, 62) for branch in (1, 2)]
        cases += [("DirectPeakPairs", "StepPair16Fast" + str(mask), 2) for mask in (32, 60, 62)]
        cases += [("DirectPeakPairs", "StepPair32Fast60", 2)]
        results = list(TestRun(cases))
        TestCheck(results)
        print(json.dumps(results, indent=2, allow_nan=False))
