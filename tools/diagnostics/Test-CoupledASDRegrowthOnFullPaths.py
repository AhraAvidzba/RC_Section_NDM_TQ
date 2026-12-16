"""ДЛЯ ТЕСТОВ. Сопоставление первого спада и повторного роста по полным историям шести путей."""
from hashlib import sha256
import json
from pathlib import Path
from runpy import run_path
import subprocess
import sys
from zipfile import ZipFile

import numpy as np


REPLAY = run_path(str(Path(__file__).with_name("Test-CoupledASDPeakReversal.py")))
DIRECTORY = REPLAY["DIRECTORY"]
SHA = "83c7c38051073f966ef8862d331698b3fdeea0ed4a190370bb1620f6cfae2185"


def TestHistory(archive, mask, concrete, material):
    """Находит первое наблюдаемое снижение на 5 % без интерполяции между принятыми состояниями."""
    import openseespy.opensees as ops
    case = f"DeferredSecantFull{mask}"
    fields, trace = REPLAY["AUDIT"]["TestRead"](archive, case, 1)
    reference = json.loads(archive.read(case + "/NativeProof.json"))
    proof = reference["branches"]["Branch0001"]
    assert proof["verified_states"] == len(fields) and proof["maximum_residual_ratio"] <= 1.
    factors = trace[:, 1]
    assert np.argmax(factors) == len(fields) - 1
    assert proof["peak"]["lambda"] == factors[-1] == reference["factor"]
    assert proof["terminal"]["index"] == len(fields)
    earlier = np.maximum.accumulate(factors)
    below = np.flatnonzero((earlier > 0.) & (factors <= .95 * earlier))
    result = dict(mask=mask, states=len(fields), maximum=float(factors[-1]), first=None)
    if not len(below):
        return result
    end = int(below[0])
    peak = int(np.argmax(factors[:end]))
    assert peak > 0 and (trace[peak:, 0] == 1.).all()
    recovery = int(peak + 1 + np.flatnonzero(factors[peak + 1:] > factors[peak])[0])
    low = int(peak + np.argmin(factors[peak:recovery]))

    def read(name):
        return archive.read(case + "/Independent/Inputs/" + name + ".bin")

    points = np.frombuffer(read("Points"), "<f8", offset=8).reshape(184, 3)
    active = points[:, 2] > 0.
    assert sum(active) == 120
    operators = REPLAY["TestOperators"](read("Operators"))
    parameters = np.frombuffer(read("Parameters"), "<f8")
    assert list(parameters[10:12]) == [concrete["poisson"], concrete["concrete_E_MPa"]]
    bars = REPLAY["TestBars"](material["axes_by_id"], read("Steel-Rebar"), read("Steel-A240"))
    REPLAY["TestConcrete"](ops, concrete)
    damage, plastic = {}, {}
    try:
        for i, field in enumerate(fields):
            strain = operators @ field
            REPLAY["TestStress"](ops, strain)
            bars.stress(strain)
            if i in (peak, peak + 1, end, low):
                damage[i] = REPLAY["TestDamage"](ops)[:, active, :]
                plastic[i] = bars.accumulated.copy()
            if i == low:
                break
    finally:
        ops.wipe()
    growth = np.diff(np.array(list(damage.values())), axis=0)
    assert np.isfinite(growth).all() and np.isfinite(list(plastic.values())).all() and np.min(growth) >= -1.e-13
    result.update(first=float(factors[peak]), first_index=peak + 1, crossing=end + 1,
                  crossing_factor=float(factors[end]), low=float(factors[low]), low_index=low + 1,
                  recovered_at=recovery + 1, recovered_factor=float(factors[recovery]),
                  damaged_to_crossing=(damage[end] - damage[peak] > 1.e-12).sum(axis=(0, 1)).tolist(),
                  damaged_at_first_step=(growth[0] > 1.e-12).sum(axis=(0, 1)).tolist(),
                  first_plastic_increment=float((plastic[peak + 1] - plastic[peak]).max()),
                  damaged_to_low=(damage[low] - damage[peak] > 1.e-12).sum(axis=(0, 1)).tolist(),
                  plastic_to_low=float((plastic[low] - plastic[peak]).max()))
    return result


def TestReplay(mask):
    """Воспроизводит материал на трёх станциях только при наличии спада в полном расчёте."""
    source = DIRECTORY / "CoupledASDSecantTiming_20261216.zip"
    assert sha256(source.read_bytes()).hexdigest() == SHA
    material = json.loads((DIRECTORY / "CoupledASDPeakMaterial_20261216.json").read_bytes())
    assert material["source_material_sha256"] == "59f5e82189ff8b425f1b95033463df254ac50d200eb478668f1ec397ffc24b8c"
    with ZipFile(source) as archive:
        return TestHistory(archive, mask, material["concrete"], material)


def TestAll():
    """Каждая история получает собственный экземпляр библиотеки и начальное состояние материала."""
    results = []
    for mask in (16, 20, 32, 44, 48, 50):
        # Внешний материал печатает заголовок при каждом запросе повреждения во всех 552 точках.
        completed = subprocess.run([sys.executable, "-B", __file__, "--native", str(mask)],
                                   stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, check=True,
                                   text=True, encoding="utf-8")
        results.append(json.loads(completed.stdout))
    assert [r["mask"] for r in results if r["first"] is None] == [44]
    with ZipFile(DIRECTORY / "CoupledASDDeferredAll63User100_20261216.zip") as matrix:
        for record in results:
            row = json.loads(matrix.read(f"Series/full-{record['mask']:02d}-1.json"))
            assert row["confirmed"] and record["maximum"] == row["factor"]
            if record["first"] is None:
                continue
            assert record["maximum"] > record["first"] and record["crossing_factor"] <= .95 * record["first"]
            assert record["damaged_at_first_step"][0] > 0 and record["damaged_to_crossing"][0] > 0
            assert record["damaged_to_low"][1] == 0 and record["plastic_to_low"] == 0.
    return results


if __name__ == "__main__":
    if sys.argv[1:2] == ["--native"]:
        print(json.dumps(TestReplay(int(sys.argv[2]))))
    else:
        print(json.dumps(TestAll(), indent=2))
