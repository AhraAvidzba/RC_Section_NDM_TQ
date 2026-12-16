"""ДЛЯ ТЕСТОВ. Сверка шага поля в независимых поисках первого пика по архивам без Excel."""
from hashlib import sha256
import json
from pathlib import Path
from runpy import run_path
from struct import unpack_from
from zipfile import ZipFile

import numpy as np


DIRECTORY = Path(__file__).resolve().parents[2] / "tests" / "fixtures"
TestStrainMetric = run_path(str(Path(__file__).with_name("Test-CoupledASDColdSecants.py")))["TestStrainMetric"]


def TestRead(archive, case, number):
    """Извлекает полную принятую историю, включая постоянную часть нагрузки."""
    key = f"{case}/Branches/Branch{number:04d}."
    raw, values = (archive.read(key + kind + ".bin") for kind in ("History", "LoadTrace"))
    width, = unpack_from("<i", raw)
    count, = unpack_from("<i", values)
    assert width == 60 and count > 0
    fields = np.frombuffer(raw, "<f8", offset=4).reshape(count, width)
    trace = np.frombuffer(values, "<f8", offset=4).reshape(count, 2)
    assert np.isfinite(fields).all() and np.isfinite(trace).all()
    return fields, trace


def TestStep(fields, trace, metric, anchor, denominator):
    """Вычисляет верхнюю границу первого прогноза и остаток по неравномерным фактическим длинам."""
    lengths = np.linalg.norm(np.diff(fields @ metric.T, axis=0), axis=1)
    i = anchor - 1
    assert i >= 16 and (trace[i-16:i+2, 0] == 1.).all()
    left, middle, current, reached = trace[i-2:i+2, 1]
    first, previous, actual = lengths[i-2:i+1]
    assert min(first, previous, actual) > 0. and current > 1.
    slope = (current - middle) / previous
    curvature = 2. * abs(slope - (middle - left) / first) / (first + previous)
    nominal = max(np.median(lengths[i-4:i]), np.median(lengths[i-16:i]))
    # Для исследуемых точек вдали от λ = 1 задана относительная точность 2 %.
    proposed = min(2. * nominal, np.sqrt(2. * .02 * current / (denominator * curvature)))
    remainder = abs(reached - current - slope * actual) * actual / (actual + previous)
    return dict(anchor=anchor, share=denominator, factor_before=float(current), factor_after=float(reached),
                proposed_micro=float(1.e6 * proposed), actual_micro=float(1.e6 * actual),
                quadratic_percent=float(100. * remainder / current))


def TestEvidence(archive):
    """Сверяет нагрузки, поля пика, остановки, невязки и повторяемость входов независимо от сводной таблицы."""
    cases = json.loads(archive.read("Summary.json"))["cases"]
    assert len({c["override_sha256"] for c in cases.values()}) == 1
    confirmed, count = set(), 0
    for mask in (24, 32, 40, 44, 50, 52, 60, 62):
        case = f"DeferredPairFast{mask}"
        proof = json.loads(archive.read(case + "/NativeProof.json"))
        assert proof["live_components"] == 314 and proof["source_unchanged"]
        assert sha256(archive.read(case + "/LiveOverrides/Overrides.json")).hexdigest() == cases[case]["override_sha256"]
        histories = []
        for i, (name, branch) in enumerate(sorted(proof["branches"].items()), 1):
            assert name == f"Branch{i:04d}"
            fields, trace = TestRead(archive, case, i)
            assert branch["verified_states"] == len(fields) and branch["maximum_residual_ratio"] <= 1.
            top = trace[trace[:, 0] == 1., 1].max()
            assert branch["peak"]["lambda"] == top
            histories.append((fields, trace, top))
            count += len(fields)
        result = np.frombuffer(archive.read(case + "/Result.bin"), "<f8")
        assert result.shape == (33,)
        if proof["status"] == "OK":
            assert proof["capacity_confirmed"] and result[0] == 1. and result[5] <= 120.
            assert len(histories) == 3 and result[1] == proof["factor"] == histories[1][2]
            for _, trace, top in histories[:2]:
                assert trace[-1, 0] == 1. and trace[-1, 1] <= .95 * top
            peak_fields, peak_trace, _ = histories[2]
            assert peak_trace[-1, 1] == result[1]
            for long, short in zip(histories[1][:2], (peak_fields, peak_trace)):
                assert long[:len(short)].tobytes() == short.tobytes()
            confirmed.add(mask)
        else:
            assert proof["status"] == "TimeOut" and not proof["capacity_confirmed"]
            assert not np.any(result[:2]) and not np.any(result[8:20]) and not np.any(result[26:32])
            lower, = np.frombuffer(archive.read(case + "/ConfirmedLower.bin"), "<f8")
            assert lower == max(row[2] for row in histories)
            kept = archive.read(case + "/ConfirmedLoadTrace.bin")
            assert any(row[2] == lower and kept[4:] == row[1].tobytes() for row in histories)
    assert confirmed == {32, 50, 52, 62} and count == 1810


def TestPairSteps():
    """Восстанавливает первый различающийся шаг по двум независимым сборкам и трём уровням уточнения."""
    baseline = DIRECTORY / "CoupledASDDirectPeakPairs_20261216.zip"
    pairs = DIRECTORY / "CoupledASDDeferredFastPairs_20261216.zip"
    assert sha256(baseline.read_bytes()).hexdigest() == "6af26f2f8bb382b7532bbb9f9317fcaad32be190c5e1a08ae3dd78aa2507a227"
    assert sha256(pairs.read_bytes()).hexdigest() == "833a6f7b573a2b2397ee2bf26c10ab9bd5b7e4dcb5b9e0d1c315b66428ce0b0a"
    with ZipFile(baseline) as old, ZipFile(pairs) as new:
        TestEvidence(new)
        raw = {(z.read(n.removesuffix("Operators.bin") + "Points.bin"), z.read(n))
               for z in (old, new) for n in z.namelist() if n.endswith("/Inputs/Operators.bin")}
        assert len(raw) == 1
        metric = TestStrainMetric(*raw.pop())
        results = {}
        for mask in (32, 60, 62):
            levels = []
            for number in (1, 2):
                previous = TestRead(old, f"ObservedFieldPairFast{mask}", number)
                recent = TestRead(new, f"DeferredPairFast{mask}", number)
                assert all(a.tobytes() == b.tobytes() for a, b in zip(previous, recent))
                levels.append(recent)
            levels.append(TestRead(old, f"StepPair16Fast{mask}", 2))
            anchor = next(i for i in range(min(len(fields) for fields, _ in levels))
                          if len({(fields[i].tobytes(), trace[i].tobytes()) for fields, trace in levels}) > 1)
            rows = [TestStep(fields, trace, metric, anchor, den)
                    for (fields, trace), den in zip(levels, (8, 16, 32))]
            assert rows[2]["proposed_micro"] < rows[1]["proposed_micro"]
            if mask in (60, 62):
                assert rows[2]["actual_micro"] > rows[1]["actual_micro"]
            results[mask] = rows
    return results


if __name__ == "__main__":
    print(json.dumps(TestPairSteps(), indent=2, ensure_ascii=False))
