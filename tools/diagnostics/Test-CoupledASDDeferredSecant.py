"""ДЛЯ ТЕСТОВ. Сверяет принятые состояния ASD и передачу нагрузки при TimeOut без Excel и каталогов на D."""
from hashlib import sha256
import json
from pathlib import Path
from struct import iter_unpack, unpack, unpack_from
from zipfile import ZipFile


FIXTURES = Path(__file__).resolve().parents[2] / "tests" / "fixtures"


def TestReadTrace(data):
    """Отделяет наращивание постоянной части от множителя выбранных усилий."""
    count, = unpack_from("<i", data)
    assert len(data) == 4 + 16 * count
    return [factor for fraction, factor in iter_unpack("<dd", data[4:]) if fraction == 1.]


def TestHandoff(archive, mask):
    """Сравнивает исходную и исправленную передачу одного и того же физического префикса."""
    reference = None
    for kind in ("Original", "Kept"):
        stem = f"{kind}HandoffFast{mask}/"
        trace, fields = (archive.read(stem + "Branches/Branch0001." + name + ".bin")
                         for name in ("LoadTrace", "History"))
        if reference is None:
            reference = trace, fields
        assert reference == (trace, fields)
        assert unpack_from("<i", trace) == (5,) and len(fields) == 4 + 5 * 60 * 8
        assert max(TestReadTrace(trace)) == .25
        assert archive.read(stem + "Status.txt").decode("utf-16").splitlines()[0] == "TimeOut"
        out = unpack("<33d", archive.read(stem + "Result.bin"))
        assert not any(out[:2] + out[8:20] + out[26:32])  # Предельные усилия, состояние и запас не публикуются.
        lower, = unpack("<d", archive.read(stem + "ConfirmedLower.bin"))
        kept = archive.read(stem + "ConfirmedLoadTrace.bin")
        if kind == "Original":
            assert lower == 0. and not TestReadTrace(kept)
        else:
            assert lower == .25 and kept == trace
            assert archive.read(stem + "LoadTrace.bin") == trace
            assert archive.read(stem + "History.bin") == fields


def TestColdSearch(archive, parent):
    """Вычисляет максимумы по первичным двоичным данным и сверяет протокол независимого расчёта."""
    summary = json.loads(archive.read("Summary.json"))
    assert sha256((FIXTURES / summary["parent_archive"]).read_bytes()).hexdigest() == summary["parent_sha256"]
    assert len(summary["cases"]) == 14
    total, solved = 0, set()
    for name in summary["cases"]:
        stem = name + "/Branches/Branch0001."
        trace, fields = (archive.read(stem + kind + ".bin") for kind in ("LoadTrace", "History"))
        proof = json.loads(archive.read(name + "/NativeProof.json"))
        branch = proof["branches"]["Branch0001"]
        count, = unpack_from("<i", trace)
        assert len(proof["branches"]) == 1 and count == branch["verified_states"]
        assert sha256(trace).hexdigest() == branch["trace_sha256"]
        assert sha256(fields).hexdigest() == branch["history_sha256"]
        assert len(fields) == 4 + 60 * count * 8 and branch["maximum_residual_ratio"] <= 1.
        total += count
        peak = max(TestReadTrace(trace))
        assert peak == branch["peak"]["lambda"]
        if proof["status"] == "TimeOut":
            assert not proof["capacity_confirmed"] and proof["unresolved_output"]["ultimate_and_state_outputs_empty"]
            assert proof["unresolved_output"]["confirmed_lower"] == peak
            continue
        assert proof["capacity_confirmed"] and proof["factor"] == peak
        if name.startswith("DeferredSecant"):
            mask = proof["mask"]
            solved.add(mask)
            assert .99 <= branch["terminal"]["utilization"] <= 1. and proof["core_seconds"] <= 240.
            if mask in (16, 32, 48):
                old = f"cold/Full{mask}/Branches/Branch0001."
                assert parent.read(old + "LoadTrace.bin") == trace
                assert parent.read(old + "History.bin") == fields
    assert solved == {16, 20, 32, 44, 48, 50} and total == 845


def TestDeferredSecant():
    """Проверяет сохранённые доказательства отдельно от нового расчёта в VBA."""
    with ZipFile(FIXTURES / "CoupledASDDeferredBuild_20261216.zip") as build:
        audit = json.loads(build.read("build/Verification.json"))
        assert audit["all_314_decoded_stored_and_live_modules_verified"]
        assert audit["saved_code_matches_current_sources"] and len(audit["worksheet_layout_checks"]) == 5
        for name, digest in audit["build"]["Updated"].items():
            assert sha256(build.read("build/" + name + ".cls")).hexdigest().upper() == digest
        for mask in (32, 52):
            TestHandoff(build, mask)
    with ZipFile(FIXTURES / "CoupledASDSecantTiming_20261216.zip") as calculations, \
            ZipFile(FIXTURES / "CoupledASDConstraintRestart_20261216.zip") as parent:
        TestColdSearch(calculations, parent)
    print("Проверены 14 расчётов, 845 записей и две пары прерываний при передаче истории.")


if __name__ == "__main__":
    TestDeferredSecant()
