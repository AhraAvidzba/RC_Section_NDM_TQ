"""ДЛЯ ТЕСТОВ: повторяет независимые проверки распакованной контрольной точки материального продолжения."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import subprocess
import sys

import numpy as np


def TestMain():
    """Проверяет хеши до повторов; подтверждает состояния и регрессии, сохраняя отрицательный холодный предел."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--evidence', type=Path, required=True)
    args = parser.parse_args()
    evidence = args.evidence.resolve()
    manifest = json.loads((evidence/'MANIFEST.json').read_bytes())
    for name, expected in manifest.items():
        path = (evidence/name).resolve()
        assert path.is_relative_to(evidence), name
        assert hashlib.sha256(path.read_bytes()).hexdigest() == expected, name
    source = evidence/'Source'
    audit = source/'tools/diagnostics/Test-CoupledForceGuidedHistoryAudit.py'
    cold = evidence/'Cold11/PathMx'
    subprocess.run([sys.executable, '-B', '-X', 'utf8', str(audit), '--folder', str(cold)], check=True)
    native = json.loads((cold/'NativeHistoryVerification.json').read_bytes())
    assert native['passed'] and len(native['records']) == 80 and not native['physical_limit_certified']
    tail = evidence/'FrozenTail'
    result = run_path(str(source/'tools/diagnostics/Test-CoupledVBARawCompression.py'))['TestVerifySeries'](tail)
    assert result['passed'] and result['accepted_count'] == 17
    subprocess.run([sys.executable, '-B', '-X', 'utf8', str(tail/'TestFrozenVBATerminalAccuracy.py'), '--run', str(tail)], check=True)
    accuracy = json.loads((tail/'TerminalAccuracy.json').read_bytes())
    assert accuracy['load_precision_check_passed'] and accuracy['strict_equilibrium_passed']
    records = []
    for key in ('NM', 'NMT', 'PathT', 'PathMxPeak', 'ConfigSteelCompression', 'ConfigSteelTension'):
        original, candidate = evidence/'Baseline'/key, evidence/'Cold10'/key
        before = np.fromfile(original/'Result.bin', '<f8')
        after = np.fromfile(candidate/'Result.bin', '<f8')
        mask = np.arange(33) != 5
        assert np.array_equal(before[mask], after[mask]), key
        for name in ('History.bin', 'LoadTrace.bin'):
            assert (original/name).read_bytes() == (candidate/name).read_bytes(), (key, name)
        assert (original/'Status.txt').read_text('utf-16').splitlines()[:2] == (candidate/'Status.txt').read_text('utf-16').splitlines()[:2]
        records.append(key)
    proof = dict(verified_hashes=len(manifest), cold_states=len(native['records']),
                 new_tail_states=result['accepted_count'], native_replay_passed=True,
                 terminal_accuracy_passed=True, regression_exact=records,
                 cold_vba_limit_certified=False, full_acceptance_passed=False)
    (evidence/'ReplayResult.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    print(json.dumps(proof, indent=2), flush=True)


if __name__ == '__main__':
    TestMain()
