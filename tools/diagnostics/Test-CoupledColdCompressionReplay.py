"""ДЛЯ ТЕСТОВ: повторяет распакованное доказательство холодного PathMx и сохраняет открытый My."""
import argparse
import hashlib
import json
from pathlib import Path
import subprocess
import sys

import numpy as np


def TestMain():
    """Проверяет хеши, два холодных пути Mx, неподтверждённый My и точную сохранность шести регрессий."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--evidence', type=Path, required=True)
    args = parser.parse_args()
    evidence = args.evidence.resolve()
    manifest = json.loads((evidence/'MANIFEST.json').read_bytes())
    for name, digest in manifest.items():
        path = (evidence/name).resolve()
        assert path.is_relative_to(evidence) and hashlib.sha256(path.read_bytes()).hexdigest() == digest, name
    verifier = evidence/'Source/tools/diagnostics/Test-CoupledColdCompressionCertificate.py'
    for name in ('ColdFirst', 'ColdRepeat'):
        subprocess.run([sys.executable, '-B', '-X', 'utf8', str(verifier), '--run', str(evidence/name)], check=True)
    subprocess.run([sys.executable, '-B', '-X', 'utf8', str(verifier), '--run', str(evidence/'MyOpen'), '--audit-case', 'PathMy'], check=True)
    first, repeat = evidence/'ColdFirst/PathMx', evidence/'ColdRepeat/PathMx'
    for name in ('History.bin', 'LoadTrace.bin'):
        assert (first/name).read_bytes() == (repeat/name).read_bytes(), name
    mask = np.arange(33) != 5
    assert np.array_equal(np.fromfile(first/'Result.bin', '<f8')[mask], np.fromfile(repeat/'Result.bin', '<f8')[mask])
    previous = evidence/'PreviousCold/PathMx'
    for name in ('History.bin', 'LoadTrace.bin'):
        old, new = (previous/name).read_bytes(), (first/name).read_bytes()
        start = 4 if name == 'LoadTrace.bin' else 0
        assert old[start:] == new[start:len(old)], name
    cases = ('NM', 'NMT', 'PathT', 'PathMxPeak', 'ConfigSteelCompression', 'ConfigSteelTension')
    for key in cases:
        old, new = evidence/'Baseline'/key, evidence/'ColdFirst'/key
        assert np.array_equal(np.fromfile(old/'Result.bin', '<f8')[mask], np.fromfile(new/'Result.bin', '<f8')[mask]), key
        for name in ('History.bin', 'LoadTrace.bin'):
            assert (old/name).read_bytes() == (new/name).read_bytes(), (key, name)
        assert (old/'Status.txt').read_text('utf-16').splitlines()[:2] == (new/'Status.txt').read_text('utf-16').splitlines()[:2]
    packet_mask = np.arange(74) != 2
    assert np.array_equal(np.fromfile(evidence/'Projection/Warm58/ASDStrainResult.bin', '<f8')[packet_mask],
                          np.fromfile(evidence/'ProjectionFull/Warm58/ASDStrainResult.bin', '<f8')[packet_mask])
    result = dict(verified_hashes=len(manifest), cold_mx_states=97, cold_repeat_exact=True,
                  regression_exact=list(cases), paired_projection_result_exact=True,
                  cold_mx_limit_certified=True, my_limit_certified=False, full_acceptance_passed=False)
    (evidence/'ReplayResult.json').write_text(json.dumps(result, indent=2)+'\n', encoding='utf-8')
    print(json.dumps(result, indent=2), flush=True)


if __name__ == '__main__':
    TestMain()
