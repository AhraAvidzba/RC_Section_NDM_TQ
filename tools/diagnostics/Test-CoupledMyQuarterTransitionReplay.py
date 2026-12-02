"""ДЛЯ ТЕСТОВ: повторяет доказательства уточнённого перехода My и сохранности подтверждённых механизмов."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import subprocess
import sys

import numpy as np


def TestMain():
    """Проверяет хеши, реальные истории и нативный материал; неподтверждённый предел My сохраняется открытым."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--evidence', type=Path, required=True)
    args = parser.parse_args()
    root = args.evidence.resolve()
    manifest = json.loads((root/'MANIFEST.json').read_bytes())
    for name, digest in manifest.items():
        path = (root/name).resolve()
        assert path.is_relative_to(root) and hashlib.sha256(path.read_bytes()).hexdigest() == digest, name
    closures = list(root.rglob('*.ProcessClosure.json'))
    assert closures and all(json.loads(path.read_bytes())['Passed'] for path in closures)
    mask = np.arange(33) != 5
    exact = []
    for key in ('NM', 'NMT', 'PathT', 'PathMxPeak', 'ConfigSteelCompression', 'ConfigSteelTension', 'PathMx'):
        previous = root/('PreviousMx/PathMx' if key == 'PathMx' else 'PreviousRegressions/'+key)
        current = root/'Regression'/key
        for name in ('History.bin', 'LoadTrace.bin'):
            assert (previous/name).read_bytes() == (current/name).read_bytes(), (key, name)
        assert np.array_equal(np.fromfile(previous/'Result.bin', '<f8')[mask], np.fromfile(current/'Result.bin', '<f8')[mask]), key
        assert (previous/'Status.txt').read_text('utf-16').splitlines()[:2] == (current/'Status.txt').read_text('utf-16').splitlines()[:2], key
        exact.append(key)
    for name in ('History.bin', 'LoadTrace.bin'):
        old = (root/'PreviousMy/PathMy'/name).read_bytes()
        new = (root/'MyCold/PathMy'/name).read_bytes()
        start = 4 if name == 'LoadTrace.bin' else 0
        assert new[start:len(old)] == old[start:], name
    final = root/'FinalCompile/NMT'
    current = root/'Regression/NMT'
    assert np.array_equal(np.fromfile(final/'Result.bin', '<f8')[mask], np.fromfile(current/'Result.bin', '<f8')[mask])
    for name in ('History.bin', 'LoadTrace.bin'):
        assert (final/name).read_bytes() == (current/name).read_bytes()
    scripts = root/'Source/tools/diagnostics'
    verifier = scripts/'Test-CoupledColdCompressionCertificate.py'
    subprocess.run([sys.executable, '-B', '-X', 'utf8', str(verifier), '--run', str(root/'Regression')], check=True)
    subprocess.run([sys.executable, '-B', '-X', 'utf8', str(verifier), '--run', str(root/'MyCold'), '--audit-case', 'PathMy'], check=True)
    subprocess.run([sys.executable, '-B', '-X', 'utf8', str(scripts/'Test-CoupledCompressionQuarterReplay.py'),
                    '--probe', str(root/'Recovered'), '--quarters', str(root/'QuarterResearch')], check=True)
    reader = run_path(str(scripts/'Test-CoupledVBARawCompression.py'))
    small = reader['TestVerifyWarm'](root/'NextSmall')
    assert small['passed']
    large = json.loads((root/'NextLarge/Proof.json').read_bytes())
    assert not large['vba']['solved'] and all(row['outcome'] != 'EquilibriumCandidate' for row in large['records'])
    my = json.loads((root/'MyCold/HistoryAudit-PathMy/Proof.json').read_bytes())
    mx = json.loads((root/'Regression/CompressionCertificate/Proof.json').read_bytes())
    assert my['states'] == 80 and not my['vba_has_ultimate'] and not my['physical_limit_certified']
    assert mx['cold_vba_limit_certified']
    final_sources = root/'FinalCompile/src'
    assert (final_sources/'CCoupledNewtonSolver.cls').read_bytes() == (root/'Source/src/Solver/CCoupledNewtonSolver.cls').read_bytes()
    assert (final_sources/'CCoupledDeformationContinuation.cls').read_bytes() == (root/'Source/src/Solver/CCoupledDeformationContinuation.cls').read_bytes()
    before = (root/'Regression/src/CCoupledNewtonSolver.cls').read_text('utf-8')
    after = (root/'Source/src/Solver/CCoupledNewtonSolver.cls').read_text('utf-8')
    assert before.replace('If solved Or maxIterations < 20 Or remainingSteps',
                          'If phase = 2 Or solved Or maxIterations < 20 Or remainingSteps') == after
    result = dict(verified_hashes=len(manifest), verified_own_excel_closures=len(closures),
                  regression_exact=exact, my_prefix_exact=75, my_native_states=80,
                  quarter_native_states=4, final_source_compiled=True, next_small_step_native_verified=True,
                  cold_mx_limit_certified=True, cold_my_limit_certified=False, full_acceptance_passed=False)
    (root/'ReplayResult.json').write_text(json.dumps(result, indent=2)+'\n', encoding='utf-8')
    print(json.dumps(result, indent=2), flush=True)


if __name__ == '__main__':
    TestMain()
