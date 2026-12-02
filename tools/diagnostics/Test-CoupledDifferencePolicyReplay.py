"""ДЛЯ ТЕСТОВ: повторяет сравнение частных политик разности с сохранением отрицательной холодной регрессии."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import subprocess
import sys

import numpy as np


def TestMain():
    """Проверяет исходники, фактические истории, совпадающий вход и нативный материал; частный вариант остаётся непринятым."""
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
    reset = json.loads((root/'MicroReset/Proof.json').read_bytes())
    reuse = json.loads((root/'MicroReuse/Proof.json').read_bytes())
    assert [row['solved'] for row in reset['records']] == [True, True]
    assert [row['solved'] for row in reuse['records']] == [False, True]
    reader = run_path(str(root/'Source/tools/diagnostics/Test-CoupledVBARawCompression.py'))
    for index in (1, 2):
        first = root/f'MicroReset/Case{index}'
        second = root/f'MicroReuse/Case{index}'
        left, right = reader['TestCaseFolder'](first), reader['TestCaseFolder'](second)
        for name in ('Input.bin', 'Limits.bin', 'SpatialArc.bin', 'ASDStrainControl.bin'):
            assert (left/name).read_bytes() == (right/name).read_bytes(), (index, name)
        assert reader['TestVerifyWarm'](first)['passed']
        if index == 2:
            assert reader['TestVerifyWarm'](second)['passed']
        else:
            values = np.fromfile(right/'ASDStrainResult.bin', '<f8')
            assert values.shape == (8,) and values[0] == 0. and values[7] == 30.
    mask = np.arange(33) != 5
    exact = []
    for key in ('NM', 'NMT', 'PathT', 'PathMxPeak', 'ConfigSteelCompression', 'ConfigSteelTension'):
        before, after = root/'Reference'/key, root/'ExperimentalMx'/key
        for name in ('History.bin', 'LoadTrace.bin'):
            assert (before/name).read_bytes() == (after/name).read_bytes(), (key, name)
        assert np.array_equal(np.fromfile(before/'Result.bin', '<f8')[mask], np.fromfile(after/'Result.bin', '<f8')[mask]), key
        assert (before/'Status.txt').read_text('utf-16').splitlines()[:2] == (after/'Status.txt').read_text('utf-16').splitlines()[:2]
        exact.append(key)
    analysis = json.loads((root/'Variants/Analysis.json').read_bytes())
    for key, baseline, current in (('PathMx', root/'Reference', root/'ExperimentalMx'),
                                   ('PathMy', root/'ReferenceMy', root/'ExperimentalMy')):
        a = np.frombuffer((baseline/key/'History.bin').read_bytes(), '<f8', offset=4).reshape(-1, 60)
        b = np.frombuffer((current/key/'History.bin').read_bytes(), '<f8', offset=4).reshape(-1, 60)
        ta = np.frombuffer((baseline/key/'LoadTrace.bin').read_bytes(), '<f8', offset=4).reshape(-1, 2)
        tb = np.frombuffer((current/key/'LoadTrace.bin').read_bytes(), '<f8', offset=4).reshape(-1, 2)
        prefix = analysis['comparisons'][key]['exact_prefix']
        assert np.array_equal(a[:prefix], b[:prefix]) and np.array_equal(ta[:prefix], tb[:prefix])
        assert not np.array_equal(a[prefix], b[prefix])
    scripts = root/'Source/tools/diagnostics'
    certificate = scripts/'Test-CoupledColdCompressionCertificate.py'
    for name, key in (('ExperimentalMy', 'PathMy'), ('ExperimentalMx', 'PathMx')):
        subprocess.run([sys.executable, '-B', '-X', 'utf8', str(certificate), '--run', str(root/name), '--audit-case', key], check=True)
        proof = json.loads((root/name/('HistoryAudit-'+key)/'Proof.json').read_bytes())
        assert proof['native_all_states_passed'] and not proof['vba_has_ultimate'] and not proof['physical_limit_certified']
    subprocess.run([sys.executable, '-B', '-X', 'utf8', str(certificate), '--run', str(root/'Reference')], check=True)
    working = root/'Source/src/Solver/CCoupledNewtonSolver.cls'
    baseline = root/'ReferenceFinal/src/CCoupledNewtonSolver.cls'
    assert working.read_bytes() == baseline.read_bytes()
    result = dict(verified_hashes=len(manifest), own_closure_protocols=len(closures),
                  native_micro_states=3, exact_regressions=exact, experimental_mx_states=69, experimental_my_states=78,
                  production_solver_changed=False, policy_accepted=False, full_acceptance_passed=False)
    (root/'ReplayResult.json').write_text(json.dumps(result, indent=2)+'\n', encoding='utf-8')
    print(json.dumps(result, indent=2), flush=True)


if __name__ == '__main__':
    TestMain()
