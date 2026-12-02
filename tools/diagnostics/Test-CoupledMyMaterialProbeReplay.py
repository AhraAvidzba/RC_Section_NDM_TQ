"""ДЛЯ ТЕСТОВ: повторяет самодостаточную проверку малого шага My без запуска Excel."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import subprocess
import sys

import numpy as np


def TestMain():
    """Проверяет хеши, неизменный физический вход, единственную частную правку и настоящий материал; предел My не подтверждается."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--evidence', type=Path, required=True)
    args = parser.parse_args()
    folder = args.evidence.resolve()
    manifest = json.loads((folder/'MANIFEST.json').read_bytes())
    for name, digest in manifest.items():
        path = (folder/name).resolve()
        assert path.is_relative_to(folder) and hashlib.sha256(path.read_bytes()).hexdigest() == digest, name
    best, original = folder/'Recovered', folder/'OriginalSmall'
    for name in ('Input.bin', 'Limits.bin', 'SpatialArc.bin', 'ASDStrainControl.bin'):
        assert (best/'Warm75'/name).read_bytes() == (original/'Warm75'/name).read_bytes(), name
    for name in ('FrozenFields.npy', 'FrozenTrace.npy'):
        assert (best/name).read_bytes() == (original/name).read_bytes(), name
    baseline = (folder/'Source/src/Solver/CCoupledNewtonSolver.cls').read_text('utf-8')
    patched = (best/'Patches/CCoupledNewtonSolver.cls').read_text('utf-8')
    token = 'relativeDifferenceStep:=100# * HYBRID_DIFFERENCE_STEP'
    assert patched.count(token) == 1
    assert patched.replace(token, 'relativeDifferenceStep:=HYBRID_DIFFERENCE_STEP') == baseline
    reader = run_path(str(folder/'Source/tools/diagnostics/Test-CoupledVBARawCompression.py'))
    result = reader['TestVerifyWarm'](best)
    assert result['passed']
    values = np.fromfile(best/'Warm75/ASDStrainResult.bin', '<f8')
    assert values[0] == 1. and values[7] == 7. and values[3] < .99
    corner = json.loads((folder/'Corner/Proof.json').read_bytes())
    assert not corner['passed'] and corner['half_native_passed'] and corner['end_native_passed']
    assert corner['half_distance_ratio'] > .75
    api = run_path(str(best/'ControlSource.py'))
    model = api['TestFrozenASDReference'](best/'Fixture')
    reader['TestApplyInputPath'](model, best/'Warm75')
    model.fields = np.load(best/'FrozenFields.npy')
    model.trace = np.load(best/'FrozenTrace.npy')
    model.TestReset(len(model.fields))
    native = api['TestCreateNativeContext'](model, len(model.fields), folder/'CornerReplay')
    point, side, target = reader['TestControl'](best/'Warm75')
    measure = float(model.state[2][1, side+1, point-1])
    try:
        for name, level in (('Middle.npy', .5*(measure+target)), ('End.npy', target)):
            state = np.load(folder/'Corner'/name)
            _, errors, _, _ = native.EvaluateTest(state[:60], state[60], model.offset, model.direction, np.zeros(60), 0., 0.)
            _, _, tolerance, cuse, suse, _ = model.TestEvaluate(state[:60], state[60])
            scalar = 30000.*(model.TestRawCompression(state[:60])[side+1, point-1]-level)
            assert max(errors) <= tolerance and max(cuse, suse) <= 1. and abs(scalar) <= .0001
            native.ResponseTest(state[:60], True)
            model.TestResponse(state[:60], True)
    finally:
        native.CloseTest()
    subprocess.run([sys.executable, '-B', '-X', 'utf8', str(folder/'Source/tools/diagnostics/Test-CoupledFrozenPathTangent.py'), '--run', str(best)], check=True)
    proof = dict(verified_hashes=len(manifest), physical_input_exact=True, single_private_difference_change=True,
                 vba_step_native_verified=True, vba_lambda=float(values[1]), vba_seconds=float(values[2]),
                 corner_locality_passed=False, cold_my_limit_certified=False, full_acceptance_passed=False)
    (folder/'ReplayResult.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    print(json.dumps(proof, indent=2), flush=True)


if __name__ == '__main__':
    TestMain()
