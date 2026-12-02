"""ДЛЯ ТЕСТОВ: независимо повторяет четыре материальных подшага и неизменный контроль локальности."""
import argparse
import json
from pathlib import Path
from runpy import run_path

import numpy as np


ROOT = Path(__file__).resolve().parents[2]


def TestMain():
    """Проверяет сохранённые исследовательские поля настоящим ASD; поля в VBA не передаются."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--probe', type=Path, required=True)
    parser.add_argument('--quarters', type=Path, required=True)
    args = parser.parse_args()
    reader = run_path(str(ROOT/'tools/diagnostics/Test-CoupledVBARawCompression.py'))
    source = reader['TestCaseFolder'](args.probe)
    api = run_path(str(args.probe/'ControlSource.py'))
    model = api['TestFrozenASDReference'](args.probe/'Fixture')
    reader['TestApplyInputPath'](model, source)
    model.fields = np.load(args.probe/'FrozenFields.npy')
    model.trace = np.load(args.probe/'FrozenTrace.npy')
    prefix = len(model.fields)
    model.TestReset(prefix)
    anchor = model.anchor.copy()
    point, side, target = reader['TestControl'](source)
    measure = float(model.state[2][1, side+1, point-1])
    values = np.fromfile(source/'ASDStrainResult.bin', '<f8')
    assert values.shape == (74,) and values[0] == 1.
    coarse = np.r_[values[14:], values[1]]
    states = np.load(args.quarters/'States.npy')
    assert states.shape == (4, 61) and np.isfinite(states).all()
    with np.load(args.probe/'Fixture/Scope.npz') as data:
        metric = data['metric']

    def TestNorm(field):
        return float(np.sqrt(max(0., field@metric@field)))

    native = api['TestCreateNativeContext'](model, prefix, args.quarters)
    records = []
    try:
        for index, state in enumerate(states, 1):
            _, errors, _, _ = native.EvaluateTest(state[:60], state[60], model.offset, model.direction, np.zeros(60), 0., 0.)
            _, _, tolerance, cuse, suse, _ = model.TestEvaluate(state[:60], state[60])
            scalar = 30000.*(model.TestRawCompression(state[:60])[side+1, point-1] - (measure+index/4.*(target-measure)))
            assert max(errors) <= tolerance and max(cuse, suse) <= 1. and abs(scalar) <= .0001
            records.append(dict(index=index, lambda_value=float(state[60]), errors_MPa=errors.tolist(),
                                tolerance_MPa=tolerance, concrete_use=cuse, steel_use=suse,
                                control_error_MPa=float(scalar)))
            native.ResponseTest(state[:60], True)
            model.TestResponse(state[:60], True)
    finally:
        native.CloseTest()
    first, middle, third, endpoint = states[:, :60]
    distance = TestNorm(coarse[:60]-anchor)
    ratios = [TestNorm(first-anchor)/TestNorm(middle-anchor),
              TestNorm(third-middle)/TestNorm(endpoint-middle),
              TestNorm(middle-anchor)/TestNorm(endpoint-anchor)]
    assert max(ratios) <= .75
    field_error = TestNorm(endpoint-coarse[:60])/distance
    lambda_error = abs(states[-1, 60]/coarse[60]-1.)
    assert field_error <= .25 and lambda_error <= .02
    chain = np.vstack((anchor, states[:, :60]))
    proof = dict(prefix=prefix, native_states_verified=4, locality_ratios=ratios,
                 endpoint_field_difference_ratio=field_error, relative_lambda_difference=float(lambda_error),
                 arc_chord_ratio=sum(TestNorm(b-a) for a, b in zip(chain[:-1], chain[1:]))/distance,
                 records=records, passed=True, vba_imported_external_fields=False,
                 cold_my_limit_certified=False)
    (args.quarters/'Replay.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    print(json.dumps({key: value for key, value in proof.items() if key != 'records'}, indent=2), flush=True)


if __name__ == '__main__':
    TestMain()
