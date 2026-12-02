"""ДЛЯ ТЕСТОВ: независимая проверка материального поворота двумя полушагами и настоящим ASDConcrete3D."""
import argparse
from datetime import datetime
import hashlib
import json
from pathlib import Path
from runpy import run_path
from uuid import uuid4

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ/NativeSpatialArc')


def TestMain():
    """Проверяет сохранённый кандидат и оба полушага; явный исследовательский кандидат не импортируется в VBA."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run', type=Path, required=True)
    parser.add_argument('--index', type=int, required=True)
    parser.add_argument('--candidate', type=Path)
    args = parser.parse_args()
    folder = BASE/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'CompressionCorner-'+uuid4().hex[:8])
    folder.mkdir()
    (folder/'TestSource.py').write_bytes(Path(__file__).read_bytes())
    print(folder, flush=True)
    reader = run_path(str(ROOT/'tools/diagnostics/Test-CoupledVBARawCompression.py'))
    source = reader['TestCaseFolder'](args.run)
    prefix = json.loads((source/'Expected.json').read_bytes())['fixed_prefix_count']
    point, side, _ = reader['TestControl'](source)
    code = args.run/'ResearchControlSource.py'
    if not code.is_file():
        code = args.run/'ControlSource.py'
    api = run_path(str(code))
    model = api['TestFrozenASDReference'](args.run/'Fixture')
    reader['TestApplyInputPath'](model, source)
    if (args.run/'FrozenFields.npy').is_file():
        model.fields = np.load(args.run/'FrozenFields.npy')
        model.trace = np.load(args.run/'FrozenTrace.npy')
    model.TestReset(prefix)
    native = api['TestCreateNativeContext'](model, prefix, folder)
    if args.candidate:
        candidate = np.load(args.candidate)
        assert candidate.shape == (61,) and np.isfinite(candidate).all()
        states = np.array([candidate])
        records = [dict(target=reader['TestControl'](source)[2])]
    elif (source/'VBAAccepted.npy').is_file():
        verification = json.loads((source/'IndependentSeriesVerification.json').read_bytes())
        states = np.load(source/'VBAAccepted.npy')
        records = [row for row in verification['records'] if row['accepted']]
    else:
        values = np.fromfile(source/'ASDStrainResult.bin', '<f8')
        assert (args.run/'FrozenFields.npy').is_file() and len(values) == 74 and values[0] == 1.
        states = np.array([np.r_[values[14:], values[1]]])
        records = [dict(target=reader['TestControl'](source)[2])]
    index = args.index-1
    assert 0 <= index < len(states)
    for candidate in states[:index]:
        model.TestResponse(candidate[:60], True)
        native.ResponseTest(candidate[:60], True)
    anchor = model.anchor.copy() if index == 0 else states[index-1, :60].copy()
    factor = model.factor if index == 0 else float(states[index-1, 60])
    coarse = states[index]
    target = records[index]['target']
    measure = float(model.state[2][1, side+1, point-1])
    with np.load(args.run/'Fixture/Scope.npz') as data:
        metric = data['metric']

    def TestNorm(field):
        """Читает ту же тензорную метрику трёх станций, исключая служебные множители связей."""
        return float(np.sqrt(max(0., field@metric@field)))

    proof = dict(source_run=str(args.run), prefix=prefix, index=args.index, point=point, station=side,
                 start=measure, target=target, passed=False, cold_vba_limit_certified=False)
    if args.candidate:
        _, errors, _, _ = native.EvaluateTest(coarse[:60], coarse[60], model.offset, model.direction, np.zeros(60), 0., 0.)
        _, _, tolerance, cuse, suse, _ = model.TestEvaluate(coarse[:60], coarse[60])
        control_error = 30000.*(model.TestRawCompression(coarse[:60])[side+1, point-1]-target)
        assert max(errors) <= tolerance and max(cuse, suse) <= 1. and abs(control_error) <= .0001
        proof.update(candidate_origin='independent research, not imported into VBA', candidate_sha256=hashlib.sha256(args.candidate.read_bytes()).hexdigest())
    half_target = measure+.5*(target-measure)
    middle, half = api['TestSolveRawControl'](model, anchor, factor, side+1, point-1, half_target, 25.,
                                            initial=.5*(np.r_[anchor, factor]+coarse))
    proof['half'] = half
    if half['outcome'] == 'EquilibriumCandidate':
        np.save(folder/'Middle.npy', middle)
        _, errors, _, _ = native.EvaluateTest(middle[:60], middle[60], model.offset, model.direction, np.zeros(60), 0., 0.)
        proof['half_native_errors_MPa'] = errors.tolist()
        proof['half_native_passed'] = bool(max(errors) <= half['tolerance_MPa'] and max(half['concrete_use'], half['steel_use']) <= 1.)
        model.TestResponse(middle[:60], True)
        native.ResponseTest(middle[:60], True)
        endpoint, end = api['TestSolveRawControl'](model, middle[:60], middle[60], side+1, point-1, target, 25., initial=coarse)
        proof['end'] = end
        if end['outcome'] == 'EquilibriumCandidate':
            np.save(folder/'End.npy', endpoint)
            _, errors, _, _ = native.EvaluateTest(endpoint[:60], endpoint[60], model.offset, model.direction, np.zeros(60), 0., 0.)
            proof['end_native_errors_MPa'] = errors.tolist()
            proof['end_native_passed'] = bool(max(errors) <= end['tolerance_MPa'] and max(end['concrete_use'], end['steel_use']) <= 1.)
            distance = TestNorm(coarse[:60]-anchor)
            assert distance > 0.
            proof['half_distance_ratio'] = TestNorm(middle[:60]-anchor)/distance
            proof['endpoint_field_difference_ratio'] = TestNorm(endpoint[:60]-coarse[:60])/distance
            proof['relative_lambda_difference'] = float(abs(endpoint[60]/coarse[60]-1.))
            proof['passed'] = bool(proof['half_native_passed'] and proof['end_native_passed'] and
                                   proof['half_distance_ratio'] <= .75 and proof['endpoint_field_difference_ratio'] <= .25 and
                                   proof['relative_lambda_difference'] <= .02)
    native.CloseTest()
    np.save(folder/'Anchor.npy', np.r_[anchor, factor])
    np.save(folder/'Coarse.npy', coarse)
    (folder/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    print(json.dumps(proof, indent=2), flush=True)
    if not proof['passed']:
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
