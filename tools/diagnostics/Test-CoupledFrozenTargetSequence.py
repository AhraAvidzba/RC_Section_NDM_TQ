"""ДЛЯ ТЕСТОВ: сравнивает прямую коррекцию и последовательные цели на одной замороженной истории ASD."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct
from time import monotonic

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
SCRATCH = Path('D:/CodexScratch/RC_Section_NDM_TQ')


def TestSolveTargets(api, model, case, point, station, measure, span, seconds, staged):
    """Использует только собственные решения предыдущих целей. Интервал не меняет принятую историю."""
    history = [value.copy() for value in (*model.state, model.plastic, model.back)]
    initial = np.r_[model.anchor, model.factor]
    previous = current = initial
    before = reached = 0.
    increment = .1 if staged else 1.
    started = monotonic()
    records, accepted = [], []
    while reached < 1. and len(records) < 20:
        remaining = seconds - (monotonic() - started)
        if remaining <= 0.:
            break
        goal = min(1., reached + increment)
        guess = current if reached == before else current + (goal-reached)/(reached-before)*(current-previous)
        limit = min(remaining, 6.) if staged and goal < 1. else remaining
        candidate, row = api['TestSolveRawControl'](model, model.anchor, model.factor, station, point,
                                                    measure+goal*span, limit, initial=guess)
        row['target_fraction'] = goal
        records.append(row)
        if row['outcome'] == 'EquilibriumCandidate':
            accepted.append(candidate.copy())
            previous, current = current, candidate
            before, reached = reached, goal
            increment *= 2.
        elif not staged or increment < .025:
            break
        else:
            increment *= .5
    elapsed = monotonic() - started
    assert all(np.array_equal(a, b) for a, b in zip(history, (*model.state, model.plastic, model.back), strict=True))
    if accepted:
        np.save(case/'AcceptedCandidates.npy', np.stack(accepted))
    for index, (candidate, row) in enumerate(zip(accepted, (r for r in records if r['outcome'] == 'EquilibriumCandidate'), strict=True), 1):
        destination = case/f'Candidate{index}'
        destination.mkdir()
        row['native'] = api['TestVerifyNative'](model, len(model.fields), candidate[:60], float(candidate[60]), station, point, destination)
        assert row['native']['passed'] and abs(row['control_error_MPa']) <= .0001
        native_error = 30000.*abs(row['native']['native_coordinate'][1] - (measure+row['target_fraction']*span))
        assert native_error <= .0001, native_error
        row['native_target_error_MPa'] = native_error
    return dict(reached_fraction=reached, final_target_solved=reached == 1., seconds_before_native=elapsed,
                material_history_commits=0, records=records)


def TestMain():
    """Берёт точный вход VBA из сохранённой крупной пробы и сравнивает одинаковый общий бюджет обоих поисков."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--probe', required=True, type=Path)
    parser.add_argument('--output', required=True, type=Path)
    parser.add_argument('--seconds', default=30., type=float)
    args = parser.parse_args()
    assert 0. < args.seconds <= 60. and args.output.resolve().is_relative_to(SCRATCH.resolve())
    args.output.mkdir()
    api = run_path(str(args.probe/'ControlSource.py'))
    reader = run_path(str(ROOT/'tools/diagnostics/Test-CoupledVBARawCompression.py'))
    case = reader['TestCaseFolder'](args.probe)
    model = api['TestFrozenASDReference'](args.probe/'Fixture')
    reader['TestApplyInputPath'](model, case)
    model.fields = np.load(args.probe/'FrozenFields.npy')
    model.trace = np.load(args.probe/'FrozenTrace.npy')
    model.TestReset(len(model.fields))
    point, side, goal = struct.unpack('<iid', (case/'ASDStrainControl.bin').read_bytes())
    point -= 1
    station = side+1
    measure = float(model.state[2][1, station, point])
    assert goal > measure
    proof = dict(source=str(args.probe), prefix=len(model.fields), station=side, point=point+1,
                 measure=measure, target=goal, seconds_per_method=args.seconds, capacity_certified=False)
    for label, staged in [('Direct', False), ('Sequence', True)]:
        folder = args.output/label
        folder.mkdir()
        proof[label] = TestSolveTargets(api, model, folder, point, station, measure, goal-measure, args.seconds, staged)
        (args.output/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
        print(label, proof[label]['reached_fraction'], proof[label]['seconds_before_native'], flush=True)


if __name__ == '__main__':
    TestMain()
