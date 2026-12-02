"""ДЛЯ ТЕСТОВ. Делит отклонённые равновесные пробы Excel по физической хорде с повторным интегрированием ASD."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
from time import monotonic
from zipfile import ZipFile

import numpy as np


TOOLS = Path(__file__).parent
OBSERVED = run_path(str(TOOLS / 'Test-CoupledObservedArc.py'))
CORNER = OBSERVED['CORNER']
REPLAY = OBSERVED['REPLAY']
SHEAR = CORNER['SHEAR']


def TestCases(archive, case):
    """Выбирает равновесные пробы первой фазы, отклонённые контроллером, и сверяет оба предыдущих поля."""
    case.mkdir()
    with ZipFile(archive) as source:
        audit = json.loads(source.read('Observed/Proof.json'))
        for name in ('Input.bin', 'Limits.bin', 'ReadBack.bin', 'History.bin', 'LoadTrace.bin', 'ArcProbes.bin'):
            data = source.read('ColdExcel/' + name)
            if name in audit['source']:
                assert hashlib.sha256(data).hexdigest() == audit['source'][name]
            (case/name).write_bytes(data)
    history = REPLAY['TestColdFields'](case)
    packets = OBSERVED['TestReadProbes'](case/'ArcProbes.bin')
    decisions = {(int(p[0]), int(p[2])): int(p[18]) for p, *_ in packets if p[1] == 2}
    cases = []
    for p, control, _, anchor, prior, trial, _ in packets:
        if p[1] != 1 or p[17] != 1 or p[21] != 1 or decisions.get((int(p[0]), int(p[2]))) != 0:
            continue
        indices = [i for i in range(84, 88) if np.array_equal(anchor, history[i][0])
                   and np.array_equal(prior, history[i-1][0])]
        if indices:
            assert len(indices) == 1
            cases.append((indices[0], int(p[2]), trial, float(p[24]), control))
    assert len(cases) == 6 and len({probe for _, probe, *_ in cases}) == 6
    return history, cases


def TestDivide(folder, case, history, event, count):
    """Каждая цепочка восстанавливает историю с нуля и фиксирует только подтверждённые подшаги."""
    started = monotonic()
    idx, probe, trial, trial_factor, original_control = event
    initial, fraction, anchor_factor, _ = history[idx]
    assert fraction == 1.
    model = SHEAR['TestModel'](folder, case)
    native = REPLAY['CREATE'](model, 0, folder)
    limits = np.fromfile(case/'ReadBack.bin', '<f8')[:3]
    metric = CORNER['TestMetric'](model)
    direction = trial - initial
    length = float(np.linalg.norm(metric@direction))
    projection = metric.T@(metric@direction)/length
    saved, records = [], []
    coords = np.zeros((3, model.nc, 2))
    baseline = None
    zero = np.zeros(60)
    result = dict(anchor=idx+1, probe=probe, divisions=count, original_lambda=trial_factor,
                  chord_length=length, substeps=records, complete=False)
    try:
        for field, fraction, factor, _ in history[:idx+1]:
            baseline, coords = SHEAR['TestRecord'](native, model, field, factor, model.offset*fraction,
                                                   model.direction, limits, zero, coords)
        original_coords = model.TestResponse(trial)[1][2][:, :, :model.nc].transpose(1, 2, 0)
        original_force_error = native.EvaluateTest(trial, trial_factor, model.offset, model.direction, zero, 0., 0.)[1]
        original_tol = model.TestEvaluate(trial, trial_factor)[2]
        assert max(original_force_error) <= original_tol
        original_plastic = model.plastic.copy()
        axial_strain = model.TestResponse(trial)[2]
        relative = model.E * (axial_strain - original_plastic) - model.back
        original_plastic += (np.maximum(relative-model.fyt, 0.) + np.minimum(relative+model.fyc, 0.))/(model.E+model.H)
        original_use = float(original_coords[:, :, 1].max()/limits[2])
        result.update(anchor_compression=baseline['compression_use'], original_compression=original_use,
                      original_error_ratio=float(max(original_force_error)/original_tol))
        _, bar = CORNER['CONTROL']['TestBarProjection'](model, initial, limits)
        anchor, factor = initial, anchor_factor
        for i in range(1, count+1):
            part = i/count
            seed = initial + part*direction
            predicted_factor = anchor_factor + part*(trial_factor-anchor_factor)
            goal = float(projection@seed)
            _, errors, tolerance, *_ = model.TestEvaluate(seed, predicted_factor)
            step = dict(part=i, linear_seed_force_ratio=float(max(errors)/tolerance))
            records.append(step)
            solution = None
            if max(errors) <= tolerance:
                # Прогноз является равновесным только после проверки в нативном материале на текущей истории.
                _, external, _, _ = native.EvaluateTest(seed, predicted_factor, model.offset, model.direction, projection, goal, 0.)
                if max(external[:3]) <= tolerance and external[3] <= .0001:
                    solution = seed, predicted_factor
                    step['method'] = 'admissible_linear_seed'
            if solution is None:
                predictor = seed - anchor
                local = CORNER['TestCorner'](model, anchor-predictor, anchor, projection, bar, goal, True)
                solution, correction = local.TestSolve(native, None, True, 6., 1., False)
                step.update(method='bounded_native_corrector', correction=correction)
            if solution is None:
                result['reason'] = 'no_local_equilibrium'
                break
            anchor, factor = solution
            row, coords = SHEAR['TestRecord'](native, model, anchor, factor, model.offset, model.direction, limits, projection, coords)
            step.update(equilibrium=row, correction_over_chord=float(np.linalg.norm(metric@(anchor-seed))/length),
                        original_control=float(original_control@(anchor-initial)))
            saved.append(np.r_[anchor, factor])
        result['native_coordinate_error'] = float(np.max(abs(SHEAR['TestReadCoordinates'](native)-coords)))
        assert result['native_coordinate_error'] < 1.e-10
        if len(saved) == count:
            result.update(complete=True, final_lambda=float(factor), final_compression=row['compression_use'],
                          final_field_difference_over_chord=float(np.linalg.norm(metric@(anchor-trial))/length),
                          lambda_difference=float(factor-trial_factor),
                          compression_change_from_anchor=row['compression_use']-baseline['compression_use'],
                          concrete_history_difference=np.max(abs(coords-original_coords), axis=(0, 1)).tolist(),
                          steel_plastic_strain_difference=float(np.max(abs(model.plastic-original_plastic))))
    finally:
        native.CloseTest()
    result['seconds'] = monotonic()-started
    return result, np.array(saved)


def TestCompare(folder):
    """Сравнивает совпадающие сечения хорд при двух и четырёх шагах по полям и всей истории бетона."""
    case = folder/'Cold'
    history = REPLAY['TestColdFields'](case)
    runs = json.loads((folder/'Proof.json').read_bytes())['runs']
    pairs = []
    with np.load(folder/'Fields.npz') as data:
        for coarse in (row for row in runs if row['divisions'] == 2):
            probe = coarse['probe']
            fine = next(r for r in runs if r['probe'] == probe and r['divisions'] == 4)
            if not (coarse['complete'] and fine['complete']):
                continue
            model = SHEAR['TestModel'](folder, case)
            metric = CORNER['TestMetric'](model)
            for field, *_ in history[:coarse['anchor']]:
                model.TestResponse(field, True)
            start_state = tuple(t.copy() for t in model.state)
            start_plastic, start_back = model.plastic.copy(), model.back.copy()
            paths = {}
            for n in (2, 4):
                model.state = tuple(t.copy() for t in start_state)
                model.plastic, model.back = start_plastic.copy(), start_back.copy()
                path = []
                for field in data[f'probe{probe}_parts{n}']:
                    model.TestResponse(field[:60], True)
                    path.append((field, model.state[2][:, :, :model.nc].copy()))
                paths[n] = path
            comparison = []
            for i, (field, coords) in enumerate(paths[2]):
                refined, history_coords = paths[4][2*i+1]
                comparison.append(dict(part=(i+1)/2, lambda_difference=float(refined[-1]-field[-1]),
                    field_difference_over_chord=float(np.linalg.norm(metric@(refined[:60]-field[:60]))/coarse['chord_length']),
                    concrete_history_difference=np.max(abs(coords-history_coords), axis=(1, 2)).tolist()))
            pairs.append(dict(probe=probe, anchor=coarse['anchor'], comparison=comparison))
    (folder/'Comparison.json').write_text(json.dumps(pairs, indent=2, allow_nan=False), encoding='utf-8')
    return pairs


def TestMain():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--archive', type=Path, default=TOOLS.parents[1]/'docs/reports/Coupled6DMyMinimaxEndpoint_2026-12-02.zip')
    parser.add_argument('--out', type=Path, required=True)
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=False)
    case = args.out/'Cold'
    history, cases = TestCases(args.archive, case)
    proof = dict(source_sha256=hashlib.sha256(args.archive.read_bytes()).hexdigest(), runs=[])
    arrays = {}
    for event in cases:
        for count in (2, 4):
            row, fields = TestDivide(args.out, case, history, event, count)
            arrays[f'probe{event[1]}_parts{count}'] = fields
            proof['runs'].append(row)
            (args.out/'Proof.json').write_text(json.dumps(proof, indent=2, allow_nan=False), encoding='utf-8')
            np.savez_compressed(args.out/'Fields.npz', **arrays)
            print(event[1], count, row['complete'], row.get('final_lambda'), row.get('compression_change_from_anchor'), flush=True)
    TestCompare(args.out)


if __name__ == '__main__':
    TestMain()
