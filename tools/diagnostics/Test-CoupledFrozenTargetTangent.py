"""ДЛЯ ТЕСТОВ: сравнивает секущий и касательный прогнозы одной цели при одной замороженной истории ASD."""
import argparse
import json
from pathlib import Path
from runpy import run_path

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
SCRATCH = Path('D:/CodexScratch/RC_Section_NDM_TQ')


def TestMain():
    """Линеаризует исходное равновесие у последней подтверждённой точки и проверяет прогноз полным откликом."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--sequence', required=True, type=Path)
    parser.add_argument('--fraction', required=True, type=float)
    parser.add_argument('--seconds', default=12., type=float)
    args = parser.parse_args()
    assert 0 < args.seconds <= 60 and args.sequence.resolve().is_relative_to(SCRATCH.resolve())
    output = args.sequence/('Tangent-'+str(args.fraction))
    output.mkdir()
    source = json.loads((args.sequence/'Proof.json').read_bytes())
    folder = Path(source['source'])
    api = run_path(str(folder/'ControlSource.py'))
    reader = run_path(str(ROOT/'tools/diagnostics/Test-CoupledVBARawCompression.py'))
    model = api['TestFrozenASDReference'](folder/'Fixture')
    reader['TestApplyInputPath'](model, reader['TestCaseFolder'](folder))
    model.fields = np.load(folder/'FrozenFields.npy')
    model.trace = np.load(folder/'FrozenTrace.npy')
    model.TestReset(len(model.fields))
    prefix = [r for r in source['Sequence']['records'] if r['outcome'] == 'EquilibriumCandidate']
    states = np.load(args.sequence/'Sequence/AcceptedCandidates.npy')
    assert len(prefix) == len(states) >= 2
    before, last = (r['target_fraction'] for r in prefix[-2:])
    assert before < last < args.fraction <= 1.
    station, point = source['station'] + 1, source['point'] - 1
    target = source['measure'] + args.fraction*(source['target']-source['measure'])
    state = states[-1]

    def TestResidual(candidate):
        """Добавляет скалярное управление к шестидесяти исходным уравнениям без принятия материала."""
        weak = model.TestEvaluate(candidate[:60], candidate[60])[0]
        scalar = 30000.*(model.TestRawCompression(candidate[:60])[station, point]-target)
        return np.r_[weak, scalar]

    columns = []
    for degree in range(60):
        delta = np.zeros(61)
        delta[degree] = 1.e-6*model.scale[degree]
        columns.append((TestResidual(state+delta)-TestResidual(state-delta))/(2.e-6))
    columns.append(np.r_[-(model.L@model.direction)*np.r_[np.ones(56), np.full(4, 30000.)], 0.])
    matrix = np.column_stack(columns)
    lengths = np.linalg.norm(matrix, axis=0)
    assert np.all(lengths > 0.)
    correction, _, rank, singular = np.linalg.lstsq(matrix/lengths, -TestResidual(state), rcond=None)
    tangent = state + model.scale*(correction/lengths)
    secant = state + (args.fraction-last)/(last-before)*(state-states[-2])
    proof = dict(rank=int(rank), column_scaled_condition=float(singular[0]/singular[-1]),
                 target=target, fraction=args.fraction, history_commits=0, prefix=len(model.fields),
                 seconds_per_method=args.seconds, capacity_certified=False)
    np.savez(output/'Predictors.npz', secant=secant, tangent=tangent, column_norms=lengths, singular_values=singular)
    for label, guess in [('Secant', secant), ('Tangent', tangent)]:
        _, errors, tolerance, _, _, _ = model.TestEvaluate(guess[:60], guess[60])
        candidate, row = api['TestSolveRawControl'](model, model.anchor, model.factor, station, point,
                                                    target, args.seconds, initial=guess)
        row['initial_errors_MPa'] = errors.tolist()
        row['initial_tolerance_MPa'] = tolerance
        row['initial_control_MPa'] = float(TestResidual(guess)[-1])
        if row['outcome'] == 'EquilibriumCandidate':
            case = output/label
            case.mkdir()
            np.save(case/'Candidate.npy', candidate)
            row['native'] = api['TestVerifyNative'](model, len(model.fields), candidate[:60], float(candidate[60]), station, point, case)
            assert row['native']['passed'] and 30000.*abs(row['native']['native_coordinate'][1]-target) <= .0001
        proof[label] = row
        (output/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
        print(label, row['outcome'], row['best_score'], flush=True)


if __name__ == '__main__':
    TestMain()
