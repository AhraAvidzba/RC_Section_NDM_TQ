"""ДЛЯ ТЕСТОВ. Определяет достижимую ошибку слабых уравнений при смене весов на 120 узлах кольца."""
import argparse
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
HERE = Path(__file__).resolve().parent
WEAK = run_path(str(HERE/'Test-CoupledRingWeakEquilibrium.py'))
REPLAY = WEAK['REPLAY']
FIT = run_path(str(HERE/'Test-CoupledRingHistoryWeights.py'))


def TestPointRows(model, fields, trace, material, path, dense, reference_rule):
    """Раскрывает линейную зависимость вкладов от площадей при заданной материальной истории."""
    applied, scales, tolerance = WEAK['LOADS'](trace, model, path)
    stresses = {}
    weak, force, _, _ = WEAK['TestWeakHistory'](model, fields, applied, material, concrete_response=stresses)
    rows, fixed_weights = TestConcreteWeakRows(model, stresses, tolerance)

    def normalized(residual, forces):
        return np.column_stack((residual[:, :56], (forces-applied)/scales))/tolerance[:, None]

    native = normalized(weak, force)
    reference = normalized(dense[path+'_'+reference_rule+'_rows'], dense[path+'_'+reference_rule+'_forces'])
    np.testing.assert_array_equal(trace, dense[path+'_trace'])
    # Арматура и геометрические связи общие. При точных геометрических моментах их вклад остаётся тем же.
    target = rows @ fixed_weights + (reference-native)
    return rows, target, fixed_weights


def TestConcreteWeakRows(model, stresses, tolerance):
    """Возвращает вклад единицы площади бетона в каждую слабую строку и шесть сил."""
    count = model['concrete']
    active = model['points'][:count, 2] > 0.
    operators = model['operators'][:count][active]
    points = model['points'][:count][active]
    shape = WEAK['TestShapes'](points, operators, model['length'])
    x, y = ((points[:, :2]-model['center'])/model['length']).T
    center = stresses[0]
    gradient = (stresses[1]-stresses[-1])/(2.*WEAK['HALF_STATION'])
    integrand = np.empty((len(center), len(points), 62))
    integrand[:, :, :52] = np.einsum('spc,pcd->spd', center, operators[:, :, :52])
    for row, component in ((4, 4), (5, 5), (6, 2)):
        integrand[:, :, row:52:3] -= gradient[:, :, component, None]*shape
    integrand[:, :, 52:56] = np.einsum('spc,pcd->spd', gradient, operators[:, :, :4])
    zz, xz, yz = (center[:, :, i] for i in (2, 4, 5))
    integrand[:, :, 56:] = np.stack((zz, zz*y, zz*x, yz*x-xz*y, xz, yz), axis=2)
    rows = (integrand/tolerance[:, None, None]).transpose(0, 2, 1).copy()
    return rows, points[:, 2]/model['area']


def TestWeakWeights(ring, trial, residuals, output, reference_rule='dense64'):
    """Сравнивает положительные веса на исходном быстром префиксе и полной ветви с All6 вне подбора."""
    paths = dict(Qy='ColdQyFull', All6='ColdAll6')
    with TemporaryDirectory(dir=output) as temp, ZipFile(ring) as first, ZipFile(trial) as second, np.load(residuals) as dense:
        folder = Path(temp)
        for name in ('Candidate.bin', 'Contour4.bin', 'Material.bin'):
            (folder/name).write_bytes(first.read('Operators/'+name))
        base = REPLAY['TestReadOperators'](folder/'Candidate.bin')
        auxiliary = REPLAY['TestReadOperators'](folder/'Contour4.bin')
        coeff, contract = REPLAY['TestFitOperators'](dict(auxiliary, operators=auxiliary['raw_operators']),
                                                     [dict(base, operators=base['raw_operators'])])
        points = np.frombuffer(second.read('Results/exchange_all.bin'), '<f8').reshape(-1, 3).copy()
        points[:, :2] += base['center']
        model = WEAK['TestModel'](base, coeff, points)
        material = REPLAY['TestReadMaterial'](folder/'Material.bin')
        data = {}
        for path, case in paths.items():
            fields, trace = WEAK['TestArchivedHistory'](second, case)
            data[path] = TestPointRows(model, fields, trace, material, path, dense, reference_rule)
    rows, target, baseline = data['Qy']
    other_rows, other_target, other_weights = data['All6']
    np.testing.assert_array_equal(baseline, other_weights)
    indices = np.arange(len(rows))
    all6_indices = np.arange(len(other_rows))
    geometry = FIT['TestMomentConstraints'](points[:, :2], baseline, 6)
    evidence = dict(reference_rule=reference_rule, original_Qy=FIT['TestScores'](rows, target, baseline, indices),
                    original_All6=FIT['TestScores'](other_rows, other_target, baseline, all6_indices),
                    operator_comparison=contract)
    archive = dict(points=points, original=baseline)
    for key, training in (('fast', indices[:37]), ('full', indices)):
        fitted, result, _ = FIT['TestBestWeights'](rows, target, geometry, training)
        result['Qy_holdout'] = FIT['TestScores'](rows, target, fitted, np.setdiff1d(indices, training))
        result['All6'] = FIT['TestScores'](other_rows, other_target, fitted, all6_indices)
        archive[key] = fitted
        evidence[key] = result
        print(key, result, flush=True)
    (output/'WeakWeights.json').write_text(json.dumps(evidence, ensure_ascii=False, indent=2)+'\n', 'utf-8')
    np.savez_compressed(output/'WeakWeights.npz', **archive)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--ring', type=Path, default=ROOT/'tests/fixtures/CoupledRingFixedField_20261217.zip')
    parser.add_argument('--trial', type=Path, default=ROOT/'tests/fixtures/CoupledRingHistoryWeights_20261217.zip')
    parser.add_argument('--residuals', type=Path, required=True)
    parser.add_argument('--reference', choices=('dense32', 'dense64'), default='dense64')
    parser.add_argument('--output', type=Path, required=True)
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=True)
    TestWeakWeights(args.ring, args.trial, args.residuals, args.output, args.reference)
