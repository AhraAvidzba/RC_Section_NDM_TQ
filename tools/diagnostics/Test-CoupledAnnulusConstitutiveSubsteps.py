"""Для испытаний. Сравнивает интегрирование отклика на неизменном отрезке деформаций."""

import argparse
from hashlib import sha256
import json
import os
from pathlib import Path
from runpy import run_path
from zipfile import ZIP_DEFLATED, ZipFile

import numpy as np
from scipy.optimize import linprog


HERE = Path(__file__).resolve().parent
FIXTURES = HERE.parents[1] / 'tests/fixtures'
CONTINUATION = run_path(str(HERE / 'Run-CoupledAnnulusExternalContinuation.py'))
AUDIT = run_path(str(HERE / 'Audit-CoupledAnnulusPeakSupport.py'))
COUNTS = (1, 2, 4, 8, 16, 32)
BRANCHES = {
    'Steel': ('CoupledASDAnnulus44NativeSteelEnd20261229.zip', 'Annulus44NativeSteelCone135Final20261229',
              'TestFollowedWorksheetBranch.bin'),
    'Window': ('CoupledASDAnnulus44RecoveryAssemblyIdle20261230.zip', 'Excel/Cold', 'TestAcceptedBranch.bin'),
    'Cold': ('CoupledASDProjectionOpenTerminalPaths20261230.zip', 'Excel/Annulus44ProjectionRelease20261230',
             'TestAcceptedBranchAttempt001.bin'),
}


def norm(values):
    return float(np.max(np.abs(values)))


def fit_load_and_reactions(witness, law, direction, residual, tolerance, target, factor):
    """Находит минимальное превышение переменного силового допуска при фиксированном поле."""
    load = -np.r_[law.load @ direction, direction / law.section.scale]
    reactions = np.pad(law.reaction, ((0, 6), (0, 0)))
    columns = np.column_stack((load, reactions))
    scale = tolerance / np.max(abs(columns), axis=0)
    rows = columns * scale / tolerance
    initial = residual / tolerance
    matrix = np.c_[np.vstack((rows, -rows)), -np.ones(2 * len(initial))]
    objective = np.r_[np.zeros(len(scale)), 1.]
    bounds = [(-factor / scale[0], None), *[(None, None)] * (1 + reactions.shape[1])]
    section_scale = law.section.scale
    native_tolerance = witness['tolerance']
    absolute = native_tolerance(np.zeros(6), law.section)
    relative = native_tolerance(section_scale, law.section) - absolute
    best = None
    # Допуск равен максимуму 12 линейных функций λ. Минимум превышения — минимум по всем этим функциям.
    for sign in (-1., 1.):
        for component in range(len(target)):
            constant = (absolute + sign * relative * target[component] / section_scale[component]) / tolerance
            slope = sign * relative * direction[component] / section_scale[component] * scale[0] / tolerance
            plane = matrix.copy()
            plane[:, 0] -= slope
            fit = linprog(objective, A_ub=plane, b_ub=np.r_[-initial, initial] + constant,
                          bounds=bounds, method='highs')
            assert fit.success, fit.message
            if best is None or fit.fun < best.fun:
                best = fit
    shift = float(scale[0] * best.x[0])
    updated = residual + columns @ (scale * best.x[:-1])
    allowed = native_tolerance(target + shift * direction, law.section)
    actual = (norm(updated) - allowed) / tolerance
    np.testing.assert_allclose(actual, best.fun, rtol=0., atol=2.e-8)
    return dict(ratio=norm(updated) / allowed, excess_in_reference_tolerances=actual, factor_shift=shift)


def endpoint(witness, model, history, row, count, *, commit_intermediate=True):
    section, material, limit, offset, direction = model
    # Оператор и свойства общие. У каждого разбиения своя заново восстановленная история напряжений.
    law = witness['Equilibrium'](section, material, limit, direction, numerical_tangent=False)
    try:
        for accepted in history:
            law.commit(law.coordinates(accepted[2:]))
        origin = law.coordinates(history[-1, 2:])
        field = law.coordinates(row[2:])
        target = row[0] * offset + row[1] * direction
        reactions = row[2 + section.physical:]
        for index in range(1, count):
            portion = index / count
            sample = origin + portion * (field - origin)
            if commit_intermediate:
                # Промежуточные точки задают путь деформаций только для интегрирования закона материала.
                law.commit(sample)
            else:
                # Контроль восстанавливает конечный отклик после незаписанных проб.
                law.evaluate(sample, target, verify=True)
        residual, tolerance = AUDIT['equilibrium'](law, field, target, reactions)
        fit = fit_load_and_reactions(witness, law, direction, residual, tolerance, target, row[1])
        stress = law.material.sigma.copy()
        strain = section.b @ (row[2:] - history[-1, 2:])
        result = dict(weak=norm(residual[:-6]) / tolerance, force=norm(residual[-6:]) / tolerance,
                      tolerance_mpa=tolerance, best_fixed_field=fit, max_strain_increment=norm(strain),
                      concrete_points=section.nc)
        if count == 1:
            # Сверяет отклик при нулевом приращении сразу после записи принятого поля.
            law.commit(field)
            next_residual, _ = AUDIT['equilibrium'](law, field, target, reactions)
            change = (next_residual - residual) / tolerance
            result['after_commit'] = dict(weak=norm(next_residual[:-6]) / tolerance,
                                          force=norm(next_residual[-6:]) / tolerance,
                                          weak_delta=norm(change[:-6]), force_delta=norm(change[-6:]),
                                          concrete_stress_delta=norm((law.material.sigma - stress)[:, :section.nc]))
        return result, stress, residual
    finally:
        witness['OPS'].wipe()


def compare(witness, model, history, row):
    reference, stress, residual = endpoint(witness, model, history, row, 1)
    assert max(reference['weak'], reference['force']) <= 1.
    control, control_stress, control_residual = endpoint(witness, model, history, row, 8, commit_intermediate=False)
    np.testing.assert_allclose(control_stress, stress, rtol=0., atol=1.e-12)
    np.testing.assert_allclose(control_residual, residual, rtol=0., atol=1.e-12)
    trials = {'1': reference}
    prior = stress
    nc = reference['concrete_points']
    for count in COUNTS[1:]:
        trial, new_stress, new_residual = endpoint(witness, model, history, row, count)
        np.testing.assert_allclose(trial['tolerance_mpa'], reference['tolerance_mpa'], rtol=0., atol=0.)
        difference = new_stress - stress
        point = np.unravel_index(abs(difference[:, :nc]).argmax(), difference[:, :nc].shape)
        trial.update(concrete_stress_difference_mpa=norm(difference[:, :nc]),
                     changes_at_steel_points_mpa=norm(difference[:, nc:]),
                     largest_concrete_delta=[int(point[0]) - 1, int(point[1]) + 1, int(point[2]) + 1],
                     concrete_difference_from_prior_mpa=norm((new_stress - prior)[:, :nc]),
                     weak_delta=norm((new_residual - residual)[:-6]) / reference['tolerance_mpa'],
                     force_delta=norm((new_residual - residual)[-6:]) / reference['tolerance_mpa'])
        trials[str(count)] = trial
        prior = new_stress
    return dict(anchor=len(history), factor=float(row[1]), no_commit_control=control, trials=trials)


def run(output):
    witness = CONTINUATION['OPERATORS']['test_operators']()
    witness['OPS'].logFile(os.devnull, '-noEcho')
    grid, material, limit, section = CONTINUATION['read_isolated_operators'](witness)
    with ZipFile(CONTINUATION['REFERENCE']) as archive:
        reference = json.loads(archive.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
    offset, direction = CONTINUATION['load_path'](reference, grid[1], mask=44)
    model = section, material, limit, offset, direction
    read = CONTINUATION['REPLAY']['read_states']
    rows, inputs = {}, {}
    for label, (filename, folder, branch) in BRANCHES.items():
        with ZipFile(FIXTURES / filename) as archive:
            passport = json.loads(archive.read(f'{folder}/NativeRun.json'))
            assert passport['WorksheetPath']['Mask'] == 44
            matched = CONTINUATION['masked_load_path'](passport, reference, grid[1], follow_recorded=(label == 'Steel'))
            np.testing.assert_array_equal(matched, (offset, direction))
            raw = archive.read(f'{folder}/{branch}')
        rows[label] = np.asarray(read(raw, require_design=False))
        inputs[label] = dict(archive=filename, fields=f'{folder}/{branch}', fields_sha256=sha256(raw).hexdigest())
    for label, common in ('Cold', 37), ('Window', 52):
        np.testing.assert_array_equal(rows[label][:common], rows['Steel'][:common])
        assert not np.array_equal(rows[label][common], rows['Steel'][common])
    report = {}
    for label, index in (('Steel', 38), ('Cold', 38), ('Steel', 53), ('Window', 53), ('Steel', 88), ('Window', 100)):
        history = rows[label][:index - 1]
        result = compare(witness, model, history, rows[label][index - 1])
        report[f'{label}/{index}'] = result
        print(label, index, result['factor'], [(count, round(max(item['weak'], item['force']), 6),
               round(item.get('concrete_stress_difference_mpa', 0.), 6), round(item['best_fixed_field']['ratio'], 6))
              for count, item in result['trials'].items()], flush=True)
    with ZipFile(output, 'x', ZIP_DEFLATED, compresslevel=8) as archive:
        archive.writestr('Verification.json', json.dumps(dict(inputs=inputs, results=report),
                         indent=2, allow_nan=False, default=lambda value: value.item()))
        archive.write(__file__, 'Reproduction/tools/diagnostics/' + Path(__file__).name)
    with ZipFile(output) as archive:
        assert archive.testzip() is None
    print(sha256(output.read_bytes()).hexdigest(), flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('output', type=Path)
    run(parser.parse_args().output)
