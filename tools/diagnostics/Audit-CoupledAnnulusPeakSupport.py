"""ДЛЯ ТЕСТОВ. Сверяет, как невязки поля и шести усилий ограничивают нагрузку около пика."""

import argparse
import json
import os
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile

import numpy as np
from scipy.linalg import null_space
from scipy.optimize import linprog


EXTERNAL = run_path(str(Path(__file__).with_name('Run-CoupledAnnulusExternalContinuation.py')))
ABSOLUTE = 1.e-4


def equilibrium(law, field, target, reactions):
    response = law.evaluate(field, target, verify=True)
    weak = law.linear @ field - law.load @ target + np.einsum('spci,spc->i', law.weights, law.material.sigma)
    weak += law.reaction @ reactions
    force = (np.array(response['forces']) - target) / law.section.scale
    return np.r_[weak, force], float(response['tolerance'])


def split_resultants(law, witness, steel, observed, target):
    """Вычитает бетон на месте стержней и возвращает вклады трёх групп в центре сечения."""
    material = law.material
    native_at_bars = np.array([witness['OPS'].NDTest('GetStress', material.count + index + 1)
                               for index in range(material.nc, material.count)])[:, witness['ORDER']]
    operators = law.section.integrate
    at_bars = operators[:, material.nc:]
    net = material.sigma[1, material.nc:]
    concrete = (np.einsum('npc,pc->n', operators[:, :material.nc], material.sigma[1, :material.nc])
                - np.einsum('npc,pc->n', at_bars, native_at_bars))
    bar_stress = net + native_at_bars
    transverse = steel['hoop'] > 0
    longitudinal = np.einsum('npc,pc->n', at_bars[:, ~transverse], bar_stress[~transverse])
    hoops = np.einsum('npc,pc->n', at_bars[:, transverse], bar_stress[transverse])
    recovered = concrete + longitudinal + hoops
    np.testing.assert_allclose((recovered - observed) / law.section.scale, 0., rtol=0., atol=1.e-12)
    # След одноосного тензора равен знаковому напряжению вдоль стержня.
    hoop_axial = bar_stress[transverse, :3].sum(axis=1)
    return dict(concrete=concrete.tolist(), longitudinal=longitudinal.tolist(), transverse=hoops.tolist(),
                total=recovered.tolist(), target=target.tolist(),
                hoop_axial_mpa=[float(hoop_axial.min()), float(hoop_axial.max())] if hoop_axial.size else [])


def extreme_interval(columns, residual, envelope):
    constraints = np.vstack((columns, -columns)) / ABSOLUTE
    bounds = np.r_[envelope - residual, envelope + residual] / ABSOLUTE
    result = []
    for sign in (1., -1.):
        objective = np.zeros(columns.shape[1])
        objective[-1] = sign
        solved = linprog(objective, A_ub=constraints, b_ub=bounds,
                         bounds=[(None, None)] * len(objective), method='highs')
        if not solved.success:
            return None
        assert np.max(abs(residual + columns @ solved.x) - envelope) < 1.e-9
        result.append(float(solved.x[-1]))
    return result


def coefficients(law, witness, field, target, reactions, directions):
    residual, tolerance = equilibrium(law, field, target, reactions)
    weak, force = EXTERNAL['native_tangents'](law, witness, lambda: None, raw_weak=True)
    shaped = np.vstack((weak, force)) @ directions
    supports = np.pad(law.reaction, ((0, 6), (0, 0)))
    return residual, tolerance, shaped, supports


def refine_fixed_load(law, witness, field, target, reactions, directions):
    """Ищет меньшую фактическую невязку при прежних λ, фазе и предыстории материала."""
    current, supports = field.copy(), reactions.copy()
    scale = ABSOLUTE / np.max(abs(law.reaction), axis=0)
    residual, tolerance = equilibrium(law, current, target, supports)
    start = float(max(abs(residual)) / tolerance)
    sequence = [start]
    radius = .5
    maximum_step = .5 * law.norm(directions[:, 0])
    for _ in range(6):
        residual, tolerance, shaped, reaction_columns = coefficients(law, witness, current, target, supports, directions)
        columns = np.column_stack((shaped, reaction_columns * scale)) / ABSOLUTE
        commands = np.c_[np.vstack((columns, -columns)), -np.ones(2 * len(residual))]
        objective = np.zeros(columns.shape[1] + 1)
        objective[-1] = 1.
        limits = [(-radius, radius)] * directions.shape[1] + [(None, None)] * len(scale) + [(0., None)]
        solved = linprog(objective, A_ub=commands, b_ub=np.r_[-residual, residual] / ABSOLUTE,
                         bounds=limits, method='highs')
        if not solved.success:
            break
        delta = directions @ solved.x[:directions.shape[1]]
        reaction_delta = scale * solved.x[directions.shape[1]:-1]
        best = sequence[-1]
        candidate, candidate_reactions = current, supports
        for fraction in (1., .5, .25, .125, .0625):
            trial = current + fraction * delta
            if law.norm(trial - field) > maximum_step:
                continue
            extra = supports + fraction * reaction_delta
            check, tol = equilibrium(law, trial, target, extra)
            score = float(max(abs(check)) / tol)
            if score < best and max(law.criteria(trial).values()) <= 1.:
                candidate, candidate_reactions, best = trial, extra, score
        if best >= sequence[-1] - 1.e-6:
            radius *= .25
        else:
            current, supports = candidate, candidate_reactions
            sequence.append(best)
    residual, tolerance = equilibrium(law, current, target, supports)
    return current, supports, residual, tolerance, sequence


def inspect(law, witness, rows, position, state, offset, direction, steel, refine):
    fraction, factor = rows[position, :2]
    target = fraction * offset + factor * direction
    reactions = rows[position, 2 + law.section.physical:]
    prior = law.coordinates(rows[position - 1, 2:])
    earlier = law.coordinates(rows[position - 2, 2:])
    orthogonal = np.linalg.solve(np.linalg.cholesky(law.metric).T, np.eye(len(state)))
    width = law.norm(prior - earlier)
    phase = (prior - earlier) @ law.metric @ orthogonal / width
    basis = orthogonal @ null_space(phase[None]) * width
    residual, tolerance, shaped, reaction_columns = coefficients(law, witness, state, target, reactions, basis)
    observed = target + residual[-6:] * law.section.scale
    resultants = split_resultants(law, witness, steel, observed, target)
    load = -np.r_[law.load @ direction, direction / law.section.scale]
    scale = ABSOLUTE / np.max(abs(law.reaction), axis=0)
    physical = np.column_stack((reaction_columns * scale, load))
    phased = np.column_stack((shaped, physical))
    envelope = np.maximum(ABSOLUTE, abs(residual))
    n = law.section.physical
    adjoint = np.linalg.solve(phased[:n].T, np.r_[np.zeros(n-1), 1.])
    result = dict(index=position+1, factor=float(factor), absolute_floor=float(np.sum(abs(adjoint)) * ABSOLUTE),
                  componentwise=float(abs(adjoint) @ envelope[:n]), signed_correction=float(-adjoint @ residual[:n]),
                  weak_use=float(max(abs(residual[:n]))/tolerance), force_use=float(max(abs(residual[n:]))/tolerance),
                  weak_box=extreme_interval(phased[:n], residual[:n], envelope[:n]),
                  resultant_box=extreme_interval(phased, residual, envelope),
                  fixed_field_box=extreme_interval(physical, residual, np.full(len(residual), tolerance)),
                  resultants=resultants)
    if refine:
        field, reactions, residual, tol, sequence = refine_fixed_load(law, witness, state, target, reactions, basis)
        corrected, _, shaped, reaction_columns = coefficients(law, witness, field, target, reactions, basis)
        phased = np.column_stack((shaped, reaction_columns * scale, load))
        new_envelope = np.maximum(ABSOLUTE, abs(corrected))
        adjoint = np.linalg.solve(phased[:n].T, np.r_[np.zeros(n-1), 1.])
        result['refined'] = dict(residual_uses=sequence, physical_step=law.norm(field-state),
                                 material=law.criteria(field), absolute_floor=float(sum(abs(adjoint)) * ABSOLUTE),
                                 componentwise=float(abs(adjoint) @ new_envelope[:n]),
                                 resultant_box=extreme_interval(phased, corrected, new_envelope),
                                 field=np.r_[law.basis @ field, reactions].tolist())
    return result


def survey(archive_filename, group, indices, refined):
    witness = EXTERNAL['OPERATORS']['test_operators']()
    witness['OPS'].logFile(os.devnull, '-noEcho')
    grid, material, limit, section = EXTERNAL['read_isolated_operators'](witness)
    with ZipFile(EXTERNAL['REFERENCE']) as archive:
        inputs = json.loads(archive.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
    with ZipFile(archive_filename) as archive:
        passport = json.loads(archive.read(group + '/NativeRun.json'))
        rows = np.array(EXTERNAL['REPLAY']['read_states'](archive.read(group + '/TestReplayInput.bin')))
    offset, direction = EXTERNAL['masked_load_path'](passport, inputs, grid[1], follow_recorded=True)
    law = witness['Equilibrium'](section, material, limit, direction)
    law.witness = witness['CompressionWitness'](witness['OPS'], section, material, limit)
    result = []
    try:
        for position, row in enumerate(rows[:max(indices)]):
            field = law.coordinates(row[2:])
            if position+1 in indices:
                result.append(inspect(law, witness, rows, position, field, offset, direction, grid[4],
                                      position+1 in refined))
            law.commit(field)
    finally:
        witness['OPS'].wipe()
    assert {row['index'] for row in result} == indices
    return result


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive', type=Path)
    parser.add_argument('group')
    parser.add_argument('output', type=Path)
    parser.add_argument('--indices', type=int, nargs='+', required=True)
    parser.add_argument('--refine', type=int, nargs='*', default=[])
    args = parser.parse_args()
    if min(args.indices) < 3 or not set(args.refine) <= set(args.indices):
        parser.error('Для оценки нужна точка с двумя предшествующими полями.')
    result = survey(args.archive, args.group, set(args.indices), set(args.refine))
    with args.output.open('x', encoding='utf-8') as output:
        json.dump(result, output, ensure_ascii=False, indent=2, allow_nan=False)
