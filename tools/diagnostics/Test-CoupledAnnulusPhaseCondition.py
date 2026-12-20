"""ДЛЯ ТЕСТОВ. Сравнивает касательные и фазовые ограничения на сохранённых полях кольца."""

import argparse
import json
import os
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np
from scipy.optimize import linprog


CONTINUATION = run_path(str(Path(__file__).with_name('Run-CoupledAnnulusExternalContinuation.py')))
CHORD_LENGTHS = (1, 3, 15)


def unit_vector(vector):
    length = np.linalg.norm(vector)
    if length <= np.finfo(float).eps:
        raise ValueError('Нулевое направление фазового ограничения.')
    return vector / length


def sample_condition(law, witness, coordinates, target, physical, load_column, normals, outgoing):
    """Использует одну шкалу поля, нагрузки и фазовой строки для всех сравниваемых хорд."""
    law.evaluate(coordinates, target)
    weak, force = CONTINUATION['native_tangents'](law, witness, lambda: float('inf'))
    fixed_load = np.vstack((law.free @ weak, force)) @ physical
    system = np.c_[fixed_load, -load_column]
    _, singular, vectors = np.linalg.svd(system, full_matrices=False)
    direction = unit_vector(vectors[-1, :-1])
    fixed_singular = np.linalg.svd(fixed_load, compute_uv=False)
    row_scale = np.linalg.norm(system, ord='fro') / np.sqrt(system.shape[0])
    phases = {}
    for length, normal in normals.items():
        augmented = np.linalg.svd(np.vstack((system, np.r_[normal * row_scale, 0.])), compute_uv=False)
        phases[str(length)] = dict(alignment=float(abs(normal @ direction)), ratio=float(augmented[-1] / augmented[0]))
    result = dict(fixed_load_ratio=float(fixed_singular[-1] / fixed_singular[0]),
                  continuation_ratio=float(singular[-2] / singular[0]),
                  continuation_nullity=int(np.count_nonzero(singular <= np.finfo(float).eps * max(system.shape) * singular[0])),
                  alignment_with_recorded_outgoing=float(abs(outgoing @ direction)), phases=phases)
    return result, vectors[-1]


def forecast_residual(law, current, target, physical, direction, load_scale, normal, width, tangent):
    """Сравнивает стартовые невязки на одной и той же фазовой плоскости вне поправки."""
    projection = normal @ tangent[:-1]
    if abs(projection) <= np.finfo(float).eps:
        return None
    step = width / projection
    movement = step * (physical @ tangent[:-1])
    if law.norm(movement) > 2.5 * width:
        return None
    load_shift = step * load_scale * tangent[-1]
    check = law.evaluate(current + movement, target + load_shift * direction, verify=True)
    return dict(relative_residual=float(max(check['weak'], check['force_error']) / check['tolerance']),
                load_shift=float(load_shift))


def linear_rebalance(law, witness, current, target, physical, direction, load_scale, reference_width):
    """Измеряет нужное смещение в линейной модели с точными реакциями связей."""
    check = law.evaluate(current, target, verify=True)
    tolerance = check['tolerance']
    raw_weak = law.linear @ current - law.load @ target + np.einsum('spci,spc->i', law.weights, law.material.sigma)
    scaled_force = (np.array(check['forces']) - target) / law.section.scale
    weak, force = CONTINUATION['native_tangents'](law, witness, lambda: float('inf'), raw_weak=True)
    field = np.vstack((weak, force)) @ physical * (reference_width / tolerance)
    load = -np.r_[law.load @ direction, direction / law.section.scale] * (reference_width * load_scale / tolerance)
    reaction_scale = np.max(abs(law.reaction), axis=0)
    reactions = np.vstack((law.reaction / reaction_scale, np.zeros((6, len(reaction_scale)))))
    residual = np.r_[raw_weak, scaled_force] / tolerance
    system = np.c_[field, load, reactions]
    count = field.shape[1]
    box = np.c_[np.eye(count), np.zeros((count, system.shape[1] - count))]
    matrix = np.r_[np.c_[system, np.zeros(len(residual))], np.c_[-system, np.zeros(len(residual))],
                   np.c_[box, -np.ones(count)], np.c_[-box, -np.ones(count)]]
    rhs = np.r_[1. - residual, 1. + residual, np.zeros(2 * count)]
    objective = np.r_[np.zeros(system.shape[1]), 1.]
    output = dict(tolerance_mpa=tolerance, weak_mpa=check['weak'], force_error_mpa=check['force_error'])
    for mode, interval in (('free_lambda', (None, None)), ('fixed_lambda', (0., 0.))):
        bounds = [(None, None)] * count + [interval] + [(None, None)] * len(reaction_scale) + [(0., None)]
        result = linprog(objective, A_ub=matrix, b_ub=rhs, bounds=bounds, method='highs')
        if not result.success:
            raise RuntimeError(f'{mode}: {result.message}')
        if np.max(matrix @ result.x - rhs) > 2.e-6:
            raise ValueError(f'{mode}: линейная поправка вышла за допуск неравенств.')
        if abs(result.ineqlin.marginals @ rhs - result.fun) > 2.e-6:
            raise ValueError(f'{mode}: оценка нормы смещения не подтверждена двойственной задачей.')
        movement = physical @ result.x[:count] * reference_width
        load_shift = float(result.x[count] * reference_width * load_scale)
        candidate = law.evaluate(current + movement, target + load_shift * direction, verify=True)
        scale = np.max(abs(law.reaction), axis=0)
        candidate = CONTINUATION['verify_weak_reactions'](law, current + movement, target + load_shift * direction,
                                                         candidate, scale, lambda: float('inf'))
        output[mode] = dict(linear_lower_bound=float(result.fun * reference_width),
                            candidate_movement=law.norm(movement), load_shift=load_shift,
                            candidate_residual_ratio=float(max(candidate['weak'], candidate['force_error'])
                                                           / candidate['tolerance']))
    return output


def audit(case, fields, rebalance=False):
    """Воспроизводит историю. Соседние пробы используют одну и ту же принятую историю."""
    witness = CONTINUATION['OPERATORS']['test_operators']()
    witness['OPS'].logFile(os.devnull, '-noEcho')
    grid, material, limit, section, rows, offset, direction, digest = CONTINUATION['read_native_case'](
        case, witness, isolated=False)
    if not fields or any(not 2 <= i < len(rows) or rows[i - 1, 0] != 1. for i in fields):
        raise ValueError('Нужны внутренние поля принятой ветви с полностью приложенной постоянной частью.')
    law = witness['Equilibrium'](section, material, limit, direction)
    law.witness = witness['CompressionWitness'](witness['OPS'], section, material, limit)
    physical = np.linalg.solve(np.linalg.cholesky(law.metric).T, np.eye(law.basis.shape[1]))
    dual = physical.T @ law.metric
    load_scale = 1. / np.linalg.norm(law.load_column)
    load_column = np.r_[law.free @ law.load_column, direction / section.scale] * load_scale
    targets = rows[:, 0, None] * offset + rows[:, 1, None] * direction
    coordinates = np.array([law.coordinates(row[2:]) for row in rows])
    data = []
    try:
        for i, current in enumerate(coordinates[:max(fields)]):
            if i + 1 not in fields:
                law.commit(current)
                continue
            normals = {length: unit_vector(dual @ (current - coordinates[max(0, i - length)])) for length in CHORD_LENGTHS}
            incoming = current - coordinates[i - 1]
            outgoing = coordinates[i + 1] - current
            distance = .05 * min(law.norm(incoming), law.norm(outgoing))
            if distance <= 0.:
                raise ValueError(f'Нулевое приращение поля {i + 1}.')
            # Одинаковое физическое смещение для прогнозируемого и фактически принятого направлений.
            sample_outgoing = unit_vector(dual @ outgoing)
            audit_entry = dict(field=i + 1, factor=float(rows[i, 1]), sample_distance=distance)
            width = law.norm(outgoing)
            if rebalance:
                audit_entry['before_commit'] = linear_rebalance(
                    law, witness, current, targets[i], physical, direction, load_scale, width)
            law.commit(current)
            if rebalance:
                audit_entry['after_commit'] = linear_rebalance(
                    law, witness, current, targets[i], physical, direction, load_scale, width)
                audit_entry['outgoing_width'] = width
            secant = np.r_[dual @ incoming, (rows[i, 1] - rows[i - 1, 1]) / load_scale]
            seeds = dict(secant=forecast_residual(law, current, targets[i], physical, direction, load_scale,
                                                  normals[1], width, secant))
            for name, increment, target_change in (
                ('anchor', incoming, np.zeros(6)),
                ('secant', incoming, targets[i] - targets[i - 1]),
                ('recorded', outgoing, targets[i + 1] - targets[i]),
            ):
                step = 0. if name == 'anchor' else distance / law.norm(increment)
                condition, tangent = sample_condition(law, witness, current + step * increment,
                    targets[i] + step * target_change, physical, load_column, normals, sample_outgoing)
                audit_entry[name] = condition
                if name != 'recorded':
                    seeds[f'{name}_tangent'] = forecast_residual(law, current, targets[i], physical, direction,
                        load_scale, normals[1], width, tangent)
            audit_entry['predicted_residual'] = seeds
            data.append(audit_entry)
    finally:
        witness['OPS'].wipe()
    return dict(history_sha256=digest, fields=data)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive', type=Path)
    parser.add_argument('member', help='Каталог холодной истории внутри архива.')
    parser.add_argument('fields', nargs='+', type=int)
    parser.add_argument('--rebalance', action='store_true', help='Сравнивает линейные поправки до и после записи истории.')
    args = parser.parse_args()
    with TemporaryDirectory(prefix='ndm-phase-condition-') as tmp, ZipFile(args.archive) as archive:
        case = Path(tmp)
        for name in ('NativeRun.json', 'TestAcceptedBranch.bin'):
            (case / name).write_bytes(archive.read(f'{args.member}/{name}'))
        print(json.dumps(audit(case, sorted(set(args.fields)), args.rebalance), indent=2, allow_nan=False))


if __name__ == '__main__':
    main()
