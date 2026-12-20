"""ДЛЯ ТЕСТОВ. Продолжает принятую ветвь кольца независимым корректором OpenSees."""

import argparse
import json
from pathlib import Path
from runpy import run_path
from time import monotonic
from types import SimpleNamespace
from zipfile import ZipFile

import numpy as np
from scipy.optimize import linprog


HERE = Path(__file__).resolve().parent
REFERENCE = HERE.parents[1] / 'tests' / 'fixtures' / 'CircleOpening20261219.zip'
REPLAY = run_path(str(HERE / 'Test-CoupledAnnulusQy.py'))
OPERATORS = run_path(str(HERE / 'Test-CoupledCompositeMyQx.py'))


def load_path(reference, center):
    n, mx, my, torque, qx, qy = np.array(reference['loadsAtPoint']) * [1.e3, 1.e6, 1.e6, 1.e6, 1.e3, 1.e3]
    x, y = np.array(reference['offset']) - center
    offset = np.array([n, mx + n * y, my + n * x, torque - y * qx, qx, 0.])
    direction = np.array([0., 0., 0., x * qy, 0., qy])
    return offset, direction


def native_tangents(law, witness, require_time):
    """Собирает производные слабых уравнений и физических усилий за один проход по точкам."""
    material = law.material
    ops, order = witness['OPS'], witness['ORDER']
    matrices = np.empty((3, material.count, 6, 6))
    for tag, matrix in enumerate(matrices.reshape(-1, 6, 6), 1):
        if tag % 32 == 1:
            require_time()
        native = np.asarray(ops.NDTest('GetTangentStiffness', tag)).reshape(6, 6)
        matrix[:] = native[np.ix_(order, order)]
    relative = material.es * (material.axial - material.plastic) - material.back
    plastic = (relative < material.fyc) | (relative > material.fyt)
    hardening = np.where(relative > material.fyt, material.ht, material.hc)
    steel_tangent = np.where(plastic, material.es * hardening / (material.es + hardening), material.es)
    axis = np.einsum('pi,pj->pij', material.axis, material.axis)
    matrices[:, material.nc:] = steel_tangent[..., None, None] * axis - matrices[:, material.nc:]
    stress_gradient = matrices @ law.strain
    weak = law.projected_linear + np.einsum('spci,spcj->ij', law.projected_weights, stress_gradient, optimize=True)
    force = np.einsum('ipc,pcj->ij', law.section.integrate, stress_gradient[1], optimize=True)
    law.njev += 1
    return weak, force / law.section.scale[:, None]


def correct_feasible(law, phase, width, reference, seed, offset, direction, load_scale, physical_basis, require_time,
                     timings, resultant_witness, preferred_residual):
    """Ищет малую поправку до допустимой невязки при фиксированной фазе."""
    value = seed.copy()
    size = len(value)
    phase_row = np.r_[phase @ physical_basis, 0.]
    equality = np.r_[phase_row, 0.][None, :]
    unit = np.eye(size)
    box = np.c_[np.vstack((unit, -unit)), -np.ones(2 * size)]
    for iteration in range(4):
        require_time()
        factor = value[-1] * load_scale
        if factor <= 0.:
            break
        target = offset + factor * direction
        started = monotonic()
        check = law.evaluate(value[:-1], target, verify=True)
        timings['response'] += monotonic() - started
        phase_error = float(phase @ (value[:-1] - reference[:-1]) - width)
        movement = law.norm(value[:-1] - reference[:-1])
        if (max(check['weak'], check['force_error']) <= preferred_residual * check['tolerance']
                and abs(phase_error) <= 1.e-4 * width and movement <= 2.5 * width):
            started = monotonic()
            measures = law.criteria(value[:-1])
            timings['criteria'] += monotonic() - started
            require_time()
            return value, dict(lam=factor, step=width, movement=movement, phase_error=abs(phase_error),
                               material=measures, use=max(measures.values()), corrections=iteration, **check)
        if iteration == 3:
            break
        # Реакции связей исключены тем же ортогональным проектором, что и при итоговой проверке.
        started = monotonic()
        weak = law.free @ law.evaluate(value[:-1], target) / check['tolerance']
        timings['response'] += monotonic() - started
        started = monotonic()
        if resultant_witness is None:
            tangent = law.tangent(require_time)
        else:
            tangent, force_tangent = native_tangents(law, resultant_witness, require_time)
        timings['tangent'] += monotonic() - started
        changes = np.c_[tangent @ physical_basis, -law.load_column * load_scale]
        changes = width * (law.free @ changes) / check['tolerance']
        if resultant_witness is not None:
            force_residual = (np.array(check['forces']) - target) / law.section.scale / check['tolerance']
            force_changes = np.c_[force_tangent @ physical_basis, -direction * load_scale / law.section.scale]
            weak = np.r_[weak, force_residual]
            changes = np.vstack((changes, width * force_changes / check['tolerance']))
        # Цель линейной поправки оставляет запас для последующей нелинейной проверки.
        margin = min(.95, .98 * preferred_residual)
        rows = np.c_[np.vstack((changes, -changes)), np.zeros(2 * len(weak))]
        started = monotonic()
        correction = linprog(np.r_[np.zeros(size), 1.], A_ub=np.vstack((rows, box)),
                             b_ub=np.r_[margin - weak, margin + weak, np.zeros(2 * size)],
                             A_eq=equality, b_eq=[-phase_error / width],
                             bounds=[(-1., 1.)] * size + [(0., 1.)], method='highs',
                             options={'time_limit': require_time()})
        timings['linear_program'] += monotonic() - started
        if not correction.success or correction.x[-1] <= 1.e-10:
            break
        value[:-1] += width * (physical_basis @ correction.x[:-2])
        value[-1] += width * correction.x[-2]
    return None, None


def follow_feasible(witness, section, grid, material, limit, rows, loads, offset, direction, anchor, seconds, maximum_step,
                    vectorized_criteria, resultant_constraints, preferred_residual, maximum_trials):
    """Продолжает ветвь через проверку секущего прогноза и ограниченную линейную поправку."""
    started = monotonic()

    def require_time():
        remaining = seconds - (monotonic() - started)
        if remaining <= 0.:
            raise TimeoutError('Время независимого продолжения истекло.')
        return remaining

    law = witness['Equilibrium'](section, material, limit, direction)
    if vectorized_criteria:
        law.witness = witness['CompressionWitness'](witness['OPS'], section, material, limit)
    scale = 1. / np.linalg.norm(law.load_column)
    physical_basis = np.linalg.solve(np.linalg.cholesky(law.metric).T, np.eye(law.basis.shape[1]))
    for row, strain in zip(rows[:anchor], grid[-1][:anchor], strict=True):
        require_time()
        law.material.response(strain, accept=True)
        if law.witness is not None:
            law.witness.commit(law.witness.evaluate(row[2:2+section.physical]))
    previous, current = [np.r_[law.coordinates(row[2:]), row[1] / scale] for row in rows[anchor-1:anchor+1]]
    anchor_check = law.evaluate(current[:-1], loads[anchor], verify=True)
    assert max(anchor_check['weak'], anchor_check['force_error']) <= anchor_check['tolerance']
    law.commit(current[:-1])
    fields, accepted = [current.copy()], []
    width = min(maximum_step, law.norm(current[:-1] - previous[:-1]))
    timings = dict(preparation=monotonic() - started, response=0., tangent=0., linear_program=0.,
                   criteria=0., criteria_audit=0., commit=0., cleanup=0.)
    rejected = 0
    criterion_audit = None
    status = 'step_limit'
    trials = 0
    try:
        while maximum_trials is None or trials < maximum_trials:
            require_time()
            trials += 1
            movement = current - previous
            tangent = movement / law.norm(movement[:-1])
            phase = law.metric @ tangent[:-1]
            value, report = correct_feasible(law, phase, width, current, current + width * tangent,
                                             offset, direction, scale, physical_basis, require_time, timings,
                                             witness if resultant_constraints else None, preferred_residual)
            if report is None or report['use'] > 1.:
                rejected += 1
                width *= .5
                if width < maximum_step / 2**14:
                    status = 'small_step_without_local_equilibrium'
                    break
                continue
            if law.witness is not None and criterion_audit is None:
                checked_at = monotonic()
                full_measures = law.material.criteria()
                np.testing.assert_allclose(full_measures['concrete'], report['material']['concrete'], rtol=0., atol=1.e-10)
                criterion_audit = full_measures['concrete']
                timings['criteria_audit'] += monotonic() - checked_at
            require_time()
            committed_at = monotonic()
            law.commit(value[:-1])
            timings['commit'] += monotonic() - committed_at
            previous, current = current, value
            fields.append(current.copy())
            accepted.append(report)
            if report['use'] >= .99:
                status = 'near_material_limit'
                break
            width = min(maximum_step, width * (1.4 if report['corrections'] == 0 else 1.15))
    except TimeoutError:
        status = 'time_limit'
    finally:
        cleanup_at = monotonic()
        witness['OPS'].wipe()
        timings['cleanup'] = monotonic() - cleanup_at
    return dict(status=status, start_history=anchor + 1, start_lambda=float(rows[anchor, 1]), anchor=anchor_check,
                accepted=accepted, rejected=rejected, trials=trials, seconds=monotonic() - started, evaluations=law.nfev,
                jacobians=law.njev, timings=timings, criterion_audit=criterion_audit,
                criterion_checks=0 if law.witness is None else law.witness.witness_checks,
                criterion_witness_error=0. if law.witness is None else law.witness.max_witness_error,
                maximum_admissible_lambda=max([float(rows[:anchor+1, 1].max()),
                                                                 *(row['lam'] for row in accepted)])), np.asarray(fields)[:, :-1] @ law.basis.T


def run(folder, seconds, maximum_step, anchor_field, jacobian, feasible_corrector, vectorized_criteria,
        resultant_constraints, preferred_residual, maximum_trials):
    witness = OPERATORS['test_operators']()
    grid = witness['DATA']['read_grid'](folder / 'TestHollowGrid100.bin')
    material, limit = witness['DATA']['read_material'](folder / 'TestHollowMaterial.bin')
    section = witness['REBALANCE']['Operator'](folder / 'TestHollowEquations.bin', grid)
    rows = np.array(REPLAY['read_states']((folder / 'TestReplayInput.bin').read_bytes()))
    trace = rows[:, 1]
    design = int(np.flatnonzero(np.all(rows[:, :2] == 1., axis=1))[0])
    with ZipFile(REFERENCE) as archive:
        reference = json.loads(archive.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
    offset, direction = load_path(reference, grid[1])
    loads = rows[:, 0, None] * offset + trace[:, None] * direction
    np.testing.assert_allclose(loads[-1], grid[2][:, 0], rtol=1.e-12)
    np.testing.assert_allclose(section.b @ rows[:, 2:].T, grid[-1].transpose(1, 2, 3, 0), rtol=1.e-9, atol=1.e-14)
    anchor = anchor_field - 1 if anchor_field else len(trace) - 2
    if not design < anchor < len(trace) - 1:
        raise ValueError('Опора должна быть после заданного НДС и перед последним сохранённым полем.')
    if feasible_corrector:
        result, fields = follow_feasible(witness, section, grid, material, limit, rows, loads, offset, direction,
                                         anchor, seconds, maximum_step, vectorized_criteria, resultant_constraints,
                                         preferred_residual, maximum_trials)
    else:
        args = SimpleNamespace(cold=False, fast_criteria=False, start_after_design=anchor - design,
                               seconds=seconds, maximum_step=maximum_step, jacobian=jacobian,
                               stress_only=False, rotate_phase=True)
        result, fields = witness['continue_branch'](args, section, grid[-1], trace, loads, offset, direction, material, limit, design)
    result['jacobian_method'] = 'native' if feasible_corrector else jacobian
    result['feasible_corrector'] = feasible_corrector
    result['vectorized_criteria'] = vectorized_criteria
    result['resultant_constraints'] = resultant_constraints
    result['preferred_residual'] = preferred_residual
    result['requested_seconds'] = seconds
    return result, fields


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--seconds', default=120., type=float)
    parser.add_argument('--maximum-step', default=.25, type=float, help='Наибольший шаг тензорной длины в промилле.')
    parser.add_argument('--anchor-field', type=int, help='Номер опорного поля, начиная с единицы.')
    parser.add_argument('--jacobian', choices=('native', 'reused'), default='reused')
    parser.add_argument('--feasible-corrector', action='store_true', help='Проверять прогноз до поиска минимальной допустимой поправки.')
    parser.add_argument('--vectorized-criteria', action='store_true', help='Вычислять пределы по всем точкам с нативной сверкой определяющей точки.')
    parser.add_argument('--resultant-constraints', action='store_true', help='Включать шесть физических усилий в ограничения поправки.')
    parser.add_argument('--preferred-residual', default=1., type=float, help='Внутренняя цель приёмки в долях штатного допуска равновесия.')
    parser.add_argument('--maximum-trials', type=int, help='Предел числа проб при воспроизведении диагностической серии.')
    args = parser.parse_args()
    if not 0 < args.seconds <= 240 or not 0 < args.maximum_step <= 1:
        parser.error('Нужны положительный срок до 240 с и шаг до 1 промилле.')
    if not 0 < args.preferred_residual <= 1:
        parser.error('Цель приёмки должна быть положительной и в пределах штатного допуска равновесия.')
    if args.maximum_trials is not None and args.maximum_trials < 1:
        parser.error('Ограничение числа проб должно быть положительным.')
    if (args.vectorized_criteria or args.resultant_constraints or args.preferred_residual != 1.
            or args.maximum_trials is not None) and not args.feasible_corrector:
        parser.error('Дополнительные проверки подключаются к корректору допустимости.')
    result, fields = run(args.folder, args.seconds, args.maximum_step, args.anchor_field, args.jacobian,
                         args.feasible_corrector, args.vectorized_criteria, args.resultant_constraints,
                         args.preferred_residual, args.maximum_trials)
    args.output.write_text(json.dumps(result, ensure_ascii=False, allow_nan=False, indent=2) + '\n', encoding='utf-8')
    np.save(args.output.with_suffix('.npy'), fields, allow_pickle=False)
    print(result['status'], len(result['accepted']), result['maximum_admissible_lambda'], result['seconds'])


if __name__ == '__main__':
    main()
