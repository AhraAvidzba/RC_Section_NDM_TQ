"""ДЛЯ ТЕСТОВ. Уточняет групповую фазу сжатия с учётом границ материальных ветвей."""

import numpy as np
from scipy.optimize import linprog


def material_faces(model, coordinates, spectral):
    """Линеаризует границы ветвей бетона, вытесненного бетона и арматуры."""
    dense = model.dense
    kernel = dense.kernel
    prior, effective, history = dense.state
    strain = model.evaluate(coordinates)[3]
    trial = effective + np.einsum('ij,...j->...i', kernel.D, strain - prior)
    tensor = np.empty((*trial.shape[:-1], 3, 3))
    elastic = np.empty((3, 3, 6))
    for component, (row, column) in enumerate(kernel.components):
        tensor[..., row, column] = tensor[..., column, row] = trial[..., component]
        elastic[row, column] = elastic[column, row] = kernel.D[component]
    values, axes = np.linalg.eigh(tensor)
    principal = np.einsum('...ai,abk,...bi->...ik', axes, elastic, axes, optimize=True)
    slopes = principal @ model.strain_basis
    gaps = [values.ravel() / kernel.E]
    gradients = [slopes.reshape(-1, model.n) / kernel.E]
    concrete_count = model.s.nc
    axial = np.einsum('spc,pc->sp', strain[:, concrete_count:], dense.axis)
    relative = dense.es * (axial - dense.plastic) - dense.back
    steel_gradient = np.einsum('pi,spij->spj', dense.axis, model.strain_basis[:, concrete_count:])
    for limit in (dense.fyt, dense.fyc):
        gaps.append(((relative - limit) / dense.es).ravel())
        gradients.append(steel_gradient.reshape(-1, model.n))

    gaps.append(((values[..., -1] - kernel.curves[0].floor) / kernel.E).ravel())
    gradients.append(slopes[..., -1, :].reshape(-1, model.n) / kernel.E)
    for mode, curve in enumerate(kernel.curves):
        excursion, derivative = spectral['equivalent_trial'](kernel, curve, mode, values)
        old = curve.value(history[mode], curve.effective) / kernel.E
        gradient = np.einsum('...i,...ij->...j', derivative, slopes)
        gaps.append((excursion - old).ravel())
        gradients.append(gradient.reshape(-1, model.n))
        coordinate, _, _ = curve.update(history[mode], excursion)
        segment = np.searchsorted(curve.edges, coordinate)
        for boundary in (segment - 1, segment):
            reachable = (boundary >= 0) & (boundary < len(curve.edges)) & (excursion > old)
            gaps.append(coordinate[reachable] - curve.edges[boundary[reachable]])
            gradients.append(gradient[reachable])
    physical = np.vstack(gradients)
    return np.concatenate(gaps), np.column_stack((physical, np.zeros(physical.shape[0])))


def linearized_problem(model, coordinates, basis, matrix, radius, spectral):
    """Готовит силовые строки и достижимые границы материальных ветвей."""
    residual = model.evaluate(coordinates)[4]
    jacobian = matrix @ basis
    gaps, gradients = material_faces(model, coordinates, spectral)
    directions = np.where(gaps >= 0., 1., -1.)
    faces = (directions[:, None] * gradients) @ basis
    # Через остальные границы линейная поправка в заданной области пройти не может.
    selected = abs(gaps) <= radius * np.sum(abs(faces), axis=1)
    relevant = faces[selected]
    scales = np.maximum(1.e-10, np.linalg.norm(relevant, ord=np.inf, axis=1))
    return residual, jacobian, -relevant / scales[:, None], abs(gaps[selected]) / scales


def constrained_step(model, coordinates, basis, matrix, radius, spectral):
    """Ищет минимаксную поправку по всем силовым строкам внутри локальных ветвей."""
    residual, jacobian, planes, bounds = linearized_problem(model, coordinates, basis, matrix, radius, spectral)
    inequalities = np.vstack((
        np.column_stack((np.vstack((jacobian, -jacobian)), -np.ones(2 * len(residual)))),
        np.column_stack((planes, np.zeros(len(bounds)))),
    ))
    limits = np.r_[-residual, residual, bounds]
    objective = np.r_[np.zeros(basis.shape[1]), 1.]
    widths = [(-radius, radius)] * basis.shape[1] + [(0., None)]
    solution = linprog(objective, A_ub=inequalities, b_ub=limits, bounds=widths, method='highs')
    if not solution.success:
        raise ValueError(f'Линейная поправка по границам материалов отклонена. {solution.message}')
    return basis @ solution.x[:-1], max(abs(residual)), len(bounds)


def refine(model, coordinates, width, target, point, prepare, spectral):
    """Принимает только точный нелинейный пересчёт с исходными допусками."""
    current = coordinates
    for iteration in range(10):
        basis, normal, matrix = prepare['phase_basis'](model, current, point)
        correction, previous, count = constrained_step(
            model, current, basis, matrix, .003 * width, spectral)
        for fraction in 2. ** -np.arange(12):
            trial = prepare['restore_forecast_phase'](
                model, current + fraction * correction, normal, width, point, target)
            if trial is not None and max(abs(model.evaluate(trial)[4])) < previous:
                current = trial
                break
        else:
            break
        result = model.check(current, width, target, point)
        print(f'Поправка {iteration + 1}, границ {count}, доля шага {fraction:.5f}, '
              f'λ = {result["factor"]:.9f}, невязки {result["equilibrium"]}.')
        if result['accepted']:
            return result
    raise ValueError('Уточнение не подтвердило равновесие.')
