"""Для тестов. Двусторонняя оценка ошибки множителя по остаткам связанных уравнений ASD."""

import numpy as np
from scipy.optimize import linprog


def signed_terminal_bound(floor, residual, weights, resultants, projection, material_width):
    """Оценивает приращение λ от записанного поля на той же касательной.

    `weights` — строка обратной дополненной системы для λ. После слабых
    строк идут точные кинематические связи и одна материальная строка.
    `material_width` задаётся в единицах этой строки. Проекция связывает
    слабые остатки с шестью остатками интегралов усилий.
    """
    residual = np.asarray(residual, dtype=float)
    weights = np.asarray(weights, dtype=float)
    resultants = np.asarray(resultants, dtype=float)
    projection = np.asarray(projection, dtype=float)
    if projection.ndim != 2 or projection.shape[1] != 6 or resultants.shape != (6,):
        raise ValueError('Ожидалась проекция слабых строк на шесть усилий.')
    weak_count = projection.shape[0]
    if weak_count == 0 or residual.ndim != 1 or residual.shape != weights.shape or len(residual) <= weak_count:
        raise ValueError('Размер сопряжённой строки не соответствует остаткам и проекции.')
    if floor <= 0. or material_width < 0. or not all(np.isfinite(values).all() for values in (
            [floor, material_width], residual, weights, resultants, projection)):
        raise ValueError('Ширины и данные линейной оценки должны быть конечными.')

    weak_width = np.maximum(floor, abs(residual[:weak_count]))
    force_width = np.maximum(floor, abs(resultants))
    projection_offset = resultants - projection.T @ residual[:weak_count]
    if max(abs(projection_offset)) > 1.e-5*floor:
        raise ValueError('Проекция слабых остатков расходится с остатками интегралов усилий.')
    limits = np.r_[force_width-projection_offset, force_width+projection_offset]/floor
    constraints = np.r_[projection.T, -projection.T]*weak_width/floor
    center_shift = -float(weights @ residual)
    material_allowance = abs(weights[-1])*material_width
    intervals = []

    for sign in (-1., 1.):
        objective = sign*weights[:weak_count]*weak_width
        solution = linprog(-objective, A_ub=constraints, b_ub=limits, bounds=(-1., 1.), method='highs')
        if not solution.success:
            raise ValueError(f'Линейная граница λ недоступна: {solution.message}')
        dual = -solution.ineqlin.marginals
        projected_weights = projection @ ((dual[:6]-dual[6:])/floor)
        unused_weights = sign*weights[:weak_count]-projected_weights
        support = float(abs(unused_weights) @ weak_width + limits @ dual)
        gap = abs(support+solution.fun)
        violation = float(max(0., np.max(constraints @ solution.x - limits)))
        if gap > 1.e-8*(1.+abs(support)) or violation > 1.e-7 or np.min(dual) < -1.e-12:
            raise ValueError('Прямая и сопряжённая оценки λ не согласованы.')
        # Допустимое изменение остатка отсчитывается от фактического остатка, а связи остаются точными.
        endpoint = support + material_allowance + sign*center_shift
        intervals.append(dict(sign=sign, bound=float(endpoint), dual_gap=float(gap)))

    return dict(bounds=intervals, signed_center=center_shift,
                phase_coefficient=float(weights[-1]), material_width=float(material_width))
