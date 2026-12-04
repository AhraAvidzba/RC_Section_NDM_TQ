"""Проверяет один шаг и два равновесных подшага при общем начальном состоянии и конечной плоскости управления."""
import argparse
import json
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
API = run_path(str(HERE / 'Test-CoupledASDStepIntegration.py'))
ARCHIVE = run_path(str(HERE / 'Test-CoupledASDMxTColdTurn.py'))


def verify_trial(model, native, state, plane, coordinate, width):
    """Проверяет слабые уравнения, шесть внутренних усилий, материалы и положение в секущей плоскости."""
    field, factor = state[:-1], state[-1]
    _, errors, tolerance, concrete, steel, _ = model.TestEvaluate(field, factor)
    _, native_errors, resultants, _ = native.EvaluateTest(
        field, factor, model.offset, model.direction, np.zeros(len(field)), 0., 0.)
    force_errors = (resultants - model.offset - factor * model.direction) / model.force_scales
    ratio = float(max(*errors, *native_errors, *abs(force_errors)) / tolerance)
    plane_error = float(abs(plane @ field - coordinate) / width)
    if not np.all(np.isfinite([ratio, plane_error, concrete, steel, factor])):
        raise ValueError('Неконечное усилие, деформация или невязка.')
    if ratio > 1. or plane_error > 1.e-6 or max(concrete, steel) > 1.:
        raise ValueError(f'Проба не прошла контроль при λ = {factor:.9g}.')
    return dict(factor=float(factor), residual_ratio=ratio, plane_error_fraction=plane_error,
                concrete_use=concrete, steel_use=steel)


def compare(case, fixture, output):
    """Принимает только половинный шаг второй траектории. Дальний шаг проверяется из обеих предысторий."""
    model, fields, trace = API['model_from_case'](case, fixture)
    record = json.loads((case / 'HalfSteps.json').read_bytes())
    prefix = record['accepted_prefix']
    if not 3 <= prefix < len(trace) or not np.all(trace[prefix - 2:prefix + 1, 0] == 1.):
        raise ValueError('Для контроля шага нужен префикс с полной постоянной нагрузкой.')
    with np.load(case / 'States.npz', allow_pickle=False) as states:
        full, half, followed = (states[key] for key in ('full', 'half', 'followed'))
    if not np.array_equal(full, np.r_[fields[prefix], trace[prefix, 1]]):
        raise ValueError('Дальний шаг не совпадает с сохранённым состоянием Excel.')
    gram = model.scope['metric']
    movement = fields[prefix - 1] - fields[prefix - 2]
    plane = gram @ movement / np.sqrt(movement @ gram @ movement)
    target = float(plane @ full[:-1])
    width = float(plane @ (full[:-1] - fields[prefix - 1]))
    if not np.isfinite(width) or width <= 0.:
        raise ValueError('Для сравнения нужна положительная длина шага по секущей.')
    model.TestReset(prefix)
    native = API['REPLAY']['CONTROL']['TestCreateNativeContext'](model, prefix, output)
    try:
        direct = verify_trial(model, native, full, plane, target, width)
        middle = verify_trial(model, native, half, plane, target - width / 2., width)
        model.TestResponse(half[:-1], True)
        native.ResponseTest(half[:-1], True)
        other = verify_trial(model, native, followed, plane, target, width)
    finally:
        native.CloseTest()
    difference = followed[:-1] - full[:-1]
    field_gap = float(np.sqrt(max(0., difference @ gram @ difference)) / width)
    load_gap = float(abs(followed[-1] / full[-1] - 1.))
    if not np.allclose([field_gap, load_gap], [record['relative_field_difference'],
                       record['relative_load_difference']], rtol=1.e-8, atol=1.e-12):
        raise ValueError('Независимый расчёт не воспроизвёл зарегистрированные расхождения.')
    return dict(prefix=prefix, original=direct, middle=middle, followed=other,
                relative_load_difference=load_gap, field_difference_over_step=field_gap)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out', required=True, type=Path)
    args = parser.parse_args()
    output = args.out.resolve()
    output.mkdir(parents=True, exist_ok=False)
    archives = ARCHIVE['FIXTURES']
    with ZipFile(archives / 'CoupledASDMxTPostPeakExcel_20261203.zip') as archive:
        ARCHIVE['extract'](archive, output, 'Fixture/')
    with ZipFile(archives / 'CoupledASDEquilibratedHalfSteps_20261204.zip') as archive:
        for key in ('full-10', 'full-16'):
            ARCHIVE['extract'](archive, output, key + '/')
    report = {}
    for key in ('full-10', 'full-16'):
        destination = output / key / 'Replay'
        destination.mkdir()
        report[key] = compare(output / key, output / 'Fixture', destination)
    data = json.dumps(report, indent=2, allow_nan=False)
    (output / 'Comparison.json').write_text(data + '\n', encoding='utf-8')
    print(data)


if __name__ == '__main__':
    main()
