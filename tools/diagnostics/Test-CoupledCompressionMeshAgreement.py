"""ДЛЯ ТЕСТОВ. Сверяет равновесия и поля на общих уровнях сжатия при последовательном дроблении материального шага."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct

import numpy as np


HERE = Path(__file__).resolve().parent
CONTROL = run_path(str(HERE / 'Test-CoupledASDStrainControl.py'))
READER = run_path(str(HERE / 'Test-CoupledVBARawCompression.py'))


def read_matrix(path, width, header_is_width):
    data = path.read_bytes()
    matrix = np.frombuffer(data, '<f8', offset=4).reshape(-1, width)
    if struct.unpack_from('<i', data)[0] != (width if header_is_width else len(matrix)):
        raise ValueError(f'Некорректный заголовок матрицы {path.name}.')
    if not np.all(np.isfinite(matrix)):
        raise ValueError(f'В матрице {path.name} есть неконечные значения.')
    return matrix


def replay(source, case, fixture, prefix_fields, prefix_loads, destination):
    recorded = json.loads((source / 'Result.json').read_bytes())
    prefix = recorded['prefix']
    if not 2 <= prefix <= len(prefix_fields) or not np.all(prefix_loads[prefix-2:prefix, 0] == 1.):
        raise ValueError('Предшествующие шаги должны содержать полную постоянную нагрузку.')
    prefix_hash = hashlib.sha256(prefix_fields[:prefix].tobytes()).hexdigest()
    if prefix_hash != recorded['prefix_sha256']:
        raise ValueError('История до начала уточнения изменилась.')
    extension = np.load(source / 'States.npy', allow_pickle=False)
    accepted = [item for item in recorded['rows'] if 'load' in item]
    if (extension.shape != (len(accepted), 64) or len(accepted) != recorded['accepted']
            or not np.all(np.isfinite(extension))):
        raise ValueError('Число записанных полей и принятых уровней расходится.')
    if not 0. < recorded['residual_acceptance'] <= 1. or recorded['divisions'] <= 0 or recorded['span'] <= 0.:
        raise ValueError('Недопустимый шаг управления или допуск равновесия.')
    limit = struct.unpack('<3d', (case / 'Limits.bin').read_bytes())[2]
    model = CONTROL['TestFrozenASDReference'](fixture, history=(prefix_fields, prefix_loads), compression_limit=limit)
    READER['TestApplyInputPath'](model, case)
    READER['TestApplySteelReadback'](model, case)
    model.TestReset(prefix)
    native = CONTROL['TestCreateNativeContext'](model, prefix, destination)
    initial = model.state[2][1, :, :model.nc]
    point = tuple(map(int, np.unravel_index(initial.argmax(), initial.shape)))
    if (point[0]-1, point[1]+1) != (recorded['station'], recorded['point']):
        raise ValueError('Управляющая точка не совпадает с начальным максимумом сжатия.')
    first_use = float(initial[point] / limit)
    zero = np.zeros(60)
    result = []
    try:
        for index, (saved, sample) in enumerate(zip(accepted, extension, strict=True), 1):
            factor, use, field = sample[0], sample[1], sample[2:62]
            target = first_use + index*recorded['span']/recorded['divisions']
            target = min(.995, target)
            if abs(target - saved['target']) > 1.e-12 or abs(factor - saved['load']) > 1.e-12:
                raise ValueError(f'Шаг {index} имеет другое управление или нагрузку.')
            _, weak, tolerance, concrete, steel, state = model.TestEvaluate(field, factor)
            _, external, forces, _ = native.EvaluateTest(field, factor, model.offset, model.direction, zero, 0., 0.)
            actual = model.offset + factor*model.direction
            errors = np.abs((forces - actual) / model.force_scales)
            ratio = float(max(*weak, *external, *errors) / tolerance)
            permitted = recorded['residual_acceptance']
            if ratio > permitted or max(concrete, steel) > 1. or factor <= 0. or not np.isfinite(ratio):
                raise ValueError(f'Шаг {index} не прошёл равновесие или материальное ограничение.')
            attained = float(state[2][1][point] / limit)
            if (abs(attained - use) > 1.e-9 or abs(attained - target)*model.kernel.E*limit > .0001 or
                    abs(concrete - sample[62]) > 1.e-9 or abs(steel - sample[63]) > 1.e-9):
                raise ValueError(f'Управление или экстремум деформации на шаге {index} не воспроизводится.')
            if np.any(state[2] < model.state[2] - 1.e-14):
                raise ValueError(f'Нарушена необратимость материальной истории на шаге {index}.')
            model.TestResponse(field, True)
            native.ResponseTest(field, True)
            result.append(dict(step=index, target=float(target), factor=float(factor), material_use=attained,
                               relative_residual=ratio, force_residual_MPa=errors.tolist(),
                               concrete_use=float(concrete), steel_use=float(steel)))
    finally:
        native.CloseTest()
    return recorded, extension[:, 2:62], result, model.scope['metric']


def compare_levels(case, fixture, series, destination):
    history = read_matrix(case / 'History.bin', 60, True)
    loads = read_matrix(case / 'LoadTrace.bin', 2, False)
    if len(history) != len(loads):
        raise ValueError('Число нагрузок и полей исходной истории расходится.')
    runs = []
    for folder in series:
        config, fields, records, metric = replay(folder, case, fixture, history, loads, destination/folder.name)
        runs.append((config, fields, records))
    runs.sort(key=lambda trial: trial[0]['divisions'])
    first = runs[0][0]
    for trial, _, _ in runs:
        for key in ('prefix_sha256', 'prefix', 'initial_use', 'span', 'point', 'station', 'mask'):
            if trial[key] != first[key]:
                raise ValueError(f'У разбиений различаются начальные данные {key}.')
    if len({r[0]['divisions'] for r in runs}) != len(runs):
        raise ValueError('Для сравнения нужны разные разбиения.')
    def norm(field):
        return float(np.sqrt(max(0., field @ metric @ field)))
    anchor = history[first['prefix']-1]
    comparisons = []
    for (coarse, cfields, crecords), (fine, ffields, frecords) in zip(runs, runs[1:]):
        multiplier, rem = divmod(fine['divisions'], coarse['divisions'])
        if rem or multiplier < 2:
            raise ValueError('Уточнённая сетка должна содержать все уровни крупной сетки.')
        prior = anchor
        fine_index = 0
        for index, a in enumerate(crecords):
            while fine_index < len(frecords) and frecords[fine_index]['target'] < a['target']-1.e-12:
                fine_index += 1
            if fine_index == len(frecords):
                break
            b = frecords[fine_index]
            if abs(a['target']-b['target']) > 1.e-12:
                raise ValueError('Сравниваемые конечные уровни не совпадают.')
            delta = norm(cfields[index] - ffields[fine_index])
            advance = norm(ffields[fine_index] - prior)
            total = norm(ffields[fine_index])
            from_anchor = norm(ffields[fine_index] - anchor)
            comparisons.append(dict(coarse=coarse['divisions'], fine=fine['divisions'], material_target=b['target'],
                                    coarse_lambda=a['factor'], fine_lambda=b['factor'],
                                    relative_load_difference=abs(a['factor']/b['factor']-1.),
                                    rms_field_difference=delta, rms_reference_increment=advance,
                                    relative_increment_error=delta/advance if advance else None,
                                    relative_prefix_advance_error=delta/from_anchor if from_anchor else None,
                                    relative_total_field_error=delta/total if total else None))
            prior = ffields[fine_index]
            fine_index += 1
    report = dict(prefix_states=first['prefix'], prefix_sha256=first['prefix_sha256'],
                  input_sha256=hashlib.sha256((case/'Input.bin').read_bytes()).hexdigest(),
                  governing_point=first['point'], station=first['station'], initial_use=first['initial_use'],
                  levels={str(trial['divisions']): records for trial, _, records in runs},
                  comparisons=comparisons, certified_capacity=False)
    (destination/'Proof.json').write_text(json.dumps(report,indent=2,allow_nan=False)+'\n',encoding='utf-8')
    return report


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case', type=Path, required=True)
    parser.add_argument('--fixture', type=Path, required=True)
    parser.add_argument('--series', type=Path, nargs='+', required=True)
    parser.add_argument('--out', type=Path, required=True)
    args = parser.parse_args()
    if len(args.series) < 2:
        parser.error('Нужны хотя бы два разбиения.')
    args.out.mkdir(parents=True, exist_ok=False)
    evidence = compare_levels(args.case, args.fixture, args.series, args.out)
    print('Проверено состояний:', sum(map(len,evidence['levels'].values())),
          'пар на общих уровнях:', len(evidence['comparisons']))
