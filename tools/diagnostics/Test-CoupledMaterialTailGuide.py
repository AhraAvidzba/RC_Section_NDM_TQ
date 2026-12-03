"""Проверяет продолжение уточнённой постпиковой ветви по ориентирам из отдельной истории того же сечения."""

import argparse
import json
import struct
from pathlib import Path
from runpy import run_path

import numpy as np


HERE = Path(__file__).resolve().parent
REFERENCE = run_path(str(HERE / 'Test-CoupledASDStrainControl.py'))
READER = run_path(str(HERE / 'Test-CoupledVBARawCompression.py'))
SOLVE = run_path(str(HERE / 'Test-CoupledShearReturn.py'))['TestSolve']
METRIC = run_path(str(HERE / 'Test-CoupledSteelCorner.py'))['TestMetric']
POST_PEAK_ARC_EQUILIBRIUM_SCALE = 0.1  # CCoupledDeformationContinuation


def read_path(folder):
    """Читает все поля и обе составляющие истории нагрузки контрольного прямоугольника."""
    data = (folder / 'History.bin').read_bytes()
    width, = struct.unpack_from('<i', data)
    if width != 60:
        raise ValueError('Операторы контрольного сечения требуют 60 координат.')
    fields = np.frombuffer(data, '<f8', offset=4).reshape(-1, width)
    trace = (folder / 'LoadTrace.bin').read_bytes()
    count, = struct.unpack_from('<i', trace)
    loads = np.frombuffer(trace, '<f8', offset=4).reshape(-1, 2)
    if len(fields) != count or len(loads) != count or count < 3 or loads[-1, 0] != 1.:
        raise ValueError('Нужны согласованные истории с завершённым приложением постоянной нагрузки.')
    if not np.isfinite(fields).all() or not np.isfinite(loads).all():
        raise ValueError('Нарушена согласованность полей и множителей.')
    return fields, loads


def check_inputs(start, guide):
    """Сверяет исходные усилия, путь, сетку, армирование и пределы. Порог остановки может различаться."""
    a, b = [struct.unpack('<6dii5d', (d / 'Input.bin').read_bytes()) for d in (start, guide)]
    if a[:10] + a[11:] != b[:10] + b[11:] or a[7] != 5:
        raise ValueError('Нужны одинаковые входы контрольного сечения и 25 силовых точек.')
    for name in ('Limits.bin', 'ReferenceSteel.bin', 'LambdaAccuracy.bin'):
        if (start / name).read_bytes() != (guide / name).read_bytes():
            raise ValueError(f'В историях различается {name}.')
    if struct.unpack('<3d', (start / 'Limits.bin').read_bytes())[:2] != (.018, .025):
        raise ValueError('Независимая модель контрольного прямоугольника использует пределы стали 0,018 и 0,025.')


def evaluate(model, native, metric, anchor, seed, load, normal, target):
    """Решает шаг от последней принятой истории и проверяет фактические усилия двумя реализациями."""
    field, factor, calls = SOLVE(model, seed, load, normal, target)
    _, errors, tolerance, concrete, steel, _ = model.TestEvaluate(field, factor)
    _, other, _, _ = native.EvaluateTest(field, factor, model.offset, model.direction, normal, target, 0.)
    advance = float(normal @ (field - anchor))
    expected = float(target - normal @ anchor)
    error = float(max(max(errors), max(other[:3])))
    if expected <= 0.:
        raise ValueError('Приращение управляемой координаты должно быть положительным.')
    control = abs(advance - expected) / expected
    tolerance *= POST_PEAK_ARC_EQUILIBRIUM_SCALE
    valid = np.isfinite([factor, error, tolerance, concrete, steel, advance, control]).all()
    record = dict(factor=factor, calls=calls, residual_MPa=error, tolerance_MPa=tolerance,
                  relative_control_error=control, positive_advance=advance > 0.,
                  field_distance=float(np.linalg.norm(metric @ (field-anchor))),
                  concrete=concrete, steel=steel,
                  equilibrium=bool(valid and error <= tolerance and
                                   factor >= 0. and advance > 0. and control <= .001))
    return field, record


def run(start, guide, fixture, out, divisions):
    """Пересчитывает каждый новый ориентир. Материал изменяется только при принятии допустимого равновесия."""
    check_inputs(start, guide)
    fields, loads = read_path(start)
    reference, reference_loads = read_path(guide)
    model = REFERENCE['TestFrozenASDReference'](fixture, history=(fields, loads),
                                                compression_limit=struct.unpack('<3d', (start/'Limits.bin').read_bytes())[2])
    READER['TestApplyInputPath'](model, start)
    READER['TestApplySteelReadback'](model, start)
    model.TestReset(len(fields))
    native = REFERENCE['TestCreateNativeContext'](model, len(fields), out)
    metric = METRIC(model)
    gram = metric.T @ metric
    current = fields[-1].copy()
    factor = float(loads[-1, 1])
    peak = int(np.argmax(reference_loads[:, 1]))
    if peak + 2 >= len(reference) or factor >= max(loads[:, 1]):
        native.CloseTest()
        raise ValueError('В обеих историях требуется нисходящий участок после максимума.')
    distances = np.linalg.norm((reference[peak:-1] - current) @ metric.T, axis=1)
    nearest = peak + int(np.argmin(distances))
    records, accepted = [], []
    result = dict(start_states=len(fields), guide_states=len(reference), guide_peak=peak+1, capacity_confirmed=False,
                  nearest_guide_state=nearest+1, nearest_distance=float(min(distances)), divisions=divisions)
    reason = 'Исчерпаны ориентиры.'
    try:
        for index in range(nearest+1, len(reference)):
            origin = current.copy()
            step = reference[index]-origin
            length = float(np.linalg.norm(metric @ step))
            if length == 0.:
                continue
            normal = gram @ step / length
            first = float(normal @ origin)
            for part in range(1, divisions+1):
                target = first + length*part/divisions
                forecast = current + step*((target-normal@current)/length)
                try:
                    trial, row = evaluate(model, native, metric, current, forecast, factor, normal, target)
                except TimeoutError:
                    reason = 'Локальный корректор достиг ограничения времени.'
                    return
                row.update(guide_state=index+1, part=part)
                records.append(row)
                if not row['equilibrium']:
                    reason = 'Не подтверждено равновесие или положительное продвижение.'
                    return
                used = max(row['concrete'], row['steel'])
                if used > 1.:
                    reason = 'Решена проба за материальным пределом; сохранено предыдущее допустимое поле.'
                    return
                model.TestResponse(trial, True)
                native.ResponseTest(trial, True)
                current, factor = trial, row['factor']
                accepted.append(np.r_[current, factor])
                if used >= .99:
                    reason = 'Достигнута допустимая окрестность материального предела.'
                    return
    finally:
        native.CloseTest()
        result.update(reason=reason, records=records, accepted=len(accepted), final_load=factor)
        np.save(out / 'FieldsAndFactors.npy', np.array(accepted).reshape(-1, 61))
        (out / 'Trial.json').write_text(json.dumps(result, indent=2, ensure_ascii=False, allow_nan=False), encoding='utf-8')
        print(reason, len(accepted), factor, flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for key in ('start', 'guide', 'fixture', 'out'):
        parser.add_argument('--'+key, type=Path, required=True)
    parser.add_argument('--divisions', type=int, required=True)
    args = parser.parse_args()
    if args.divisions <= 0:
        parser.error('Количество подшагов должно быть положительным.')
    args.out.mkdir(parents=True, exist_ok=False)
    run(args.start, args.guide, args.fixture, args.out, args.divisions)
