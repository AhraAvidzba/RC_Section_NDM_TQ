"""Проверяет историю холодного поиска Excel с переходом на среднюю растягивающую координату ASD."""

import argparse
import hashlib
import json
import os
import struct
from pathlib import Path
from runpy import run_path

import numpy as np


HERE = Path(__file__).resolve().parent
REFERENCE = run_path(str(HERE/'Test-CoupledASDStrainControl.py'))
READER = run_path(str(HERE/'Test-CoupledVBARawCompression.py'))


def read_prefix(case, branch):
    """Сверяет общий участок до уточнения с фактически принятыми равновесиями первого расчёта."""
    initial = (case/'ColdPrefix.bin').read_bytes()
    width, = struct.unpack_from('<i', initial)
    if width != 60:
        raise ValueError('Операторы контрольного сечения должны иметь 60 степеней свободы.')
    original = np.frombuffer(initial, '<f8', offset=4).reshape(-1, width+2)
    local = case/'FinePrefix.bin'
    if branch.name != 'Fine' or not local.is_file():
        return initial, original
    packet = local.read_bytes()
    if not packet.startswith(initial):
        raise ValueError('При уточнении потеряна общая начальная история поля или нагрузки.')
    prefix = np.frombuffer(packet, '<f8', offset=4).reshape(-1, width+2)
    extension = prefix[len(original):]
    coarse = np.fromfile(case/'Coarse/MeanTensionPath.bin', '<f8').reshape(-1, width+4)
    expected = coarse[:len(extension)]
    if (len(extension) > len(coarse) or np.any(extension[:, 0] != 1.) or
            not np.array_equal(extension[:, 1], expected[:, 0]) or
            not np.array_equal(extension[:, 2:], expected[:, 4:])):
        raise ValueError('Общий участок перед вершиной отличается от принятых полей первого разбиения.')
    return packet, prefix


def verify(case, branch, fixture, readback, out):
    """Воспроизводит начальный участок и продолжение из нулевой истории, включая набор постоянных усилий."""
    for name in ('Input.bin', 'Limits.bin', 'ReferenceSteel.bin'):
        if (case/name).read_bytes() != (readback/name).read_bytes():
            raise ValueError(f'Чтение параметров книги относится к другому вводу {name}.')
    prefix_packet, prefix = read_prefix(case, branch)
    width = prefix.shape[1]-2
    suffix = np.fromfile(branch/'MeanTensionPath.bin', '<f8').reshape(-1, width+4)
    if len(prefix) < 2 or prefix[-1, 0] != 1. or not len(suffix):
        raise ValueError('Отсутствует полный исходный участок или хотя бы одно равновесие продолжения.')
    inputs = struct.unpack('<6dii5d', (case/'Input.bin').read_bytes())
    drop = inputs[10]/100.
    if not 0. < drop < 1.:
        raise ValueError('Для контроля первого пика требуется положительный порог спада до 100%.')
    fields = np.vstack((prefix[:, 2:], suffix[:, 4:]))
    trace = np.vstack((prefix[:, :2], np.column_stack((np.ones(len(suffix)), suffix[:, 0]))))
    if not np.isfinite(fields).all() or not np.isfinite(trace).all() or np.any((trace[:, 0] < 0.) | (trace[:, 0] > 1.)):
        raise ValueError('Недопустимое поле или доля постоянной нагрузки.')
    limits = struct.unpack('<3d', (case/'Limits.bin').read_bytes())
    model = REFERENCE['TestFrozenASDReference'](fixture, history=(fields, trace), compression_limit=limits[2])
    READER['TestApplyInputPath'](model, case)
    steel = READER['TestApplySteelReadback'](model, readback)
    if (limits[:2] != (.018, .025) or
            struct.unpack('<3d', (case/'ReferenceSteel.bin').read_bytes()) !=
            (steel['compression_MPa'], steel['tension_MPa'], steel['modulus_MPa'])):
        raise ValueError('Критерии стали или фактические параметры диаграммы отличаются от условий опыта.')
    model.TestReset(0)
    native = REFERENCE['TestCreateNativeContext'](model, 0, out)
    offset = model.offset.copy()
    weights = model.coords[:model.nc, 2]
    weights = weights/weights.sum()
    peak_index = int(np.argmax(trace[:, 1]))
    running_peak = np.maximum.accumulate(trace[:, 1])
    records, tensor_checks = [], {}
    previous_mean = 0.
    try:
        for i, (field, (fraction, factor)) in enumerate(zip(fields, trace, strict=True)):
            model.offset = fraction*offset
            _, independent, _, _ = native.EvaluateTest(field, factor, model.offset, model.direction, np.zeros(60), 0., 0.)
            _, residual, tolerance, concrete, bars, state = model.TestEvaluate(field, factor)
            mean = float(weights @ state[2][0, 1, :model.nc])
            error = float(np.max(np.r_[residual, independent]))
            new = i >= len(prefix)
            allowed = float(tolerance)*(.1 if new else 1.)
            if not np.isfinite([error, allowed, concrete, bars, mean]).all() or error > allowed or max(concrete, bars) > 1.:
                raise ValueError(f'Состояние {i+1} выходит за допуски равновесия или материалов.')
            if new:
                row = suffix[i-len(prefix)]
                if mean <= previous_mean or abs(mean-row[1]) > 1.e-10 or abs(max(concrete, bars)-row[2]) > 1.e-7:
                    raise ValueError(f'Состояние {i+1} расходится с материальной историей VBA.')
            if i in (peak_index, len(fields)-1):
                coords = np.empty((2, 3, model.nc))
                stderr = os.dup(2)
                try:
                    with (out/'NativeReadback.log').open('ab') as log:
                        os.dup2(log.fileno(), 2)
                        for station in range(3):
                            for point in range(model.nc):
                                tag = station*len(model.coords) + point + 1
                                coords[:, station, point] = native.ops.NDTest('GetResponse', tag, 'equivalentTotalStrain')
                finally:
                    os.dup2(stderr, 2)
                    os.close(stderr)
                delta = float(np.max(abs(coords-state[2][:, :, :model.nc])))
                if not np.isfinite(delta) or delta > 1.e-10:
                    raise ValueError(f'Внутренние координаты бетона расходятся в состоянии {i+1}.')
                tensor_checks[str(i+1)] = delta
            records.append(dict(index=i+1, fraction=fraction, factor=factor, residual_MPa=error, allowed_MPa=allowed,
                                concrete=concrete, steel=bars, mean_tension=mean))
            model.TestResponse(field, True)
            native.ResponseTest(field, True)
            previous_mean = mean
    finally:
        native.CloseTest()
    peak = float(trace[peak_index, 1])
    terminal = float(trace[-1, 1])
    hit = np.flatnonzero((trace[:, 0] == 1.) & (running_peak > 0.) & (trace[:, 1] <= (1.-drop)*running_peak))
    report = dict(cold_prefix=len(prefix), new_states=len(suffix), all_states=len(fields), peak_index=peak_index+1,
                  peak=peak, terminal=terminal, drop_percent=100.*(1.-terminal/peak), requested_percent=100.*drop,
                  first_raw_drop_index=int(hit[0]+1) if len(hit) else None, material_readback_from_this_run=case==readback,
                  source_prefix_sha256=hashlib.sha256(prefix_packet).hexdigest(),
                  native_equivalent_strain_errors=tensor_checks, native_equilibrium_verified=True, records=records)
    (out/'Proof.json').write_text(json.dumps(report, indent=2, allow_nan=False), encoding='utf-8')
    return report


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for key in ('case', 'fixture', 'out'):
        parser.add_argument('--'+key, type=Path, required=True)
    parser.add_argument('--branch', type=Path, help='Каталог отдельного разбиения.')
    parser.add_argument('--material-readback-case', type=Path, help='Контрольный запуск с теми же входами и сохранённым чтением стали.')
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=False)
    result = verify(args.case, args.branch or args.case, args.fixture, args.material_readback_case or args.case, args.out)
    print(json.dumps({k:v for k,v in result.items() if k != 'records'}, ensure_ascii=False))
