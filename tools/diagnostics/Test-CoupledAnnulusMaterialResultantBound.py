"""ДЛЯ ТЕСТОВ. Сверяет оценку нагрузки со связанными остатками шести усилий."""

import argparse
from io import BytesIO
import json
from pathlib import Path
import re
from runpy import run_path
import struct
from zipfile import ZipFile

import numpy as np
from scipy.optimize import linprog


FIXTURES = Path(__file__).resolve().parents[2] / 'tests' / 'fixtures'
CHECK_SNAPSHOT = run_path(str(Path(__file__).with_name('Test-CoupledAnnulusMaskedMatrix.py')))['verify_strength_snapshot']


def read_audit(data):
    """Читает размеры, сопряжённые веса и знаковые остатки из VBA."""
    stream = BytesIO(data)
    while header := stream.read(24):
        rows, weak, factor, absolute = struct.unpack('<2i2d', header)
        if not (rows == weak + 5 and weak >= 4 and factor > 0. and absolute > 0.):
            raise ValueError('Неверные размеры или масштаб оценки нагрузки.')
        residual, weights = np.frombuffer(stream.read(16 * rows), '<f8').reshape(rows, 2).T
        force = np.frombuffer(stream.read(48 * (weak + 1)), '<f8').reshape(6, weak + 1).T
        if not np.all(np.isfinite(np.r_[residual, weights, force.flatten()])):
            raise ValueError('Оценка содержит неконечные данные.')
        yield factor, absolute, residual, weights, force[0], force[1:]


def linear_bound(absolute, residual, weights, resultants, projection):
    """Вычисляет исходную и уточнённую оценки, проверяя прямую и двойственную задачи."""
    weak = len(projection)
    projected = projection.T @ residual[:weak]
    mismatch = float(np.max(abs(projected - resultants)))
    if mismatch > absolute * 1.e-5:
        raise ValueError(f'Проекция слабых строк отличается от интегралов усилий на {mismatch:.6g} МПа.')
    box = np.maximum(absolute, abs(residual))
    force_box = np.maximum(np.maximum(absolute, abs(resultants)), abs(projected))
    original = float(abs(weights) @ box)
    other = float(abs(weights[weak:]) @ box[weak:])
    rows = np.vstack((projection.T, -projection.T)) * box[:weak]
    objective = weights[:weak] * box[:weak]
    result = linprog(-objective, A_ub=rows / absolute, b_ub=np.tile(force_box / absolute, 2),
                     bounds=[(-1., 1.)] * weak, method='highs')
    if not result.success:
        raise RuntimeError(result.message)
    dual = -result.ineqlin.marginals
    alternative = (dual[:6] - dual[6:]) / absolute
    reweighted = weights[:weak] - projection @ alternative
    upper = float(abs(reweighted) @ box[:weak] + abs(alternative) @ force_box + other)
    lower = float(-result.fun + other)
    np.testing.assert_allclose(upper, lower, atol=1.e-8, rtol=1.e-8)
    assert 0. <= lower <= original + 1.e-8
    return original, upper, alternative, mismatch


def verify(data, study):
    """Проверяет оценки на тех же двух сохранённых материальных опорах."""
    results = []
    measurements = study.decode('ascii').splitlines()
    for (factor, absolute, residual, weights, resultants, projection), text in zip(
            read_audit(data), measurements, strict=True):
        index, checked, use, remainder, tolerance, _, measured, _ = map(float, text.split('\t'))
        np.testing.assert_allclose(factor, checked, rtol=1.e-13)
        original, upper, alternative, mismatch = linear_bound(absolute, residual, weights, resultants, projection)
        np.testing.assert_allclose(original, measured, atol=1.e-8, rtol=1.e-8)
        assert .99 <= use <= 1.
        results.append((int(index), factor, use, tolerance, original, upper, remainder, alternative, mismatch))
    assert [r[0] for r in results] == [42, 43]
    return results


def verify_cold(archive):
    """Проверяет материальное окончание при 2 % в полном и быстром режимах."""
    original = archive.read('Material/TestReplayInput.bin')
    peak = archive.read('Mask55Peak/TestAcceptedBranch.bin')
    assert peak == archive.read('Mask55Full/TestAcceptedBranch.bin')
    count, width = struct.unpack_from('<2i', peak)
    assert count == 42 and width == 60
    stride = 8 * (2 + width)
    assert peak[8:8 + 41 * stride] == original[8:8 + 41 * stride]
    assert peak[-stride:] != original[8 + 41 * stride:8 + 42 * stride]
    final = np.frombuffer(peak[-stride:], '<f8')
    cases = (('Mask55Peak', 120, True), ('Mask55Full', 240, True), ('CorePeak', 120, False), ('CoreFull', 240, False))
    for folder, limit, diagnostic in cases:
        run = json.loads(archive.read(f'{folder}/NativeRun.json'))
        assert run['RetargetWithinMaterialBand'] == diagnostic and run['SearchSeconds'] == limit
        if not diagnostic:
            assert run['CurrentSolverSources'] and not run['SourceExportSkipped']
            source = archive.read(f'{folder}/CCoupledFieldContinuation.txt').decode('utf-8-sig')
            assert 'If retargetWithinBand Then' in source and 'field, factor, retargetWithinBand:=True)' in source
        assert archive.read(f'{folder}/TestAcceptedBranch.bin') == peak
        status = run['Strength']
        CHECK_SNAPSHOT(archive.read(f'{folder}/TestNativeStrength.bin'), status)
        assert status[29] == status[51] == 'OK' and status[37] == status[50] == final[1]
        path = run['WorksheetPath']
        assert path['Mask'] == 55 and bool(path['DropPercent']) == (limit == 120)
        expected = np.asarray(path['Loads']) * np.where(path['Flags'], final[1], 1.)
        np.testing.assert_allclose(status[38:44], expected, atol=1.e-9, rtol=0.)
        report = archive.read(f'{folder}/RC_Section_NDM_execution_report.txt').decode('utf-16')
        assert 'Итоговый комментарий: Пик ветви; предел деформации бетона при сжатии.' in report
        use, error = map(float, re.search(r'использование (\d+\.\d+), ошибка lambda (\d+\.\d+)\.', report).groups())
        seconds = float(re.search(r'Поиск подтверждён за ([\d.]+) с', report).group(1))
        assert .99 <= use <= 1. and error <= .02 * final[1] and seconds <= limit
        print(f'{folder} λ={final[1]:.6f}, сжатие {use:.3%}, оценка {error / final[1]:.3%}, {seconds:.2f} с.')


def verify_neighbor(archive):
    """Сверяет ранее принятый путь N+Qx+Qy до истечения срока."""
    original = archive.read('Mask49Control/TestAcceptedBranch.bin')
    current = archive.read('Mask49Peak/TestAcceptedBranch.bin')
    assert struct.unpack_from('<2i', original) == (47, 60)
    assert struct.unpack_from('<2i', current) == (48, 60)
    assert current[8:len(original)] == original[8:]
    run = json.loads(archive.read('Mask49Peak/NativeRun.json'))
    assert run['RetargetWithinMaterialBand'] and run['WorksheetPath']['Mask'] == 49
    assert run['Strength'][51] == 'TimeOut' and run['Strength'][37:44] == [None] * 7
    CHECK_SNAPSHOT(archive.read('Mask49Peak/TestNativeStrength.bin'), run['Strength'])
    full = archive.read('Mask49Full/TestAcceptedBranch.bin')
    fields = np.frombuffer(full[8:], '<f8').reshape(53, 62)
    max_factor = float(np.max(fields[:, 1]))
    run = json.loads(archive.read('Mask49Full/NativeRun.json'))
    status = run['Strength']
    assert run['WorksheetPath']['Mask'] == 49 and run['SearchSeconds'] == 240
    assert status[51] == 'OK' and status[37] == status[50] == max_factor
    assert max_factor > fields[-1, 1] and np.isclose(max_factor, 154.229806968923, rtol=1.e-13)
    CHECK_SNAPSHOT(archive.read('Mask49Full/TestNativeStrength.bin'), status)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', nargs='?', type=Path, default=FIXTURES / 'CoupledAnnulusMaterialResultantBound20261221.zip')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для сверки необходимы включённые проверки assert.')
    names = ('TestMaterialResultantBound.bin', 'TestRecordedMaterialProof.tsv')
    if args.source.is_dir():
        data, study = ((args.source / name).read_bytes() for name in names)
    else:
        with ZipFile(args.source) as archive:
            data, study = (archive.read(f'Material/{name}') for name in names)
            verify_cold(archive)
            verify_neighbor(archive)
    for index, factor, use, tolerance, original, upper, remainder, alternative, mismatch in verify(data, study):
        print(f'{index}: λ={factor:.6f}, сжатие {use:.2%}, оценка {original:.6f} -> {upper:.6f}, '
              f'с остатком {(upper + remainder) / factor:.4%}, допуск {tolerance / factor:.2%}, '
              f'проекция {mismatch:.3g} МПа, веса {alternative.tolist()}')


if __name__ == '__main__':
    main()
