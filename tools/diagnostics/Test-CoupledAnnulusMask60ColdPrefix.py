"""ДЛЯ ТЕСТОВ. Сверяет холодный префикс, подтверждение спада и повтор Mx+Qx."""

import argparse
import csv
import hashlib
from io import BytesIO
import json
import math
from pathlib import Path
import re
from runpy import run_path
from zipfile import ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
QX = run_path(str(HERE / 'Test-CoupledAnnulusQxRegrowth.py'))
FIXTURES = QX['FIXTURES']


def read_summary(archive, folder):
    rows = archive.read(f'{folder}/TestFollowedWorksheetSummary.tsv').decode('cp1251').splitlines()
    result, = csv.DictReader(rows, delimiter='\t')
    return result


def confirmed_drop(summary, peak, last):
    """Сверяет консервативную оценку спада по обеим опорам."""
    assert (summary['confirmed'], summary['by_drop']) == ('1', '1')
    assert math.isclose(peak, float(summary['verified_lambda']), rel_tol=1.e-13)
    assert math.isclose(last, float(summary['last']), rel_tol=1.e-13)
    errors = re.search(r'Неопределённости равновесий ([\d.]+) и ([\d.]+)\.', summary['certificate'])
    assert errors
    peak_error, last_error = map(float, errors.groups())
    assert peak_error == float(summary['peak_error'])
    drop = 1. - (last + last_error) / (peak - peak_error)
    assert drop >= .05
    return drop


def verify_drop(archive):
    """Проверяет неизменность холодной истории и отделяет спад от погрешности."""
    prefix = archive.read('ColdClosest/TestAcceptedBranch.bin')
    for folder in ('ColdClosest', 'ColdEnergy', 'ColdKinematic'):
        assert prefix == archive.read(f'{folder}/TestAcceptedBranch.bin')
        report = archive.read(f'{folder}/RC_Section_NDM_execution_report.txt').decode('utf-16')
        assert 'Итоговый статус: TimeOut' in report
    original = QX['READ'](prefix)
    assert len(original) == 41
    alternative = QX['READ'](archive.read('ColdOrdinaryTurn/TestAcceptedBranch.bin'))
    assert len(alternative) == 40
    np.testing.assert_array_equal(alternative[:37], original[:37])
    assert not np.array_equal(alternative[37], original[37])
    turn, = csv.reader(archive.read('ColdOrdinaryTurn/TestOrdinaryWindowTurn.csv').decode('ascii').splitlines())
    assert turn[:2] == ['37', '1'] and float(turn[3]) < float(turn[4])
    report = archive.read('ColdOrdinaryTurn/RC_Section_NDM_execution_report.txt').decode('utf-16')
    assert 'Итоговый статус: TimeOut' in report

    external = json.loads(archive.read('Independent/Continuation.json'))
    assert external['start_history'] == len(original)
    assert external['masked_branch_sha256'] == hashlib.sha256(prefix).hexdigest()
    payload = archive.read('WarmDrop/TestReplayInput.bin')
    assert payload[8:len(prefix)] == prefix[8:]
    fed = QX['READ'](payload)
    states = external['accepted']
    assert len(fed) == len(original) + len(states) == 334
    physics = np.load(BytesIO(archive.read('Independent/Continuation.npy')), allow_pickle=False)
    field_end = 2 + physics.shape[1]
    np.testing.assert_allclose(fed[len(original) - 1, 2:field_end], physics[0], atol=1.e-14)
    np.testing.assert_array_equal(fed[len(original):, 2:field_end], physics[1:])
    np.testing.assert_array_equal(fed[len(original):, 1], [step['lam'] for step in states])

    trace = archive.read('WarmDrop/TestFollowedWorksheetBranch.bin')
    assert trace[8:len(payload)] == payload[8:]
    fields = QX['READ'](trace)
    summary = read_summary(archive, 'WarmDrop')
    assert int(summary['fields']) == len(fields) == len(fed) + 1
    top = int(np.argmax(fields[:, 1]))
    peak, last = map(float, (fields[top, 1], fields[-1, 1]))
    assert top + 1 == 43
    phases = QX['verify_phase_audit'](archive, 'WarmDrop', fed)
    assert math.isclose(float(summary['peak_error']), phases[top + 1, 'prior', 1], rel_tol=1.e-13)
    return peak, last, confirmed_drop(summary, peak, last)


def verify_direct(archive, folder, count):
    """Проверяет подтверждение спада без передачи внешних постпиковых полей."""
    prefix = archive.read('ColdClosest/TestAcceptedBranch.bin')
    assert archive.read(f'{folder}/TestReplayInput.bin') == prefix
    trace = archive.read(f'{folder}/TestFollowedWorksheetBranch.bin')
    assert trace[8:len(prefix)] == prefix[8:]
    fields = QX['READ'](trace)
    summary = read_summary(archive, folder)
    assert int(summary['fields']) == len(fields) == count
    peak, last = float(fields[:, 1].max()), float(fields[-1, 1])
    return peak, last, confirmed_drop(summary, peak, last), fields


def verify_qx(archive):
    """Сверяет сравнимые пробы изменения ширины на одной и той же истории."""
    source = archive.read('QxRegular/TestReplayInput.bin')
    assert source == archive.read('QxReopened/TestReplayInput.bin')
    assert len(QX['READ'](source)) == 492
    for folder, count in (('QxRegular', 527), ('QxReopened', 513)):
        branch = archive.read(f'{folder}/TestFollowedWorksheetBranch.bin')
        assert branch[8:len(source)] == source[8:]
        assert len(QX['READ'](branch)) == count
        summary = read_summary(archive, folder)
        assert (summary['confirmed'], summary['status']) == ('0', '11')
    trial = csv.reader(archive.read('QxReopened/TestConditionedEnvelopeWindow.csv').decode('cp1251').splitlines())
    assert any(row[5] == row[-1] == '1' for row in trial)


def counters(data):
    """Оставляет счётчики принятых полей и отбрасывает последнюю незавершённую пробу."""
    result = {}
    for row in data.decode('ascii').splitlines():
        index, profile = row.split('\t', 1)
        metrics = dict(re.findall(r'(matrix_calls|residual_calls)=(\d+)', profile))
        assert len(metrics) == 2
        result.setdefault(int(index), metrics)
    return result


def verify_mx(archive):
    """Сверяет холодное решение с более ранним прогоном, достигшим предела материала."""
    with ZipFile(FIXTURES / 'CoupledAnnulusMaskBatchD20261220.zip') as reference:
        control = reference.read('full-18-1/TestAcceptedBranch.bin')
        previous = counters(reference.read('full-18-1/TestStockCounters.tsv'))
    current = archive.read('MxTimeOut/TestAcceptedBranch.bin')
    assert current[8:] == control[8:len(current)]
    assert len(QX['READ'](current)) == 94 and len(QX['READ'](control)) == 104
    actual = counters(archive.read('MxTimeOut/TestStockCounters.tsv'))
    assert len(actual) == 81 and all(previous[index] == row for index, row in actual.items())
    return actual[94]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive', nargs='?', type=Path, default=FIXTURES / 'CoupledAnnulusMask60ColdPrefix20261221.zip')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для сверки необходимы включённые проверки assert.')
    with ZipFile(args.archive) as archive:
        peak, last, drop = verify_drop(archive)
        direct, direct_last, direct_drop, direct_fields = verify_direct(archive, 'WarmDirect', 51)
        stock, stock_last, stock_drop, stock_fields = verify_direct(archive, 'WarmStock', 54)
        np.testing.assert_array_equal(direct_fields[:46], stock_fields[:46])
        assert direct == stock and not np.array_equal(direct_fields[46], stock_fields[46])
        verify_qx(archive)
        mx = verify_mx(archive)
    print(f'My+T+Qx+Qy: пик λ = {peak:.6f}, после спада λ = {last:.6f}, консервативный спад {drop:.2%}.')
    print(f'Продолжение VBA от поля 41: пик λ = {direct:.6f}, после спада λ = {direct_last:.6f}, спад {direct_drop:.2%}.')
    print(f'Штатное продолжение: пик λ = {stock:.6f}, после спада λ = {stock_last:.6f}, спад {stock_drop:.2%}.')
    print(f'Mx+Qx: 94 одинаковых поля, {mx["matrix_calls"]} сборок касательной и {mx["residual_calls"]} вычислений невязки.')


if __name__ == '__main__':
    main()
