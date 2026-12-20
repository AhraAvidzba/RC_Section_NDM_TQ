"""ДЛЯ ТЕСТОВ. Сверяет два точных кэша и холодные оконные поправки на кольце."""

import csv
import json
import math
from pathlib import Path
import re
from runpy import run_path
from zipfile import ZipFile

import numpy as np


BASE = run_path(str(Path(__file__).with_name('Test-CoupledAnnulusMask60ColdPrefix.py')))
ARCHIVE = BASE['FIXTURES'] / 'CoupledAnnulusMask60DefectWarmStart20261221.zip'
READ = BASE['QX']['READ']
VERIFY_STRENGTH = run_path(str(Path(__file__).with_name('Test-CoupledAnnulusMaskedMatrix.py')))['verify_strength_snapshot']


def profile(archive, name):
    last = archive.read(f'{name}/TestStockCounters.tsv').decode('ascii').splitlines()[-1]
    index, summary = last.split('\t', 1)
    assert int(index) == 54
    return {key: float(value) for key, value in re.findall(r'(\w+)=(\d+(?:\.\d+)?)', summary)}


def verify_caches(archive):
    """Кэши работают с одной принятой историей и сохраняют результат по спаду."""
    reference = archive.read('WarmControl/TestFollowedWorksheetBranch.bin')
    control, uniform, larger = [profile(archive, case) for case in ('WarmControl', 'WarmUniform', 'WarmCache192')]
    for folder in ('WarmControl', 'WarmUniform', 'WarmCache192'):
        assert archive.read(f'{folder}/TestFollowedWorksheetBranch.bin') == reference
        summary = BASE['read_summary'](archive, folder)
        assert summary['fields'] == '54' and summary['confirmed'] == summary['by_drop'] == '1'
    for counter in ('matrix_calls', 'residual_calls', 'force_tangent_hits', 'assembly_matrix_calls'):
        assert control[counter] == uniform[counter] == larger[counter]
    assert uniform['concrete_matrix_calls'] > 0
    assert uniform['concrete_matrix_hits'] == uniform['concrete_matrix_stores'] == 0
    saved = control['assembly_residual_calls'] - larger['assembly_residual_calls']
    assert saved == 101
    return saved


def field_seconds(archive, folder, index):
    table = archive.read(f'{folder}/TestFieldSteps.tsv').decode('ascii').splitlines()
    row = next(fields for fields in csv.reader(table, delimiter='\t') if fields[1] == str(index))
    return float(row[-1])


def verify_warm_defect(archive):
    """Сверяет сокращение невязки на той же опоре и отделяет новую траекторию от исходной."""
    reference = READ(archive.read('ColdControl/TestAcceptedBranch.bin'))
    trial = READ(archive.read('ColdWarmDefect/TestAcceptedBranch.bin'))
    assert len(reference) == 41 and len(trial) == 43
    np.testing.assert_array_equal(reference[:36], trial[:36])
    assert not np.array_equal(reference[36], trial[36])
    rows = archive.read('ColdWarmDefect/TestWindowDefectWarmStart.csv').decode('ascii').splitlines()
    before, after, chosen, evaluations = next(csv.reader(rows))
    assert chosen == '1' and evaluations == '14'
    assert math.isclose(float(before), 116.239162409979) and math.isclose(float(after), 4.18081022787925)
    report = archive.read('ColdWarmDefect/RC_Section_NDM_execution_report.txt').decode('utf-16')
    assert 'Итоговый статус: TimeOut' in report
    return field_seconds(archive, 'ColdControl', 41), field_seconds(archive, 'ColdWarmDefect', 41)


def verify_joined(archive):
    separate = READ(archive.read('ColdWarmDefect/TestAcceptedBranch.bin'))
    joint = READ(archive.read('ColdJoined/TestAcceptedBranch.bin'))
    assert len(separate) == len(joint) == 43
    np.testing.assert_array_equal(separate[:41], joint[:41])
    assert not np.array_equal(separate[41], joint[41])
    assert np.max(joint[:, 1]) == np.max(separate[:, 1])
    report = archive.read('ColdJoined/RC_Section_NDM_execution_report.txt').decode('utf-16')
    assert 'Итоговый статус: TimeOut' in report
    native = archive.read('WarmJoinedDrop/TestReplayInput.bin')
    assert native == archive.read('WarmJoinedDrop/TestFollowedWorksheetBranch.bin')
    branch = READ(native)
    np.testing.assert_array_equal(branch[:len(joint)], joint)
    assert len(branch) == 308 and np.max(branch[:, 1]) == np.max(joint[:, 1])
    independent = json.loads(archive.read('IndependentJoined/Continuation.json'))
    assert independent['start_history'] == len(joint)
    np.testing.assert_array_equal(branch[len(joint):, 1], [step['lam'] for step in independent['accepted']])
    peak, last = float(np.max(branch[:, 1])), float(branch[-1, 1])
    assert BASE['confirmed_drop'](BASE['read_summary'](archive, 'WarmJoinedDrop'), peak, last) > .20


def verify_mask28(archive):
    """Сверяет обычный холодный повтор My+T+Qx и порог подтверждённого спада."""
    original = READ(archive.read('Mask28Control/TestAcceptedBranch.bin'))
    current = READ(archive.read('Mask28Cold/TestAcceptedBranch.bin'))
    assert len(original) == 44 and len(current) == 45
    np.testing.assert_array_equal(original, current[:44])
    control = BASE['counters'](archive.read('Mask28Control/TestStockCounters.tsv'))
    actual = BASE['counters'](archive.read('Mask28Cold/TestStockCounters.tsv'))
    assert all(actual[index] == row for index, row in control.items())
    run = json.loads(archive.read('Mask28Cold/NativeRun.json'))
    assert run['WorksheetPath']['Mask'] == 28 and run['SearchSeconds'] == 120
    VERIFY_STRENGTH(archive.read('Mask28Cold/TestNativeStrength.bin'), run['Strength'])
    report = archive.read('Mask28Cold/RC_Section_NDM_execution_report.txt').decode('utf-16')
    assert 'Итоговый статус: OK' in report and 'Итоговый комментарий: Первый пик; подтверждён спад 5%.' in report
    elapsed = float(re.search(r'Поиск подтверждён за ([\d.]+) с', report).group(1))
    peak, last = float(current[:, 1].max()), float(current[-1, 1])
    errors = re.search(r'Неопределённости равновесий ([\d.]+) и ([\d.]+)\.', report)
    peak_error, last_error = map(float, errors.groups())
    assert elapsed <= 120. and last + last_error <= .95 * (peak - peak_error)
    return peak, last, elapsed


if __name__ == '__main__':
    if not __debug__:
        raise RuntimeError('Для сверки необходимы включённые проверки assert.')
    with ZipFile(ARCHIVE) as archive:
        saved = verify_caches(archive)
        control, improved = verify_warm_defect(archive)
        verify_joined(archive)
        peak28, last28, seconds28 = verify_mask28(archive)
    print(f'Кэш силовых невязок пропустил {saved:.0f} штатных сборок, 54 общих поля совпадают.')
    print(f'Новая холодная траектория: 43 равновесия, поле 41 принято за {improved:.2f} с против {control:.2f} с в контроле.')
    print(f'My+T+Qx: подтверждён спад от λ = {peak28:.6f} до {last28:.6f} за {seconds28:.2f} с.')
