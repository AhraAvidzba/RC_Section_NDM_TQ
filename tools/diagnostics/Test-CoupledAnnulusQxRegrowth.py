"""ДЛЯ ТЕСТОВ. Сверяет два подъёма нагрузки на одной принятой истории Qx."""

import argparse
import csv
from hashlib import sha256
from io import StringIO
import json
import math
from pathlib import Path
from runpy import run_path
import tempfile
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
FIXTURES = HERE.parents[1] / 'tests' / 'fixtures'
READ = run_path(str(HERE / 'Test-CoupledAnnulusWindowReactions.py'))['decode_fields']


def verify_native(archive, reference, count, folder=None):
    """Сверяет точный префикс полей с журналом проверок штатного VBA."""
    folder = folder or f'Native{count}'
    raw = archive.read(f'{folder}/TestReplayInput.bin')
    fields = READ(raw)
    assert len(fields) == count and raw[8:] == reference[8:len(raw)]
    passport = json.loads(archive.read(f'{folder}/NativeRun.json'))
    assert passport['ReadOnly'] and passport['WorksheetPath']['Mask'] == 16
    assert sha256(raw).hexdigest().upper() == passport['ReplayInputSHA256']
    table = archive.read(f'{folder}/TestRecordedWorksheetFields.tsv').decode('cp1251')
    rows = list(csv.DictReader(StringIO(table), delimiter='\t'))
    assert len(rows) == count
    for sequence, (field, row) in enumerate(zip(fields, rows, strict=True), 1):
        assert int(row['index']) == sequence
        assert math.isclose(float(field[1]), float(row['factor']), rel_tol=1.e-13)
        assert 0. <= float(row['equilibrium']) <= 1. and 0. <= float(row['material']) <= 1.
    return fields


def verify(archive):
    """Сверяет максимум после повторного роста и отличает его от подтверждённого предела."""
    report = json.loads(archive.read('Verified.json'))
    raw = archive.read('External/ContinueFrom397.bin')
    original = READ(raw)
    first_peak = max(row[1] for row in original[:52] if row[0] == 1.)
    second_peak_index = int(original[:, 1].argmax())
    second_peak = float(original[second_peak_index, 1])
    minimum_index = int(original[52:second_peak_index, 1].argmin()) + 52
    minimum = float(original[minimum_index, 1])
    assert len(original) == report['count'] == 492
    assert first_peak == report['first_peak'] and second_peak == report['second_peak']
    assert second_peak_index + 1 == report['second_peak_index'] and minimum_index + 1 == report['intervening_minimum_index']
    assert minimum == report['intervening_minimum'] < first_peak < second_peak
    assert original[-1, 1] == report['final_factor'] < .95 * second_peak
    for count in (267, 397, 492):
        verify_native(archive, raw, count)
    summary, = csv.DictReader(StringIO(archive.read('Native492/TestFollowedWorksheetSummary.tsv').decode('cp1251')),
                              delimiter='\t')
    assert int(summary['fields']) == report['native']['Native492']['replayed']
    assert math.isclose(float(summary['peak']), second_peak, rel_tol=1.e-13)
    assert summary['confirmed'] == '0' and summary['verified_lambda'] == ''
    return report


def replay(archive):
    """Пересобирает все внешние поля на исходных операторах и той же материальной истории."""
    verifier = run_path(str(HERE / 'Prepare-CoupledAnnulusExternalReplay.py'))
    with tempfile.TemporaryDirectory() as working, ZipFile(FIXTURES / 'CoupledAnnulusMaskBatchA20261220.zip') as source:
        work = Path(working)
        for name in ('NativeRun.json', 'TestAcceptedBranch.bin'):
            (work / name).write_bytes(source.read(f'full-16-1/{name}'))
        output = work / 'Rechecked.bin'
        verifier['prepare'](work, archive.filename, 'External/ContinueFrom397', output, masked=True,
                            resume_members=('External/Concrete16', 'External/ConcreteWide',
                                            'External/ContinueFrom168', 'External/ContinueFrom267'))
        assert output.read_bytes() == archive.read('External/ContinueFrom397.bin')


def verify_phase_audit(archive, folder, fields):
    """Сверяет фазовые оценки с теми же принятыми полями и паспортом запуска."""
    manifest = json.loads(archive.read(f'{folder}/NativeRun.json'))
    table = archive.read(f'{folder}/TestRecordedDropPhases.tsv').decode('cp1251')
    phases = list(csv.DictReader(StringIO(table), delimiter='\t'))
    keys = {(int(row['index']), row['phase'], int(row['span'])) for row in phases}
    expected = {(index, phase, span) for index in manifest['MeasureRecordedDropPhasesAt']
                for phase in ('prior', 'incoming') for span in (1, 4, 8) if index - 1 > span}
    assert len(keys) == len(phases) and keys == expected
    for row in phases:
        index = int(row['index'])
        estimate, floor = float(row['uncertainty']), float(row['absolute_floor'])
        assert math.isclose(fields[index - 1, 1], float(row['factor']), rel_tol=1.e-13)
        assert math.isfinite(estimate) and 0. < floor <= estimate and float(row['spacing']) > 0.
    return {(int(row['index']), row['phase'], int(row['span'])): float(row['uncertainty']) for row in phases}


def verify_automatic(archive, reference):
    """Сверяет автоматический проход впадины, второй максимум и оценки спада на двух историях."""
    raw = archive.read('Native535/TestReplayInput.bin')
    fields = verify_native(archive, raw, 535)
    original = reference.read('Native492/TestFollowedWorksheetBranch.bin')
    recorded = verify_native(archive, original, 500)
    prefix_size = 8 + 52 * fields.shape[1] * 8
    assert raw[8:prefix_size] == original[8:prefix_size]
    for name, anchor, count in (('Automatic52', 52, 265), ('AutomaticFrom317', 317, 218)):
        trial = json.loads(archive.read(f'External/{name}.json'))
        assert trial['start_history'] == anchor and len(trial['accepted']) == count
        assert trial['overlap_reopened_windows'] and trial['recenter_reopened_seed']
        assert trial['window_reopening']['probes'] >= trial['window_reopening']['accepted'] > 0
        assert trial['start_lambda'] == fields[anchor - 1, 1]
        assert all(state['lam'] == field[1] and 0. <= state['use'] <= 1.
                   for state, field in zip(trial['accepted'], fields[anchor:anchor + count], strict=True))
    peak = int(fields[:, 1].argmax())
    assert peak + 1 == 280 and fields[peak, 1] > 152.7
    assert fields[52:peak, 1].min() < 57. and fields[peak + 1:, 1].min() > .95 * fields[peak, 1]
    tighter = json.loads(archive.read('External/Automatic52Tighter.json'))
    assert tighter['start_history'] == 52 and tighter['preferred_residual'] == .8
    assert tighter['status'] == 'small_step_without_local_equilibrium'
    assert len(tighter['accepted']) == 2 and max(state['lam'] for state in tighter['accepted']) < 73.
    phases = verify_phase_audit(archive, 'Native535', fields)
    late = verify_phase_audit(archive, 'Native500', recorded)
    assert phases[(280, 'incoming', 8)] < phases[(280, 'prior', 1)]
    top, tail = recorded[325, 1], recorded[491, 1]
    peak_error = min(value for (index, _, _), value in late.items() if index == 326)
    tail_error = min(value for (index, _, _), value in late.items() if index == 492)
    assert tail < .95 * top < tail + tail_error
    assert tail + tail_error > .95 * (top - peak_error)
    return float(fields[peak, 1]), peak_error, tail_error


def replay_automatic(archive):
    """Пересобирает оба внешних участка и проверяет их точную запись для VBA."""
    verifier = run_path(str(HERE / 'Prepare-CoupledAnnulusExternalReplay.py'))
    with tempfile.TemporaryDirectory() as working, ZipFile(FIXTURES / 'CoupledAnnulusMaskBatchA20261220.zip') as source:
        work = Path(working)
        for name in ('NativeRun.json', 'TestAcceptedBranch.bin'):
            (work / name).write_bytes(source.read(f'full-16-1/{name}'))
        output = work / 'Rechecked.bin'
        verifier['prepare'](work, archive.filename, 'External/AutomaticFrom317', output,
                            masked=True, resume_members=('External/Automatic52',))
        assert output.read_bytes() == archive.read('Native535/TestReplayInput.bin')
        output = work / 'RecheckedTighter.bin'
        verifier['prepare'](work, archive.filename, 'External/Automatic52Tighter', output, masked=True)
        assert len(READ(output.read_bytes())) == 54


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive', type=Path, nargs='?', default=FIXTURES / 'CoupledAnnulusQxRegrowth20261220.zip')
    parser.add_argument('--replay', action='store_true', help='Повторно проверить равновесия и материалы в OpenSees.')
    parser.add_argument('--automatic', type=Path, help='Дополнительно сверить автоматическое продолжение и фазовые оценки.')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для сверки необходимы включённые проверки assert.')
    with ZipFile(args.archive) as archive:
        report = verify(archive)
        if args.replay:
            replay(archive)
        if args.automatic:
            with ZipFile(args.automatic) as automatic:
                maximum, peak_error, tail_error = verify_automatic(automatic, archive)
                if args.replay:
                    replay_automatic(automatic)
            print(f'Автоматическая история: 535 полей, максимум {maximum:.6f}. '
                  f'Минимальные оценки на опорах спада: {peak_error:.4f} и {tail_error:.4f}.')
    print(f"Проверено полей: {report['count']}. Множители: {report['first_peak']:.6f}, "
          f"{report['intervening_minimum']:.6f}, {report['second_peak']:.6f}.")


if __name__ == '__main__':
    main()
