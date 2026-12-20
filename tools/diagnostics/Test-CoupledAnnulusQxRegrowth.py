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


def verify_native(archive, reference, count):
    """Сверяет точный префикс полей с журналом проверок штатного VBA."""
    folder = f'Native{count}'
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


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive', type=Path, nargs='?', default=FIXTURES / 'CoupledAnnulusQxRegrowth20261220.zip')
    parser.add_argument('--replay', action='store_true', help='Повторно проверить равновесия и материалы в OpenSees.')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для сверки необходимы включённые проверки assert.')
    with ZipFile(args.archive) as archive:
        report = verify(archive)
        if args.replay:
            replay(archive)
    print(f"Проверено полей: {report['count']}. Множители: {report['first_peak']:.6f}, "
          f"{report['intervening_minimum']:.6f}, {report['second_peak']:.6f}.")


if __name__ == '__main__':
    main()
