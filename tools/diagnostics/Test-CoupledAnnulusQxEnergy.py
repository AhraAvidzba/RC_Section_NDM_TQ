"""ДЛЯ ТЕСТОВ. Сверяет продолжение Qx с фазой по диссипации огибающих."""

import argparse
import csv
from io import StringIO
import json
import math
from pathlib import Path
from runpy import run_path
import tempfile
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
COMMON = run_path(str(HERE / 'Test-CoupledAnnulusQxRegrowth.py'))
FIXTURES = COMMON['FIXTURES']
BASE = ('Concrete16', 'ConcreteWide', 'ContinueFrom168', 'ContinueFrom267', 'ContinueFrom397')
ENERGY = ('Energy492', 'Energy612', 'Energy687')


def verify_vba_window(archive, reference):
    """Сверяет энергофазу VBA и независимого расчёта на совпавшей опоре."""
    for folder, count in (('NativeStock', 692), ('NativeEnvelope', 693)):
        run = json.loads(archive.read(f'{folder}/NativeRun.json'))
        assert run['FollowRecordedWorksheet'] and run['ReadOnly']
        assert run.get('ConditionedEnvelopeWindow', False) == (folder == 'NativeEnvelope')
        raw = archive.read(f'{folder}/TestFollowedWorksheetBranch.bin')
        assert len(COMMON['READ'](raw)) == count and raw[8:len(reference)] == reference[8:]
        summary, = csv.DictReader(StringIO(archive.read(f'{folder}/TestFollowedWorksheetSummary.tsv').decode('cp1251')),
                                  delimiter='\t')
        assert int(summary['fields']) == count and summary['confirmed'] == '0' and summary['status'] == '11'
    attempts = list(csv.reader(StringIO(archive.read('NativeEnvelope/TestConditionedEnvelopeWindow.csv').decode('cp1251'))))
    assert len(attempts) == 3 and all(int(row[0]) == 687 and int(row[4]) > 0 and int(row[5]) == 0 for row in attempts)
    sample = json.loads(archive.read('External/Energy687.json'))['accepted'][0]
    comparable = attempts[-1]
    assert math.isclose(1000. * float(comparable[3]), sample['step'], rel_tol=1.e-9)
    assert math.isclose(float(comparable[1]), sample['envelope_phase']['alignment'], abs_tol=1.e-8)
    assert math.isclose(float(comparable[2]), sample['envelope_phase']['envelope_share'], abs_tol=1.e-8)


def verify(archive, reference):
    """Проверяет последовательность опор, равновесия и распределение деформаций на ветви."""
    raw = archive.read('External/Energy756.bin')
    fields = COMMON['READ'](raw)
    original = reference.read('External/ContinueFrom397.bin')
    assert len(fields) == 756 and raw[8:len(original)] == original[8:]
    native = COMMON['verify_native'](archive, raw, 687)
    verify_vba_window(archive, archive.read('Native687/TestReplayInput.bin'))
    phase_errors = COMMON['verify_phase_audit'](archive, 'Native687', native)
    anchor = 492
    for name, count in zip(ENERGY, (120, 75, 69), strict=True):
        trial = json.loads(archive.read(f'External/{name}.json'))
        assert trial['start_history'] == anchor and trial['envelope_phase']['mode'] == 'conditioned'
        assert trial['start_lambda'] == fields[anchor - 1, 1]
        assert trial['envelope_phase']['attempts'] >= trial['envelope_phase']['accepted'] > 0
        assert trial['status'] == 'time_limit' and len(trial['accepted']) == count
        for state, field in zip(trial['accepted'], fields[anchor:anchor + count], strict=True):
            assert state['lam'] == field[1] and 0. <= state['use'] <= 1.
            assert max(state['weak'], state['force_error']) <= state['tolerance']
        anchor += count
    for name, start, count in (('Geometry492', 492, 37), ('Joint492', 492, 17),
                               ('Nonlinear492', 492, 22), ('Joint52', 52, 55)):
        control = json.loads(archive.read(f'External/{name}.json'))
        assert control['start_history'] == start and control['start_lambda'] == fields[start - 1, 1]
        assert control['status'] == 'small_step_without_local_equilibrium' and len(control['accepted']) == count
        assert all(max(state['weak'], state['force_error']) <= state['tolerance']
                   and 0. <= state['use'] <= 1. for state in control['accepted'])
    bottom = int(fields[492:, 1].argmin()) + 492
    peak = float(fields[:, 1].max())
    assert bottom + 1 == 619 and math.isclose(fields[bottom, 1], 133.125784228373, rel_tol=1.e-12)
    peak_lower = native[326, 1] - min(value for (index, _, _), value in phase_errors.items() if index == 327)
    tail_upper = min(native[index - 1, 1] + value for (index, _, _), value in phase_errors.items() if index > 492)
    assert tail_upper > .95 * peak_lower
    return peak, float(fields[bottom, 1])


def replay(archive, reference):
    """Пересобирает все поля с исходными операторами и проверяет точную запись для VBA."""
    runner = run_path(str(HERE / 'Prepare-CoupledAnnulusExternalReplay.py'))
    with tempfile.TemporaryDirectory() as working, ZipFile(FIXTURES / 'CoupledAnnulusMaskBatchA20261220.zip') as source:
        work = Path(working)
        for name in ('NativeRun.json', 'TestAcceptedBranch.bin'):
            (work / name).write_bytes(source.read(f'full-16-1/{name}'))
        evidence = work / 'External.zip'
        with ZipFile(evidence, 'w') as combined:
            for package, names in ((reference, BASE), (archive, ENERGY)):
                for name in names:
                    for extension in ('.json', '.npy'):
                        member = f'External/{name}{extension}'
                        combined.writestr(member, package.read(member))
        output = work / 'Rechecked.bin'
        runner['prepare'](work, evidence, 'External/Energy687', output, masked=True,
                          resume_members=tuple(f'External/{name}' for name in (*BASE, *ENERGY[:-1])))
        expected = archive.read('External/Energy756.bin')
        assert output.read_bytes() == expected


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive', type=Path, nargs='?', default=FIXTURES / 'CoupledAnnulusQxEnvelopeAudit20261221.zip')
    parser.add_argument('--replay', action='store_true', help='Вновь проверить равновесие и материалы в OpenSees.')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для сверки необходимы включённые проверки assert.')
    with ZipFile(args.archive) as archive, ZipFile(FIXTURES / 'CoupledAnnulusQxRegrowth20261220.zip') as reference:
        peak, bottom = verify(archive, reference)
        if args.replay:
            replay(archive, reference)
    print(f'Проверена история из 756 полей, максимум {peak:.6f}, минимум после продолжения {bottom:.6f}.')


if __name__ == '__main__':
    main()
