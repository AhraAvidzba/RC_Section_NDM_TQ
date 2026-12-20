"""ДЛЯ ТЕСТОВ. Сверяет секущие пробы и ранний вход в фазовое окно кольца."""

from csv import DictReader
from hashlib import sha256
import json
from math import isclose
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile


QY = run_path(str(Path(__file__).with_name('Test-CoupledAnnulusQy.py')))
FIXTURES = QY['FIXTURES']
ARCHIVE = FIXTURES / 'CoupledAnnulusQyContractedWindow20261220.zip'
read_states = QY['read_states']


def verify_branches(archive, reference, warm):
    """Проверяет неизменную опору, отдельный статус и независимый пересчёт каждой ветви."""
    proof_file = 'WarmOpenSees.json' if warm else 'ColdOpenSees.json'
    field_file = 'TestFollowedWorksheetBranch.bin' if warm else 'TestAcceptedBranch.bin'
    replay = json.loads(archive.read(proof_file))
    branches = {}
    for label, proof in replay.items():
        passport = json.loads(archive.read(f'{label}/NativeRun.json'))
        assert passport['ReadOnly'] and passport['SourceSHA256'] == QY['SOURCE_SHA']
        assert passport['WorksheetPath']['Mask'] == 32 and passport['WorksheetPath']['DropPercent'] is None
        assert passport['SearchSeconds'] == (85 if warm else 240)
        branches[label] = fields = read_states(archive.read(f'{label}/{field_file}'))
        common = min(len(fields), len(reference))
        assert fields[:common] == reference[:common]
        assert max(row[1] for row in fields) == max(row[1] for row in reference)
        if warm:
            assert len(fields) > len(reference)
            seed = archive.read(f'{label}/TestReplayInput.bin')
            assert read_states(seed) == reference and passport['ReplayInputSHA256'] == sha256(seed).hexdigest().upper()
            summary, = DictReader(archive.read(f'{label}/TestFollowedWorksheetSummary.tsv').decode('cp1251').splitlines(), delimiter='\t')
            assert int(summary['fields']) == len(fields) and summary['confirmed'] == '0'
            assert isclose(float(summary['last']), fields[-1][1], rel_tol=1.e-12)
        else:
            assert passport['Strength'][51] == 'TimeOut'
            assert all(value is None for value in [*passport['Strength'][37:44], passport['Strength'][50]])
        for index, (field, row) in enumerate(zip(fields, proof, strict=True), 1):
            assert row['index'] == index and row['factor'] == field[1]
            assert 0. <= row['ratio'] <= 1. and max(row['material'].values()) < .3
    return branches, replay


def verify_windows(archive, label, fields):
    """Проверяет принятые и отклонённые ширины, включая повторные пробы одного поля."""
    lines = archive.read(f'{label}/TestRecordedWindowReserve.tsv').decode('ascii').splitlines()
    trials = [tuple(map(float, line.split('\t'))) for line in lines]
    assert trials[0][0] == 97 and trials[0][3] == 1 and trials[0][4] == 8
    for index, factor, width, accepted, calls, found, movement in trials:
        assert isclose(factor, fields[int(index)-1][1], rel_tol=1.e-12)
        assert width > 0. and 0. < calls <= 13.
        if accepted:
            assert width * (1.-1.e-9) <= movement <= 2. * width * (1.+1.e-9)
            assert isclose(found, fields[int(index)][1], rel_tol=1.e-12)
    return trials


def verify_archive(archive, anchor):
    """Сопоставляет физическую длину принятой траектории, а также расход времени на плато."""
    warm, warm_proof = verify_branches(archive, anchor, warm=True)
    cold, cold_proof = verify_branches(archive, anchor, warm=False)
    assert set(warm) == {'Control', 'Secant', 'WarmWindow', 'WarmSubdivision'}
    assert set(cold) == {'ColdWindow', 'ColdSubdivision'}
    change = {name: sum(row['movement'] for row in proof[len(anchor):])
              for name, proof in (warm_proof | cold_proof).items()}
    bound = warm_proof['Control'][len(anchor)-1]['movement'] / 31.
    assert 0. < change['Control'] <= bound * (1.+1.e-8)
    assert change['Secant'] < 1.1 * bound
    for name in ('WarmWindow', 'WarmSubdivision', 'ColdWindow'):
        fields = (warm | cold)[name]
        assert change[name] > 4. * bound
        trials = verify_windows(archive, name, fields)
        if 'Subdivision' in name:
            assert trials[1][0] == trials[2][0] == 98
            assert trials[1][3] == 0. and trials[2][3] == 1.
            assert isclose(trials[1][2], 2. * trials[2][2], rel_tol=1.e-14)
    assert cold['ColdWindow'] == warm['WarmWindow'][:len(cold['ColdWindow'])]
    assert len(cold['ColdSubdivision']) == len(anchor) - 1
    assert 'ColdSubdivision/TestRecordedWindowReserve.tsv' not in archive.namelist()
    print(f'Раннее окно. Холодная ветвь из {len(cold["ColdWindow"])} полей совпала с началом продолжения от опоры. '
          'Холодный повтор с уменьшением окна исчерпал время до входа в окно.')


def verify_isolated_qy(archive):
    """Сверяет отдельный контроль с нулевыми постоянными усилиями и без эксцентриситета."""
    proof = json.loads(archive.read('Isolated/InputToResults.json'))
    assert proof['geometryFixture'] == 'Annulus' and proof['source'] == QY['SOURCE_SHA']
    assert proof['loads'] == proof['loadsAtPoint'] == [0., 0., 0., 0., 0., -9.]
    assert proof['offset'] == [0., 0.] and proof['mask'] == 32 and proof['actualForcePointCount'] == 100
    assert proof['compressionLimit'] == .0035 and proof['steelLimits'] == [.025] * 4
    row = proof['strength'][2]
    assert proof['directStatus'] == row[29] == 'OK' and row[51] == 'TimeOut'
    assert proof['full'] and proof['searchSeconds'] == 240 and proof['dropPercent'] is None
    assert all(value in (None, '') for value in [*row[37:44], row[50]])
    assert 'нисходящей ветви' in row[34] and '193.378264' in row[34]


if __name__ == '__main__':
    with ZipFile(ARCHIVE) as archive, ZipFile(QY['COLD_LATE_MATERIAL_ARCHIVE']) as original:
        verify_archive(archive, read_states(original.read('Cold/TestAcceptedBranch.bin')))
        verify_isolated_qy(archive)
