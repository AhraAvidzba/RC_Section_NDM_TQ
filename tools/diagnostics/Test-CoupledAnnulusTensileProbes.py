"""ДЛЯ ТЕСТОВ. Сверяет очередность растягивающих фаз и сохранённые равновесия."""

import json
from math import isclose
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
QY = run_path(str(HERE / 'Test-CoupledAnnulusQy.py'))
FIXTURES = QY['FIXTURES']
ARCHIVE = FIXTURES / 'CoupledAnnulusQyTensileProbes20261220.zip'
NATIVE_ARCHIVE = FIXTURES / 'CoupledASDNativeTensileTrust20261220.zip'
read_states = QY['read_states']


def read_probes(archive, label, index):
    lines = archive.read(f'{label}/TestProjectedProbe.tsv').decode('ascii').splitlines()
    return [tuple(map(float, line.split('\t'))) for line in lines if line.split('\t', 1)[0] == str(index)]


def verify_annulus(archive, baseline):
    """Проверяет входы, историю и физическую приёмку трёх холодных вариантов Qy."""
    expected = read_states(baseline.read('Cold/TestAcceptedBranch.bin'))
    proofs = json.loads(archive.read('OpenSeesReplay.json'))
    fields = {}
    for label, budget, count in (('Control', 133, 66), ('Capped', 240, 98), ('TrustOnly', 240, 99)):
        passport = json.loads(archive.read(f'{label}/NativeRun.json'))
        assert passport['ReadOnly'] and passport['SourceSHA256'] == QY['SOURCE_SHA']
        assert passport['WorksheetPath']['Mask'] == 32 and passport['WorksheetPath']['DropPercent'] is None
        assert passport['ProfileStockField'] and passport['SearchSeconds'] == budget
        assert passport['Strength'][51] == 'TimeOut'
        assert bool(passport.get('PreferHalfTensilePhase')) == (label != 'Control')
        assert bool(passport.get('KeepTensileTrustTrial')) == (label == 'TrustOnly')
        fields[label] = read_states(archive.read(f'{label}/TestAcceptedBranch.bin'))
        assert len(fields[label]) == count
        for i, (row, proof) in enumerate(zip(fields[label], proofs[label], strict=True), 1):
            assert i == proof['index'] and proof['factor'] == row[1]
            assert 0. <= proof['ratio'] <= 1. and max(proof['material'].values()) < .3

    assert fields['Control'] == expected[:66]
    assert fields['Capped'][:45] == expected[:45] and fields['Capped'][45] != expected[45]
    assert fields['TrustOnly'][:len(expected)] == expected
    assert max(row[1] for row in fields['TrustOnly']) == max(row[1] for row in expected)
    for index in (48, 59):
        first, second = read_probes(archive, 'Control', index)
        quick, accepted = read_probes(archive, 'TrustOnly', index)
        assert first[:5] == quick[:5] and first[8:11] == (150., 0., 0.)
        assert quick[8:11] == (24., 0., 0.)
        assert second[:11] == accepted[:11] and accepted[10] == -1.
        assert isclose(accepted[3] * 2., quick[3], rel_tol=1.e-14)

    lines = archive.read('TrustOnly/TestFieldCorrection.tsv').decode('ascii').splitlines()
    for index in (97, 98):
        local = [tuple(map(float, line.split('\t'))) for line in lines if line.startswith(f'{index}\t')]
        assert len(local) >= 5 and all(probe[2] > local[-1][2] and probe[6] == 0. for probe in local[:-1])
        incoming = proofs['TrustOnly'][index-1]['movement']
        assert isclose(local[-1][2] * 32., incoming * .001, rel_tol=1.e-8)
        assert local[-1][6] == -1. and local[-1][10] == 0.
    print('Qy. 97 общих полей побайтно совпали, OpenSees подтвердил 99 равновесий. '
          'Две широкие пробы сокращены со 150 до 24 вычислений каждая.')


def verify_control(archive, label, reference, mask, prefix):
    """Сверяет ранее подтверждённый предел, шесть усилий и все принятые поля."""
    current = json.loads(archive.read(f'{label}/NativeRun.json'))
    control = json.loads(reference.read(prefix + '/NativeRun.json'))
    assert current['KeepTensileTrustTrial'] and current['WorksheetPath']['Mask'] == mask
    assert current['SourceSHA256'] == control['SourceSHA256']
    assert current['Strength'][51] == control['Strength'][51] == 'OK'
    assert current['Strength'][37:44] == control['Strength'][37:44]
    assert current['Strength'][50] == control['Strength'][50]
    assert archive.read(f'{label}/TestAcceptedBranch.bin') == reference.read(prefix + '/TestAcceptedBranch.bin')


def verify_native_annulus(archive, experiment):
    """Сверяет сокращённые пробы рабочего решателя на той же холодной истории."""
    passport = json.loads(archive.read('Annulus/NativeRun.json'))
    assert passport['ReadOnly'] and passport['SourceSHA256'] == QY['SOURCE_SHA']
    assert passport['TraceTensilePhase'] and not passport['PreferHalfTensilePhase'] and not passport['KeepTensileTrustTrial']
    assert passport['WorksheetPath']['Mask'] == 32 and passport['SearchSeconds'] == 240
    assert passport['Strength'][51] == 'TimeOut'
    assert all(value is None for value in [*passport['Strength'][37:44], passport['Strength'][50]])
    fields = read_states(archive.read('Annulus/TestAcceptedBranch.bin'))
    reference = read_states(experiment.read('TrustOnly/TestAcceptedBranch.bin'))
    assert 97 <= len(fields) <= len(reference) and fields == reference[:len(fields)]
    for index in (48, 59):
        native = read_probes(archive, 'Annulus', index)
        tested = read_probes(experiment, 'TrustOnly', index)
        assert [row[:11] for row in native] == [row[:11] for row in tested]
    print(f'Рабочий ASD повторил {len(fields)} полей кольца и обе последовательности растягивающих проб.')


def verify_native_hollow(archive, experiment):
    """Сверяет ранее подтверждённое материальное окончание на полом прямоугольнике."""
    base = 'Hollow34StepEconomy20261219/FrozenFirst/HollowColdWidthMemoryRepeat20261220/Cases/full-34-1'
    native = json.loads(archive.read('Hollow/NativeRun.json'))
    baseline = json.loads(experiment.read(f'{base}/NativeRun.json'))
    assert native['ReadOnly'] and native['CurrentSolverSources'] and native['SearchSeconds'] == 240
    assert native['WorksheetPath']['Mask'] == 34 and native['WorksheetPath']['DropPercent'] is None
    assert native['WorksheetPath']['Loads'] == [-100., -8., 3., 1., 12., -9.]
    assert native['Strength'][29] == native['Strength'][51] == baseline['Strength'][51] == 'OK'
    assert native['Strength'][37:44] == baseline['Strength'][37:44]
    assert native['Strength'][50] == baseline['Strength'][50]
    assert archive.read('Hollow/TestAcceptedBranch.bin') == experiment.read(f'{base}/TestAcceptedBranch.bin')
    print('Рабочий ASD повторил предел по хомуту и все 89 полей полого прямоугольника.')


if __name__ == '__main__':
    with ZipFile(ARCHIVE) as archive, ZipFile(QY['COLD_LATE_MATERIAL_ARCHIVE']) as baseline:
        verify_annulus(archive, baseline)
        with ZipFile(QY['NATIVE_WINDOW_SEED_ARCHIVE']) as all6:
            verify_control(archive, 'All6', all6, 63, 'All6')
        with ZipFile(FIXTURES / 'CoupledStandardRecentWidthRegression20261220.zip') as circle:
            verify_control(archive, 'Circle', circle, 49, 'Runs/CircleStock')
        with ZipFile(NATIVE_ARCHIVE) as native:
            verify_native_annulus(native, archive)
            with ZipFile(FIXTURES / 'CoupledStandardHollowRecentWidth20261220.zip') as hollow:
                verify_native_hollow(native, hollow)
    print('Контроль All6 на кольце и N+Qx+Qy на сплошном круге воспроизвёл прежние пределы.')
