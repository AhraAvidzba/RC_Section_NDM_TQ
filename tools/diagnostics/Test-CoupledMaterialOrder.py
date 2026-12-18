"""ДЛЯ ТЕСТОВ. Сверяет смену управляющей координаты по истории ASD, графикам Excel и балансу усилий."""

from hashlib import sha256
import json
from pathlib import Path
import re
from runpy import run_path
import struct
from tempfile import TemporaryDirectory

import numpy as np


BAND = run_path(str(Path(__file__).with_name('Test-CoupledBandCorrection.py')))
BASE = 'Pointed59RateTrace20261218/Cases/full-59-1'
PILOT = 'Pointed59RateLong20261218/full-59-1'
FAST_PILOT = 'Pointed59RateOrder20261218/Cases/peak-59-1'
GUARD = 'Pointed59RateGuard20261218/Cases/full-59-1'
FAST = 'ASDRateGuardSource20261218/Cases/peak-59-1'
FULL = 'PointedRateGuardLong20261218/full-59-1'
CONTROL = {
    'PointedRateGuardReg20261218/full-55-1': 'ASDBandSource20261218/Cases/full-55-1',
    'PointedRateGuardReg20261218/full-45-1': 'PointedBandControl20261218/full-45-1',
    'PointedRateGuardAll20261218/peak-63-1': 'PointedFastTransfer20261218/peak-63-1',
    'CircleRateGuardReg20261218/full-59-1': 'CircleBandControl20261218/full-59-1',
}


def fields(case):
    """Читает все степени свободы вместе с долей постоянной нагрузки и множителем."""
    data = (case / 'TestAcceptedBranch.bin').read_bytes()
    count, width = struct.unpack_from('<ii', data)
    assert width > 6 and len(data) == 8 + count * (width + 2) * 8
    return np.frombuffer(data, dtype='<f8', offset=8).reshape(count, width + 2)


def counters(case):
    """Сравнивает трудоёмкость по отказам и обычным поправкам независимо от загрузки компьютера."""
    log = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    steps = re.findall(r'Продолжение полного поля: принято (\d+), отклонено (\d+),', log)
    usual = re.findall(r'Обычная поправка: ([\d/]+)', log)
    assert len(steps) == len(usual) == 1
    return steps, usual


def check_trace(root):
    """Проверяет идентичность полей и указывает, где вмешивался первый пробный порядок."""
    base, pilot, guarded, short = [fields(root / key) for key in (BASE, PILOT, GUARD, FAST_PILOT)]
    assert len(base) == 53 and len(short) == 44
    assert guarded[:len(base)].tobytes() == base.tobytes()
    assert short.tobytes() == base[:len(short)].tobytes()
    assert pilot[:48].tobytes() == base[:48].tobytes()
    assert abs(pilot[48, 1] - base[48, 1]) > 8.
    rejected = []
    for key in (BASE, GUARD):
        events = (root / key / 'TestFieldTrials.tsv').read_text(encoding='ascii').splitlines()
        accepted = {int(t[2]) + 1: t for t in (line.split('\t') for line in events) if t[0] == 'accept'}
        assert [(int(accepted[k][7]), int(accepted[k][9])) for k in (40, 41, 42)] == [(2, 3), (2, 4), (2, 3)]
        assert int(accepted[49][7]) == 0
        rejected.append(int(accepted[53][17]))
        print('Состояния 39, 42, 44 и 53, с', [float(accepted[k][1]) for k in (39, 42, 44, 53)])
    assert rejected == [58, 25]


def check_reports(root):
    """Подтверждает режимы, усилия и оценку спада по опорному равновесию перед вершиной."""
    prior = json.loads((root / 'Checks/ReviewedASDBand20261218.json').read_bytes())
    reports = json.loads((root / 'Checks/Order/ReviewedASDRate20261218.json').read_bytes())
    assert len(reports) == 11
    for name, result in reports.items():
        BAND['verify_worksheet'](root, name, result)
    source = json.loads((root / 'ASDRateGuardSource20261218/docs/regression/CodeUpdate.json').read_bytes())
    assert source['Compiled'] and not source['ProductionChanged']
    modules = json.loads((root / 'Checks/Order/SourceSHA256.json').read_bytes())
    assert set(modules) == set(source['Modules'])
    code = (root / 'ASDRateGuardSource20261218/src/CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
    assert sha256(code.encode()).hexdigest() == modules['CCoupledFieldContinuation']
    for name in [FAST, FULL, *CONTROL]:
        assert reports[name]['source'] == source['WorkbookSHA256'].lower()
    for current, reference in CONTROL.items():
        first, second = prior[reference], reports[current]
        assert first['curve'] == second['curve'] and first['efforts'] == second['efforts']
        assert first['data']['criterion'] == second['data']['criterion']
        assert counters(root / current) == counters(root / reference)
    assert prior['PointedFastTransfer20261218/peak-59-1']['data']['status'] == 'TimeOut'
    assert prior['PointedIncomingTransferA20261218/full-59-1']['curve'] == reports[BASE]['curve']
    assert reports[GUARD]['curve'][:53] == reports[BASE]['curve']
    assert reports[FULL]['curve'][:53] == reports[BASE]['curve']
    common = min(len(reports[key]['curve']) for key in (GUARD, FULL))
    assert reports[FULL]['curve'][:common] == reports[GUARD]['curve'][:common]
    assert reports[GUARD]['data']['status'] == reports[FULL]['data']['status'] == 'TimeOut'
    assert len(reports[FULL]['curve']) == 68 and abs(reports[FULL]['end'] - 5.901870184851) < 1.e-9
    assert reports[FULL]['maximum'] == reports[FAST]['maximum']
    fast = reports[FAST]
    for name in [FAST_PILOT, 'ASDRateSource20261218/Cases/peak-59-1', FAST]:
        case = reports[name]
        assert case['data']['status'] == 'OK' and case['data']['seconds'] < 120.
        assert case['curve'] == reports[BASE]['curve'][:44] and case['efforts'] == fast['efforts']
        assert case['data']['criterion'] == fast['data']['criterion']
    drop = fast['data']['criterion']
    assert drop['reason'] == 'drop' and drop['support_point'] == 39
    assert fast['maximum'] == fast['curve'][39][1] and drop['peak_error'] > fast['maximum']
    assert abs(fast['curve'][38][1] - drop['support_factor']) < 1.e-10
    lower = drop['support_factor'] - drop['support_error']
    assert 0. < fast['maximum'] - lower <= .02 * fast['maximum']
    percent = 100. * (1. - (fast['end'] + drop['end_error']) / lower)
    assert abs(percent - drop['certified_drop_percent']) < 1.e-9 and percent > 5.
    return reports


def replay(root, reports):
    """Повторяет принятые состояния с материалом OpenSees и проверяет рост на одной станции."""
    checks = root / 'Checks'
    reference = root / 'Singles/PointedSection/full/Tplus'
    audit = run_path(str(checks / 'Replay-HollowMask21RecordedBranch20261218.py'))
    drive = run_path(str(checks / 'Test-ASDSpectralDerivative20261218.py'))['compression_drive']
    for key in (GUARD, PILOT):
        states = audit['audit'](root / key, reference, 59, 'PointedSection')
        for record, (_, factor) in zip(states, reports[key]['curve'], strict=True):
            assert abs(record['factor'] - factor) < 1.e-10
        assert abs(max(record['compression'] for record in states) - .77227394364719) < 1.e-10
        if key == GUARD:
            assert len(states) == 67 and max(r['gap_MPa'] for r in states) < 5.e-9
            assert abs(states[-1]['factor'] - 8.711272451231) < 1.e-9
        assert audit['assess_drop'](states)[0]['tail'] == 44
    _, section, _, dense, _, _, states = audit['PAIR']['VECTOR']['prepare'](root / GUARD, reference)
    for k, (_, _, *coords) in enumerate(states, 1):
        strain = section.b @ np.array(coords)
        dense.response(strain, accept=True)
        if k in (39, 40, 41, 48, 53):
            point = np.array([int(dense.raw_compression.argmax())])
            current = drive(dense, strain, point)[0]
            before = drive(dense, previous, point)[0]
            history = dense.raw_compression.max() / dense.limit
            # Половина остатка до ограничения, затем три и четыре деления шага пополам.
            advance = (1. - current) / 16.
            assert current - before >= advance
            assert bool(current + advance / 2. > history) == (k <= 41)
            print(k, 'текущая мера, прошлое поле, максимум', current, before, history)
        previous = strain


if __name__ == '__main__':
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as temp:
        evidence = Path(temp).resolve()
        for name in ('PostTargetRetry', 'MaterialEvent', 'IncomingLimit', 'BandCorrection', 'MaterialOrder'):
            BAND['EVENT']['load_evidence'](evidence, f'CoupledStandard{name}20261218.zip')
        check_trace(evidence)
        replay(evidence, check_reports(evidence))
