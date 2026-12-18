"""ДЛЯ ТЕСТОВ. Сверяет два режима ASD и поправку равновесия в предельной полосе бетона."""

from io import BytesIO
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


EVENT = run_path(str(Path(__file__).with_name('Test-CoupledMaterialEvent.py')))
SOURCE = 'ASDBandSource20261218/Cases/'
PILOT = 'PointedMaterialBandCorrection20261218/Cases/full-55-1'
FIRST = 'PointedIncomingTransferB20261218/full-55-1'


def verify_worksheet(root, key, report):
    """Сверяет график Excel, статус, шесть знаков усилий и незаполненные пределы при истечении времени."""
    folder = root / key
    raw = json.loads((folder / 'InputToResults.json').read_bytes())
    inputs = json.loads((folder.parent / 'Inputs.json').read_bytes())
    mask = report['mask']
    full = report['mode'] == 'full'
    assert raw['source'].lower() == report['source'] == inputs['source_sha256']
    assert raw['geometryFixture'] == inputs['geometry'] == report['shape']
    assert raw['full'] == full and raw['mask'] == mask
    assert raw['searchSeconds'] == (240 if full else 120) and raw['dropPercent'] == (None if full else 5.)
    assert raw['actualForcePointCount'] == 100 and raw['integrationMode'] == 'User'
    assert raw['compressionLimit'] == .0035 and raw['steelLimits'] == [.025] * 4
    assert raw['loadsAtPoint'] == [-100., -8., 3., 1., 12., -9.] and raw['offset'] == [15., -20.]
    row = raw['strength'][2]
    assert row[29] == raw['directStatus'] == 'OK'
    assert row[51] == report['data']['status']
    if row[51] == 'OK':
        EVENT['check_chart'](folder, report)
        # Постоянные компоненты сохраняются в точке приложения, до переноса к центру сечения.
        efforts = [f * (row[37] if mask & (1 << i) else 1.) for i, f in enumerate(raw['loadsAtPoint'])]
        np.testing.assert_allclose(row[38:44], efforts, atol=1.e-9, rtol=0.)
    else:
        assert row[51] == 'TimeOut' and all(v in (None, '') for v in [*row[37:44], row[50]])
        assert row[34] == report['data']['reason']
        book = BytesIO()
        with ZipFile(book, 'w') as archive:
            for chart in (folder / 'xl/charts').glob('chart*.xml'):
                archive.write(chart, chart.relative_to(folder).as_posix())
        label, curve = EVENT['CHART'](book)
        assert label == 'Нагружение' and curve == list(map(tuple, report['curve']))
    print(key, row[51], len(report['curve']), report['maximum'])


def verify_paths(root):
    """Проверяет совпадение общей части режимов и неизменность двух прежних решений на разных сечениях."""
    checks = root / 'Checks'
    reports = json.loads((checks / 'ReviewedASDBand20261218.json').read_bytes())
    assert len(reports) == 12
    for name, result in reports.items():
        verify_worksheet(root, name, result)
    build = json.loads((root / 'ASDBandSource20261218/docs/regression/CodeUpdate.json').read_bytes())
    assert build['Compiled'] and not build['ProductionChanged']
    assert set(build['Modules']) == set(json.loads((checks / 'BandSourceSHA256.json').read_bytes()))
    full, fast = (reports[SOURCE + mode + '-55-1'] for mode in ('full', 'peak'))
    for result in (full, fast, reports[PILOT]):
        assert result['data']['status'] == 'OK' and not result['post_target_retry']
        assert result['previous']['status'] == 'TimeOut'
        assert result['data']['criterion'] == full['data']['criterion']
        assert result['curve'] == full['curve'] and result['efforts'] == full['efforts']
    assert len(full['curve']) == 41 and full['maximum'] == full['end']
    assert full['source'] == fast['source'] == build['WorkbookSHA256'].lower()
    assert reports[FIRST]['post_target_retry'] and len(reports[FIRST]['curve']) == 69
    assert reports[FIRST]['curve'] == reports['PointedMaterialBandPilot20261218/Cases/full-55-1']['curve']
    for key, label in [('PointedBandControl20261218/full-45-1', 'PointedFull'),
                       ('CircleBandControl20261218/full-59-1', 'CircleFull')]:
        prior = json.loads((checks / f'IncomingNew{label}20261218.json').read_bytes())
        assert reports[key]['source'] == full['source']
        for field in ('efforts', 'curve', 'maximum'):
            assert reports[key][field] == prior[field]
    for mask in (59, 63):
        long = reports[f'PointedIncomingTransferA20261218/full-{mask}-1']
        short = reports[f'PointedFastTransfer20261218/peak-{mask}-1']
        assert long['data']['status'] == 'TimeOut' and short['curve'] == long['curve'][:len(short['curve'])]
        if mask == 59:
            assert short['data']['status'] == 'TimeOut'
        else:
            assert short['data']['status'] == 'OK' and short['maximum'] == long['maximum']
            criterion = short['data']['criterion']
            # Для спада используются нижняя граница максимума и верхняя граница достигнутой нагрузки.
            bound = 100. * (1. - (short['end'] + criterion['end_error']) /
                            (short['maximum'] - criterion['peak_error']))
            assert abs(bound - criterion['certified_drop_percent']) < 1.e-9 and bound >= 5.
    return reports


def replay(root, reports):
    """Воспроизводит альтернативные последние шаги от одной истории без принятия отклонённых проб."""
    checks = root / 'Checks'
    ref = root / 'Singles/PointedSection/full/Tplus'
    first = root / 'Incoming55'
    pilot = root / PILOT
    audit = run_path(str(checks / 'Replay-HollowMask21RecordedBranch20261218.py'))['audit']
    for key, mask in ((FIRST, 55), ('PointedIncomingTransferB20261218/full-57-1', 57)):
        fields = audit(root / key, ref, mask, 'PointedSection')
        for field, (_, factor) in zip(fields, reports[key]['curve'], strict=True):
            assert abs(field['factor'] - factor) < 1.e-10
    previous = audit(first, ref, 55, 'PointedSection')
    trace = reports[PILOT]['curve']
    assert len(previous) == len(trace)
    for field, (_, factor) in zip(previous[:-1], trace[:-1], strict=True):
        assert abs(field['factor'] - factor) < 1.e-10
    recompute = run_path(str(checks / 'Replay-ASDBandCorrection20261218.py'))['replay']
    trials = recompute(first, ref, pilot, checks / 'RecheckedBand.json')
    for index in (0, 1, 2, 99):
        trial = trials[f'TestBandProbe{index}.bin']
        assert trial['passed'] == (index in (2, 99))
        assert trial['leader'] == 434 and max(trial['actual_residual'].values()) <= 1.
    accepted = trials['TestBandProbe99.bin']
    criterion = reports[PILOT]['data']['criterion']
    assert criterion['point'] == 101 and criterion['station'] == 1 and criterion['limit_kind'] == 2
    assert abs(accepted['check']['factor'] - trace[-1][1]) < 1.e-10
    assert abs(accepted['total'] - criterion['lambda_error']) < 1.e-6
    assert abs(accepted['check']['controlled'] - criterion['utilization']) < 1.e-9
    assert .99 <= criterion['utilization'] <= 1.
    # Интервал выражен в долях малой поправки поля, а не в процентах нагрузки.
    nearby = run_path(str(checks / 'Check-ASDBandNeighborhood20261218.py'))['check']
    rows = nearby(first, ref, pilot, checks / 'RecheckedNeighborhood.json')
    assert len(rows) == 15 and not rows[0]['valid']
    assert all(row['valid'] for row in rows if .95 <= row['part'] <= 1.05)


if __name__ == '__main__':
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as temp:
        evidence = Path(temp).resolve()
        for name in ('PostTargetRetry', 'MaterialEvent', 'IncomingLimit', 'BandCorrection'):
            EVENT['load_evidence'](evidence, f'CoupledStandard{name}20261218.zip')
        replay(evidence, verify_paths(evidence))
