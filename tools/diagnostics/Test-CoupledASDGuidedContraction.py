"""ДЛЯ ТЕСТОВ. Сверка досрочного завершения фазовых поправок и всей принятой истории."""

from io import BytesIO
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import json

import numpy as np


COST = run_path(str(Path(__file__).with_name('Test-CoupledASDFieldCost.py')))
CTRL, EXT, SENS, BAND, read, REF = (COST[k] for k in ('CTRL', 'EXT', 'SENS', 'BAND', 'read', 'REF'))


def verify(case, root, audit, reference, geometry, mask, mode):
    """Проверяет непрерывность сохранённой траектории, связь с Config и повторно прочитанный результат."""
    row, = read(case.parent/'Latest.json')
    raw = read(case/'InputToResults.json')
    build = read(case.parents[1]/'docs/regression/CodeUpdate.json')
    values = read(case/'SavedValues.json')['values']
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert values['Capacity.CoupledRelativeTolerancePercent'] == ['2', '%']
    assert row['budget'] == (120 if mode == 'peak' else 240)
    states, records = CTRL['verify_material'](case, reference, audit)
    pack = BytesIO()
    with ZipFile(pack, 'w') as archive:
        for xml in (case/'xl/charts').glob('chart*.xml'):
            archive.write(xml, xml.relative_to(case).as_posix())
    label, curve = BAND['EVENT']['CHART'](pack)
    assert label == 'Нагружение' and len(curve) == len(states)
    np.testing.assert_allclose(np.array(curve)[:, 1], states[:, 1], rtol=0., atol=1.e-10)
    maximum = max(factor for _, factor in curve)
    report = dict(shape=geometry, mask=mask, mode=mode, data=row, curve=curve,
                  source=raw['source'].lower(), efforts=row['efforts'], maximum=maximum)
    BAND['verify_worksheet'](root, case.relative_to(root).as_posix(), report)
    if row['status'] == 'TimeOut':
        lower = float(values['Coupled.Capacity.LowerLambda'][1])
        assert abs(lower-maximum) < 1.e-10 and not row['confirmed'] and row['factor'] is None
    else:
        assert row['status'] == 'OK' and row['confirmed'] and abs(row['factor']-maximum) < 1.e-10
    return row, states, records


def verify_attempts(case):
    """Отделяет успешное решение уравнений от локального прекращения слабого уменьшения невязки."""
    summary = np.loadtxt(case/'TestGuidedHybrid.tsv', ndmin=2)
    trace = np.loadtxt(case/'TestGuidedRatios.tsv', ndmin=2)
    assert summary.shape[1] == 11 and trace.shape[1] == 12
    np.testing.assert_array_equal(summary[:, 0], np.arange(1, len(summary)+1))
    assert np.isin(trace[:, 1], (0., 1., 2., 3.)).all()
    assert np.isin(summary[:, 4:6], (0., -1.)).all()
    assert np.all(summary[:, 7:] >= 0.)
    cuts = trace[trace[:, 1] == 3.]
    for event in cuts:
        ident = int(event[0])
        row = summary[ident-1]
        assert row[4] == -1. and row[5] == 0. and row[6] == 2.
        assert event[2] == 0. and event[3] % 10 == 0
        assert 0. <= event[8] < .1 and np.all(row[7:10] == event[[4, 5, 3]])
        past = trace[(trace[:, 0] == ident) & (trace[:, 1] == 1.)]
        assert np.all(past[:, 3] <= event[3])
        first = past[past[:, 3] == event[3]-10]
        if len(first):
            before = first[0, 6]
            assert event[5] > first[0, 5]
        else:
            assert event[3] == 10. and past[0, 3] == 1.
            before = past[0, 6]
            if past[0, 11] == -1.:
                before /= np.sqrt(1.-past[0, 8])
        assert abs(1.-(event[6]/before)**2-event[8]) < 1.e-11
    print(case.parents[1].name, 'вызовы',len(summary), 'вычисления',sum(summary[:,7]), 'пересборки',sum(summary[:,8]),
          'повторы',sum(trace[:,1]==0.), 'ранние остановки',len(cuts),'с',sum(summary[:,10]))
    return summary, trace


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        SENS['load'](root)
        for name in ('CoupledStandardAdjointSigns20261219.zip','CoupledStandardGuidedContraction20261219.zip'):
            BAND['EVENT']['load_evidence'](root, name)
        audit = run_path(str(root/'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        ref = root / REF
        nominal = EXT['OLD']['ORDER']['fields'](root/'PointedDualE20261219/Cases/full-59-1')
        reuse = root/'PointedGuidedReuse20261219/Cases/peak-59-1'
        gate = root/'PointedGuidedGate20261219/Cases/peak-59-1'
        outcomes = []
        for label, case in enumerate((reuse, gate)):
            row, states, _ = verify(case, root, audit, ref, 'PointedSection', 59, 'peak')
            assert row['status'] == 'TimeOut' and len(states) == (49, 53)[label]
            np.testing.assert_array_equal(states, nominal[:len(states)])
            stage = 'на нисходящей ветви' if label == 0 else 'после пика'
            assert stage in row['reason']
            outcome, trace = verify_attempts(case)
            assert sum(trace[:,1] == 3.) == (0, 18)[label] and sum(trace[:,1] == 0.) == 14
            outcomes.append(outcome)
        a,b = outcomes
        np.testing.assert_array_equal(a[:,:7], b[:,:7])
        assert (sum(a[:,7]),sum(b[:,7])) == (1285.,996.)
        assert (sum(a[:,8]),sum(b[:,8])) == (229.,177.)
        controls(root, audit)


def controls(root, audit):
    """Проверяет сохранение полной несущей способности на полом сечении."""
    with ZipFile('tests/fixtures/CoupledStandardHollowMask21Output20261218.zip') as archive:
        reference = root/'HollowReference'
        reference.mkdir()
        for part in ('TestHollowGrid100.bin','TestHollowEquations.bin','TestHollowMaterial.bin','GeometryReadback.json'):
            (reference/part).write_bytes(archive.read('Reference/'+part))
    case = root/'PointedGuidedGate20261219/Hollow18/full-18-1'
    row, states, records = verify(case, root, audit, reference, 'HollowRectangle', 18, 'full')
    assert row['status'] == 'OK' and row['confirmed'] and abs(row['factor']-65.04547256115832) < 1.e-10
    assert len(states) == 51 and abs(records[-1][1]['hoop']-.995) < 1.e-9
    with ZipFile('tests/fixtures/CoupledStandardAdjointControls20261219.zip') as archive:
        original = archive.read('PointedDualE20261219/HollowFull18/full-18-1/TestAcceptedBranch.bin')
        assert original == (case/'TestAcceptedBranch.bin').read_bytes()
    with ZipFile('tests/fixtures/CoupledStandardHollowMaterialBridge20261218.zip') as archive:
        previous = json.loads(archive.read('Excel/full-18-1/InputToResults.json'))
    np.testing.assert_array_equal(row['efforts'], previous['strength'][2][38:44])
    _, trace = verify_attempts(case)
    assert sum(trace[:,1] == 3.) == 1


if __name__ == '__main__':
    main()
