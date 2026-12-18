"""ДЛЯ ТЕСТОВ. Сравнение стоимости продолжения и проверка точного пересчёта столбца нагрузки."""

from io import BytesIO
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


CTRL = run_path(str(Path(__file__).with_name('Test-CoupledASDAdjointControls.py')))
EXT, SENS, BAND, read = (CTRL[k] for k in ('EXT', 'SENS', 'BAND', 'read'))
REF = EXT['REFERENCE']


def verify_case(root, variant, audit):
    """Проверяет ход поиска, фактически сохранившиеся поля и опубликованный статус."""
    name = f'PointedProfile{variant}20261219/Cases/peak-59-1'
    case = root / name
    row, = read(case.parent/'Latest.json')
    build = read(case.parents[1]/'docs/regression/CodeUpdate.json')
    raw = read(case/'InputToResults.json')
    saved = read(case/'SavedValues.json')['values']
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert row['budget'] == 120 and row['mask'] == 59
    assert saved['Capacity.CoupledRelativeTolerancePercent'] == ['2', '%']
    states, records = CTRL['verify_material'](case, root/REF, audit)
    xls = BytesIO()
    with ZipFile(xls, 'w') as archive:
        for xml in (case/'xl/charts').glob('chart*.xml'):
            archive.write(xml, xml.relative_to(case).as_posix())
    label, curve = BAND['EVENT']['CHART'](xls)
    assert label == 'Нагружение' and len(curve) == len(states)
    np.testing.assert_allclose(np.array(curve)[:, 1], states[:, 1], atol=1.e-10, rtol=0.)
    maximum = max(factor for _, factor in curve)
    description = dict(shape='PointedSection', mask=59, mode='peak', data=row, curve=curve,
                       source=raw['source'].lower(), efforts=row['efforts'], maximum=maximum)
    BAND['verify_worksheet'](root, name, description)
    if row['status'] == 'TimeOut':
        lower = float(saved['Coupled.Capacity.LowerLambda'][1])
        assert abs(lower-maximum) < 1.e-10 and not row['confirmed'] and row['factor'] is None
    else:
        assert row['status'] == 'OK' and row['confirmed'] and abs(row['factor']-maximum) < 1.e-10
    steps = np.loadtxt(case/'TestFieldSteps.tsv', ndmin=2)
    corrections = np.loadtxt(case/'TestFieldCorrection.tsv', ndmin=2)
    assert steps.shape[1] == 7 and corrections.shape[1] == 13
    accepted = steps[steps[:, 4] == -1.]
    assert np.all(accepted[:, 1] == accepted[:, 0]+1.)
    np.testing.assert_allclose(accepted[:, 3], states[accepted[:, 1].astype(int)-1, 1], atol=1.e-10, rtol=0.)
    assert np.all(steps[:, 6] >= steps[:, 5]) and np.all(corrections[:, 9:13] >= 0.)
    assert np.all(corrections[:, 9:13].sum(axis=1)- (corrections[:, 8]-corrections[:, 7]) <= .005)
    print(variant, 'принято',len(states),'пик',maximum,'сжатие',max(r[0] for r in records))
    return case, row, states, accepted, corrections


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        SENS['load'](root)
        for name in ('CoupledStandardAdjointSigns20261219.zip','CoupledStandardFieldCost20261219.zip'):
            BAND['EVENT']['load_evidence'](root, name)
        audit = run_path(str(root/'Checks/Replay-HollowMask21RecordedBranch20261218.py'))

        base_case, a, base, steps, corr = verify_case(root, 'A', audit)
        folder, b, shadow, _, shadow_corr = verify_case(root, 'B2_', audit)
        assert a['status'] == b['status'] == 'TimeOut'
        assert len(base) == 48 and len(shadow) == 47 and len(corr) == len(shadow_corr) == 43
        np.testing.assert_array_equal(shadow, base[:len(shadow)])
        np.testing.assert_array_equal(corr[:, :7], shadow_corr[:, :7])
        standard = EXT['OLD']['ORDER']['fields'](root/'PointedDualE20261219/Cases/full-59-1')
        np.testing.assert_array_equal(base, standard[:len(base)])
        reduced = np.loadtxt(folder/'TestAffineOrigin.tsv', ndmin=2)
        assert reduced.shape == (31,6) and np.all(reduced[:, 3] == -1.)
        assert np.all(reduced[:, 4:] > 0.) and .1 < sum(reduced[:, 5]-reduced[:, 4]) < .2
        print('Сверки столбца нагрузки',len(reduced),'измеренные секунды',reduced[:,4:].sum(axis=0))
        important = steps[(39 <= steps[:, 0]) & (steps[:, 0] <= 41)]
        assert len(important) == 3 and 62. < sum(important[:,6]-important[:,5]) < 63.
        print('Коррекции до первого перехода',corr[:,9:13].sum(axis=0))
        _, _, law, *_, fields = audit['PAIR']['VECTOR']['prepare'](base_case, root/REF)
        turns = EXT['OLD']['NATIVE']['TURN']['field_turns'](law, fields)
        np.testing.assert_allclose([turns[40][2], turns[41][2]], [50.592236436, 75.015992050], atol=1.e-7, rtol=0.)
        assert turns[41][0] > 2.5 * turns[40][0]

        folder, short_summary, short, _, short_corr = verify_case(root, 'Short', audit)
        width = np.loadtxt(folder/'TestPreviousPhaseWidth.tsv', ndmin=2)
        assert width.shape == (1, 7) and width[0,0] == 40
        assert np.all((width[:,3] > 0.) & (width[:,3] <= .25*width[:,2]))
        assert np.all(width[:,2] / (2.**width[:,5]) <= width[:,3])
        assert short_summary['status'] == 'TimeOut' and len(short) == 46 and len(short_corr) == 45
        np.testing.assert_array_equal(short, base[:len(short)])
        trial = int(np.flatnonzero(short_corr[:,0] == 40)[0])
        extra = short_corr[trial:trial+2]
        assert np.all(extra[:,6] == 0.) and 4.7 < sum(extra[:,8]-extra[:,7]) < 4.8
        np.testing.assert_array_equal(np.delete(short_corr, [trial,trial+1], axis=0)[:, :7], corr[:, :7])
        print('Короткие прогнозы',width[:,0].astype(int).tolist(),
              'время двух дополнительных отказов',sum(extra[:,8]-extra[:,7]))


if __name__ == '__main__':
    main()
