"""ДЛЯ ТЕСТОВ. Сверка холодного поиска с резервным базисом и ограничением знаковых переходов ASD."""

from io import BytesIO
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


EXT = run_path(str(Path(__file__).with_name('Test-CoupledASDExtendedPlanes.py')))
LATE, SENS, BAND, read = (EXT[k] for k in ('LATE', 'SENS', 'BAND', 'read'))
REF = EXT['REFERENCE']


def zero_sign_planes(model, strain, radius):
    """Строит независимую спектральную производную и отбирает достижимые границы."""
    prior, effective, _ = model.dense.state
    elastic = model.dense.kernel.D
    stress = effective + np.einsum('ij,...j->...i', elastic, strain-prior)
    tensor = np.empty((*stress.shape[:-1], 3, 3))
    stiffness = np.empty((3, 3, 6))
    for k, (i, j) in enumerate(model.dense.kernel.components):
        tensor[..., i, j] = tensor[..., j, i] = stress[..., k]
        stiffness[i, j] = stiffness[j, i] = elastic[k]
    principal, vectors = np.linalg.eigh(tensor)
    derivative = np.einsum('spai,abk,spbi->spik', vectors, stiffness, vectors, optimize=True)
    normals = (derivative @ model.strain_basis).reshape(-1, model.n)
    values = principal.ravel()
    limits = .9 * abs(values)
    reachable = np.abs(normals).sum(axis=1)*radius > limits
    sign = np.where(values < 0., -1., 1.)
    return -sign[reachable, None]*normals[reachable], limits[reachable]


def verify_linear(case):
    """Сверяет все зарегистрированные цели с независимым минимумом и повторяет выборку."""
    log = np.loadtxt(case/'TestDual.tsv', ndmin=2)
    assert log.shape[1] == 11 and np.isin(log[:, 8], (-1., 0.)).all()
    solved = log[log[:, 8] == -1.]
    report = read(case/'Sample/AllChecked.json')
    assert len(report['results']) == len(solved)
    np.testing.assert_array_equal(np.loadtxt(case/'Sample/TestDual.tsv', ndmin=2), solved[report['selected']])
    for measured, item in zip(solved, report['results'], strict=True):
        assert item['count'] == measured[4] and abs(item['objective'] - measured[9]) < 1.e-8
        assert max(item['gap'], item['violation']) <= 2.e-8
    EXT['LP']['verify'](case/'Sample')
    return log


def verify_case(root, key, audit, engine, cycle='Cases'):
    """Проверяет исходные параметры, журнал Excel и отклик материалов на каждом принятом поле."""
    name = f'PointedDual{key}20261219/{cycle}/full-59-1'
    case = root / name
    row, = read(case.parent/'Latest.json')
    raw = read(case/'InputToResults.json')
    build = read(case.parents[1]/'docs/regression/CodeUpdate.json')
    solver = (case.parents[1]/'src/CCoupledNewtonSolver.cls').read_text(encoding='utf-8-sig')
    driver = (case.parents[1]/'src/CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert 'TestExtendWithReserve(reserve,' in solver and 'TestLoadPrefix(' not in driver
    assert ('TestPrepareAdjointSigns(' in solver) == (key == 'E')
    assert ('TestPrepareAdjointSigns(' in driver) == (key == 'E')
    settings = read(case/'SavedValues.json')['values']
    assert settings['Capacity.CoupledRelativeTolerancePercent'] == ['2', '%'] and row['budget'] == 240
    fields = EXT['OLD']['ORDER']['fields'](case)
    rows = audit['audit'](case, root / REF, 59, 'PointedSection')
    assert len(fields) == len(rows) and max(max(r['residual'].values()) for r in rows) <= 1.
    assert max(r['gap_MPa'] for r in rows) < 1.e-6
    assert max(max(r['compression'], r['longitudinal'], r['hoop']) for r in rows) <= 1.
    blob = BytesIO()
    with ZipFile(blob, 'w') as archive:
        for xml in (case/'xl/charts').glob('chart*.xml'):
            archive.write(xml, xml.relative_to(case).as_posix())
    label, curve = BAND['EVENT']['CHART'](blob)
    assert label == 'Нагружение' and len(curve) == len(fields)
    np.testing.assert_allclose(np.array(curve)[:, 1], fields[:, 1], rtol=0., atol=1.e-10)
    efforts = row['efforts']
    maximum = fields[:, 1].max()
    assert int(np.argmax(fields[:, 1])) == 43 and abs(maximum-85.82485203972577) < 1.e-10
    check = dict(shape='PointedSection', mask=59, mode='full', data=row, curve=curve,
                 source=raw['source'].lower(), efforts=efforts, maximum=maximum)
    BAND['verify_worksheet'](root, name, check)
    if row['status'] == 'TimeOut':
        assert not row['confirmed'] and row['factor'] is None
        assert abs(float(settings['Coupled.Capacity.LowerLambda'][1])-maximum) < 1.e-10
        assert 'после пика' in row['reason'] or 'на нисходящей ветви' in row['reason']
    else:
        assert row['status'] == 'OK' and row['confirmed'] and abs(row['factor']-maximum) < 1.e-10
        review = run_path(str(Path(__file__).with_name('ASDNativeEnd')/'Review-AdjointTolerance.py'))
        report = (case/'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
        detail, = review['QA']['CHECK']['MATERIAL'].findall(report)
        kind, point, station = map(int, detail[:3])
        use, error, strain, limit = (float(v.replace(',', '.')) for v in detail[3:])
        assert kind == 2 and limit == .0035 and abs(strain/limit-use) < 1.e-10
        inputs = engine['A']['make'](case, root / REF, len(fields)-1)
        model = engine['T']['model'](inputs)
        point = (station+1) * inputs[0].nc + point - 1
        x = model.coordinates(fields[-1, 2:], fields[-1, 1])
        score = engine['assess'](model, x, point)
        assert abs(score['total'] - error) < 1.e-5 and score['ratio'] <= .02
        assert .99 <= use <= 1. and abs(score['use']-use) < 1.e-7
    end = np.loadtxt(case/'TestConeEnd.tsv', ndmin=2)
    adjoint = np.loadtxt(case/'TestAdjoint.tsv', ndmin=2)
    assert adjoint.shape[1] == (14 if key == 'E' else 13)
    if key == 'E':
        assert (adjoint[:, 13] > 0).any()
    assert np.all(adjoint[:, 9:13] >= 0.)
    for line in end:
        assert (line[5] + line[6] <= line[7]) == (line[8] == -1)
        attempts = adjoint[adjoint[:, 0] == line[0]]
        if len(attempts):
            assert np.all(np.diff(attempts[:, 9]) <= 1.e-9)
    print(key, 'сжатие', max(r['compression'] for r in rows), 'конечное λ', fields[-1, 1],
          'уточнения', end[:, 8:10].tolist())
    if cycle == 'Repeat':
        original = case.parents[1]/'Cases/full-59-1'
        assert read(case/'SavedValues.json')['linear_blob_sha256'] == read(original/'SavedValues.json')['linear_blob_sha256']
        linear = np.loadtxt(case/'TestDual.tsv', ndmin=2)
    else:
        linear = verify_linear(case)
    return fields, linear


def replay_candidates(root, engine):
    """Сопоставляет поправки к тем же пробам из книги при одинаковых материальной истории и ширине шага."""
    case = root/'PointedDualD20261219/Cases/full-59-1'
    fields = EXT['OLD']['ORDER']['fields'](case)
    raw = np.fromfile(case/'TestConeRaw.bin', dtype='<f8').reshape(-1, fields.shape[1]-1)
    ends = np.loadtxt(case/'TestConeEnd.tsv', ndmin=2)
    trials = np.loadtxt(case/'TestNativeCone.tsv', encoding='cp1251', delimiter='\t', usecols=(0, 2, 3))
    # Из ранее проверенных ограничений берём только нулевые границы главных напряжений.
    # Порог включения растяжения в варианте VBA не линеаризуется.
    signs = dict(engine, G=dict(engine['G'], spectral_guards=zero_sign_planes))
    api = engine['A']
    ratios = []
    for row, end in zip(raw, ends, strict=True):
        n = int(end[0])
        inputs = api['make'](case, root / REF, n)
        m = engine['T']['model'](inputs)
        seed = m.coordinates(row[1:], row[0])
        info = api['inspect'](m, seed)
        index = info['point'] - 1
        score = engine['assess'](m, seed, index)
        np.testing.assert_allclose([info['factor'], score['error'], score['remainder']], end[1:4], atol=1.e-5, rtol=0.)
        width, = trials[(trials[:, 0] == n) & (abs(trials[:, 2]-row[0]) < 1.e-10), 1]
        info['length'] = width
        for guard in (False, True):
            result = LATE['refine'](signs, m, seed, info, 'common', guard)
            assert result['point'] == index+1 and .99 <= result['concrete'] <= 1.
            assert max(*result['equilibrium'].values(), result['longitudinal'], result['hoop']) <= 1.
            assert result['length'] <= 2.*width and result['length']*result['cosine'] >= .5*max(width, result['length'])
            ratios.append(result['score']['ratio'])
            print('Проба', n, 'ширина', width, 'знаки', guard, 'результат', result['factor'], 'оценка', ratios[-1])
    assert len(ratios) == 4 and ratios[3] < .02 < min(ratios[:3])


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = SENS['load'](root)
        for name in ('CoupledStandardExtendedPlanes20261218.zip', 'CoupledStandardAdjointSigns20261219.zip'):
            BAND['EVENT']['load_evidence'](root, name)
        audit = run_path(str(root/'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        d, dl = verify_case(root, 'D', audit, engine)
        previous = root / EXT['CASES']['C']
        np.testing.assert_array_equal(d, EXT['OLD']['ORDER']['fields'](previous)[:len(d)])
        np.testing.assert_array_equal(dl[:, :10], np.loadtxt(previous/'TestDual.tsv')[:, :10])
        e, el = verify_case(root, 'E', audit, engine)
        np.testing.assert_array_equal(e[:-1], d[:len(e)-1])
        assert len(e) == 71 and e[-1, 1] != d[len(e)-1, 1]
        np.testing.assert_array_equal(el[:, :10], dl[:len(el), :10])
        common = [root/f'PointedDual{k}20261219/Cases/full-59-1/TestConeRaw.bin' for k in ('D', 'E')]
        assert common[0].read_bytes() == common[1].read_bytes()
        repeat, rl = verify_case(root, 'E', audit, engine, 'Repeat')
        np.testing.assert_array_equal(e, repeat)
        np.testing.assert_array_equal(el[:, :10], rl[:, :10])
        first, second = [root/f'PointedDualE20261219/{cycle}/full-59-1/TestAdjoint.tsv' for cycle in ('Cases', 'Repeat')]
        np.testing.assert_array_equal(np.loadtxt(first)[:, :11], np.loadtxt(second)[:, :11])
        replay_candidates(root, engine)


if __name__ == '__main__':
    main()
