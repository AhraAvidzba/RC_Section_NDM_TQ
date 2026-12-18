"""ДЛЯ ТЕСТОВ. Воспроизводит переход к предельной деформации до изменения принятой истории ASD."""

from hashlib import sha256
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
import json
import shutil

import numpy as np
from scipy.linalg import null_space


EVENT = run_path(str(Path(__file__).with_name('Test-CoupledMaterialEvent.py')))


def review(root):
    """Проверяет исходные параметры, реальные графики Excel, усилия и свидетельство сборки."""
    checks = root / 'Checks'

    def read(name):
        return json.loads((checks / (name + '20261218.json')).read_bytes())

    previous = read('ASDFractionsource')
    proof_path = root / 'ASDIncomingLimitSource20261218/docs/regression/CodeUpdate.json'
    build = json.loads(proof_path.read_text(encoding='utf-8-sig'))
    assert build['Compiled'] and not build['ProductionChanged']
    assert set(build['Modules']) == set(json.loads((checks / 'IncomingSourceSHA256.json').read_bytes()))
    results = {}
    for folder, shape, mode, mask, label in (
        ('ASDIncomingLimitSource20261218/Cases', 'PointedSection', 'full', 45, 'PointedFull'),
        ('ASDIncomingLimitSource20261218/Cases', 'PointedSection', 'peak', 45, 'PointedPeak'),
        ('Circle59IncomingLimit20261218', 'Circle', 'full', 59, 'CircleFull'),
        ('Circle59IncomingLimit20261218', 'Circle', 'peak', 59, 'CirclePeak'),
        ('Hollow63IncomingLimit20261218', 'HollowRectangle', 'full', 63, 'HollowFull'),
    ):
        result = read('IncomingNew' + label)
        baseline = previous[shape + '_' + mode]
        case = root / folder / f'{mode}-{mask}-1'
        EVENT['check_chart'](case, result)
        assert result['source'] == build['WorkbookSHA256'].lower()
        assert result['mask'] == mask and result['mode'] == mode
        for key in ('shape', 'path', 'geometry', 'design_point', 'design_state'):
            assert result[key] == baseline[key], (label, key)
        if shape != 'PointedSection':
            for key in ('curve', 'efforts', 'maximum'):
                assert result[key] == baseline[key], (label, key)
        else:
            assert len(result['curve']) == 42 and not result['post_target_retry']
            assert result['curve'][:-1] == previous['PointedSection_peak']['curve'][:41]
            assert result['maximum'] == result['curve'][-1][1]
            report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
            assert 'Прогноз предельной деформации 1/1, с регуляризацией 1.' in report
            assert result['data']['criterion']['reason'] == 'material'
            assert result['data']['criterion']['lambda_error'] <= .02 * result['maximum']
            factor = result['maximum']
            expected = [-100 * factor, -8, 3 * factor, factor, 12, -9 * factor]
            np.testing.assert_allclose(result['efforts'], expected, rtol=1.e-12, atol=1.e-10)
        results[label] = result
        print(label, len(result['curve']), result['maximum'], result['data']['seconds'])
    recorded = read('DampedIncomingPilot')
    case = root / 'Pointed45DampedIncoming20261218/Cases/full-45-1'
    EVENT['check_chart'](case, recorded)
    for result in (results['PointedFull'], results['PointedPeak']):
        for key in ('curve', 'design_state', 'efforts', 'maximum'):
            assert recorded[key] == result[key]
        assert recorded['data']['criterion'] == result['data']['criterion']
    return recorded


def review_signed(root):
    """Проверяет оба знака осевой нагрузки, включая сохранённые операторы и историю материала."""
    checks = root / 'Checks'
    proof_path = root / 'ASDIncomingWitnessSigned20261218/docs/regression/CodeUpdate.json'
    proof = json.loads(proof_path.read_text(encoding='utf-8-sig'))
    assert proof['Compiled'] and not proof['ProductionChanged']
    signed = json.loads((checks / 'IncomingSignedReview20261218.json').read_bytes())
    assert set(signed) == {'Nplus', 'Nminus'}
    audit = run_path(str(checks / 'Replay-HollowMask21RecordedBranch20261218.py'))['audit']
    for key, load, kind, limit in (('Nplus', 100., 1, .025), ('Nminus', -100., 2, .0035)):
        case = root / 'IncomingLimitWitnessAxial20261218/Rectangle/full' / key
        result = signed[key]
        EVENT['check_chart'](case, result)
        assert result['source'] == proof['WorkbookSHA256'].lower()
        assert result['shape'] == 'Rectangle' and result['mask'] == 1
        for name, digest in result['previous_hashes'].items():
            assert sha256((case / name).read_bytes()).hexdigest() == digest
        data = result['data']
        criterion = data['criterion']
        assert criterion['reason'] == 'material' and criterion['limit_kind'] == kind
        assert criterion['strain_limit'] == limit and .99 <= criterion['strain'] / limit <= 1.
        np.testing.assert_allclose(result['efforts'], [load * data['factor'], 0, 0, 0, 0, 0], atol=1.e-10)
        rows = audit(case, case, 1, 'Rectangle')
        for state, (_, factor) in zip(rows, result['curve'], strict=True):
            assert abs(state['factor'] - factor) < 1.e-10
        print(key, len(rows), data['factor'], data['seconds'])


def check_damping(model, case):
    """Восстанавливает поправку через независимое решение расширенной задачи наименьших квадратов."""
    candidate = np.fromfile(case / 'TestCandidate2.bin', dtype='<f8')
    final = np.fromfile(case / 'TestFinal42.bin', dtype='<f8')[-(model.s.n + 1):]
    x = model.coordinates(candidate[1:], candidate[0])
    y = model.coordinates(final[1:], final[0])
    n = model.s.physical
    reaction_free = null_space(model.b.reactions[:n].T)
    control = model.material_jacobian(x, 128) * model.dense.kernel.E * model.dense.limit / model.b.tol
    jacobian = np.vstack((reaction_free.T @ model.mechanical_jacobian(x)[:n], control))
    residual = np.r_[reaction_free.T @ model.evaluate(x)[4][:n], 0.]
    norms = np.linalg.norm(jacobian, axis=0)
    norms[:-1] = np.sqrt(np.mean(norms[:-1] ** 2))
    log = (case / 'TestFieldTrials.tsv').read_text(encoding='ascii').splitlines()
    attempts = [row.split('\t') for row in log if row.startswith('damp\t')]
    assert [(int(row[9]), int(row[10])) for row in attempts] == [(1, 0), (2, 0), (3, 0)]
    for row in attempts:
        parameter = .001 / (10 ** (int(row[9]) - 1))
        matrix = np.vstack((jacobian / norms, np.sqrt(parameter) * np.eye(len(x))))
        delta = np.linalg.lstsq(matrix, np.r_[-residual, np.zeros(len(x))], rcond=None)[0] / norms
        assert abs(model.b.factor + x[-1] + delta[-1] - float(row[13])) < 1.e-8
        valid = float(row[11]) + float(row[12]) <= .02 * float(row[13])
        assert valid == (row is attempts[-1])
    np.testing.assert_allclose(x + delta, y, rtol=0., atol=1.e-9)
    assert np.max(abs(model.s.b @ (model.evaluate(x + delta)[0] - final[1:]))) < 1.e-11


def replay(root, recorded):
    """Воспроизводит историю OpenSees, два отклонённых равновесия и принятую поправку."""
    checks = root / 'Checks'
    prior = root / 'Pointed45LocalMaterialJump20261218/Cases/full-45-1'
    case = root / 'Pointed45DampedIncoming20261218/Cases/full-45-1'
    reference = root / 'Singles/PointedSection/full/Tplus'
    probe = run_path(str(checks / 'Probe-ASDPointedCompression20261218.py'))
    model, states, _ = probe['setup'](prior, reference, 42)
    movement = model.coordinates(states[42, 2:], states[42, 1])[:model.n]
    cosine = model.b.axis @ movement / np.linalg.norm(movement)
    log = (prior / 'TestFieldTrials.tsv').read_text(encoding='ascii').splitlines()
    step, = (line.split('\t') for line in log if line.startswith('accept\t') and line.split('\t')[2] == '42')
    width_ratio = np.linalg.norm(movement) * model.b.last_length / (1000. * float(step[11]))
    assert 0. < cosine < .03 and 8.9 < width_ratio < 9.1
    print('Previous step', states[41, 1], states[42, 1], cosine, width_ratio)
    initial = np.fromfile(case / 'TestIncoming41.bin', dtype='<f8', offset=8)
    np.testing.assert_array_equal(initial, states[:41].ravel())
    model, _, _ = probe['setup'](prior, reference, 41)
    check_damping(model, case)
    shutil.copyfile(case / 'TestFinal42.bin', case / 'TestAcceptedBranch.bin')
    audit = probe['r']['REPLAY']['audit']
    rows = audit(case, reference, 45, 'PointedSection')
    for row, (_, y) in zip(rows, recorded['curve'], strict=True):
        assert abs(row['factor'] - y) < 1.e-10
        assert row['fraction'] == (row['factor'] if row['index'] <= recorded['design_point'] else 1.)
    verify = run_path(str(checks / 'Replay-ASDIncomingCandidate20261218.py'))['replay']
    values = verify(prior, reference, case, checks / 'Rechecked.json')
    assert set(values) == {'TestCandidate1.bin', 'TestCandidate2.bin', 'TestFinal42.bin'}
    for key, row in values.items():
        assert row['check']['accepted'] and max(row['actual_residual'].values()) <= 1.
        assert row['passed'] == (key == 'TestFinal42.bin')
        assert row['passed'] == (row['total'] <= .02 * row['check']['factor'])
    final = values['TestFinal42.bin']
    criterion = recorded['data']['criterion']
    assert criterion['point'] == final['leader'] + 1 == 129 and criterion['station'] == -1
    assert abs(final['total'] - criterion['lambda_error']) < 1.e-6
    assert abs(rows[-1]['compression'] - criterion['utilization']) < 1.e-7
    assert .99 <= rows[-1]['compression'] <= 1.
    assert abs(criterion['strain'] - .0035 * rows[-1]['compression']) < 1.e-10


if __name__ == '__main__':
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as directory:
        root = Path(directory).resolve()
        for archive in ('PostTargetRetry', 'MaterialEvent', 'IncomingLimit'):
            EVENT['load_evidence'](root, f'CoupledStandard{archive}20261218.zip')
        replay(root, review(root))
        review_signed(root)
