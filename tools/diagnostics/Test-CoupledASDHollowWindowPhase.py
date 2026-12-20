"""ДЛЯ ТЕСТОВ. Пересчитывает равновесия оконного фазового продолжения VBA."""

from pathlib import Path
import re
from runpy import run_path
from struct import unpack_from
from tempfile import TemporaryDirectory

import numpy as np


PRIOR = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowProjectedLoad.py')))
P, BASE, PREPARE, NATIVE, GUIDE = (PRIOR[name] for name in ('P', 'BASE', 'PREPARE', 'NATIVE', 'GUIDE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowWindowPhase20261219.zip')


def read_field_trace(path):
    """Читает размеры и поля записи VBA, сверяя точный объём записи."""
    data = path.read_bytes()
    count, degrees = unpack_from('<ii', data)
    return np.frombuffer(data[8:], '<f8').reshape((count, degrees+2))


def take_fields(arc, state, fields):
    """Принимает только поля после независимой проверки исходных уравнений."""
    section, law, dense, offset, direction, prefix, _ = state
    np.testing.assert_array_equal(fields[:len(prefix)], prefix)
    for row in fields[len(prefix):]:
        assert row[0] == 1.
        field = row[2:]
        checked = arc['CHECK']['verify_trial'](section, law, dense, field, offset+row[1]*direction)
        assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
        arc['CHECK']['take'](section, law, dense, field)


def verify_vba_case(arc, state, pilot, label, prefix_size, search_seconds, cold=False,
                    ending_material=('деформации бетона при сжатии', 'concrete')):
    """Сверяет опубликованный результат, историю, физический шаг и равновесие каждой точки."""
    case = pilot / label / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['ReadOnly'] and passport['FollowPhase'] and not passport['TerminalWitness']
    span = passport.get('PhaseSpan', 1.)
    if 'SearchSeconds' in passport:
        assert passport['SearchSeconds'] == search_seconds
    packet = pilot / label / 'docs/regression/CondensedPrefix.bin'
    if cold:
        assert not packet.exists() and passport['ColdWindowHandoff']
        prefix = state[-2]
    else:
        prefix = read_field_trace(packet)
    states = read_field_trace(case / 'TestAcceptedBranch.bin')
    assert len(prefix) == prefix_size
    np.testing.assert_array_equal(states[:len(prefix)], prefix)
    take_fields(arc, state, prefix)
    raw = np.loadtxt(case / 'TestWindowPhase.csv', delimiter=',', ndmin=2)
    assert raw.shape[1] in (12, 13) and np.all(np.diff(raw[:, 11]) >= 0.)
    rows = raw[raw[:, 3] == 1.]
    assert len(rows) == len(states)-len(prefix)
    np.testing.assert_array_equal(rows[:, 0], np.arange(len(prefix), len(states)))
    np.testing.assert_allclose(rows[:, 5], states[len(prefix):, 1], atol=1.e-10, rtol=0.)
    assert np.all(rows[:, 11] < search_seconds)

    section, law, dense, offset, direction, _, _ = state
    for row, field in zip(rows, states[len(prefix):, 2:]):
        index, _, _, _, width, factor, use, _, moved, forward, _, _ = row[:12]
        index = int(index)
        phase_direction = row[12] if len(row) == 13 else 0.
        older = law.coordinates(states[index-(2 if phase_direction == 1. else 16), 2:])
        anchor = law.coordinates(states[index-1, 2:])
        trial = law.coordinates(field)
        length = law.norm(trial-anchor)
        chord = law.norm(anchor-older)
        advance = (law.norm(trial-older)**2-chord**2-length**2)/(2.*chord)
        np.testing.assert_allclose(length, 1000.*moved, atol=1.e-8, rtol=0.)
        if phase_direction in (0., 1.):
            np.testing.assert_allclose(advance, 1000.*forward, atol=1.e-8, rtol=0.)
        if span > 1. and row[1] in (2., 3., 4.):
            assert width-1.e-12 <= forward <= span*width+1.e-12
            assert forward+1.e-12 >= .5*moved > 0.
        else:
            assert 0. < moved <= 2.*width and forward >= .5*max(moved, width)
        checked = arc['CHECK']['verify_trial'](section, law, dense, field, offset+factor*direction)
        assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
        np.testing.assert_allclose(max(checked[key] for key in ('concrete', 'hoop', 'longitudinal')),
                                   use, atol=1.e-8, rtol=0.)
        arc['CHECK']['take'](section, law, dense, field)
    strength = passport.get('Strength')
    if strength is None or strength[51] == 'OK':
        raw_report = (case / 'RC_Section_NDM_execution_report.txt').read_bytes()
        report = raw_report.decode('utf-16' if raw_report.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig')
    if strength is None:
        assert passport.get('ExcelReadbackError') in ('StrengthSummaryUnavailable', '0x80010100')
        assert 'Пакетный расчет завершен.' in report
        if 'Статус несущей способности: OK' in report:
            assert 'Итоговый статус: OK' in report and 'Статус прямого НДС: OK' in report
            status = 'OK'
        else:
            maximum = re.search(r'Лимит \d+ с[^\r\n]*предел деформаций не достигнут\. Достигнуто λ = ([\d.E+-]+)', report)
            assert maximum and np.all(rows[:, 10] == 0.)
            np.testing.assert_allclose(float(maximum[1].rstrip('.')), max(states[:, 1]), atol=5.1e-7, rtol=0.)
            print(f'{label}. TimeOut по завершённому журналу, найдено {len(rows)} новых полей, '
                  f'максимум {max(states[:, 1]):.9f}.')
            return states, rows, 'TimeOut'
    else:
        assert strength[29] == 'OK'
        status = strength[51]
    if status == 'OK':
        assert len(rows) and rows[-1, 10] == 1. and .99 <= rows[-1, 6] <= 1.
        material_comment, material_key = ending_material
        assert checked[material_key] == max(checked[key] for key in ('concrete', 'hoop', 'longitudinal'))
        factor = max(states[:, 1])
        assert f'Пик ветви; предел {material_comment}.' in report
        assert 'фактически силовых точек 100' in report
        error = re.search(r'ошибка lambda ([\d.E+-]+)\.? ', report, re.IGNORECASE)
        assert error and float(error[1].rstrip('.'))/factor < .02
        if strength is None:
            maximum = re.search(r'Множитель при максимуме: ([\d.E+-]+)', report)
            assert maximum and f'Итоговый комментарий: Пик ветви; предел {material_comment}.' in report
            np.testing.assert_allclose(float(maximum[1]), factor, atol=1.e-10, rtol=0.)
        else:
            np.testing.assert_allclose(strength[37], factor, atol=1.e-10, rtol=0.)
            loads = np.array([-100., -8.*factor, 3., 1., 12., -9.*factor])
            np.testing.assert_allclose(strength[38:44], loads, atol=1.e-8, rtol=0.)
    else:
        assert status in ('TimeOut', 'NumFail') and np.all(rows[:, 10] == 0.)
        assert all(value is None for value in [*strength[37:44], strength[50]])
    print(f'{label}. {status}, найдено {len(rows)} новых полей, '
          f'последнее λ = {states[-1, 1]:.9f}, максимум {max(states[:, 1]):.9f}.')
    return states, rows, status


def verify_independent(arc, state, prefix, records):
    """Перепроверяет независимое продолжение от той же принятой истории."""
    section, law, dense, offset, direction, _, _ = state
    for row in records:
        if row['accepted']:
            record = dict(row, method=row['variant'], distance=row['length'])
            prefix = P['verify_linear'](arc, section, law, dense, offset, direction, prefix, record)
    return prefix


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREPARE['EXPERIMENT'])
        NATIVE['load_runs'](root, P['ARCHIVE'])
        NATIVE['load_runs'](root, PRIOR['ARCHIVE'])
        NATIVE['load_runs'](root, ARCHIVE)
        ref = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', ref, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        arc = PREPARE['load_group_code'](root / 'Checks')['ARC']
        case = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        pilot = root / BASE['PILOT']
        phase = root / 'Independent/Window'
        independent = arc['original_history'](case, ref, 48)
        early = verify_independent(arc, independent, independent[-2], GUIDE['read'](phase / 'WindowFrom48.json'))
        assert len(early) == 59
        np.testing.assert_allclose(early[-1, 1], 113.49713653154807, atol=1.e-8, rtol=0.)
        for label, prefix, seconds, added, expected_status in (
                ('HollowWindowPhaseNative', 63, 75, 1, 'TimeOut'),
                ('HollowWindowPhaseAnchorRadius', 63, 240, 9, 'TimeOut'),
                ('HollowWindowPhaseArcMinimax', 63, 240, 30, 'TimeOut'),
                ('HollowWindowPhaseEarlierPreferred', 63, 240, 41, 'TimeOut'),
                ('HollowWindowPhaseAfterTurn', 69, 240, 39, 'OK')):
            state = arc['original_history'](case, ref, 48)
            fields, rows, status = verify_vba_case(arc, state, pilot, label, prefix, seconds)
            assert len(rows) == added and status == expected_status
            if label == 'HollowWindowPhaseAnchorRadius':
                assert len(fields) == 72 and status == 'TimeOut'
                resumed = verify_independent(arc, state, fields, GUIDE['read'](phase / 'Native72Follow.json'))
                assert len(resumed) == 76
                np.testing.assert_allclose(resumed[-1, 1], 138.7121090056879, atol=1.e-8, rtol=0.)


if __name__ == '__main__':
    main()
