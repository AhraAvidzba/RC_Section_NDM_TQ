"""ДЛЯ ТЕСТОВ. Повторяет найденные поля полого сечения на исходной истории ASD."""

from pathlib import Path
from runpy import run_path
from struct import iter_unpack, unpack_from
from tempfile import TemporaryDirectory
import re

import numpy as np


BASE = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowNativeCompression.py')))
PREPARE, NATIVE, GUIDE = (BASE[name] for name in ('PREPARE', 'NATIVE', 'GUIDE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowPhaseProgress20261219.zip')


def compression_model(group, section, law, dense, offset, direction, states):
    """Восстанавливает группу точек и масштаб шага от последнего принятого поля."""
    coarse, axis, rate, scale = group['ARC']['build'](section, law, dense, offset, direction, states, 'window')
    model = group['CurrentCompressionGroup'](coarse.b, dense, explicit_reactions=False)
    model.b.axis = axis
    model.set_group(np.zeros(model.size), np.r_[axis, rate], 6, 'current')
    return model, scale['scale']


def verify_mechanics(checked, recorded):
    """Сравнивает равновесие и состояние материалов при повторном вычислении."""
    assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
    for key in ('concrete', 'hoop', 'longitudinal'):
        np.testing.assert_allclose(checked[key], recorded[key], atol=1.e-9, rtol=0.)
    for kind, residual in checked['equilibrium'].items():
        np.testing.assert_allclose(residual, recorded['equilibrium'][kind], atol=2.e-6, rtol=0.)


def verify_group(model, scale, record, width, target):
    """Проверяет равновесие и фазу сжатия без изменения принятого материала."""
    field = np.array(record['field'])
    result = model.check(model.coordinates(field, record['factor']), width / scale, target, int(model.indices[0]))
    verify_mechanics(result, record)
    np.testing.assert_allclose(result['controlled'], record['controlled'], atol=1.e-10, rtol=0.)
    np.testing.assert_allclose(result['length'], record['length'], atol=1.e-9, rtol=0.)
    return field


def verify_native(source, prefix, modes, fraction, relaxed, record=None):
    """Сверяет историю VBA и различает проверку готового поля и его поиск."""
    case = source / 'Cases/full-34-1'
    passport = GUIDE['read'](case / 'NativeRun.json')
    assert passport['ReadOnly'] and 'Завершён локальный опыт' in passport['Calculation']
    assert passport['PhaseFraction'] == fraction and passport.get('RelaxTrialCone', False) == relaxed
    packet = source / 'docs/regression'
    accepted = (packet / 'CondensedPrefix.bin').read_bytes()
    assert accepted == (case / 'TestAcceptedBranch.bin').read_bytes()
    np.testing.assert_array_equal(np.frombuffer(accepted[8:], '<f8').reshape(prefix.shape), prefix)
    rows = np.loadtxt(case / 'TestHollowCompressionProbe.csv', delimiter=',', ndmin=2)
    np.testing.assert_array_equal(rows[:, 0], modes)
    np.testing.assert_array_equal(rows[0, 3:5], [1., 1.])
    assert np.all(rows[1:, 3:5] == 0.)
    plan = (packet / 'HollowCompressionProbe.bin').read_bytes()
    magic, degrees, count, _, width, _, aim, _, witness_factor = unpack_from('<4i5d', plan)
    assert magic == PREPARE['MAGIC'] and witness_factor > 0.
    witness = np.frombuffer(plan[56+16*count:], '<f8').reshape((2, degrees))[1]
    saved = (case / 'TestHollowCompressionFields.bin').read_bytes()
    (mode, factor, *field), = iter_unpack('<id' + 'd'*degrees, saved)
    assert mode == 0 and factor == witness_factor
    np.testing.assert_array_equal(field, witness)
    np.testing.assert_allclose(rows[:, 7], width, rtol=2.e-14)
    np.testing.assert_allclose(rows[0, 6], factor, rtol=2.e-14)
    assert abs(rows[0, 12]) < 1.e-9 and 0. < rows[0, 11] < 1.
    if record is not None:
        np.testing.assert_array_equal(field, record['field'])
        np.testing.assert_allclose(aim, record['target'] * .0035, atol=1.e-13, rtol=0.)
        np.testing.assert_allclose(rows[0, 11], record['equilibrium']['weak'], atol=2.e-6, rtol=0.)

    messages = (case / 'TestHollowCompressionMethod.tsv').read_text(encoding='cp1251').splitlines()[1:]
    ratios = []
    for line in messages:
        residual = re.search(r'невязка, МПа: ([0-9.E+-]+)', line, re.IGNORECASE)
        tolerance = re.search(r'допуск=([0-9.E+-]+)', line, re.IGNORECASE)
        if residual and tolerance:
            ratios.append(float(residual[1]) / float(tolerance[1]))
    if relaxed:
        passes = np.loadtxt(case / 'TestGroupBranchPasses.csv', delimiter=',', ndmin=2)
        np.testing.assert_allclose(passes[-1, 5], 1.27991481242214, atol=1.e-9, rtol=0.)
    return ratios


def verify_linear(arc, section, law, dense, offset, direction, states, record):
    """Воспроизводит фазовую плоскость и проверяет новое равновесие до принятия."""
    method = record.get('phase_method', record.get('method'))
    factor = record.get('factor', record.get('load'))
    model, axis, _, scale = arc['build'](section, law, dense, offset, direction, states, method)
    field = np.array(record['field'])
    coordinates = model.coordinates(field, factor)[:len(axis)]
    width = record['width']
    distance = scale['scale'] * np.linalg.norm(coordinates)
    np.testing.assert_allclose(axis @ coordinates * scale['scale'], width, atol=2.e-8, rtol=0.)
    np.testing.assert_allclose(distance, record['distance'], atol=2.e-8, rtol=0.)
    assert .5 * width <= distance <= 2.001 * width
    verify_mechanics(arc['CHECK']['verify_trial'](section, law, dense, field, offset + factor*direction), record)
    arc['CHECK']['take'](section, law, dense, field)
    return np.vstack((states, np.r_[1., factor, field]))


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREPARE['EXPERIMENT'])
        NATIVE['load_runs'](root, ARCHIVE)
        reference = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', reference, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        group = PREPARE['load_group_code'](root / 'Checks')
        arc = group['ARC']
        pilot = root / BASE['PILOT']
        normalized = pilot.parent / 'Normalized'
        independent = root / 'Independent'
        section, law, dense, offset, direction, states, _ = arc['original_history'](
            normalized / 'Cases/full-34-1', reference, 48)
        resumes = [GUIDE['read'](normalized / name) for name in (
            'EarlierCurrentCompressionContinuation.json', 'ExtendedCurrentCompressionContinuation.json',
            'MinimaxCurrentCompressionContinuation.json')]
        quarter = GUIDE['read'](independent / 'Quarter.json')
        first = next(row for row in resumes[0]['trials'] if row['accepted'])
        model, scale = compression_model(group, section, law, dense, offset, direction, states)
        verify_group(model, scale, quarter, first['width'], first['start'] + .25*(first['target'] - first['start']))
        strict_ratios = verify_native(pilot / 'HollowPhaseQuarter', states, [0, 10], .25, False)
        np.testing.assert_allclose(strict_ratios, [2.62004], atol=2.e-5, rtol=0.)
        verify_native(pilot / 'HollowPhaseQuarterRadius', states, [0, 10], .25, True)

        states, _, extended = arc['append_history'](section, law, dense, offset, direction, states, 48, resumes)
        assert extended == 7 and len(states) == 55
        higher, *unused = GUIDE['read'](independent / 'GroupAfter135.json')
        assert unused and all(not row['accepted'] for row in unused)
        model, scale = compression_model(group, section, law, dense, offset, direction, states)
        np.testing.assert_array_equal(model.indices + 1, higher['points'])
        np.testing.assert_allclose(model.weights, higher['weights'], atol=1.e-12, rtol=0.)
        field = verify_group(model, scale, higher, higher['requested'], higher['target'])
        higher_ratios = verify_native(pilot / 'HollowAfter135Native', states, [0, 7, 10], 0., False, higher)
        np.testing.assert_allclose(higher_ratios, [2.213, 1.2393], atol=.002, rtol=0.)
        arc['CHECK']['take'](section, law, dense, field)
        states = np.vstack((states, np.r_[1., higher['factor'], field]))

        corrected = GUIDE['read'](independent / 'RefineLinearAfter139.json')
        continued = GUIDE['read'](independent / 'LinearAfter140.json')
        fields = [row for row in corrected + continued if row['accepted']]
        assert len(fields) == 7
        for record in fields:
            states = verify_linear(arc, section, law, dense, offset, direction, states, record)
        peak = int(np.argmax(states[:, 1]))
        factor = states[peak, 1]
        np.testing.assert_allclose(factor, 141.818413316, atol=1.e-8, rtol=0.)
        assert len(states) == 63 and len(states[peak+1:]) == 3
        drop = 1. - np.min(states[peak+1:, 1]) / factor
        assert 0.004 < drop < 0.0041 and states[-1, 1] > states[-2, 1]
        assert max(row[key] for row in fields for key in ('concrete', 'hoop', 'longitudinal')) < .99
        attempts = GUIDE['read'](independent / 'CompressionAfter141.json')
        assert len(attempts) == 4 and all(not row['accepted'] for row in attempts)
        print(f'VBA проверил готовое поле λ = {higher["factor"]:.9f}. '
              f'Независимо проверено восемь новых равновесий, максимум λ = {factor:.9f}, спад {drop:.4%}.')


if __name__ == '__main__':
    main()
