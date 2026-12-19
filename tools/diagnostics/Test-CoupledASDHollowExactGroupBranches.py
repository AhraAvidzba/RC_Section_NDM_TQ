"""ДЛЯ ТЕСТОВ. Независимо проверяет полное поле, которое получил групповой корректор VBA."""

import argparse
from pathlib import Path
import re
from runpy import run_path
from struct import iter_unpack, unpack_from
from tempfile import TemporaryDirectory

import numpy as np


SOFT = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowSoftModes.py')))
PREPARE, NATIVE, GUIDE = (SOFT[name] for name in ('PREPARE', 'NATIVE', 'GUIDE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowExactGroupBranches20261219.zip')
PILOT = NATIVE['PILOT'] + '/ExactGroupBranchCompare'


def compare_rough_start(source, prefix, witness, degrees, start, expected_ratios, cutting_planes):
    """Проверяет результат доуточнения грубого прогноза по журналу VBA."""
    case = source / 'Cases/full-34-1'
    assert (case / 'TestAcceptedBranch.bin').read_bytes() == prefix
    rows = np.loadtxt(case / 'TestHollowCompressionProbe.csv', delimiter=',', ndmin=2)
    np.testing.assert_array_equal(rows[:, 0], [0, 7, 10])
    np.testing.assert_array_equal(rows[:, 3:5], [[1., 1.], [0., 0.], [0., 0.]])
    np.testing.assert_allclose(rows[1:, 5], start, rtol=2.e-14)
    raw = (case / 'TestHollowCompressionFields.bin').read_bytes()
    (mode, _, *field), = iter_unpack('<id' + 'd'*degrees, raw)
    assert mode == 0
    np.testing.assert_array_equal(field, witness)
    ratios = []
    for line in (case / 'TestHollowCompressionMethod.tsv').read_text(encoding='cp1251').splitlines()[1:]:
        residual = re.search(r'невязка, МПа: ([0-9.E+-]+)', line, re.IGNORECASE)
        tolerance = re.search(r'допуск=([0-9.E+-]+)', line, re.IGNORECASE)
        assert residual and tolerance
        ratios.append(float(residual[1]) / float(tolerance[1]))
    np.testing.assert_allclose(ratios, expected_ratios, atol=.002, rtol=0.)
    passes = np.loadtxt(case / 'TestGroupBranchPasses.csv', delimiter=',', ndmin=2)
    assert passes.shape == (14, 6)
    assert np.all(passes[:, 5] < passes[:, 3])
    if cutting_planes:
        counts = np.loadtxt(case / 'DelayedRows.csv', delimiter=',', ndmin=2)
        assert counts.shape == (14, 3)
        np.testing.assert_array_equal(counts[:, 2], passes[:, 1])
        assert np.all(counts[:, 0] > 1) and np.all(counts[:, 1] < counts[:, 2])
    print(f'Прогноз λ = {start:.6f}. Слабая невязка до и после доуточнения '
          f'{ratios[0]:.6f} и {ratios[1]:.6f} допуска.')


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    archived = source is None
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        PREPARE['NATIVE']['load_runs'](root, PREPARE['EXPERIMENT'])
        if source is None:
            PREPARE['NATIVE']['load_runs'](root, ARCHIVE)
            source = root / PILOT
        reference = root / 'HollowReference'
        NATIVE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', reference, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        group = PREPARE['load_group_code'](root / 'Checks')
        arc = group['ARC']
        normalized = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        section, law, dense, offset, direction, states, _ = arc['original_history'](normalized, reference, 48)
        coarse, axis, rate, scale = arc['build'](section, law, dense, offset, direction, states, 'window')
        model = group['CurrentCompressionGroup'](coarse.b, dense, explicit_reactions=False)
        model.b.axis = axis
        model.set_group(np.zeros(model.size), np.r_[axis, rate], 6, 'current')
        point = int(model.indices[0])

        packet = source / 'docs/regression'
        case = source / 'Cases/full-34-1'
        packet_prefix = (packet / 'CondensedPrefix.bin').read_bytes()
        assert packet_prefix == (case / 'TestAcceptedBranch.bin').read_bytes()
        stored = np.frombuffer(packet_prefix[8:], dtype='<f8').reshape(states.shape)
        np.testing.assert_array_equal(stored, states)
        plan = (packet / 'HollowCompressionProbe.bin').read_bytes()
        magic, degrees, count, _, width, before, aim, guess, witness_factor = unpack_from('<4i5d', plan)
        assert magic == PREPARE['MAGIC'] and count == len(model.indices)
        data = list(iter_unpack('<iid', plan[56:56+16*count]))
        np.testing.assert_array_equal(model.indices,
                                     [(side + 1) * section.nc + index - 1 for index, side, _ in data])
        np.testing.assert_allclose(model.weights, [weight for _, _, weight in data], rtol=2.e-13, atol=1.e-15)
        forecast, witness = np.frombuffer(plan[56+16*count:], dtype='<f8').reshape((2, degrees))
        target = aim / dense.limit
        span = width * 1000. / scale['scale']
        load_report = GUIDE['read'](case / 'NativeRun.json')
        assert load_report['ReadOnly'] and 'Завершён локальный опыт' in load_report['Calculation']
        assert not model.check(model.coordinates(forecast, guess), span, target, point)['accepted']
        np.testing.assert_allclose(model.phase_value(np.zeros(model.size), point), before / dense.limit, atol=1.e-12)
        rows = np.loadtxt(case / 'TestHollowCompressionProbe.csv', delimiter=',', ndmin=2)
        np.testing.assert_array_equal(rows[:, 0], [0, 7, 9])
        np.testing.assert_array_equal(rows[:, 3:5], [[1., 1.], [0., 0.], [1., 1.]])
        np.testing.assert_allclose(rows[1:, 5], guess, rtol=2.e-14)
        fields = {index: (factor, np.array(field)) for index, factor, *field in
                  iter_unpack('<id' + 'd'*degrees, (case / 'TestHollowCompressionFields.bin').read_bytes())}
        assert set(fields) == {0, 9}
        assert fields[0][0] == witness_factor
        np.testing.assert_array_equal(fields[0][1], witness)
        factor, field = fields[9]
        assert not np.array_equal(field, witness) and not np.array_equal(field, forecast)
        outcome = model.check(model.coordinates(field, factor), span, target, point)
        assert outcome['accepted'] and max(outcome['equilibrium'].values()) <= 1.
        np.testing.assert_allclose(outcome['equilibrium']['weak'], rows[2, 11], atol=2.e-6, rtol=0.)
        np.testing.assert_allclose(outcome['concrete'], rows[2, 10], atol=1.e-8)
        np.testing.assert_allclose(outcome['length'], 1000. * rows[2, 8], atol=1.e-8)
        passes = np.loadtxt(case / 'TestGroupBranchPasses.csv', delimiter=',', ndmin=2)
        assert passes.shape == (2, 6)
        np.testing.assert_array_equal(passes[:, 1], [1353, 1357])
        np.testing.assert_allclose(passes[:, 2], [.125, .0625])
        assert np.all(passes[:, 5] < passes[:, 3])
        print(f'Независимо проверено поле VBA. λ = {factor:.9f}, '
              f'силовые невязки {outcome["equilibrium"]}, сжатие {outcome["concrete"]:.6%}.')
        rough_starts = (
            ('ExactGroupBranchFromSecant', 117.537864222354, (5.434, 1.293), False),
            ('ExactGroupBranchFromDamped', 121.576165075489, (2.020, 1.698), True),
        )
        for label, start, ratios, cutting_planes in rough_starts:
            rough = source.with_name(label)
            if archived or rough.is_dir():
                compare_rough_start(rough, packet_prefix, witness, degrees, start, ratios, cutting_planes)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с результатами частного опыта.')
    main(parser.parse_args().source)
