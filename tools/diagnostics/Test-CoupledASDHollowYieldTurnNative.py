"""ДЛЯ ТЕСТОВ. Сверяет сравнение двух направлений VBA на одной материальной истории."""

from pathlib import Path
from runpy import run_path
from struct import iter_unpack, unpack_from
from tempfile import TemporaryDirectory

import numpy as np


ROOT = Path(__file__).parent
PLAN = run_path(str(ROOT / 'ASDNativeEnd/Prepare-HollowYieldTurn.py'))
STUDY = PLAN['STUDY']
WINDOW = run_path(str(ROOT / 'Test-CoupledASDHollowWindow104Directions.py'))
NATIVE = 'HollowYieldTurnCurrentCoreDirections20261220'


def verify_turn(pilot, group, state):
    """Повторяет построение направления и пересчитывает принятые штатным VBA поля."""
    area = pilot / NATIVE
    packet = area / 'docs/regression'
    case = area / 'Cases/full-34-1'
    stored = (packet / 'YieldTurnDirection.bin').read_bytes()
    history, expected = PLAN['build_packet'](group, state)
    assert history == (packet / 'CondensedPrefix.bin').read_bytes()
    size, anchor_factor, rate = unpack_from('<i2d', stored)
    assert size == state[-2].shape[1] - 2
    expected_size, expected_factor, expected_rate = unpack_from('<i2d', expected)
    assert size == expected_size and anchor_factor == expected_factor
    np.testing.assert_allclose(rate, expected_rate, atol=1.e-6, rtol=0.)
    motion = np.frombuffer(stored[20:], '<f8')
    np.testing.assert_allclose(motion, np.frombuffer(expected[20:], '<f8'), atol=1.e-4, rtol=1.e-6)

    meta = STUDY['GUIDE']['read'](case / 'NativeRun.json')
    assert meta['ProbeYieldTurn'] and meta['CoreWindowCorrection'] and meta['CurrentSolverSources']
    rows = WINDOW['verify_probe'](pilot, NATIVE, state[-2], group['ARC'], state, 5, (0, 6))
    np.testing.assert_array_equal(rows[:, 1], [0., 0., 0., 6., 6., 6.])
    np.testing.assert_array_equal(rows[:3, 2], rows[3:, 2])
    np.testing.assert_array_equal(rows[:, 5], [1., 1., 0., 1., 1., 1.])
    direct = np.loadtxt(case / 'TestYieldTurnForecast.csv', delimiter=',', ndmin=2)
    np.testing.assert_array_equal(rows[:, 0], direct[:, 0])
    np.testing.assert_array_equal(direct[:, 1], [0., 0., 0., 1., 1., 0.])
    assert sum(direct[:3, 4]) >= 100. and sum(direct[3:, 4]) < 10.
    assert np.all(direct[:, 3] >= direct[:, 2])
    predictions = list(iter_unpack('<id' + 'd' * (2 * size), (case / 'TestPhasePredictions.bin').read_bytes()))
    assert len(predictions) == len(rows)
    anchor = state[-2][-1, 2:]
    for row, (index, guess, *fields) in zip(rows, predictions):
        seed, phase = np.array(fields).reshape((2, size))
        assert index == row[0]
        np.testing.assert_allclose(guess, row[3], atol=1.e-10, rtol=0.)
        np.testing.assert_allclose(phase @ (seed - anchor), row[2], atol=1.e-12, rtol=0.)
        if row[1] == 6.:
            np.testing.assert_allclose(seed - anchor, 1000. * row[2] * motion, atol=1.e-8, rtol=1.e-6)
            np.testing.assert_allclose(guess, anchor_factor + 1000. * row[2] * rate, atol=1.e-9, rtol=0.)
    old_axis = np.array(predictions[0][2 + size:])
    cosine = float(1000. * (old_axis @ motion))
    assert .35 < cosine < .40
    for direction in (0., 6.):
        mask = rows[:, 1] == direction
        print(f'Направление {int(direction)}. Равновесий {sum(rows[mask, 5])}, '
              f'прямых проверок {sum(direct[mask, 1])}, время {sum(direct[mask, 3] - direct[mask, 2]):.3f} с.')
    return rows, direct


def main():
    """Проверяет эксперимент по заархивированным полям на исходной истории."""
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        group, initial, ref = STUDY['load_study'](root)
        state = group['ARC']['original_history'](initial, ref, 48)
        verify_turn(root / STUDY['HOLLOW']['BASE']['PILOT'], group, state)


if __name__ == '__main__':
    main()
