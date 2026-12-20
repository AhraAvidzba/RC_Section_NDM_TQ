"""ДЛЯ ТЕСТОВ. Готовит направление от принятой истории для локальной пробы VBA."""

import argparse
from pathlib import Path
from runpy import run_path
from struct import pack
from tempfile import TemporaryDirectory

import numpy as np


STUDY = run_path(str(Path(__file__).parents[1] / 'Test-CoupledASDHollowYieldTurn.py'))


def build_packet(group, state):
    """Возвращает только историю, направленное приращение и соответствующий наклон нагрузки."""
    prefix = state[-2]
    model, _ = STUDY['PROGRESS']['compression_model'](group, *state[:-1])
    direction, rate, _ = STUDY['turn_direction'](model, prefix)
    physical = model.b.law.basis @ direction
    coordinate = np.r_[np.linalg.solve(model.b.transform, direction), rate]
    width = 1.e-4  # Возмущение в ‰ для производной геометрических реакций.
    anchor = model.evaluate(np.zeros(model.size))[0]
    probe = model.evaluate(width * coordinate)[0]
    increment = (probe - anchor) / width
    np.testing.assert_allclose(increment[:len(physical)], physical, atol=1.e-8, rtol=0.)
    increment[:len(physical)] = physical
    degrees = prefix.shape[1] - 2
    assert len(increment) == degrees and np.all(np.isfinite(increment)) and np.isfinite(rate)
    history = pack('<2i', len(prefix), degrees) + prefix.astype('<f8', copy=False).tobytes()
    vector = pack('<i2d', degrees, prefix[-1, 1], rate) + increment.astype('<f8', copy=False).tobytes()
    return history, vector


def main():
    """Записывает отдельный вход исследования без готового равновесия за точкой опоры."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--output', type=Path, required=True, help='Новый каталог входных записей.')
    args = parser.parse_args()
    with TemporaryDirectory() as temporary:
        group, initial, ref = STUDY['load_study'](Path(temporary))
        history, vector = build_packet(group, group['ARC']['original_history'](initial, ref, 48))
    args.output.mkdir()
    (args.output / 'CondensedPrefix.bin').write_bytes(history)
    (args.output / 'YieldTurnDirection.bin').write_bytes(vector)
    print(args.output.resolve())


if __name__ == '__main__':
    main()
