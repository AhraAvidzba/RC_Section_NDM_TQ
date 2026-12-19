"""ДЛЯ ТЕСТОВ. Сверяет прогнозы нагрузки при одном поле и фазе сжатия."""

import argparse
import json
from pathlib import Path
from runpy import run_path
from struct import pack_into, unpack_from
from tempfile import TemporaryDirectory

import numpy as np
from scipy.optimize import brentq, linprog


PROGRESS = run_path(str(Path(__file__).parents[1] / 'Test-CoupledASDHollowPhaseProgress.py'))
BASE, PREPARE, NATIVE, GUIDE = (PROGRESS[name] for name in ('BASE', 'PREPARE', 'NATIVE', 'GUIDE'))


def balance_resultants(model, initial, width):
    """Минимизирует невязку шести усилий внутри лучшего доступного слабого остатка."""
    residual = model.evaluate(initial)[4]
    slope = model.mechanical_jacobian(initial)[:, model.n]
    minimax = model.balance_load(initial, width)
    ceiling = np.max(abs(model.evaluate(minimax)[4])) + 1.e-8
    active = np.r_[np.zeros(len(residual)-6), np.ones(6)]
    bounds = ceiling * (1.-active)
    matrix = np.column_stack((np.r_[slope, -slope], -np.tile(active, 2)))
    solved = linprog([0., 1.], A_ub=matrix,
                     b_ub=np.r_[bounds-residual, bounds+residual],
                     bounds=[(-2.*width, 2.*width), (0., None)], method='highs')
    assert solved.success
    improved = initial.copy()
    improved[model.n] += solved.x[0]
    return improved


def compare(destination):
    """Готовит для VBA общий прогноз поля с предварительно подобранным множителем."""
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREPARE['EXPERIMENT'])
        NATIVE['load_runs'](root, PROGRESS['ARCHIVE'])
        reference = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', reference, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        group = PREPARE['load_group_code'](root / 'Checks')
        normalized = root / 'Hollow34StepEconomy20261219/Normalized'
        section, law, dense, offset, direction, states, _ = group['ARC']['original_history'](
            normalized / 'Cases/full-34-1', reference, 48)
        model, scale = PROGRESS['compression_model'](group, section, law, dense, offset, direction, states)
        packet = root / BASE['PILOT'] / 'HollowPhaseQuarter/docs/regression'
        packet_data = bytearray((packet / 'HollowCompressionProbe.bin').read_bytes())
        magic, degrees, count, _, width, before, aim, guess, _ = unpack_from('<4i5d', packet_data)
        assert magic == PREPARE['MAGIC'] and count == len(model.indices)
        forecast = np.frombuffer(packet_data[56+16*count:], '<f8').reshape((2, degrees))[0]
        source = states[-1, 2:]
        anchor_factor = float(states[-1, 1])
        target = (before + .25*(aim - before)) / dense.limit
        point = int(model.indices[0])

        def candidate(length):
            return model.coordinates(source + length*(forecast-source), anchor_factor + length*(guess-anchor_factor))

        fraction = brentq(lambda length: model.phase_value(candidate(length), point)-target,
                          0., 1., xtol=1.e-13)
        raw = candidate(fraction)
        span = width * 1000. / scale
        balanced = model.balance_load(raw, span)
        resultant = balance_resultants(model, raw, span)
        _, axis, rate, _ = group['ARC']['build'](section, law, dense, offset, direction, states, 'window')
        secant = span * np.r_[axis, rate]
        bracket = brentq(lambda length: model.phase_value(length*secant, point)-target,
                         0., 1.75, xtol=1.e-10)
        canonical = model.balance_load(bracket*secant, span)
        np.testing.assert_array_equal(raw[:model.n], balanced[:model.n])
        np.testing.assert_allclose(raw[:model.n], canonical[:model.n], atol=1.e-8, rtol=0.)
        witness = GUIDE['read'](root / 'Independent/Quarter.json')
        PROGRESS['verify_group'](model, scale, witness, span*scale, target)

        attempts = []
        for name, start in (('interpolated', raw), ('balanced', balanced), ('resultants', resultant),
                            ('window', canonical)):
            _, factor, _, _, residual, _ = model.evaluate(start)
            initial = model.check(start, span, target, point)
            if name == 'window':
                model.solve(start, span, target, point, 5., objective='distance', phase_scale=target-before/dense.limit)
            correction, _ = model.solve(start, span, target, point, 6., phase_scale=target-before/dense.limit)
            result = model.check(correction, span, target, point)
            attempts.append(dict(start=name, predictedLambda=float(factor), initialError=float(np.max(abs(residual))),
                                 initialEquilibrium=initial['equilibrium'],
                                 orientation=float(model.b.axis@start[:model.n]/np.linalg.norm(start[:model.n])),
                                 **result))
            print(f'{name}: прогноз λ = {factor:.9f}, остаток {attempts[-1]["initialError"]:.4f}, '
                  f'после поправки λ = {result["factor"]:.9f}, равновесие {result["equilibrium"]}.', flush=True)

        for name, start in (('Window', canonical), ('Resultants', resultant)):
            field, factor, *_ = model.evaluate(start)
            pack_into('<3d', packet_data, 32, target*dense.limit, factor, witness['factor'])
            packet_data[56+16*count:] = np.asarray((field, witness['field']), dtype='<f8').tobytes()
            trial = destination / name
            trial.mkdir(parents=True, exist_ok=True)
            (trial / 'CondensedPrefix.bin').write_bytes((packet / 'CondensedPrefix.bin').read_bytes())
            (trial / 'HollowCompressionProbe.bin').write_bytes(packet_data)
        (destination / 'BalanceComparison.json').write_text(json.dumps(attempts), encoding='utf-8')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('destination', type=Path)
    compare(parser.parse_args().destination)
