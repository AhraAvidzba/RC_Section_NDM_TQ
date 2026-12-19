"""ДЛЯ ТЕСТОВ. Проверяет промежуточные фазы у первого спада круглой ветви ASD."""

import argparse
import json
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


TOOLS = Path(__file__).parent
PROOF = run_path(str(TOOLS / 'Test-CoupledASDCirclePeakCompressionSwitch.py'))
PHASE = run_path(str(TOOLS / 'Test-CoupledASDProjectedPhase.py'))
GUIDE, NATIVE, CASE = (PROOF[name] for name in ('GUIDE', 'NATIVE', 'CASE'))
FRACTIONS = (.25, .5, .75)
PREFIXES = (50, 51, 52)


def probe(engine, model, base, tail, basis, sample):
    """Использует хорду только как прогноз, корректирует поле на заданной фазовой плоскости."""
    center = base + sample * (tail - base)
    width = float(model.b.axis @ (center - base)[:model.n])
    assert width > 0.
    guess = PHASE['projected_seed'](model, center, basis, width)
    row, field = PHASE['correct'](model, engine['A'], center, basis, width, guess, 48)
    if not row['accepted']:
        row, field = PHASE['correct'](model, engine['A'], center, basis, width, np.zeros(basis.shape[1]), 48)
    row['fraction'], row['width'] = sample, width
    row['uncertainty'], row['floor'] = estimate(model, field) if row['accepted'] else (None, None)
    return row


def estimate(model, field):
    """Вычисляет неопределённость нагрузки и нижний вклад абсолютного допуска."""
    try:
        data = PROOF['ADJOINT']['SENSITIVITY'](model, field)
    except np.linalg.LinAlgError:
        return None, None
    return float(sum(data[4])), float(sum(abs(data[3])) * (.0001 / model.b.tol))


def verify(root, input_path, engine, reference):
    """Проверяет сохранённые пробные поля без повторной оптимизации."""
    NATIVE['load_runs'](root, PROOF['ARCHIVE'])
    case = root / PROOF['COLD'] / CASE
    history = GUIDE['SENS']['DATA']['ORDER']['fields'](case)
    data = GUIDE['read'](input_path)
    assert data['peak'] == float(max(history[:52, 1])) and data['threshold'] == .95 * data['peak']
    assert [(row['prefix'], row['fraction']) for row in data['rows']] == [
        (prefix, fraction) for prefix in PREFIXES for fraction in FRACTIONS]
    for row in data['rows']:
        prefix = row['prefix']
        _, *inputs = engine['A']['PAIR']['load_states'](case, reference, prefix)
        model = engine['T']['model'](inputs)
        base, _, _ = PHASE['phase_coordinates'](model, inputs[-1])
        tail = model.coordinates(history[prefix, 2:], history[prefix, 1])
        width = row['fraction'] * (model.b.axis @ (tail - base)[:model.n])
        field = model.coordinates(row['field'], row['factor'])
        result = engine['A']['inspect'](model, field)
        np.testing.assert_allclose([row['width'], model.b.axis @ (field - base)[:model.n]], width, atol=1.e-10)
        assert row['accepted'] and row['factor'] > 0. and result['cosine'] >= .5 and result['length'] <= 2 * width
        assert max(*result['equilibrium'].values(), result['concrete'], result['longitudinal'], result['hoop']) <= 1.
        error, floor = estimate(model, field)
        np.testing.assert_allclose([error, floor], [row['uncertainty'], row['floor']], rtol=2.e-6, atol=1.e-8)
        assert data['threshold'] - row['factor'] < floor
    print(f'Проверено {len(data["rows"])} промежуточных равновесий. При их касательных спад 5 % не подтверждается.')


def main(output):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PROOF['ARCHIVE'])
        case = root / PROOF['COLD'] / CASE
        reference = root / 'Singles/Circle/full/Tplus'
        history = GUIDE['SENS']['DATA']['ORDER']['fields'](case)
        peak = float(max(history[:52, 1]))
        threshold = .95 * peak
        rows = []
        for prefix in PREFIXES:
            _, *inputs = engine['A']['PAIR']['load_states'](case, reference, prefix)
            model = engine['T']['model'](inputs)
            base, _, basis = PHASE['phase_coordinates'](model, inputs[-1])
            tail = model.coordinates(history[prefix, 2:], history[prefix, 1])
            for sample in FRACTIONS:
                row = probe(engine, model, base, tail, basis, sample)
                row['prefix'] = prefix
                uncertainty = row['uncertainty']
                row['margin_at_exact_peak'] = None if uncertainty is None else threshold - row['factor'] - uncertainty
                print(f'{prefix}+{sample:.2f} λ={row["factor"]:.6f}, равновесие {row["accepted"]}, '
                      f'неопределённость {uncertainty}, запас {row["margin_at_exact_peak"]}', flush=True)
                rows.append(row)
        with output.open('x', encoding='utf-8') as stream:
            json.dump(dict(peak=peak, threshold=threshold, rows=rows), stream, ensure_ascii=False, indent=2, allow_nan=False)
            stream.write('\n')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out', type=Path, required=True, help='Новый JSON журнала проб.')
    main(parser.parse_args().out)
