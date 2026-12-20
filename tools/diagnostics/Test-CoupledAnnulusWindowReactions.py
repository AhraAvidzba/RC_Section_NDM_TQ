"""ДЛЯ ТЕСТОВ. Сравнивает реакции связей и направления на повторённой в Excel ветви кольца."""

import argparse
import csv
from io import StringIO
import json
import os
from pathlib import Path
from runpy import run_path
from struct import unpack_from
from zipfile import ZipFile

import numpy as np


CONTINUATION = run_path(str(Path(__file__).with_name('Run-CoupledAnnulusExternalContinuation.py')))
FIXTURES = Path(__file__).resolve().parents[2] / 'tests' / 'fixtures'


def decode_fields(payload):
    """Читает масштабы двух частей нагрузки, поле и реакции из сохранённой траектории."""
    count, width = unpack_from('<2i', payload)
    if count <= 1 or width <= 0 or len(payload) != 8 + count * (width + 2) * 8:
        raise ValueError('Размер записи полей не совпадает с паспортом траектории.')
    return np.frombuffer(payload[8:], '<f8').reshape((count, width + 2))


def audit_reactions(law, offset, direction, rows):
    """Проверяет различие методов на одном и том же деформационном поле и истории."""
    reaction_count = law.reaction.shape[1]
    reaction_inverse = np.linalg.pinv(law.reaction)
    row_norm = np.sum(abs(law.free @ law.free.T), axis=1)
    results = []
    for index, row in enumerate(rows, 1):
        field = row[2:]
        coordinates = law.coordinates(field)
        target = offset * row[0] + direction * row[1]
        check = law.evaluate(coordinates, target, verify=True)
        raw = law.linear @ coordinates - law.load @ target + np.einsum('spci,spc->i', law.weights, law.material.sigma)
        projected = raw - law.reaction @ (reaction_inverse @ raw)
        recorded = raw + law.reaction @ field[-reaction_count:]
        tolerance = check['tolerance']
        projected_norm = float(np.max(abs(projected)))
        np.testing.assert_allclose(projected_norm, check['weak'], atol=1.e-10)
        result = dict(index=index, factor=float(row[1]),
                      weak_least_squares=projected_norm / tolerance,
                      weak_recorded=float(np.max(abs(recorded))) / tolerance,
                      weak_lower_bound=float(np.max(abs(projected) / row_norm)) / tolerance,
                      resultants=check['force_error'] / tolerance)
        # Нижняя граница следует из |(Pr)_i| <= ||P_i||_1 * ||r||_inf.
        assert result['weak_lower_bound'] <= result['weak_recorded'] + 1.e-8
        assert max(result['weak_recorded'], result['resultants']) <= 1. + 1.e-8
        results.append(result)
        law.commit(coordinates)
    return results


def audit_angles(law, external, recorded, shared):
    """Сверяет физическую метрику с VBA и измеряет поворот относительно двух секущих."""
    field = np.array([law.coordinates(row[2:]) for row in external])
    results = []
    for i in range(shared - 1, len(field) - 1):
        outgoing = field[i + 1] - field[i]
        incoming = field[i] - field[i - 1]
        long = field[i] - field[i - 15]
        length = law.norm(outgoing)
        if i + 1 < len(recorded):
            np.testing.assert_allclose(length * .001, float(recorded[i + 1]['distance']), rtol=5.e-9, atol=1.e-14)
        long = long * np.sign(long @ law.metric @ incoming)
        dual = law.metric @ outgoing / length
        recent = float(incoming @ dual / law.norm(incoming))
        results.append(dict(index=i + 2, recent=recent, long=float(long @ dual / law.norm(long)),
                            distance_permille=length, advance_recent_permille=recent * length))
    return results


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive', type=Path, nargs='?', default=FIXTURES / 'CoupledAnnulusPhaseLoadCorrection20261220.zip')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для сверки необходимы включённые проверки assert.')
    witness = CONTINUATION['OPERATORS']['test_operators']()
    witness['OPS'].logFile(os.devnull, '-noEcho')
    grid, material, limit, section = CONTINUATION['read_isolated_operators'](witness)
    try:
        with ZipFile(CONTINUATION['REFERENCE']) as reference, ZipFile(args.archive) as archive:
            inputs = json.loads(reference.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
            passport = json.loads(archive.read('Native60/NativeRun.json'))
            offset, direction = CONTINUATION['masked_load_path'](passport, inputs, grid[1], follow_recorded=True)
            shared = json.loads(archive.read('Rebuilt.json'))['Compression60']['prefix']
            checked = decode_fields(archive.read('Native60/TestReplayInput.bin'))
            external = decode_fields(archive.read('Compression60.bin'))
            np.testing.assert_array_equal(checked, external[:len(checked)])
            tsv = archive.read('Native60/TestRecordedWorksheetFields.tsv').decode('cp1251')
        law = witness['Equilibrium'](section, material, limit, direction)
        reactions = audit_reactions(law, offset, direction, checked)
        angles = audit_angles(law, external, list(csv.DictReader(StringIO(tsv), delimiter='\t')), shared)
        print(json.dumps(dict(prefix=shared, reactions=reactions, angles=angles), indent=2, allow_nan=False))
    finally:
        witness['OPS'].wipe()


if __name__ == '__main__':
    main()
