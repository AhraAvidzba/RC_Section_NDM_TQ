"""ДЛЯ ТЕСТОВ. Сверяет допустимость коротких оконных поправок Qx."""

import argparse
import csv
from io import StringIO
import json
import math
import os
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
COMMON = run_path(str(HERE / 'Test-CoupledAnnulusQxRegrowth.py'))
FIXTURES = COMMON['FIXTURES']


def read_audit(archive, folder, energy, corrected):
    """Проверяет, что VBA испытывал одно внешнее поле на исходной опоре."""
    data = archive.read(f'{folder}/TestEnvelopeSeedAuditInput.bin')
    count, width, factor, step = struct.unpack_from('<2i2d', data)
    sample = json.loads(energy.read('External/Energy687.json'))['accepted'][0]
    fields = COMMON['READ'](energy.read('External/Energy756.bin'))
    assert (count, factor, step) == (687, sample['lam'], sample['step'] / 1000.)
    np.testing.assert_array_equal(np.frombuffer(data[24:], '<f8', count=width), fields[687, 2:])
    table = archive.read(f'{folder}/TestEnvelopeSeedAudit.tsv').decode('cp1251')
    row, = csv.DictReader(StringIO(table), delimiter='\t')
    assert all(row[key] == '1' for key in ('in_window', 'force_ready', 'energy_rise'))
    assert 0. < float(row['equilibrium']) <= 1. and 0. < float(row['material']) <= 1.
    assert math.isclose(float(row['equilibrium']), .9917141568, rel_tol=1.e-7)
    assert row['window_ready'] == str(int(corrected))
    if corrected:
        assert math.isclose(float(row['window_factor']), factor, rel_tol=1.e-13)
        assert float(row['correction']) == 0.
    return row


def verify(archive, energy):
    """Сверяет опыт передачи равновесия и автономный переход с той же опоры."""
    prefix = energy.read('Native687/TestReplayInput.bin')
    stock = read_audit(archive, 'NativeAudit', energy, corrected=False)
    corrected = read_audit(archive, 'NativeAffineAudit', energy, corrected=True)
    assert float(stock['initial_norm']) > 1. and stock['initial_norm'] == corrected['initial_norm']
    raw = archive.read('NativeClosest/TestFollowedWorksheetBranch.bin')
    assert raw[8:len(prefix)] == prefix[8:]
    fields = COMMON['READ'](raw)
    manifest = json.loads(archive.read('NativeClosest/NativeRun.json'))
    assert manifest['ClosestFeasibleWindowSeed'] and manifest['FollowRecordedWorksheet']
    table = archive.read('NativeClosest/TestFollowedWorksheetSummary.tsv').decode('cp1251')
    result, = csv.DictReader(StringIO(table), delimiter='\t')
    assert int(result['fields']) == len(fields) == 695 and result['confirmed'] == '0' and result['status'] == '11'
    assert math.isclose(float(result['last']), fields[-1, 1], rel_tol=1.e-13)
    table = archive.read('NativeClosest/TestConditionedEnvelopeWindow.csv').decode('cp1251')
    accepted = [row for row in csv.reader(StringIO(table)) if row[5] == '1']
    assert [int(row[0]) for row in accepted] == list(range(687, 695))
    for row in accepted:
        assert math.isclose(float(row[6]), fields[int(row[0]), 1], rel_tol=1.e-13)
    independent = [json.loads(row) for row in archive.read('External/AffineCorrection.jsonl').splitlines()]
    small, = [row for row in independent[1:] if row['reactions'] and row['radius'] == .15 and row['target'] == .999]
    pure, = [row for row in independent[1:] if row['reactions'] and row['radius'] == 0. and row['target'] is None]
    assert small['status'] == 0 and small['use'] <= 1. < small['projected'] and small['correction'] < .001
    assert pure['status'] == 0 and pure['use'] > 1.
    return fields


def replay(fields):
    """Проверяет восемь нативных шагов в OpenSees на той же принятой истории."""
    runner = run_path(str(HERE / 'Run-CoupledAnnulusExternalContinuation.py'))
    witness = runner['OPERATORS']['test_operators']()
    witness['OPS'].logFile(os.devnull, '-noEcho')
    grid, material, limit, section = runner['read_isolated_operators'](witness)
    with ZipFile(runner['REFERENCE']) as reference:
        inputs = json.loads(reference.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
    offset, direction = runner['load_path'](inputs, grid[1], 16)
    law = witness['Equilibrium'](section, material, limit, direction)
    law.witness = witness['CompressionWitness'](witness['OPS'], section, material, limit)
    largest_use = 0.
    largest_compression = 0.
    try:
        for index, row in enumerate(fields):
            coordinates = law.coordinates(row[2:])
            if index >= 687:
                target = row[0] * offset + row[1] * direction
                result = law.evaluate(coordinates, target, verify=True)
                weak = law.linear @ coordinates - law.load @ target
                weak += np.einsum('spci,spc->i', law.weights, law.material.sigma)
                weak += law.reaction @ row[-law.reaction.shape[1]:]
                use = max(np.max(abs(weak)), result['force_error']) / result['tolerance']
                assert use <= 1. and np.max(abs(law.gauge @ row[2:2 + section.physical])) <= result['tolerance'] / 30000.
                measures = law.criteria(coordinates)
                assert all(0. <= value <= 1. for value in measures.values())
                largest_use = max(largest_use, use)
                largest_compression = max(largest_compression, measures['concrete'])
            law.commit(coordinates)
    finally:
        witness['OPS'].wipe()
    print(f'Независимый повтор VBA: 8 новых полей, невязка до {largest_use:.6f} допуска, '
          f'сжатие бетона до {largest_compression:.6%} предельного значения.')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive', nargs='?', type=Path, default=FIXTURES / 'CoupledAnnulusQxWindowFeasibility20261221.zip')
    parser.add_argument('--replay', action='store_true', help='Вновь проверить новые поля в OpenSees.')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для сверки необходимы включённые проверки assert.')
    with ZipFile(args.archive) as archive, ZipFile(FIXTURES / 'CoupledAnnulusQxEnvelopeAudit20261221.zip') as energy:
        fields = verify(archive, energy)
    if args.replay:
        replay(fields)
    print(f'Оконное продолжение VBA: 8 новых полей, последнее λ = {fields[-1, 1]:.6f}.')


if __name__ == '__main__':
    main()
