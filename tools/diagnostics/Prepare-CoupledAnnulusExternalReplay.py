"""ДЛЯ ТЕСТОВ. Добавляет реакции линейных связей к полям для проверки в VBA."""

import argparse
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path
from runpy import run_path
from struct import pack
from zipfile import ZipFile

import numpy as np


CONTINUATION = run_path(str(Path(__file__).with_name('Run-CoupledAnnulusExternalContinuation.py')))


def prepare(folder, archive, member, output, masked=False, zero_boundary=False):
    witness = CONTINUATION['OPERATORS']['test_operators']()
    witness['OPS'].logFile(os.devnull, '-noEcho')
    if masked:
        grid, material, limit, section, original, offset, direction, digest = CONTINUATION['read_native_case'](
            folder, witness, isolated=False)
    else:
        grid = witness['DATA']['read_grid'](folder / 'TestHollowGrid100.bin')
        material, limit = witness['DATA']['read_material'](folder / 'TestHollowMaterial.bin')
        section = witness['REBALANCE']['Operator'](folder / 'TestHollowEquations.bin', grid)
        original = np.array(CONTINUATION['REPLAY']['read_states']((folder / 'TestReplayInput.bin').read_bytes()))
        with ZipFile(CONTINUATION['REFERENCE']) as reference:
            inputs = json.loads(reference.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
        offset, direction = CONTINUATION['load_path'](inputs, grid[1])
    with ZipFile(archive) as evidence:
        result = json.loads(evidence.read(f'{member}.json'))
        fields = np.load(BytesIO(evidence.read(f'{member}.npy')), allow_pickle=False)
    if masked:
        assert result['masked_branch_sha256'] == digest
        np.testing.assert_array_equal(result['fixed_loads'], offset)
        np.testing.assert_array_equal(result['load_direction'], direction)
    anchor = result['start_history']
    states = result['accepted']
    if not 0 < anchor <= len(original) or not states or fields.shape != (len(states) + 1, section.physical):
        raise ValueError('Недостаточно данных для непрерывной записи истории.')
    assert original[anchor - 1, 0] == 1.
    np.testing.assert_allclose(fields[0], original[anchor - 1, 2:2 + section.physical], rtol=1.e-9, atol=1.e-14)
    np.testing.assert_allclose(result['start_lambda'], original[anchor - 1, 1], rtol=1.e-12)
    if zero_boundary:
        # Продлеваем последнюю принятую секущую до конца диапазона управления.
        # Длина пробы ограничена предыдущим шагом. Равновесие проверяется при λ = 0.
        if not masked or len(states) < 2:
            raise ValueError('Граничная проба требует двух последовательных полей расчёта по маске.')
        previous, last = (state['lam'] for state in states[-2:])
        if not 0. < last <= previous - last:
            raise ValueError('Нулевая переменная нагрузка должна лежать в пределах следующего секущего шага.')
        field_at_zero = fields[-1] + (last / (previous - last)) * (fields[-1] - fields[-2])
        fields = np.vstack((fields, field_at_zero))
        states = [*states, {'lam': 0.}]
    law = witness['Equilibrium'](section, material, limit, direction)
    reaction_inverse = np.linalg.pinv(law.reaction)
    external = []
    boundary = None
    try:
        for tensor in grid[-1][:anchor]:
            law.material.response(tensor, accept=True)
        for field, state in zip(fields[1:], states, strict=True):
            coordinates = law.coordinates(field)
            factor = state['lam']
            target = offset + factor * direction
            check = law.evaluate(coordinates, target, verify=True)
            raw = (law.linear @ coordinates - law.load @ target
                   + np.einsum('spci,spc->i', law.weights, law.material.sigma))
            reaction = -reaction_inverse @ raw
            weak = np.max(abs(raw + law.reaction @ reaction))
            assert max(weak, check['force_error']) <= check['tolerance']
            assert np.max(abs(law.gauge @ field)) <= check['tolerance'] / 30000.
            if zero_boundary and factor == 0.:
                measures = law.criteria(coordinates)
                assert max(measures.values()) <= 1.
                boundary = dict(weak=weak, force_error=check['force_error'], tolerance=check['tolerance'], material=measures)
            external.append(np.r_[1., factor, field, reaction])
            law.commit(coordinates)
    finally:
        witness['OPS'].wipe()

    rows = np.vstack((original[:anchor], external)).astype('<f8', copy=False)
    payload = pack('<2i', len(rows), section.n) + rows.tobytes()
    with output.open('xb') as file:
        file.write(payload)
    proof = dict(prefix=anchor, external=len(external), count=len(rows), degree_count=section.n,
                 sha256=sha256(payload).hexdigest(), maximum_lambda=max(row[1] for row in rows if row[0] == 1.))
    if boundary is not None:
        proof['zero_boundary'] = boundary
    print(json.dumps(proof))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    parser.add_argument('archive', type=Path)
    parser.add_argument('member')
    parser.add_argument('output', type=Path)
    parser.add_argument('--masked', action='store_true', help='Читает исходную историю холодного расчёта по маске.')
    parser.add_argument('--zero-boundary', action='store_true', help='Проверяет последнюю секущую при нулевой переменной нагрузке.')
    args = parser.parse_args()
    prepare(args.folder, args.archive, args.member, args.output, masked=args.masked, zero_boundary=args.zero_boundary)


if __name__ == '__main__':
    main()
