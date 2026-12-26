"""Для тестов. Регистрирует знаковую оценку λ на поле круга, найденном VBA."""

import argparse
import json
from pathlib import Path
from struct import unpack_from
from zipfile import ZipFile

import numpy as np

from coupled_signed_terminal_bound import signed_terminal_bound


FIXTURE = Path(__file__).resolve().parents[2] / 'tests/fixtures/CoupledASDCircle36SignedTerminal20261226.zip'


def native_terms(archive, directory, native_subdir='VBA'):
    """Восстанавливает входы каждой оценки и проверяет её сопряжённую строку."""
    location = f'{directory}/{native_subdir}' if native_subdir else directory
    raw = archive.read(f'{location}/TestMaterialResultantBound.bin')
    tangents = archive.read(f'{location}/TestMaterialResultantTangent.bin')
    offset = tangent_offset = 0
    while offset < len(raw):
        order, weak, factor, floor = unpack_from('<2i2d', raw, offset)
        offset += 24
        residual, weights = np.frombuffer(raw, '<f8', count=2*order, offset=offset).reshape(order, 2).T
        offset += 16*order
        forces = np.frombuffer(raw, '<f8', count=6*(weak+1), offset=offset).reshape(6, weak+1)
        offset += 48*(weak+1)
        assert unpack_from('<id', tangents, tangent_offset) == (order, factor)
        tangent_offset += 12
        matrix = np.frombuffer(tangents, '<f8', count=order**2, offset=tangent_offset).reshape(order, order)
        tangent_offset += 8*order**2
        np.testing.assert_allclose(matrix.T @ weights, np.r_[np.zeros(order-1), 1.], rtol=0., atol=1.e-7)
        yield dict(factor=factor, floor=floor, residual=residual, weights=weights,
                   actual=forces[:, 0], projection=forces[:, 1:].T)
    assert offset == len(raw) and tangent_offset == len(tangents)


def test_shift_sign():
    """Проверяет, что знаковый остаток смещает противоположные границы в разные стороны."""
    result = signed_terminal_bound(1., [0.2, 0.], [2., 3.], [0.2, 0., 0., 0., 0., 0.], [[1., 0., 0., 0., 0., 0.]], .1)
    np.testing.assert_allclose([side['bound'] for side in result['bounds']], [2.7, 1.9], atol=1.e-12)


def test_recorded_states(fixture):
    """Сверяет компактные границы с полными независимыми расчётами и покомпонентной оценкой VBA."""
    with ZipFile(fixture) as archive:
        assert archive.testzip() is None
        saved = json.loads(archive.read('NativeCompact/Summary.json'))
        tight = json.loads(archive.read('StrictVBA/Summary.json'))
        refined = json.loads(archive.read('Refinement/ShortPlane13/Summary.json'))
        for label, recorded in saved.items():
            path = f'NativeCompact/{label}'
            unique = {item['factor']: item for item in native_terms(archive, path)}
            for case in recorded:
                terms = unique[case['factor']]
                result = signed_terminal_bound(terms['floor'], terms['residual'], terms['weights'], terms['actual'],
                                               terms['projection'], case['material_width'])
                fraction = max(side['bound'] for side in result['bounds'])/case['factor']
                np.testing.assert_allclose(fraction, case['relative'], atol=1.e-10, rtol=0.)
        vba = saved['Refined'][0]
        assert vba['shifted_weak'] <= .02 and vba['relative'] <= .02
        np.testing.assert_allclose(vba['relative'], refined['after']['joint'], atol=2.e-6, rtol=0.)
        assert refined['local_replay']['accepted']
        control, accurate, repeated = tight['trials']
        assert all(trial['independent']['accepted'] for trial in (control, accurate, repeated))
        assert accurate['independent']['force_ratio'] < .01
        assert accurate['independent']['factor'] == repeated['independent']['factor']
        for case, trial in zip(saved['Tight'], tight['trials'], strict=True):
            assert case['relative'] <= .02 < case['shifted_weak']
            external = trial['exact']['proof']['relative']
            np.testing.assert_allclose(external, case['relative'], atol=2.e-6, rtol=0.)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('fixture', nargs='?', default=FIXTURE, type=Path)
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для сверки необходимы включённые проверки assert.')
    test_shift_sign()
    test_recorded_states(args.fixture)
    print('PASS: знаковый сдвиг, повтор VBA и независимые границы OpenSees')
