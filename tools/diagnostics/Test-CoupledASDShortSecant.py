"""ДЛЯ ТЕСТОВ. Сверяет восстановление ширины секущей на холодных историях ASD."""

import argparse
import json
import os
from pathlib import Path
from runpy import run_path
import struct
from zipfile import Path as Entry, ZipFile


HERE = Path(__file__).resolve().parent
FIXTURES = HERE.parents[1] / 'tests' / 'fixtures'
CASES = ('QyFull', 'QyFast', 'Control59')
FIELDS = 'TestMixedFullBranch1.bin'


def load(archive, name):
    """ДЛЯ ТЕСТОВ. Читает машинный протокол из проверяемого архива."""
    return json.loads(archive.read(name))


def verify_saved(archive):
    """ДЛЯ ТЕСТОВ. Проверяет общую историю, завершение и границы признанного результата."""
    assert archive.testzip() is None
    raw = archive.read('Traced/QyFull/' + FIELDS)
    baseline = archive.read('Traced/Baseline/' + FIELDS)
    assert struct.unpack_from('<ii', raw) == (100, 60)
    steps = struct.Struct('<62d')
    earlier = list(steps.iter_unpack(baseline[8:]))
    corrected = list(steps.iter_unpack(raw[8:]))
    count = 93
    assert raw[8:8 + count * steps.size] == baseline[8:8 + count * steps.size]
    assert corrected[count] != earlier[count]
    assert 0.6 < corrected[97][1] - earlier[97][1] < 0.7

    for label in CASES:
        path = 'Traced/' + label + '/'
        proof, = load(archive, path + 'OpenSees.json')
        assert all(point['accepted'] and point['ratio'] <= 1. and max(point['material'].values()) <= 1.
                   for point in proof['proof'])
        if label == 'Control59':
            assert load(archive, path + 'Status.json')['status'] == 'OK'
            assert .99 <= proof['material_at_end']['concrete'] <= 1.

    full = load(archive, 'Clean/QyFull/Status.json')
    fast = load(archive, 'Clean/QyFast/Status.json')
    assert full['status'] == 'TimeOut' and full['factor'] is None and full['efforts'] == [None] * 6
    assert fast['status'] == 'OK' and '5%' in fast['reason']
    assert fast['actual_points'] == full['actual_points'] == [100]
    full_report = archive.read('Clean/QyFull/RC_Section_NDM_execution_report.txt').decode('utf-16')
    assert 'Укрупнение короткой секущей: 3 из 4 проб.' in full_report
    for label, status in (('QyFull', full), ('QyFast', fast)):
        key = label + '/Curve.json'
        _, curve = load(archive, 'Clean/' + key)
        _, trace = load(archive, 'Traced/' + key)
        assert curve == trace[:len(curve)] and status['matched_chart_points'] == len(curve)
        assert status['achieved'] == max(factor for _, factor in curve)
    _, fast_curve = load(archive, 'Clean/QyFast/Curve.json')
    assert fast_curve[-1][1] <= .95 * fast['factor']

    with ZipFile(FIXTURES / 'CoupledRectangleShearReboundMaterial20261222.zip') as reference:
        for name in ('Control59/Curve.json', 'Control59/' + FIELDS):
            assert archive.read('Traced/' + name) == reference.read(name)


def replay(archive, paths=tuple('Traced/' + label + '/' for label in CASES)):
    """ДЛЯ ТЕСТОВ. Воспроизводит шесть усилий и материалы без запуска книги и диска D."""
    import numpy as np

    methods = run_path(str(HERE / 'Run-CoupledAnnulusExternalContinuation.py'))
    check_material = run_path(str(HERE / 'Test-CoupledAnnulusMaterialReplay.py'))['check_material']
    clean_geometry = run_path(str(HERE / 'Test-CoupledRectangleSingles.py'))['test_geometry']
    witness = methods['OPERATORS']['test_operators']()
    ops = witness['OPS']
    with ZipFile(FIXTURES / 'CoupledStandardReboundFollowup20261218.zip') as source:
        prefix = 'Reference/Rectangle/'
        files = Entry(source) / prefix
        grid = witness['DATA']['read_grid'](files / 'TestHollowGrid100.bin')
        material, limit = witness['DATA']['read_material'](files / 'TestHollowMaterial.bin')
        section = witness['REBALANCE']['Operator'](files / 'TestHollowEquations.bin', grid)
        geometry = clean_geometry(load(source, prefix + 'GeometryReadback.json'))
    for path in paths:
        label = path.rstrip('/').rsplit('/', 1)[-1]
        assert clean_geometry(load(archive, path + 'GeometryReadback.json')) == geometry
        inputs = load(archive, path + 'InputToResults.json')
        reference = {**inputs, 'offset': (grid[1] + np.array(inputs['offset'])).tolist()}
        offset, direction = methods['load_path'](reference, grid[1], inputs['mask'])
        law = witness['Equilibrium'](section, material, limit, direction)
        law.witness = witness['CompressionWitness'](ops, section, material, limit)
        scale = np.max(abs(law.reaction), axis=0)
        states = methods['REPLAY']['read_states'](archive.read(path + FIELDS))
        saved = load(archive, path + 'OpenSees.json')
        if isinstance(saved, list):
            saved, = saved
        assert len(states) == saved['count']
        ops.logFile(os.devnull, '-noEcho')
        try:
            for state, prior in zip(states, saved['proof'], strict=True):
                fraction, factor, *field = state
                target = fraction * offset + factor * direction
                coordinates = law.coordinates(np.array(field))
                check = law.evaluate(coordinates, target, verify=True)
                check = methods['verify_weak_reactions'](law, coordinates, target, check, scale, lambda: None)
                maximum = max(check['weak'], check['force_error']) / check['tolerance']
                assert maximum <= 1., (label, prior['index'], maximum)
                use = check_material(law, coordinates)
                np.testing.assert_allclose(list(use.values()), list(prior['material'].values()), atol=1.e-11, rtol=0.)
                law.commit(coordinates)
        finally:
            ops.wipe()
        print(label, len(states), 'OpenSees')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--fixture', type=Path, default=FIXTURES / 'CoupledRectangleShortSecant20261222.zip')
    parser.add_argument('--native', action='store_true')
    args = parser.parse_args()
    with ZipFile(args.fixture) as archive:
        verify_saved(archive)
        print('Сохранённые истории ASD проверены.')
        if args.native:
            replay(archive)
