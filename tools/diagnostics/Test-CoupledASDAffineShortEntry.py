"""ДЛЯ ТЕСТОВ. Сверяет полный предел после короткой обычной поправки при запуске фазового окна ASD."""

import argparse
import json
from pathlib import Path
import re
from runpy import run_path
from struct import Struct, unpack_from
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
FIXTURES = HERE.parents[1] / 'tests' / 'fixtures'
FIELDS = 'TestMixedFullBranch1.bin'
MATERIAL = 'предел деформации бетона при сжатии'
FULL_PATHS = ('Primary/', 'Serial/', 'Control/')


def load(archive, member):
    """ДЛЯ ТЕСТОВ. Читает сохранённые результаты и настройки книги."""
    return json.loads(archive.read(member))


def verify_case(archive, path, *, fast=False):
    """ДЛЯ ТЕСТОВ. Сверяет ввод, статус, шесть предельных усилий и фактическую причину остановки."""
    status = load(archive, path+'Status.json')
    if isinstance(status, list):
        status, = status
    inputs = load(archive, path+'InputToResults.json')
    assert status['status'] == status['direct_status'] == 'OK' and status['confirmed']
    assert status['mask'] == inputs['mask'] and status['actual_points'] == [100]
    assert inputs['actualForcePointCount'] == 100 and inputs['full'] != fast
    assert 0. < status['seconds'] <= status['budget'] == (120 if fast else 240)
    assert inputs['dropPercent'] == (5. if fast else None)
    factor = status['factor']
    for index, (base, actual) in enumerate(zip(inputs['loadsAtPoint'], status['efforts'], strict=True)):
        expected = base * factor if status['mask'] & (1 << index) else base
        assert abs(actual-expected) < 1.e-9
    _, curve = load(archive, path+'Curve.json')
    assert factor == max(point[1] for point in curve)
    report = archive.read(path+'RC_Section_NDM_execution_report.txt').decode('utf-16')
    if fast:
        assert 'спадом lambda на 5%' in status['reason']
        assert curve[-1][1] <= .95*factor
    else:
        assert MATERIAL in report
        match = re.search(r'использование ([\d.]+), ошибка lambda ([\d.E+-]+)\.', report)
        assert match is not None
        use, error = map(float, match.groups())
        assert .99 <= use <= 1. and error <= .02*factor
    return status, curve


def verify_saved(archive):
    """ДЛЯ ТЕСТОВ. Сверяет две холодные истории и отдельно проверяет контрольный предел."""
    assert archive.testzip() is None
    primary = archive.read('Primary/'+FIELDS)
    assert primary == archive.read('Serial/'+FIELDS)
    assert unpack_from('<2i', primary) == (95,60)
    steps = list(Struct('<62d').iter_unpack(primary[8:]))
    with ZipFile(FIXTURES/'CoupledRectangleAffineLoadWindow20261222.zip') as previous:
        prior = previous.read('Compact/'+FIELDS)
        assert unpack_from('<2i', prior) == (94,60)
        assert primary[4:len(prior)] == prior[4:]
    with ZipFile(FIXTURES/'CoupledRectangleShortCrest20261222.zip') as previous:
        assert archive.read('Control/'+FIELDS) == previous.read('Traced/59/'+FIELDS)

    for path in FULL_PATHS:
        status, _ = verify_case(archive, path)
        proof = load(archive, path+'OpenSees.json')
        assert proof['peak'] == status['factor']
        assert .99 <= proof['proof'][-1]['material']['concrete'] <= 1.
        assert all(point['accepted'] and point['ratio'] <= 1. and max(point['material'].values()) <= 1.
                   for point in proof['proof'])
    assert load(archive,'Primary/Curve.json') == load(archive,'Serial/Curve.json')
    full, full_curve = verify_case(archive,'Clean/Full/')
    peak, peak_curve = verify_case(archive,'Clean/Peak/',fast=True)
    assert full['factor'] == steps[-1][1] and full['factor'] == max(step[1] for step in steps)
    assert full_curve == load(archive,'Primary/Curve.json')[1]
    assert peak_curve == full_curve[:len(peak_curve)]
    assert peak['factor'] < full['factor']

    independent = load(archive,'Independent/RectangleAffineShortEntryTerminal54Sensitivity_20261222.json')
    assert independent['factor'] == full['factor']
    local = [item['bounds']['componentwise']['error'] + independent['remainder']
             for item in independent['estimates'] if item['width'] <= 1.e-5]
    assert max(local) <= independent['certified_limit']
    assert max(local) - min(local) < .001


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--fixture',type=Path,default=FIXTURES/'CoupledRectangleAffineShortEntry20261222.zip')
    parser.add_argument('--native',action='store_true')
    args = parser.parse_args()
    with ZipFile(args.fixture) as archive:
        verify_saved(archive)
        print('Полные и быстрые пределы ASD по сохранённым данным подтверждены.')
        if args.native:
            replay = run_path(str(HERE/'Test-CoupledASDShortSecant.py'))['replay']
            replay(archive,FULL_PATHS)
