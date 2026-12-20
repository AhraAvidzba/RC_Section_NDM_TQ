"""ДЛЯ ТЕСТОВ. Сверяет два холодных расчёта кольца при масштабировании Qy."""

import json
from math import isclose, isfinite
from pathlib import Path
import re
from struct import Struct, unpack_from
from zipfile import ZipFile


FIXTURES = Path(__file__).resolve().parents[2] / 'tests' / 'fixtures'
ARCHIVE = FIXTURES / 'CoupledAnnulusQyCold20261220.zip'
SOURCE_SHA = 'B8ADD0B448F91965F5FF1FEF819B62F8F44577D0B0AB5E9B39EED6E04BBCFC43'
NUMBER = r'([-+]?\d+(?:\.\d*)?(?:[Ee][-+]?\d+)?)'


def read_states(data):
    count, width = unpack_from('<2i', data)
    assert count > 0 and width > 0
    rows = list(Struct(f'<{width + 2}d').iter_unpack(data[8:]))
    assert len(rows) == count and all(isfinite(value) for row in rows for value in row)
    assert any(row[:2] == (1., 1.) for row in rows)
    return rows


def read_case(archive, reference, mode, budget):
    case = f'{mode}-32-1'
    passport = json.loads(archive.read(f'{case}/NativeRun.json'))
    report = archive.read(f'{case}/RC_Section_NDM_execution_report.txt').decode('utf-16')
    states = read_states(archive.read(f'{case}/TestAcceptedBranch.bin'))
    result = passport['Strength']
    assert passport['ReadOnly'] and passport['CurrentSolverSources'] and passport['CurrentColdPhaseCore']
    assert passport['SourceSHA256'] == SOURCE_SHA and passport['SearchSeconds'] == budget
    assert passport['CoreWindowContinuation'] and passport['LoadMinimaxProjectionCheck'] == 'OK'
    assert passport['WorksheetPath'] == {
        'Mask': 32, 'Flags': [0, 0, 0, 0, 0, 1], 'Loads': reference['loadsAtPoint'],
        'DropPercent': 5 if mode == 'peak' else None,
    }
    assert 'фактически силовых точек 100' in report
    assert 'Бетонных элементов: 404.' in passport['Formation']
    assert 'Стержней арматуры: 16.' in passport['Formation']
    elements = [f'C{i}' for i in range(1, 405)] + [f'R{i}' for i in range(1, 17)]
    assert passport['StrengthFieldElements'] == elements
    assert result[29] == 'OK' and result[35] == 'λ*Qy'
    status = result[51]
    assert status in ('OK', 'TimeOut', 'NumFail') and f'Итоговый статус: {status}' in report
    duration = re.search(fr'Расчётное время связанного сочетания: {NUMBER} с из {NUMBER} с', report)
    assert duration and float(duration[2]) == budget
    seconds = float(duration[1])
    assert 0 < seconds <= budget + 1 and (status != 'OK' or seconds < budget)

    peak = max(row[1] for row in states if row[0] == 1.)
    loads = reference['loadsAtPoint']
    if status == 'OK':
        assert passport['CapacityFieldElements'] == elements
        assert isclose(result[37], peak, rel_tol=1.e-12)
        assert all(isclose(solved, expected, abs_tol=1.e-8, rel_tol=1.e-12)
                   for solved, expected in zip(result[38:44], [*loads[:5], loads[5] * peak], strict=True))
    else:
        assert passport['CapacityFieldElements'] == []
        assert all(value is None for value in [*result[37:44], result[50]])
    return states, peak, status, seconds, report


def main():
    with ZipFile(FIXTURES / 'CircleOpening20261219.zip') as source, ZipFile(ARCHIVE) as archive:
        reference = json.loads(source.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
        assert reference['geometryFixture'] == 'Annulus' and reference['actualForcePointCount'] == 100
        assert reference['offset'] == [15., -20.] and reference['hoopSpacing'] == 37.5
        assert reference['compressionLimit'] == .0035 and reference['steelLimits'] == [.025] * 4
        fast, peak, status, seconds, report = read_case(archive, reference, 'peak', 120)
        assert status == 'OK' and 'подтверждённый спадом lambda на 5%' in report
        drop = re.search(fr'После пика {NUMBER} достигнуто {NUMBER}\. '
                         fr'Неопределённости равновесий {NUMBER} и {NUMBER}', report)
        assert drop
        recorded_peak, right, left_radius, right_radius = map(float, drop.groups())
        assert isclose(recorded_peak, peak, rel_tol=1.e-12) and isclose(right, fast[-1][1], rel_tol=1.e-12)
        assert 0 < right + right_radius <= .95 * (peak - left_radius)

        full, full_peak, full_status, full_seconds, full_report = read_case(archive, reference, 'full', 240)
        assert full_status == 'TimeOut' and 'предел деформаций не достигнут' in full_report
        assert full[:len(fast)] == fast and len(full) > len(fast)
        assert isclose(peak, 121.897044842849, rel_tol=1.e-12)
        assert isclose(full_peak, 166.96841036354348, rel_tol=1.e-12)
        assert peak < .85 * full_peak and full[-1][1] == full_peak
        print(f'Кольцо λ*Qy. Быстрый: {status}, λ = {peak:.9f}, {len(fast)} полей, {seconds:.2f} с.')
        print(f'Полный: {full_status}, максимум λ = {full_peak:.9f}, {len(full)} полей, {full_seconds:.2f} с.')


if __name__ == '__main__':
    main()
