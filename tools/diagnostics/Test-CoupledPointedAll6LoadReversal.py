"""Для тестов. Сверяет два решателя на повороте нисходящей ветви Pointed All6."""

import argparse
import csv
from hashlib import sha256
import io
import json
import math
import struct
from pathlib import Path
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[2]
FIXTURE = ROOT / 'tests/fixtures/CoupledPointedAll6LoadReversal20261228.zip'


def verify(path):
    with ZipFile(path) as evidence:
        assert evidence.testzip() is None
        native = 'Excel/PointedAll6DirectionalNativeReplay105_20261228/'
        branch = evidence.read(native + 'TestReplayInput.bin')
        summary = json.loads(evidence.read(native + 'NativeRun.json'))
        assert summary['ReadOnly'] and summary['ReplayInputSHA256'].lower() == sha256(branch).hexdigest()
        with ZipFile(io.BytesIO(evidence.read('OpenSees/PointedAll6DirectionalContinuation95_20261228.zip'))) as continuation:
            assert continuation.testzip() is None
            assert branch == continuation.read('Accepted.bin')
        with ZipFile(io.BytesIO(evidence.read('OpenSees/PointedAll6LoadReversal105_20261228.zip'))) as analysis:
            independent, = json.loads(analysis.read('Results.json')).values()

        count, degrees = struct.unpack_from('<ii', branch)
        assert count == 105 and len(branch) == 8 + count * (degrees + 2) * 8
        with io.StringIO(evidence.read(native + 'TestRecordedWorksheetFields.tsv').decode('cp1251')) as source:
            rows = list(csv.DictReader(source, delimiter='\t'))
        assert len(rows) == count
        for i, row in enumerate(rows):
            factor = struct.unpack_from('<d', branch, 16 + 8 * i * (degrees + 2))[0]
            assert int(row['index']) == i + 1 and math.isclose(factor, float(row['factor']), rel_tol=0., abs_tol=1.e-10)
            assert all(0. <= float(row[key]) <= 1. for key in ('equilibrium', 'material', 'steel'))
        assert [row['index'] for row in independent] == list(range(76, count + 1))

        maximum_difference = 0.
        for row in independent:
            reference = rows[row['index'] - 1]
            assert math.isclose(row['factor'], float(reference['factor']), rel_tol=0., abs_tol=1.e-10)
            equilibrium = max(row['equilibrium'].values())
            assert equilibrium <= 1. and max(row['material'].values()) <= 1.
            maximum_difference = max(maximum_difference, abs(equilibrium - float(reference['equilibrium'])))
            assert abs(row['material']['concrete'] - float(reference['material'])) < 1.e-7
            assert row['hoop']['yielding'] == 0 and row['hoop']['weak_norm'] > 0.
            projection = row['load_projection']
            assert abs(sum(projection.values()) - row['factor']) <= 0.04
            assert abs(projection['hoop']) < 1.e-12
        # Отдельный допуск сравнения решателей. Приёмка каждого из них выше требует невязку не больше единицы.
        assert maximum_difference < 1.e-5

        minimum = min(independent, key=lambda row: row['factor'])
        following = [row for row in independent if row['index'] >= minimum['index']]
        rebound = max(following, key=lambda row: row['factor'])
        assert minimum['index'] == 90 and abs(minimum['factor'] - 13.52726886) <= 1.e-7
        assert rebound['index'] == 104 and abs(rebound['factor'] - 15.35721113) <= 1.e-7
        assert independent[-1]['factor'] < rebound['factor']
        assert all(abs(row['material']['concrete'] - .9411230358656498) <= 1.e-9 for row in following)

    return dict(fields=count, compared=len(independent), minimum=minimum['factor'],
                rebound=rebound['factor'], max_equilibrium_difference=maximum_difference)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('fixture', nargs='?', default=FIXTURE, type=Path)
    print(json.dumps(verify(parser.parse_args().fixture), indent=2))
