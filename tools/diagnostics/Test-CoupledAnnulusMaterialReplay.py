"""ДЛЯ ТЕСТОВ. Пересобирает шесть усилий кольца материалом OpenSees ASDConcrete3D."""

import argparse
from csv import DictReader
from hashlib import sha256
import json
from pathlib import Path
from runpy import run_path
from struct import unpack
from zipfile import Path as ArchivePath, ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
FIXTURES = HERE.parents[1] / 'tests' / 'fixtures'
ARCHIVE = FIXTURES / 'CoupledAnnulusQyCutWidth20261220.zip'
QUADRATURE = run_path(str(HERE / 'Test-CoupledHollowQuadrature.py'))
COMPONENTS = ('N', 'Mx', 'My', 'T', 'Qx', 'Qy')


def verify_material(archive, recorded):
    folder = ArchivePath(archive) / 'MaterialReplay'
    proof = json.loads((folder / 'NativeRun.json').read_bytes())
    assert proof['ReadOnly'] and proof['ExportWorksheetMaterialReplay']
    assert proof['ReplayInputSHA256'] == sha256(recorded).hexdigest().upper()
    rows = list(DictReader((folder / 'TestRecordedWorksheetFields.tsv').read_text(encoding='ascii').splitlines(), delimiter='\t'))
    material, limit = QUADRATURE['read_material'](folder / 'TestHollowMaterial.bin')
    grid = QUADRATURE['read_grid'](folder / 'TestHollowGrid100.bin')
    area, length = unpack('<2d', (folder / 'TestWorksheetForceScales.bin').read_bytes())
    concrete_count, center, target_actual, points, steel, strains = grid
    assert (points[:concrete_count, 2] > 0).sum() == 100
    assert limit == .0035 and np.count_nonzero(steel['hoop'] == 0) == 16
    assert len(strains) == len(rows) and area > 0 and length > 0
    np.testing.assert_allclose(center, [0., 0.], atol=1.e-10, rtol=0.)
    scales = area * np.array([1., length, length, length, 1., 1.])
    witness = QUADRATURE['replay'](grid, material, limit, scales)
    actual = np.array([[float(row[key]) for key in COMPONENTS] for row in rows])
    forces = np.array([step['force'] for step in witness['history']])
    np.testing.assert_allclose(target_actual[:, 1], actual[-1], rtol=1.e-12)
    largest_force_difference = float(np.max(np.abs((forces - actual) / scales)))
    compression = witness['terminal']['concrete']['use']
    vba_compression = float(rows[-1]['material'])
    assert largest_force_difference < 1.e-7
    assert int(rows[-1]['kind']) == 2 and abs(compression - vba_compression) < 1.e-7
    print(f'OpenSees. Полей {len(rows)}, максимум разности усилий {largest_force_difference:.3g} МПа, '
          f'сжатие бетона в последнем поле {compression:.8%}.')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--archive', type=Path, default=ARCHIVE)
    args = parser.parse_args()
    with ZipFile(args.archive) as archive:
        verify_material(archive, archive.read('Cold/TestAcceptedBranch.bin'))


if __name__ == '__main__':
    main()
