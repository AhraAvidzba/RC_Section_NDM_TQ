"""ДЛЯ ТЕСТОВ. Сравнивает чистый Qx с тем же LoadPath при малом постоянном изгибающем моменте."""

import argparse
import json
import os
from pathlib import Path
from runpy import run_path
import shutil
import struct
import subprocess
import sys
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo


HERE = Path(__file__).resolve().parent
SHARED = run_path(str(HERE / 'Check-CoupledSpatialPeakControlCases.py'))
BASE = SHARED['BASE']
SOURCE = BASE / 'Gate1946ASDValidatedPeak_20261201'
LAB = BASE / 'Check1946ASDNearPureShear_20261201'
CASE = 'QxWithSmallFixedMx'
REFERENCE = 'Qx225FirstPeak'
BOOK = SHARED['BOOK']
DIGEST = SHARED['digest']
WRITE = SHARED['write']
RESULT = HERE.parents[1] / 'docs/reports/Coupled6DNearPureShear_2026-12-01.json'


def stage():
    """Копирует входы успешно рассчитанного сдвига, изменяя только Mx при сохранении λ*Qx."""
    plan = json.loads((SOURCE / 'Plan.json').read_bytes())
    assert DIGEST(SOURCE / BOOK) == plan['source_book_sha256'] == 'EC378595C04E49A3EA57F2516BE9FA8C07B5FE461D06C7458F0B226FEFC616DF'
    case = next(c for c in plan['cases'] if c['folder'] == REFERENCE).copy()
    src_inputs = SOURCE / REFERENCE / 'Input'
    inputs = {p.name: DIGEST(p) for p in src_inputs.iterdir() if p.is_file()}
    assert inputs == case['inputs']
    raw = (src_inputs / 'CapacityLoad.bin').read_bytes()
    count, *loads, mode = struct.unpack('<i6di', raw)
    assert count == 6 and loads == [0, 0, 0, 0, 100000, 0] and mode == 5
    section_height_mm = 500.
    relative_moment = 1.e-6
    loads[1] = loads[4] * section_height_mm * relative_moment

    LAB.mkdir(exist_ok=False)
    (LAB / BOOK.parent).mkdir(parents=True)
    (LAB / 'Temp').mkdir()
    (LAB / CASE / 'Native').mkdir(parents=True)
    shutil.copyfile(SOURCE / BOOK, LAB / BOOK)
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), LAB / 'Guard-IsolatedOffice.ps1')
    shutil.copyfile(SOURCE / 'Run-TestASDCleanParityCases.ps1', LAB / 'Run-TestASDCleanParityCases.ps1')
    shutil.copytree(SOURCE / 'tools', LAB / 'tools', ignore=shutil.ignore_patterns('__pycache__'))
    target = LAB / CASE / 'Input'
    shutil.copytree(src_inputs, target)
    (target / 'CapacityLoad.bin').write_bytes(struct.pack('<i6di', count, *loads, mode))
    pins = {p.name: DIGEST(p) for p in target.iterdir() if p.is_file()}
    assert [k for k in pins if pins[k] != inputs[k]] == ['CapacityLoad.bin']
    case.update(folder=CASE, inputs=pins)
    WRITE(LAB / 'Plan.json', dict(source_book_sha256=plan['source_book_sha256'], cases=[case],
                                  reference=REFERENCE, Mx_Nmm=loads[1], h_mm=section_height_mm,
                                  Mx_divided_by_Qx_h=relative_moment, path='λ*Qx', command_units='N,Nmm'))


def report():
    """Сохраняет физический исход отдельно от статуса процесса и сопоставляет амплитуду пика."""
    parse = run_path(str(HERE.parents[1] / 'tmp/material-consistency/Finish-TestASDFullQ225Anchor.py'))['TestCapacity']
    closure = json.loads((LAB / 'ProcessClosure.json').read_bytes())
    assert closure['Stage'] == 'TERMINAL' and closure['AllOwnExcelAbsent']
    trial = parse(LAB, CASE)
    reference = parse(SOURCE, REFERENCE)
    assert reference['has_ultimate'] and reference['lambda_capacity'] > 0.
    details = (LAB / CASE / 'Native/MainCapacity.txt').read_text('utf-8-sig')
    plan = json.loads((LAB / 'Plan.json').read_bytes())
    independent_path = LAB / 'IndependentReturnedPeak.json'
    independent = json.loads(independent_path.read_bytes())[CASE]
    assert independent['lambda_value'] == trial['lambda_capacity']
    assert independent['target'] == [0., plan['Mx_Nmm'], 0., 0., 100000. * trial['lambda_capacity'], 0.]
    assert independent['residual_within_scalar_refinement'] and independent['material_admissible']
    raw = RESULT.parent / 'evidence/Coupled6DQuadrature_2026-11-28/NearPureShear/Native.zip'
    raw.parent.mkdir(exist_ok=True)
    files = [LAB / 'Plan.json', LAB / 'ProcessClosure.json', independent_path]
    for subfolder in ('Input', 'Native'):
        files.extend(p for p in (LAB / CASE / subfolder).iterdir() if p.is_file())
    files.sort()
    if not raw.exists():
        with ZipFile(raw, 'x') as out:
            for path in files:
                entry = ZipInfo(path.relative_to(LAB).as_posix())
                out.writestr(entry, path.read_bytes(), compress_type=ZIP_DEFLATED)
    with ZipFile(raw) as out:
        assert out.testzip() is None
        assert set(out.namelist()) == {p.relative_to(LAB).as_posix() for p in files}
        assert all(out.read(p.relative_to(LAB).as_posix()) == p.read_bytes() for p in files)
    WRITE(RESULT, dict(source_sha=plan['source_book_sha256'], plan_SHA256=DIGEST(LAB / 'Plan.json'),
                       perturbed_inputs=plan['cases'][0]['inputs'], fixed_Mx_Nmm=plan['Mx_Nmm'],
                       Mx_over_Qx_h=plan['Mx_divided_by_Qx_h'], path=plan['path'],
                       reference=reference, perturbed=trial, closure=closure,
                       spatial_attempt='spatial anchor=' in details,
                       scalar_attempt='Скалярная проверка исходных плеч.' in details,
                       restored_before_scalar='Восстановлена исходная ветвь' in details,
                       independent=independent,
                       raw_archive=raw.relative_to(HERE.parents[1]).as_posix(), raw_SHA256=DIGEST(raw),
                       relative_peak_change=(trial['lambda_capacity']/reference['lambda_capacity']-1.
                                             if trial['has_ultimate'] else None)))
    print(reference['lambda_capacity'], trial['status'], trial['lambda_capacity'], trial['solver_seconds'])


def independent():
    """Проверяет возвращённое поле и все шесть усилий с независимым законом ASD в отдельном процессе."""
    memory = run_path(str(HERE / 'Test-CoupledSpatialContinuation.py'))
    assert memory['has_reserve'](memory['memory']())
    env = dict(os.environ, PYTHONDONTWRITEBYTECODE='1', OPENBLAS_NUM_THREADS='1', OMP_NUM_THREADS='1')
    subprocess.run([sys.executable, '-B', __file__, 'point'], env=env, check=True, timeout=60,
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=subprocess.CREATE_NO_WINDOW)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('phase', choices=['stage', 'report', 'independent', 'point'])
    phase = parser.parse_args().phase
    if phase == 'point':
        SHARED['sparse_point'](CASE, LAB, LAB / 'IndependentReturnedPeak.json')
    else:
        {'stage': stage, 'report': report, 'independent': independent}[phase]()
