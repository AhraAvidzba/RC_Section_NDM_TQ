"""ДЛЯ ТЕСТОВ. Измеряет невязку прогнозов Qy на неизменной принятой истории ASD."""

import argparse
import json
from pathlib import Path
from runpy import run_path
from zipfile import Path as ArchivePath, ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
FIXTURES = HERE.parents[1] / 'tests' / 'fixtures'
SCALES = (1., .5, .25, .125, .0625, .03125)


def survey():
    """Сравнивает шесть ширин на одном поле с возможной скалярной поправкой нагрузки."""
    continuation = run_path(str(HERE / 'Run-CoupledAnnulusExternalContinuation.py'))
    witness = continuation['OPERATORS']['test_operators']()
    with ZipFile(FIXTURES / 'CoupledAnnulusQyColdLateMaterial20261220.zip') as archive, \
            ZipFile(FIXTURES / 'CoupledAnnulusQyEarlySecant20261220.zip') as operators, \
            ZipFile(FIXTURES / 'CoupledAnnulusQyTensileProbes20261220.zip') as recent, \
            ZipFile(continuation['REFERENCE']) as reference:
        root = ArchivePath(archive) / 'MaterialReplay'
        grid = witness['DATA']['read_grid'](root / 'TestHollowGrid100.bin')
        material, limit = witness['DATA']['read_material'](root / 'TestHollowMaterial.bin')
        section = witness['REBALANCE']['Operator'](ArchivePath(operators) / 'MaterialReplay/TestHollowEquations.bin', grid)
        states = np.array(continuation['REPLAY']['read_states'](recent.read('TrustOnly/TestAcceptedBranch.bin')))
        inputs = json.loads(reference.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
    offset, direction = continuation['load_path'](inputs, grid[1])
    law = witness['Equilibrium'](section, material, limit, direction)
    law.witness = witness['CompressionWitness'](witness['OPS'], section, material, limit)
    column = np.r_[section.l @ direction * section.row_scale, direction / section.scale]
    results = []
    try:
        for index, (_, factor, *values) in enumerate(states, 1):
            field = np.array(values)
            law.commit(law.coordinates(field))
            if index < 95:
                continue
            increment = field - states[index-2, 2:]
            length = law.norm(law.coordinates(increment))
            load_increment = factor - states[index-2, 1]
            probes = []
            for fraction in SCALES:
                target = offset + (factor + fraction * load_increment) * direction
                trial = field + fraction * increment
                stress = law.material.response(section.b @ trial)
                # Реакции связей берутся из того же прогноза по полной секущей.
                weak = section.g @ trial - section.l @ target + np.einsum('pcd,pc->d', section.w, stress[1])
                gradient = (stress[2] - stress[0]) / (2. * witness['HALF_STATION'])
                weak += np.einsum('pcd,pc->d', section.v, gradient)
                forces = np.einsum('npc,pc->n', section.integrate, stress[1])
                residual = np.r_[weak * section.row_scale, (forces - target) / section.scale]
                tolerance = witness['tolerance'](target, section)
                delta = continuation['center_affine_load'](residual, column, -.01 * factor, .01 * factor)
                centered_tolerance = witness['tolerance'](target + delta * direction, section)
                probes.append(dict(fraction=fraction, width=fraction * length,
                                   ratio=float(np.max(np.abs(residual)) / tolerance),
                                   centered_ratio=float(np.max(np.abs(residual - delta * column)) / centered_tolerance),
                                   load_change=delta))
            results.append(dict(index=index, lmbda=factor, length=length, rows=probes))
    finally:
        witness['OPS'].wipe()
    return results


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    result = survey()
    args.output.write_text(json.dumps(result, indent=2, allow_nan=False) + '\n', encoding='utf-8')
