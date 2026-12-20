"""ДЛЯ ТЕСТОВ. Продолжает принятую ветвь кольца независимым корректором OpenSees."""

import argparse
import json
from pathlib import Path
from runpy import run_path
from types import SimpleNamespace
from zipfile import ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
REFERENCE = HERE.parents[1] / 'tests' / 'fixtures' / 'CircleOpening20261219.zip'
REPLAY = run_path(str(HERE / 'Test-CoupledAnnulusQy.py'))
OPERATORS = run_path(str(HERE / 'Test-CoupledCompositeMyQx.py'))


def load_path(reference, center):
    n, mx, my, torque, qx, qy = np.array(reference['loadsAtPoint']) * [1.e3, 1.e6, 1.e6, 1.e6, 1.e3, 1.e3]
    x, y = np.array(reference['offset']) - center
    offset = np.array([n, mx + n * y, my + n * x, torque - y * qx, qx, 0.])
    direction = np.array([0., 0., 0., x * qy, 0., qy])
    return offset, direction


def run(folder, seconds, maximum_step, anchor_field, jacobian):
    witness = OPERATORS['test_operators']()
    grid = witness['DATA']['read_grid'](folder / 'TestHollowGrid100.bin')
    material, limit = witness['DATA']['read_material'](folder / 'TestHollowMaterial.bin')
    section = witness['REBALANCE']['Operator'](folder / 'TestHollowEquations.bin', grid)
    rows = np.array(REPLAY['read_states']((folder / 'TestReplayInput.bin').read_bytes()))
    trace = rows[:, 1]
    design = int(np.flatnonzero(np.all(rows[:, :2] == 1., axis=1))[0])
    with ZipFile(REFERENCE) as archive:
        reference = json.loads(archive.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
    offset, direction = load_path(reference, grid[1])
    loads = rows[:, 0, None] * offset + trace[:, None] * direction
    np.testing.assert_allclose(loads[-1], grid[2][:, 0], rtol=1.e-12)
    np.testing.assert_allclose(section.b @ rows[:, 2:].T, grid[-1].transpose(1, 2, 3, 0), rtol=1.e-9, atol=1.e-14)
    anchor = anchor_field - 1 if anchor_field else len(trace) - 2
    if not design < anchor < len(trace) - 1:
        raise ValueError('Опора должна быть после заданного НДС и перед последним сохранённым полем.')
    args = SimpleNamespace(cold=False, fast_criteria=False, start_after_design=anchor - design,
                           seconds=seconds, maximum_step=maximum_step, jacobian=jacobian,
                           stress_only=False, rotate_phase=True)
    result, fields = witness['continue_branch'](args, section, grid[-1], trace, loads, offset, direction, material, limit, design)
    result['jacobian_method'] = jacobian
    result['requested_seconds'] = seconds
    return result, fields


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--seconds', default=120., type=float)
    parser.add_argument('--maximum-step', default=.25, type=float, help='Наибольший шаг тензорной длины в промилле.')
    parser.add_argument('--anchor-field', type=int, help='Номер опорного поля, начиная с единицы.')
    parser.add_argument('--jacobian', choices=('native', 'reused'), default='reused')
    args = parser.parse_args()
    if not 0 < args.seconds <= 240 or not 0 < args.maximum_step <= 1:
        parser.error('Нужны положительный срок до 240 с и шаг до 1 промилле.')
    result, fields = run(args.folder, args.seconds, args.maximum_step, args.anchor_field, args.jacobian)
    args.output.write_text(json.dumps(result, ensure_ascii=False, allow_nan=False, indent=2) + '\n', encoding='utf-8')
    np.save(args.output.with_suffix('.npy'), fields, allow_pickle=False)
    print(result['status'], len(result['accepted']), result['maximum_admissible_lambda'], result['seconds'])


if __name__ == '__main__':
    main()
