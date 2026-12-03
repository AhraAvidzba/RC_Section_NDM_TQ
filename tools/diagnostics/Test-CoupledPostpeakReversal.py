"""Проверяет изменение внутренних координат ASD и направление поля после наблюдаемого максимума."""

import argparse
import json
import struct
from pathlib import Path
from runpy import run_path

import numpy as np


HERE = Path(__file__).resolve().parent
SHOULDERS = run_path(str(HERE / 'Test-CoupledPathPeakRefinement.py'))
REFERENCE = run_path(str(HERE / 'Test-CoupledASDStrainControl.py'))
READER = run_path(str(HERE / 'Test-CoupledVBARawCompression.py'))
METRIC = run_path(str(HERE / 'Test-CoupledSteelCorner.py'))['TestMetric']


def audit(case, fixture):
    """Воспроизводит путь до первого заданного спада, включая все сохранённые равновесия до вершины."""
    fields, loads, drop = SHOULDERS['read_history'](case)
    _, peak, end = SHOULDERS['drop_interval'](loads, drop)
    if peak == 0:
        raise ValueError('Перед вершиной отсутствует приращение тензорного поля.')
    compression_limit = struct.unpack('<3d', (case/'Limits.bin').read_bytes())[2]
    model = REFERENCE['TestFrozenASDReference'](fixture, history=(fields, loads), compression_limit=compression_limit)
    READER['TestApplyInputPath'](model, case)
    READER['TestApplySteelReadback'](model, case)
    model.TestReset(peak+1)
    movements = np.diff(fields @ METRIC(model).T, axis=0)
    force_points = model.coords[:model.nc, 2] > 0.
    initial = model.state[2][:, :, :model.nc].copy()
    previous = initial
    plastic = model.plastic.copy()
    steel_variation = np.zeros_like(plastic)
    records = []
    for i in range(peak+1, end+1):
        _, state, _ = model.TestResponse(fields[i], True)
        current = state[2][:, :, :model.nc].copy()
        steel_variation += abs(model.plastic-plastic)
        a, b = movements[i-2], movements[i-1]
        denominator = np.linalg.norm(a)*np.linalg.norm(b)
        relative = float((a @ b)/denominator) if denominator > 0. else None
        records.append(dict(index=i+1, factor=float(loads[i, 1]), tensor_cosine=relative,
                            max_coordinate_increment=(current-previous).max(axis=(1, 2)).tolist()))
        previous, plastic = current, model.plastic.copy()
    return dict(peak_index=peak+1, peak=float(loads[peak, 1]), terminal_index=end+1, terminal=float(loads[end, 1]),
                force_point_growth=(previous-initial)[:, :, force_points].max(axis=(1, 2)).tolist(),
                all_point_growth=(previous-initial).max(axis=(1, 2)).tolist(),
                maximum_steel_plastic_variation=float(steel_variation.max()), steps=records)


def run(folder, fixture, out, additional):
    results = {}
    for i in range(1, 64):
        key = f'peak-{i:02d}'
        row = json.loads((folder/(key+'.json')).read_bytes())
        proof = json.loads((folder/('HistoryAudit-'+key)/'Proof.json').read_bytes())
        if not proof['native_all_states_passed'] or row['mask'] != i:
            raise ValueError(f'Требуется независимая проверка принятой истории {key}.')
        if 'verified_peak_drop' in proof or i in additional:
            results[key] = dict(path=row['path'], vba_confirmed=bool(row['has_ultimate']), **audit(folder/key, fixture))
    out.write_text(json.dumps(results, ensure_ascii=False, indent=2, allow_nan=False), encoding='utf-8')
    return results


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for key in ('run', 'fixture', 'out'):
        parser.add_argument('--'+key, type=Path, required=True)
    parser.add_argument('--additional-mask', type=int, action='append', default=[])
    args = parser.parse_args()
    if not all(1 <= i <= 63 for i in args.additional_mask):
        parser.error('Маска должна соответствовать непустому набору из шести компонент.')
    run(args.run, args.fixture, args.out, args.additional_mask)
