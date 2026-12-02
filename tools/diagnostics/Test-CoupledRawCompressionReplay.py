"""ДЛЯ ТЕСТОВ: повторяет все новые состояния материального продолжения в OpenSees, не выполняя нового поиска."""
import argparse
import json
import os
from pathlib import Path
from runpy import run_path

import numpy as np


def TestMain():
    """Проверяет неизменность входного префикса, все усилия, управление и конечные координаты бетона; холодный VBA-предел не подтверждает."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run', type=Path, required=True)
    args = parser.parse_args()
    folder = args.run
    proof = json.loads((folder/'Proof.json').read_bytes())
    assert not proof.get('resumed_path'), 'Для автономного повтора нужен непрерывный запуск.'
    api = run_path(str(folder/'ControlSource.py'))
    model = api['TestFrozenASDReference'](folder/'Fixture')
    model.TestReset(proof['initial_prefix'])
    ctx = api['TestCreateNativeContext'](model, proof['initial_prefix'], folder)
    fields = np.load(folder/'Accepted.npy')
    records = [row for row in proof['records'] if row['accepted']]
    assert len(fields) == len(records)
    rows = []
    station, point = proof['station']+1, proof['point']-1
    for index, (candidate, record) in enumerate(zip(fields, records), 1):
        field, factor = candidate[:60], float(candidate[60])
        _, native, _, _ = ctx.EvaluateTest(field, factor, model.offset, model.direction, np.zeros(60), 0., 0.)
        _, independent, tolerance, concrete, steel, _ = model.TestEvaluate(field, factor)
        control = 30000.*(model.TestRawCompression(field)[station, point]-record['target'])
        row = dict(index=index, lambda_value=factor, native_errors_MPa=native.tolist(),
                   independent_errors_MPa=independent.tolist(), tolerance_MPa=float(tolerance),
                   control_error_MPa=float(control), concrete_use=concrete, steel_use=steel,
                   passed=bool(max(native) <= tolerance and max(independent) <= tolerance and abs(control) <= .0001 and max(concrete, steel) <= 1.))
        rows.append(row)
        ctx.ResponseTest(field, True)
        model.TestResponse(field, True)
    coordinates = np.empty((3, model.nc, 2))
    saved = os.dup(2)
    try:
        with (folder/'NativeReplayReadback.log').open('wb') as log:
            os.dup2(log.fileno(), 2)
            for side in range(3):
                for p in range(model.nc):
                    coordinates[side, p] = ctx.ops.NDTest('GetResponse', int(side*len(model.coords)+p+1), 'equivalentTotalStrain')
    finally:
        os.dup2(saved, 2)
        os.close(saved)
    ctx.CloseTest()
    expected = np.load(folder/'NativeTerminalCoordinates.npy')
    error = float(np.max(abs(coordinates-expected)))
    terminal_use = float(coordinates[:, :, 1].max())/.001
    result = dict(records=rows, terminal_coordinates_repeat_error=error, terminal_concrete_use=terminal_use,
                  passed=all(row['passed'] for row in rows) and error <= 1.e-12 and terminal_use <= 1.,
                  material_neighborhood_reached=bool(.99 <= terminal_use <= 1.), cold_vba_limit_certified=False)
    (folder/'ReplayVerification.json').write_text(json.dumps(result, indent=2)+'\n', encoding='utf-8')
    print(json.dumps({key: value for key, value in result.items() if key != 'records'}, indent=2), flush=True)
    if not result['passed']:
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
