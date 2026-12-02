"""Проверяет рост сжатия ASD на двух сохранённых постпиковых ветвях смешанного Qx."""
import argparse
import io
import json
from pathlib import Path
from runpy import run_path
import struct
from time import monotonic
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
TOOLS = ROOT/'tools/diagnostics'


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run', type=Path, required=True, help='Каталог с полями Excel в PathQx.')
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--tangent', action='store_true', help='Собрать касательную из производных по шести компонентам в материале.')
    parser.add_argument('--fraction', type=float, default=.005, help='Приращение доли ограничения сжатия для первого разбиения.')
    parser.add_argument('--equilibrium-predictor', action='store_true', help='Исправить прогноз по линеаризации всех 60 уравнений и материальной координаты.')
    args = parser.parse_args()
    if not 0. < args.fraction < 1.:
        parser.error('Приращение доли предельной деформации должно лежать между нулём и единицей.')
    folder = args.out.resolve()
    folder.mkdir(parents=True, exist_ok=False)
    (folder/'Input').mkdir()
    source = args.run/'PathQx'
    api = run_path(str(TOOLS/'Test-CoupledShearReturn.py'))
    drive = run_path(str(TOOLS/'Test-CoupledASDStrainControl.py'))['TestSolveRawControl']
    readback = struct.unpack('<7d', (source/'ReadBack.bin').read_bytes())
    with ZipFile(ROOT/'docs/reports/Coupled6DShearReturn_2026-12-02.zip') as archive:
        for name in ('Input.bin', 'Limits.bin'):
            assert (source/name).read_bytes() == archive.read('PathQx/'+name)
        prefix = np.frombuffer(archive.read('PathQx/History.bin'), '<f8', offset=4).reshape(-1, 60)
        proof = json.loads(archive.read('PathQx/Independent/Proof.json'))
        saved = np.load(io.BytesIO(archive.read('PathQx/Independent/Fields.npz')))
    records, accepted = {}, {}
    for parts in (4, 8):
        model = api['TestModel'](folder, source)
        ctx = api['TestContext'](folder, readback)
        try:
            sequence = list(prefix[:proof['workbook_refinement']['start_state']])
            sequence.extend(saved[f'workbook_turn{parts}_{i}'] for i in range(1, parts+1))
            steps = [r for r in proof['extension']['histories'][str(parts)] if r['accepted'] and r['block'] <= 5]
            sequence.extend(saved[f"extend{parts}_{r['block']}_{r['index']}"] for r in steps)
            for f in sequence:
                model.TestResponse(f, True)
                ctx.ResponseTest(f, True)
            coordinates = model.state[2][:,:,:model.nc].transpose(1,2,0)
            before, current = sequence[-2:]
            old, factor = [r['factor'] for r in steps[-2:]]
            point = tuple(np.unravel_index(coordinates[:,:,1].argmax(), coordinates[:,:,1].shape))
            initial = float(coordinates[point][1])
            assert abs(initial/readback[2]-steps[-1]['compression_use']) < 1.e-9
            operator = model.op[point]
            perturbations = np.linalg.pinv(operator).T*2.e-10
            def tangent(field):
                """Дифференцирует одну скалярную координату по шести допустимым приращениям деформации."""
                gradient = np.array([(model.TestRawCompression(field+delta)[point]-model.TestRawCompression(field-delta)[point])/4.e-10
                                     for delta in perturbations]) @ operator
                return np.vstack((api['TestTangent'](model,field), 30000.*gradient))
            weight = model.coords[:, 2]
            metric = (model.op*np.sqrt(weight[None,:,None,None]*np.array([1.,1.,1.,.5,.5,.5])[None,None,:,None]
                                       /(3.*weight.sum()))).reshape(-1,60)
            shear = np.average(model.op[1, :model.nc, 4], weights=weight[:model.nc], axis=0)
            rows = []
            started = monotonic()
            for i in range(1, 17):
                target = initial + i*args.fraction*readback[2]/(parts/4)
                raw = model.TestRawCompression(current)[point]
                secant = current-before
                rate = model.TestRawCompression(current+secant)[point]-raw
                if rate <= 0. or monotonic()-started >= 90.:
                    rows.append(dict(accepted=False, reason='nonpositive predictor or time', rate=float(rate)))
                    break
                ratio = (target-raw)/rate
                seed = np.r_[current+ratio*secant, factor+ratio*(factor-old)]
                predicted_length = np.linalg.norm(metric@(seed[:60]-current))
                if args.equilibrium_predictor:
                    residual = np.r_[model.TestEvaluate(current,factor)[0],30000.*(raw-target)]
                    load = -(model.L@model.direction)*np.r_[np.ones(56), np.full(4,30000.)]
                    matrix = np.column_stack((tangent(current)*model.scale[:60], np.r_[load,0.]))
                    norms = np.linalg.norm(matrix,axis=0)
                    if np.any(norms == 0.):
                        rows.append(dict(accepted=False, reason='zero predictor column'))
                        break
                    step,_,rank,_ = np.linalg.lstsq(matrix/norms,-residual,rcond=None)
                    if rank != 61:
                        rows.append(dict(accepted=False, reason='singular predictor', rank=int(rank)))
                        break
                    step /= norms
                    seed = np.r_[current+model.scale[:60]*step[:60],factor+step[60]]
                candidate, row = drive(model, current, factor, *map(int, point), target,
                                       min(40. if args.tangent else 12., 90.-(monotonic()-started)), initial=seed,
                                       physical_tangent=tangent if args.tangent else None)
                rows.append(row)
                row.update(accepted=False, target=float(target), predictor_ratio=float(ratio))
                if candidate is None or row['outcome'] != 'EquilibriumCandidate':
                    break
                f, value = candidate[:60], float(candidate[-1])
                move = metric@(seed[:60]-current)
                correction = np.linalg.norm(metric@(f-seed[:60]))/max(1.e-20,np.linalg.norm(move))
                row['relative_correction'] = float(correction)
                row['predictor_length_ratio'] = float(np.linalg.norm(move)/max(1.e-20,predicted_length))
                row['secant_projection'] = float(move@(metric@secant))
                if (ratio <= 0. or correction > .5 or max(row['concrete_use'], row['steel_use']) > 1. or value <= 0.
                        or row['secant_projection'] <= 0. or row['predictor_length_ratio'] > 3.):
                    break
                checks, coordinates = api['TestRecord'](ctx,model,f,value,model.offset,model.direction,readback[:3],shear,coordinates)
                row.update(checks, accepted=True)
                accepted[f'parts{parts}_step{i}'] = f
                before, current, old, factor = current, f, factor, value
            records[str(parts)] = dict(station=int(point[0]),point=int(point[1]),initial_use=initial/readback[2],
                                       seconds=monotonic()-started,steps=rows)
        finally:
            ctx.CloseTest()
    (folder/'Proof.json').write_text(json.dumps(records,indent=2),encoding='utf-8')
    np.savez_compressed(folder/'Fields.npz', **accepted)
    for parts, data in records.items():
        rows = data['steps']
        print(parts, 'accepted', sum(r['accepted'] for r in rows), 'initial', data['initial_use'], 'last',rows[-1], flush=True)


if __name__ == '__main__':
    main()
