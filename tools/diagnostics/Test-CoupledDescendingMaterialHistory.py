"""ДЛЯ ТЕСТОВ. Сверяет равновесие и измеряет развитие материальной истории на нисходящих участках ASD."""
import argparse
import csv
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct

import numpy as np


HERE = Path(__file__).resolve().parent
REPLAY = run_path(str(HERE/'Test-CoupledCompressionMeshAgreement.py'))


def check_path(series, mode, mask, fixture=None):
    name = f'{mode}-{mask:02d}'
    source = series/name
    verified = series/('HistoryAudit-'+name)
    record = json.loads((series/(name+'.json')).read_bytes())
    proof = json.loads((verified/'Proof.json').read_bytes())
    fields = REPLAY['read_matrix'](source/'History.bin', 60, True)
    trace = REPLAY['read_matrix'](source/'LoadTrace.bin', 2, False)
    if (proof['case'] != name or not proof['native_all_states_passed'] or len(fields) != len(trace)
            or proof['states'] != len(fields) or len(proof['records']) != len(fields)):
        raise ValueError(f'Отсутствует полный нативный контроль {name}.')
    limit = struct.unpack('<3d',(source/'Limits.bin').read_bytes())[-1]
    model = REPLAY['CONTROL']['TestFrozenASDReference'](fixture or verified/'Fixture', history=(fields,trace),
                                                       compression_limit=limit)
    REPLAY['READER']['TestApplyInputPath'](model,source)
    REPLAY['READER']['TestApplySteelReadback'](model,source)
    model.TestReset(0)
    fixed = model.offset.copy()
    weights = model.coords[:model.nc,2]
    weighted = weights>0.
    peak = int(np.argmax(np.where(trace[:,0]==1., trace[:,1], -np.inf)))
    if trace[peak,0] != 1.:
        raise ValueError(f'Постоянная часть нагрузки на {name} не приложена полностью.')
    rows = []
    for i, (field, (fraction,factor)) in enumerate(zip(fields, trace, strict=True)):
        model.offset = fraction*fixed
        _, error, tol, concrete, steel, _ = model.TestEvaluate(field,factor)
        if not np.all(np.isfinite(error)) or max(error)>tol or max(concrete,steel)>1.:
            raise ValueError(f'Изменилось равновесие или состояние материалов в {name}, шаг {i+1}.')
        saved = proof['records'][i]
        if (saved['index'] != i+1 or saved['lambda_value'] != factor or saved['offset_fraction'] != fraction
                or abs(saved['concrete_use']-concrete)>1.e-10 or abs(saved['steel_use']-steel)>1.e-10
                or not np.allclose(error, saved['numpy_errors_MPa'], rtol=1.e-10, atol=1.e-11)):
            raise ValueError(f'Материалы, поле или нагрузка отличаются от нативного протокола {name}, шаг {i+1}.')
        previous = model.state[2][:,:,:model.nc].copy()
        plastic = model.plastic.copy()
        model.TestResponse(field,True)
        increments = model.state[2][:,:,:model.nc] - previous
        if np.min(increments) < -1.e-14:
            raise ValueError(f'Уменьшилась историческая мера бетона в {name}, шаг {i+1}.')
        # Нулевой силовой вес не участвует в среднем по площади; такой контур отдельно влияет на предельные деформации.
        average = increments @ weights / weights.sum()
        row = dict(mask=mask, state=i+1, fixed_fraction=float(fraction), factor=float(factor),
                   residual_ratio=float(max(error)/tol), concrete_use=float(concrete), steel_use=float(steel),
                   mean_dx_t=float(average[0].mean()), mean_dx_c=float(average[1].mean()),
                   max_weighted_dx_t=float(increments[0,:,weighted].max()),
                   max_weighted_dx_c=float(increments[1,:,weighted].max()),
                   max_boundary_dx=float(increments[:,:,~weighted].max()) if not np.all(weighted) else 0.,
                   max_steel_plastic_increment=float(np.max(abs(model.plastic-plastic))))
        rows.append(row)
    tails = rows[peak+1:]
    last = rows[-1]
    summary = dict(mask=mask, status=record['status'], path=record['path'], peak_state=peak+1, states=len(fields),
                   peak_factor=float(trace[peak,1]), final_factor=last['factor'], final_use=max(last['concrete_use'],last['steel_use']),
                   after_peak=len(tails), declining_steps=sum(trace[i,1]<trace[i-1,1] for i in range(peak+1,len(fields))),
                   accumulated_mean_x_t=sum(r['mean_dx_t'] for r in tails),
                   accumulated_mean_x_c=sum(r['mean_dx_c'] for r in tails),
                   largest_bar_plastic_step=max((r['max_steel_plastic_increment'] for r in tails), default=0.),
                   field_sha256=hashlib.sha256((source/'History.bin').read_bytes()).hexdigest(),
                   load_sha256=hashlib.sha256((source/'LoadTrace.bin').read_bytes()).hexdigest())
    return summary, rows


def write_rows(target, rows):
    with target.open('x',encoding='utf-8',newline='') as stream:
        writer = csv.DictWriter(stream, fieldnames=rows[0].keys())
        writer.writeheader()
        writer.writerows(rows)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('series',type=Path)
    parser.add_argument('out',type=Path)
    parser.add_argument('--mode',choices=('peak','full'),default='full')
    parser.add_argument('--fixture',type=Path,help='Общие операторы того же сечения при повторе из архива.')
    parser.add_argument('--masks',type=int,nargs='+',required=True)
    args = parser.parse_args()
    args.out.mkdir(exist_ok=False,parents=True)
    summary = []
    for mask in args.masks:
        item, rows = check_path(args.series,args.mode,mask,args.fixture)
        summary.append(item)
        write_rows(args.out/f'{args.mode}-{mask:02d}.csv',rows)
    write_rows(args.out/'Summary.csv',summary)
