"""ДЛЯ ТЕСТОВ. Проверяет окончание постпиковой ветви при нулевой переменной нагрузке и полной постоянной части."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct
from time import monotonic

import numpy as np


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run', type=Path, required=True)
    args = parser.parse_args()
    tools = Path(__file__).parent
    api = run_path(str(tools/'Test-CoupledShearReturn.py'))
    read = run_path(str(tools/'Test-CoupledArchivedDirections.py'))['TestReadMatrix']
    proof = json.loads((args.run/'Proof.json').read_bytes())
    assert proof['case'] in ('PathQx','PathQy')
    folder = args.run/proof['case']
    fields = read(folder/'History.bin',60)
    trace = read(folder/'LoadTrace.bin',2)
    assert len(fields) == len(trace) == proof['number']
    assert trace[-1,0] == trace[-2,0] == 1 and 0 < trace[-1,1] < trace[-2,1]
    limits = struct.unpack('<7d',(folder/'ReadBack.bin').read_bytes())
    (folder/'Input').mkdir(exist_ok=True)
    model = api['TestModel'](folder,folder)
    ctx = api['TestContext'](folder,limits)
    tried = []
    started = monotonic()
    try:
        coords = np.zeros((3,89,2))
        axis = 4 if proof['case']=='PathQx' else 5
        shear = np.sign(model.direction[axis])*np.average(ctx.op[1,:89,axis],weights=ctx.weights[:89],axis=0)
        for field,(fraction,factor) in zip(fields,trace,strict=True):
            _,coords = api['TestRecord'](ctx,model,field,factor,fraction*model.offset,model.direction,limits[:3],shear,coords)
        previous,current = fields[-2:]
        previous_factor,factor = trace[-2:,1]
        step = factor
        while factor > 0 and monotonic()-started < 210 and len(tried) < 30:
            target = max(0.,factor-step)
            field,report = api['TestTarget'](model,previous,current,previous_factor,factor,target)
            tried.append(report)
            if not report['accepted']:
                step *= .5
                if step <= trace[-1,1]/256:
                    break
                continue
            row,coords = api['TestRecord'](ctx,model,field,target,model.offset,model.direction,limits[:3],shear,coords)
            report.update(row)
            (folder/f'ZeroShear-{len(tried)}.bin').write_bytes(field.astype('<f8').tobytes())
            previous,current = current,field
            previous_factor,factor = factor,target
            step *= 1.5
        result = dict(case=proof['case'],start_lambda=trace[-1,1],last_lambda=factor,
                      verified_zero=bool(factor==0.),seconds=monotonic()-started,steps=tried)
        (folder/'ZeroShear.json').write_text(json.dumps(result,indent=2)+'\n',encoding='utf-8')
        print(proof['case'],result['verified_zero'],factor,len(tried),result['seconds'],flush=True)
    finally:
        ctx.CloseTest()


if __name__ == '__main__':
    main()
