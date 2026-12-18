"""ДЛЯ ТЕСТОВ. Сверяет два режима поиска, включая слабые уравнения на сохранённых полях."""

import argparse
import os
from pathlib import Path
from runpy import run_path
from uuid import uuid4
from zipfile import ZIP_DEFLATED, ZipFile, Path as Entry

import numpy as np


HERE = Path(__file__).resolve().parent
AUDIT = run_path(str(HERE/'Test-CoupledStandardOutgoing.py'))
QA = AUDIT['QA']
EQUATIONS = AUDIT['OPERATORS'][0]


def pack(archive, series, mask):
    """Дополняет обычный архив пары одним оператором после сверки обеих книг."""
    records = {r['mode']:r for r in QA['read'](series/'Latest.json') if r['mask']==mask}
    files = [series/records[mode]['folder']/EQUATIONS for mode in QA['MODES']]
    assert files[0].read_bytes()==files[1].read_bytes()
    temporary = archive.with_name(archive.name+'.'+uuid4().hex+'.tmp')
    try:
        QA['pack']([series],temporary,[mask])
        with ZipFile(temporary,'a',ZIP_DEFLATED,compresslevel=5) as source:
            source.write(files[0],EQUATIONS)
        temporary.replace(archive)
    finally:
        temporary.unlink(missing_ok=True)


def replay(source):
    """Восстанавливает поля с кинематическими связями и напряжения с принятой историей."""
    folder = Entry(source)
    plan = QA['read'](folder/'Inputs.json')
    mask, = plan['masks']
    operators = run_path(str(HERE/'Test-CoupledCompositeMyQx.py'))['test_operators']()
    operators['OPS'].logFile(os.devnull,'-noEcho')
    result = {}
    reference = None
    for mode in QA['MODES']:
        saved,grid,summary = QA['verify_one'](folder/f'{mode}-{mask:02d}',plan,mode,mask,False,source.filename)
        tensors = grid[-1]
        curve = saved['curve']
        assert len(tensors)==len(curve) and tuple(curve[-1])==tuple(saved['peak'])
        assert summary['criterion']['reason']=='material' and summary['criterion']['limit_kind']==2
        if reference is None:
            reference = curve, tensors
        else:
            assert curve==reference[0]
            np.testing.assert_array_equal(tensors,reference[1])
        sec = operators['REBALANCE']['Operator'](folder/EQUATIONS,grid)
        args,limit = operators['DATA']['read_material'](folder/f'{mode}-{mask:02d}'/QA['FILES'][1])
        before,direction = AUDIT['load_parts'](dict(loadsAtPoint=saved['loads'],offset=saved['offset']),mask)
        law = operators['Equilibrium'](sec,args,limit,direction,False)
        witness = operators['CompressionWitness'](operators['OPS'],sec,args,limit)
        coordinates = np.linalg.lstsq(law.strain.reshape(-1,law.basis.shape[1]),
                                       tensors.reshape(len(tensors),-1).T,rcond=None)[0].T
        design = next(i for i,(_,factor) in enumerate(curve) if factor==1.)
        history = []
        for i,state in enumerate(coordinates):
            factor = curve[i][1]
            target = (factor if i<design else 1.)*before+factor*direction
            field = np.zeros(sec.n)
            field[:sec.physical] = law.basis@state
            strain = sec.b@field
            error = float(np.max(abs(strain-tensors[i])))
            assert error<1.e-12
            stress = law.material.response(strain,accept=True)
            ratio = AUDIT['residual'](sec,operators,field,target,stress,reactions=True)
            trial = witness.evaluate(field)
            concrete = witness.verify_leader(trial)
            steel = law.material.steel_criteria()
            witness.commit(trial)
            assert max(ratio.values())<1.+1.e-8 and max(concrete,*steel.values())<=1.
            history.append(dict(factor=factor,**ratio,concrete=concrete,**steel,field_error=error))
        assert abs(history[-1]['concrete']-summary['criterion']['utilization'])<1.e-8
        result[mode] = dict(source=saved['source'],history=history,summary=summary)
    assert result['full']['history']==result['peak']['history']
    return result


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('report',type=Path)
    parser.add_argument('--series',type=Path)
    parser.add_argument('--mask',type=int)
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    if args.series:
        if args.mask is None:
            parser.error('Укажите маску для сборки архива.')
        pack(args.archive,args.series,args.mask)
    with ZipFile(args.archive) as source:
        result = replay(source)
    QA['MATRIX']['write_json'](args.report,result)
    print(len(result['full']['history']),max(row['weak'] for row in result['full']['history']))
