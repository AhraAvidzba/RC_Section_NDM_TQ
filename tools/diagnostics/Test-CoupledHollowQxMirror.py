"""ДЛЯ ТЕСТОВ. Сверяет два равновесия Qx при взаимном отражении поля вдоль продольной оси."""

import argparse
import os
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile, Path as Entry

import numpy as np


HERE = Path(__file__).resolve().parent
AUDIT = run_path(str(HERE/'Test-CoupledStandardOutgoing.py'))
SINGLES = AUDIT['SINGLES']['SINGLE']
MATRIX = SINGLES['MATRIX']
OPERATORS = run_path(str(HERE/'Test-CoupledCompositeMyQx.py'))['test_operators']


def test_reflection(folder, step):
    """Восстанавливает зеркальное поле из тензора в базисе, удовлетворяющем связям."""
    plan = MATRIX['read'](folder/'Inputs.json')
    assert plan['mode']=='full' and plan['geometry']=='HollowRectangle' and 'Qx' in plan['components']
    assert plan['limits']==MATRIX['STANDARD']
    data = {}
    ops = OPERATORS()
    ops['OPS'].logFile(os.devnull,'-noEcho')
    for sign, value in SINGLES['SIGNS'].items():
        path = folder/('Qx'+sign)
        grid, _, saved = MATRIX['SHIFT']['read_case'](path)
        assert saved['loads']==[0.,0.,0.,0.,value*12.,0.] and saved['offset']==[0.,0.]
        assert saved['source'].lower()==plan['source_sha256']
        MATRIX['check_material'](path,plan['limits'],plan['geometry'])
        sec = ops['REBALANCE']['Operator'](folder/'TestHollowEquations.bin',grid)
        fields,tensors,_ = SINGLES['fields'](sec,grid,saved,path)
        assert 1<step<=len(fields)
        data[sign] = sec,saved,fields,tensors

    i = step-1
    result = {}
    for source, target in (('plus','minus'),('minus','plus')):
        _,saved,_,tensors = data[source]
        sec,other,history,other_tensors = data[target]
        args,limit = ops['DATA']['read_material'](folder/('Qx'+target)/'TestHollowMaterial.bin')
        direction = np.array(other['loads'])*[1.e3,1.e6,1.e6,1.e6,1.e3,1.e3]
        law = ops['Equilibrium'](sec,args,limit,direction,False)
        witness = ops['CompressionWitness'](ops['OPS'],sec,args,limit)
        for field in history[:i]:
            law.material.response(sec.b@field,accept=True)
            witness.commit(witness.evaluate(field))
        mirrored = tensors[i,::-1]*SINGLES['TENSOR']
        coords = np.linalg.lstsq(law.strain.reshape(-1,law.basis.shape[1]),mirrored.ravel(),rcond=None)[0]
        field = np.zeros(sec.n)
        field[:sec.physical] = law.basis@coords
        strain = sec.b@field
        strain_error = float(np.max(abs(strain-mirrored)))
        assert strain_error<1.e-12
        lam = saved['curve'][i][1]
        stress = law.material.response(strain)
        ratio = AUDIT['residual'](sec,ops,field,lam*direction,stress,reactions=True)
        use = witness.verify_leader(witness.evaluate(field))
        steel = law.material.steel_criteria()
        assert max(*ratio.values(),use,*steel.values())<=1.
        original_error = AUDIT['residual'](sec,ops,history[i],other['curve'][i][1]*direction,
                                           law.material.response(other_tensors[i]))
        assert max(original_error.values())<=1.
        result[source] = dict(mirrored_factor=lam,original_factor=other['curve'][i][1],strain_error=strain_error,
                              earlier_strain_difference=float(np.max(abs(tensors[:i,::-1]*SINGLES['TENSOR']-other_tensors[:i]))),
                              original=original_error,mirrored=ratio,concrete_use=use,steel_use=steel,
                              reflected_vs_original=float(np.max(abs(strain-other_tensors[i]))))
    return dict(step=step,inputs=plan,results=result)


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('output',type=Path)
    parser.add_argument('--step',type=int,default=41)
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    with ZipFile(args.archive) as source:
        result = test_reflection(Entry(source),args.step)
    MATRIX['MATRIX']['write_json'](args.output,result)
    print(result['step'],*(r['mirrored']['weak'] for r in result['results'].values()))
