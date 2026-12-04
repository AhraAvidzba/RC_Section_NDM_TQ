"""Сравнивает равновесия двух историй при одинаковой секущей плоскости сразу после смены управления."""
import argparse
import json
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile

import numpy as np
from scipy.optimize import least_squares, linprog


HERE=Path(__file__).resolve().parent
READER=run_path(str(HERE/'Test-CoupledASDWorksheetHistory.py'))
API=READER['ENGINE']['API']


def study(first, alternate, work):
    """Поочерёдно фиксирует каждую из двух предысторий и решает одни и те же уравнения от обоих начальных полей."""
    work.mkdir(exist_ok=False)
    ref=work/'Reference'
    for name,prefix in (('CoupledASDMxTPostPeakExcel_20261203.zip','Fixture/'),('CoupledASDSpatialTurnPaths_20261203.zip','full-16/Original/')):
        with ZipFile(READER['COLD']['FIXTURES']/name) as pack:
            READER['COLD']['extract'](pack,ref,prefix)
    if any((first/name).read_bytes()!=(alternate/name).read_bytes() for name in ('Operators.bin','Points.bin')):
        raise ValueError('Для изоляции эффекта допуска уравнений требуются совпадающие операторы и точки.')
    params=[np.fromfile(p/'Parameters.bin',dtype='<f8') for p in (first,alternate)]
    if not (params[0].shape==params[1].shape==(24,) and np.array_equal(np.flatnonzero(params[0]!=params[1]), [8])
            and abs(params[0][8]-params[1][8])<=8*np.spacing(params[0][8])):
        raise ValueError('Проверка рассчитана на отличие только в последних разрядах коэффициента начала пластичности.')
    histories=[(READER['MATRIX'](p/'History.bin',60,True),READER['MATRIX'](p/'LoadTrace.bin',2,False)) for p in (first,alternate)]
    switches=[READER['MATRIX'](p/'Switch/LoadTrace.bin',2,False) for p in (first,alternate)]
    step=len(switches[0])
    if step!=len(switches[1]) or step<3 or any(step>=len(tr) or not np.array_equal(tr[:step],sw) for (_,tr),sw in zip(histories,switches)):
        raise ValueError('Не совпадают позиции переключения и записанные префиксы.')
    model, _, _=API['model_from_case'](ref/'full-16/Original',ref/'Fixture')
    gram=model.scope['metric']
    left=histories[0][0]
    movement=left[step-1]-left[step-2]
    plane=gram@movement/np.sqrt(movement@gram@movement)
    target=plane@left[step]
    saved_factors=[float(tr[step,1]) for _,tr in histories]
    result=dict(first_step=step+1,source_factors=saved_factors,coefficient=[float(v[8]) for v in params],
                second_plane_error=float(plane@histories[1][0][step]-target),solutions=[])
    scale=np.r_[model.scale[:60],1.]
    for history_index,(fields,trace) in enumerate(histories):
        model.fields,model.trace=fields,trace
        model.TestReset(step)
        interior=[]
        for weight in np.linspace(0.,1.,5):
            field=(1.-weight)*histories[0][0][step]+weight*histories[1][0][step]
            field=field + movement*(target-plane@field)/(plane@movement)
            factor=(1.-weight)*saved_factors[0]+weight*saved_factors[1]
            _,errors,tol,concrete,steel,_=model.TestEvaluate(field,factor)
            interior.append(dict(weight=weight,factor=factor,weak_gauge_force_ratio=(errors/tol).tolist(),
                                 concrete=concrete,steel=steel,meets_checks=bool(max(errors)<=tol and max(concrete,steel)<=1.)))
        solved=[]
        for seed_index,(trial,path) in enumerate(histories):
            initial=np.r_[trial[step],path[step,1]]
            def equations(increment):
                x=initial+scale*increment
                weak=model.TestEvaluate(x[:-1],x[-1])[0]
                return np.r_[weak,model.kernel.E*(plane@x[:-1]-target)]
            def all_equations(increment):
                x=initial+scale*increment
                weak,_,_,_,_,_,forces=model.TestEvaluate(x[:-1],x[-1],signed_forces=True)
                return np.r_[weak,forces,model.kernel.E*(plane@x[:-1]-target)]
            zero=np.zeros(len(scale))
            fit=least_squares(equations,zero,jac='3-point',x_scale='jac',max_nfev=32,ftol=1.e-12,gtol=1.e-12,xtol=1.e-12)
            x=initial+scale*fit.x
            _,errors,bound,concrete,steel,_=model.TestEvaluate(x[:-1],x[-1])
            singular=np.linalg.svd(fit.jac,compute_uv=False)
            rank=int(np.linalg.matrix_rank(fit.jac))
            weak=float(max(abs(equations(fit.x))))
            position=zero.copy()
            minimax=[]
            for attempt in range(5):
                errors_at=all_equations(position)
                norm=float(max(abs(errors_at)))
                minimax.append(dict(factor=float(initial[-1]+position[-1]),max_residual=norm))
                if attempt==4:
                    break
                h=5.e-7
                jac=np.column_stack([(all_equations(position+v)-all_equations(position-v))/(2.*h) for v in h*np.eye(len(scale))])
                block=np.vstack([jac,-jac])
                trial=linprog(np.r_[zero,1.],A_ub=np.column_stack((block,-np.ones(len(block)))),
                              b_ub=np.r_[-errors_at,errors_at],bounds=[(None,None)]*len(zero)+[(0.,None)],method='highs')
                if not trial.success:
                    break
                for power in range(12):
                    probe=position+trial.x[:-1]*(.5**power)
                    test=initial+scale*probe
                    _,_,_,c,s,_=model.TestEvaluate(test[:-1],test[-1])
                    if max(c,s)<=1. and max(abs(all_equations(probe)))<norm:
                        position=probe
                        break
                else:
                    break
            solved.append(dict(seed=seed_index+1,factor=float(x[-1]),initial_residual=float(max(abs(equations(zero)))),
                               weak_residual=weak,force_residual=float(errors[2]),allowed=bound,
                               equilibrium_acceptable=bool(max(weak,*errors)<=bound and max(concrete,steel)<=1.),
                               concrete=concrete,steel=steel,rank=rank,scaled_condition=float(singular[0]/singular[-1]),
                               evaluations=int(fit.nfev),minimax=minimax))
        result['solutions'].append(dict(history=history_index+1,seeds=solved,section_between_seeds=interior))
    (work/'Comparison.json').write_text(json.dumps(result,indent=2,allow_nan=False)+'\n','utf-8')
    return result


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    for key in ('first','alternate','out'):
        parser.add_argument('--'+key,type=Path,required=True)
    args=parser.parse_args()
    print(json.dumps(study(args.first.resolve(strict=True),args.alternate.resolve(strict=True),args.out.resolve()),indent=2))
