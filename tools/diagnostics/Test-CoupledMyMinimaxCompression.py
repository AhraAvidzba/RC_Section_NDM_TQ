"""ДЛЯ ТЕСТОВ. Управление фактическим сжатием ASD по максимуму силовой невязки смешанного My."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct
from time import monotonic

import numpy as np
from scipy.optimize import linprog


TOOLS = Path(__file__).parent
CORNER = run_path(str(TOOLS/'Test-CoupledSteelCorner.py'))
REPLAY = run_path(str(TOOLS/'Test-CoupledSteelCornerReplay.py'))
SHEAR = CORNER['SHEAR']


def TestPrefix(reference, mode='end'):
    cold = REPLAY['TestColdFields'](reference/'Cold')
    if mode in ('cold','cold94'):
        return cold
    rows = cold[:88]
    if mode=='cold88':
        return rows
    for folder, through in [('refine16', 30), ('contC', 30)]:
        path = reference/'Trials'/folder
        data = json.loads((path/'Proof.json').read_bytes())
        for i, record in enumerate(data['tests'][:through+1]):
            if 'verified' in record:
                field = np.load(path/f'Accepted{i}.npy')
                rows.append((field[:60], 1., field[-1], record['verified']))
    return rows


class TestMinimax:
    """Минимизирует максимум линеаризованных невязок с ограничением физического приращения."""

    def __init__(self, model, basis, anchor, factor, target, step, point=None):
        self.model = model
        raw = model.TestRawCompression(anchor)[:,:model.nc]
        self.point = tuple(map(int,np.unravel_index(raw.argmax(), raw.shape))) if point is None else point
        self.operator = model.op[self.point]
        self.inverse = np.linalg.pinv(self.operator)
        self.target = target
        self.control_tol = min(3.33333333e-9, step*.1)
        self.field = anchor.copy()
        self.factor = factor
        self.chart = np.zeros((60,56))
        self.chart[:56,:52] = basis*max(step,1.e-6)
        self.chart[56:,52:] = np.eye(4)
        self.load = model.L@model.direction
        self.load_column = -np.r_[self.load[:56],model.direction[4:]/model.force_scales[4:],0.]
        self.tolerance = model.TestEvaluate(anchor, factor)[2]
        self.weights = np.r_[np.full(58,1./self.tolerance), 1./self.control_tol]

    def TestEvaluate(self, field, factor):
        residual,errors,tolerance,cuse,suse,_,forces = self.model.TestEvaluate(field,factor,signed_forces=True)
        raw = self.model.TestRawCompression(field)[self.point]
        r = np.r_[residual[:56],forces[4:],raw-self.target]*self.weights
        score=max(max(errors)/tolerance,abs(raw-self.target)/self.control_tol)
        info=dict(factor=float(factor),score=float(score),force_ratios=(errors/tolerance).tolist(),
                  control_strain=float(raw),concrete=cuse,steel=suse,worst_row=int(np.argmax(abs(r))))
        return r, info

    def TestJacobian(self,field):
        derivative=SHEAR['TestTangent'](self.model,field,shear_resultants=True)
        h=1.e-9
        gradient=np.array([(self.model.TestRawCompression(field+h*d)[self.point]-
                            self.model.TestRawCompression(field-h*d)[self.point])/(2*h) for d in self.inverse.T])
        equations=np.vstack((derivative[:56],derivative[60:],gradient@self.operator))
        return np.column_stack((equations@self.chart,self.load_column))*self.weights[:,None]

    def TestSolve(self, deadline, seed=None, score_limit=.97):
        field, factor = self.field.copy(), self.factor
        if seed is not None:
            field,factor = seed
        radius=1.
        info=None
        steps=[]
        while monotonic()<deadline and len(steps)<160:
            residual,info=self.TestEvaluate(field,factor)
            if info['score']<=score_limit and 0.<factor<100. and max(info['concrete'],info['steel'])<=1.:
                return (field,factor),info,steps
            matrix=self.TestJacobian(field)
            scale=np.maximum(1.,np.max(abs(matrix),axis=0))
            # Порядок переменных: 52 направления поля, 4 реакции, множитель, максимальная невязка.
            matrix=matrix/scale
            constraints=np.c_[np.vstack((matrix,-matrix)), -np.ones(2*len(residual))]
            widths=np.r_[np.full(52,radius),np.full(4,np.inf),np.inf]*scale
            bounds=[(-v,v) for v in widths]+[(0.,None)]
            lp=linprog(np.r_[np.zeros(57),1.],A_ub=constraints,b_ub=np.r_[-residual,residual],
                       bounds=bounds,method='highs')
            attempt=dict(radius=radius,score=info['score'],residual=float(max(abs(residual))),status=int(lp.status))
            steps.append(attempt)
            if not lp.success:
                break
            predicted=float(lp.x[-1]); attempt['linear_best']=predicted
            dx=lp.x[:-1]/scale
            dfield=self.chart@dx[:-1]
            old=max(abs(residual)); gain=old-predicted
            accepted=False
            for shrink in (1.,.5,.25,.125,.0625):
                trial=field+shrink*dfield; load=factor+shrink*dx[-1]
                trial_r,trial_info=self.TestEvaluate(trial,load)
                actual=max(abs(trial_r))
                if 0.<load<100. and (trial_info['score']<=score_limit or actual<old-1.e-6*max(old,1.)):
                    ratio=(old-actual)/max(shrink*gain,1.e-14)
                    radius=min(8.,radius*(1.7 if ratio>.65 and shrink==1. else .8))
                    field,factor=trial,load
                    attempt.update(new=float(actual),fraction=shrink,ratio=float(ratio))
                    accepted=True
                    break
            if not accepted:
                radius*=.3
            if radius<1.e-5: break
        return None,info,steps


def TestTerminalSensitivity(model,field,factor,use,prior,relative_accuracy=.02,*,componentwise=False):
    """Локальный прогноз неопределённости λ в той же системе равновесия и предельного сжатия, что в проверке Mx."""
    state=model.TestResponse(field)[1][2]
    coord=state[1,:,:model.nc]
    station,point=np.unravel_index(coord.argmax(),coord.shape)
    target=float(model.TestRawCompression(field)[station,point])
    assert abs(coord[station,point]-target)<1.e-8 and coord[station,point]>model.state[2][1,station,point]
    def residual(trial):
        mechanical=model.TestEvaluate(trial,factor)[0]
        control=30000.*(model.TestRawCompression(trial)[station,point]-target)
        return np.r_[mechanical,control]
    current=residual(field)
    norm=max(.0001,float(max(abs(current))),float(max(model.TestEvaluate(field,factor)[1])))
    # Покомпонентная оценка сохраняет нижнюю границу .0001 МПа для каждого уравнения.
    error_bounds=np.maximum(.0001,abs(current)) if componentwise else norm
    checks=[]
    for step in (1.e-6,5.e-7):
        columns=[]
        for degree in range(60):
            change=np.zeros(60); change[degree]=step*model.scale[degree]
            columns.append((residual(field+change)-residual(field-change))/(2.*step))
        external=-(model.L@model.direction)*np.r_[np.ones(56), np.full(4,30000.)]
        matrix=np.column_stack((*columns,np.r_[external,0.]))
        unit=np.zeros(61); unit[-1]=1.
        adjoint=np.linalg.solve(matrix.T,unit)
        uncertainty=float(np.sum(abs(adjoint)*error_bounds)) if componentwise else norm*float(sum(abs(adjoint)))
        checks.append(dict(step=step,error=float(max(abs(matrix.T@adjoint-unit))),
                           lambda_uncertainty=uncertainty))
    # Остаток до ограничения относится к той же точке и её текущей мере; максимум по сечению хранит другую историю.
    prior_current=float(model.TestRawCompression()[station,point])/model.compression_limit
    if use <= prior_current:
        raise ValueError('Текущая мера определяющей бетонной точки не увеличилась относительно принятого состояния.')
    remainder=(1.-use)*abs(factor-prior['factor'])/(use-prior_current)
    combined=max(c['lambda_uncertainty'] for c in checks)+remainder
    return dict(point=int(point)+1,station=int(station)-1,raw=target,stored=float(coord[station,point]),norm_MPa=norm,
                estimates=checks,remainder_lambda=remainder,prior_current_use=prior_current,
                prior_section_maximum_use=float(prior['compression_use']),combined_lambda_estimate=combined,
                required_lambda_accuracy=relative_accuracy*factor,local_accuracy_passed=bool(combined<=relative_accuracy*factor))


def TestAudit(reference,out,run):
    source=json.loads((run/'Proof.json').read_bytes())
    prefix=TestPrefix(reference,source.get('prefix_mode','end'))
    assert len(prefix)==source['prefix']
    case=reference/'Cold'
    out.mkdir(parents=True,exist_ok=False)
    model=SHEAR['TestModel'](out,case)
    native=REPLAY['CREATE'](model,0,out)
    limits=np.fromfile(case/'ReadBack.bin','<f8')[:3]
    coords=np.zeros((3,model.nc,2)); records=[]
    packet=np.load(run/'Fields.npz')
    extension=[(field,1.,factor,row) for field,factor,row in zip(packet['fields'],packet['factors'],source['records'],strict=True)]
    assert extension
    rows=prefix+extension
    try:
        for i,(field,fraction,factor,expected) in enumerate(rows):
            if i==len(rows)-1:
                use=float(model.TestResponse(field)[1][2][1,:,:model.nc].max()/limits[2])
                terminal=TestTerminalSensitivity(model,field,factor,use,records[-1],source.get('lambda_percent',2.)/100.)
            row,coords=SHEAR['TestRecord'](native,model,field,factor,model.offset*fraction,model.direction,limits,np.zeros(60),coords)
            if expected:
                assert max(abs(row[key]-expected[key]) for key in ('factor','compression_use','bar_use','hoop_use'))<1.e-9
                assert max(abs(np.asarray(expected['resultant_N_Nmm'])-row['resultant_N_Nmm'])/model.force_scales)<1.e-8
            records.append(row)
        err=float(np.max(abs(SHEAR['TestReadCoordinates'](native)-coords)))
        assert err<1.e-10
        peak=max(r['factor'] for r in records)
        result=dict(prefix=len(prefix),extension=len(extension),all_replayed=len(records),peak_lambda=peak,
                    terminal_lambda=factor,terminal_compression=records[-1]['compression_use'],
                    terminal_sensitivity=terminal,max_force_ratio=max(r['max_error_MPa']/r['tolerance_MPa'] for r in records),
                    native_coordinate_error=err,physical_cold_capacity_certified=False,
                    fields_sha256=hashlib.sha256((run/'Fields.npz').read_bytes()).hexdigest())
        (out/'Audit.json').write_text(json.dumps(result,indent=2),encoding='utf-8')
        print(json.dumps(result,indent=2),flush=True)
    finally:
        native.CloseTest()


def TestExcelEndpoint(reference, out, run, case):
    """Воспроизводит историю до последнего шага и независимо проверяет фактическое поле из Excel."""
    data = json.loads((run/'Proof.json').read_bytes())
    prefix = TestPrefix(reference, data.get('prefix_mode', 'end'))
    with np.load(run/'Fields.npz') as extension:
        rows = prefix + [(field, 1., factor, None) for field, factor in
                         zip(extension['fields'][:-1], extension['factors'][:-1], strict=True)]
    raw = (case/'SpatialArc.bin').read_bytes()
    width, count, seeded, _, previous, current, guess = struct.unpack_from('<iii4d', raw)
    assert (width, count) == (60, len(rows)) and seeded in (0, 1)
    saved = np.frombuffer(raw, '<f8', offset=44).reshape(-1, width)
    assert len(saved) == count + seeded and np.array_equal(saved[:count], [row[0] for row in rows])
    assert previous == rows[-2][2] and current == rows[-1][2]
    cold = reference/'Cold'
    assert all((cold/name).read_bytes() == (case/name).read_bytes() for name in ('Input.bin', 'Limits.bin'))
    assert json.loads((case/'ExcelRun.txt.ProcessClosure.json').read_bytes())['Passed']
    limits = np.fromfile(cold/'ReadBack.bin', '<f8')[:3]
    result = np.fromfile(case/'ASDStrainResult.bin', '<f8')
    assert result[0] in (0., 1.) and len(result) == (74 if result[0] else 8)
    proof = dict(accepted=bool(result[0]), prefix=count, predicted_lambda=guess, solver_seconds=result[2],
                 iterations=int(result[7]), source_sha256=hashlib.sha256(raw).hexdigest())
    out.mkdir(parents=True, exist_ok=False)
    if result[0]:
        model = SHEAR['TestModel'](out, cold)
        native = REPLAY['CREATE'](model, 0, out)
        coords = np.zeros((3, model.nc, 2))
        try:
            for field, fraction, factor, _ in rows:
                row, coords = SHEAR['TestRecord'](native, model, field, factor, model.offset*fraction,
                                                  model.direction, limits, np.zeros(60), coords)
            field, factor = result[14:], result[1]
            row, coords = SHEAR['TestRecord'](native, model, field, factor, model.offset, model.direction,
                                              limits, np.zeros(60), coords)
            point, side, target = struct.unpack('<iid', (case/'ASDStrainControl.bin').read_bytes())
            actual = coords[side+1, point-1, 1]
            assert abs(actual-target)*30000. <= .0001
            error = max(abs(np.asarray(row['resultant_N_Nmm']) - result[8:14])/model.force_scales)
            assert error < 1.e-7 and abs(row['compression_use'] - result[3]) < 1.e-9
            native_error = np.max(abs(SHEAR['TestReadCoordinates'](native)-coords))
            assert native_error < 1.e-10
            available, uncertainty = np.fromfile(case/'ASDStrainUncertainty.bin', '<f8')
            assert available == 1.
            proof.update(row=row, native_coordinate_error=float(native_error), excel_force_difference_MPa=float(error),
                         control_point=point, control_side=side, target=target, actual=float(actual),
                         excel_lambda_uncertainty=uncertainty, relative_lambda_uncertainty=uncertainty/factor)
            end_packet=case/'ASDMaterialEndUncertainty.bin'
            if end_packet.exists():
                available,actual_uncertainty=np.fromfile(end_packet,'<f8')
                assert available==1.
                proof.update(material_end_lambda_uncertainty=actual_uncertainty,
                             relative_material_end_lambda_uncertainty=actual_uncertainty/factor)
        finally:
            native.CloseTest()
    (out/'Audit.json').write_text(json.dumps(proof, indent=2), encoding='utf-8')
    print(json.dumps(proof), flush=True)


def TestMain():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--reference',type=Path,required=True)
    p.add_argument('--out',type=Path,required=True)
    p.add_argument('--step',type=float,default=5.e-6)
    p.add_argument('--seconds',type=float,default=150.)
    p.add_argument('--seed',choices=('anchor','secant'),default='anchor')
    p.add_argument('--stop-use',type=float,default=.99999)
    p.add_argument('--max-step',type=float)
    p.add_argument('--try-larger-start',action='store_true',
                   help='После отказа первой ступени попробовать удвоенное приращение из того же состояния перед дроблением.')
    p.add_argument('--lambda-percent',type=float,help='Оценивать точность λ на последнем шаге и при необходимости уточнять его от той же истории.')
    p.add_argument('--prefix-mode',choices=('end','cold','cold88','cold94'),default='end',
                   help='cold использует весь журнал самостоятельного запуска в Cold без добавления внешних полей.')
    p.add_argument('--audit',type=Path)
    p.add_argument('--excel-case',type=Path, help='Проверить последний шаг Excel на префиксе уточнения --audit.')
    args=p.parse_args()
    if args.excel_case:
        if not args.audit:
            p.error('Для проверки Excel требуется уточнение --audit.')
        TestExcelEndpoint(args.reference,args.out,args.audit,args.excel_case)
        return
    if args.audit:
        TestAudit(args.reference,args.out,args.audit)
        return
    if not 0.<args.seconds<=240. or not 1.e-8<=args.step<=.0002 or not .99<=args.stop_use<1.:
        p.error('Шаг, цель или бюджет вне допустимого диапазона.')
    if args.max_step is not None and (not np.isfinite(args.max_step) or args.max_step<args.step):
        p.error('Максимальный шаг должен быть конечным и не меньше начального шага.')
    if args.lambda_percent is not None and not 0.<args.lambda_percent<100.:
        p.error('Относительный допуск нагрузки должен лежать между 0 и 100%.')
    args.out.mkdir(parents=True,exist_ok=False)
    start=monotonic()
    case=args.reference/'Cold'
    model=SHEAR['TestModel'](args.out,case)
    prefix=TestPrefix(args.reference,args.prefix_mode)
    native=REPLAY['CREATE'](model,0,args.out)
    limits=np.fromfile(case/'ReadBack.bin','<f8')[:3]
    metric=CORNER['TestMetric'](model)
    basis=CORNER['TestEquilibriumTangent'](model,metric).basis
    fields=[]; factors=[]; records=[]
    proof=dict(prefix=len(prefix),prefix_mode=args.prefix_mode,seed=args.seed,initial_step=args.step,stop_use=args.stop_use,max_step=args.max_step,
               try_larger_start=args.try_larger_start,attempts=[],records=records)
    coords=np.zeros((3,model.nc,2))
    if args.lambda_percent is not None:
        proof['lambda_percent']=args.lambda_percent
        proof['terminal_refinement']=[]
    try:
        for field,fraction,factor,expected in prefix:
            row,coords=SHEAR['TestRecord'](native,model,field,factor,model.offset*fraction,model.direction,limits,np.zeros(60),coords)
            if expected: assert abs(expected['compression_use']-row['compression_use'])<1.e-9
            fields.append(field); factors.append(factor)
        proof['prefix_terminal']=row
        step=args.step
        larger_start_tried=False
        while monotonic()<start+args.seconds and len(records)<120:
            anchor=fields[-1]
            current=float(model.state[2][1,:,:model.nc].max())
            target=min(current+step,limits[2]*args.stop_use)
            if target<=current+3.4e-9: break
            solver=TestMinimax(model,basis,anchor,factors[-1],target,target-current)
            seed=None
            if args.seed=='secant':
                movement=anchor-fields[-2]
                slope=(model.TestRawCompression(anchor)[solver.point]-model.TestRawCompression(fields[-2])[solver.point])
                if slope>1.e-13:
                    multiplier=min(step/slope,4.)
                    seed=anchor+multiplier*movement,factors[-1]+multiplier*(factors[-1]-factors[-2])
            solution,best,steps=solver.TestSolve(min(start+args.seconds,monotonic()+14.),seed)
            proof['attempts'].append(dict(target=target,station=solver.point[0],point=solver.point[1],best=best,steps=steps))
            if solution is None:
                if args.try_larger_start and not records and not larger_start_tried and step==args.step:
                    larger_start_tried=True
                    larger=min(2.*args.step,args.max_step or 8.*args.step,limits[2]*args.stop_use-current)
                    if larger>step:
                        step=larger
                        continue
                if not records and step>args.step:
                    step=args.step
                step*=.4
                if step<args.step/512: break
                continue
            field,factor=solution
            if args.lambda_percent is not None and best['concrete']>=args.stop_use-2.e-6:
                # Последняя цель ещё не принята. Повторный корректор меняет только допустимую невязку этой пробы.
                prior=records[-1] if records else proof['prefix_terminal']
                for retry in range(3):
                    use=float(model.TestResponse(field)[1][2][1,:,:model.nc].max()/limits[2])
                    error=TestTerminalSensitivity(model,field,factor,use,prior,args.lambda_percent/100.)
                    proof['terminal_refinement'].append(error)
                    if error['local_accuracy_passed'] or retry==2:
                        break
                    bound=min(.8*best['score'],.7*best['score']*error['required_lambda_accuracy']/error['combined_lambda_estimate'])
                    polished,info,steps=solver.TestSolve(min(start+args.seconds,monotonic()+14.),(field,factor),bound)
                    if polished is None:
                        break
                    field,factor=polished
                    best=info
            row,coords=SHEAR['TestRecord'](native,model,field,factor,model.offset,model.direction,limits,np.zeros(60),coords)
            row['target']=target
            row['actual']=float(coords[solver.point][1])
            row['distance']=float(np.linalg.norm(metric@(field-anchor)))
            assert row['actual']>=target-solver.control_tol-1.e-12
            records.append(row); fields.append(field); factors.append(factor)
            print(len(records),round(factor,7),row['compression_use'],flush=True)
            step=min(args.max_step or 8.*args.step,step*1.6)
        proof['seconds']=monotonic()-start
        proof['native_max_coordinate_error']=float(np.max(abs(SHEAR['TestReadCoordinates'](native)-coords)))
        assert proof['native_max_coordinate_error']<1.e-10
    finally:
        native.CloseTest()
        np.savez_compressed(args.out/'Fields.npz',fields=np.array(fields[len(prefix):]),factors=np.array(factors[len(prefix):]))
        (args.out/'Proof.json').write_text(json.dumps(proof,indent=2),encoding='utf-8')
        print('accepted',len(records),'max',max(factors),'last',factors[-1],'seconds',monotonic()-start,flush=True)


if __name__=='__main__':
    TestMain()
