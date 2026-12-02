"""ДЛЯ ТЕСТОВ. Повтор траекторий на исходном материале, угол поворота и производная корректора."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import struct
from time import monotonic

import numpy as np


TOOLS = Path(__file__).parent
DRIVER = run_path(str(TOOLS/'Test-CoupledMixedSteelTransition.py'))
REPLAY = run_path(str(TOOLS/'Test-CoupledSteelCornerReplay.py'))


def TestTransition(reference, output):
    case = reference/'Cold'
    model = DRIVER['SHEAR']['TestModel'](output, case)
    logged = REPLAY['TestColdFields'](case)
    fields = np.array([r[0] for r in logged])
    anchor, prior = fields[87], fields[86]
    limits = np.fromfile(case/'ReadBack.bin', '<f8')[:3]
    row, bar = DRIVER['CORNER']['CONTROL']['TestBarProjection'](model, anchor, limits)
    j = bar['point']-1-model.nc
    axis = model.axis[model.nc+j]@model.op[:, model.nc+j]
    metric = DRIVER['CORNER']['TestMetric'](model)
    incoming = metric@(anchor-prior)
    incoming /= np.linalg.norm(incoming)
    loads = model.offset.copy()
    before_yield = []
    for i, (field, fraction, factor, _) in enumerate(logged[:88], 1):
        model.offset = loads*fraction
        _, errors, tolerance, *_ = model.TestEvaluate(field, factor)
        assert max(errors)<=tolerance
        margin = model.fyt[0,j]-(model.E*(axis@field-model.plastic[:,j])-model.back[:,j])
        previous = model.state[2][:,:,:model.nc].transpose(1,2,0)
        model.TestResponse(field, True)
        if i>=83:
            before_yield.append(dict(index=i, factor=factor, margin_MPa=margin.tolist(),
                                     residual_over_tolerance=(errors/tolerance).tolist()))
    history = DRIVER['TestHistoryDirection'](model, prior, anchor, previous)
    turns = []
    for name in ('Trials/refine16/Accepted0.npy','End2/Segment0Part1.npy','End4/Segment0Part1.npy','End8/Segment0Part1.npy'):
        accepted = np.load(reference/name)
        field, factor = accepted[:60], float(accepted[-1])
        movement = metric@(field-anchor)
        cosine = float(incoming@movement/np.linalg.norm(movement))
        _, errors, tolerance, _, _, state = model.TestEvaluate(field, factor)
        measure = history.TestMeasure(state)
        assert max(errors)<=tolerance and measure>history.threshold
        turns.append(dict(file=name, factor=factor, cosine=cosine, degrees=float(np.degrees(np.arccos(cosine))),
                          length=float(np.linalg.norm(movement)), history=measure, noise_threshold=history.threshold))

    free = DRIVER['CORNER']['TestEquilibriumTangent'](model,metric).basis
    step = 1.e-5
    sphere = DRIVER['TestSphere'](metric,free,anchor,incoming,step,history)
    projection=metric.T@incoming
    part = DRIVER['CORNER']['TestCorner'](model,prior,anchor,projection,bar,projection@anchor+step,True)
    problem = DRIVER['TestMixedStep'](part,'mixed',anchor,monotonic()+15.,.25,sphere)
    rng = np.random.default_rng(42)
    q = rng.normal(0., .035, 51)
    free_field = problem.TestChart(q)[0]
    full = np.r_[free_field, np.zeros(4)]
    _, exact = problem.TestPlastic(full)
    control = part.TestField(free_field,None)[2]
    vector=np.r_[q,exact.ravel()]
    fixed = problem.TestEquations(vector, .01)
    equivalence = float(max(abs(fixed[:-6]*problem.scale-control)))
    assert equivalence < 1.e-10
    vector[51:] += rng.normal(0., .009, 6)
    direction=rng.normal(size=len(vector))
    direction/=np.linalg.norm(direction)
    jac=problem.TestEquations(vector, .01, True)@direction
    jac_checks=[]
    for delta in (1.e-5, 5.e-6):
        deriv=(problem.TestEquations(vector+delta*direction,.01)-problem.TestEquations(vector-delta*direction,.01))/(2.*delta)
        jac_checks.append(float(np.linalg.norm(jac-deriv)/np.linalg.norm(deriv)))
    hist_gradient=history.TestGradient(full)
    delta_field=problem.TestChart(q)[1]@direction[:51]
    hist_direction=float(hist_gradient@delta_field)
    def measure(f):
        return history.TestMeasure(model.TestResponse(f)[1])
    d=np.r_[delta_field, np.zeros(4)]
    h=1.e-4
    hist_fd=(measure(full+h*d)-measure(full-h*d))/(2.*h)
    gradient_error=float(abs(hist_direction-hist_fd)/max(abs(hist_fd),1.e-18))
    if max(jac_checks)>.01 or gradient_error>.01:
        raise ValueError(f'Проверка касательной: {jac_checks}, {gradient_error}')
    for index,(field,fraction,factor,_) in enumerate(logged[88:],89):
        model.offset = loads*fraction
        _, errors, tolerance, *_ = model.TestEvaluate(field,factor)
        margin=model.fyt[0,j]-(model.E*(axis@field-model.plastic[:,j])-model.back[:,j])
        assert max(errors)<=tolerance
        before_yield.append(dict(index=index, factor=factor, margin_MPa=margin.tolist(),residual_over_tolerance=(errors/tolerance).tolist()))
        model.TestResponse(field,True)
    return dict(cold=before_yield,reference_turns=turns,mixed_equation_error_MPa=equivalence,
                mixed_directional_derivative_relative=jac_checks,history_derivative_relative=gradient_error)


def TestExcelOrientation(reference, lab, turns):
    source = reference/'Cold'
    case = lab/'PathMy'
    packet = (case/'SpatialArc.bin').read_bytes()
    assert struct.unpack_from('<iii',packet)==(60,88,0)
    assert packet[44:]==(source/'History.bin').read_bytes()[4:4+88*60*8]
    for name in ('Input.bin','Limits.bin'):
        assert (case/name).read_bytes()==(source/name).read_bytes()
    raw = (case/'SpatialOrientation.bin').read_bytes()
    assert struct.unpack_from('<i',raw)[0]==len(turns)
    input_rows = np.frombuffer(raw,'<f8',offset=4).reshape(-1,62)
    results = np.fromfile(case/'SpatialOrientationResult.bin','<f8').reshape(-1,2)
    maximum = 0.
    angles = []
    for row,(advance,length),turn in zip(input_rows,results,turns,strict=True):
        np.testing.assert_array_equal(row[2:],np.load(reference/turn['file'])[:60])
        expected = np.array([turn['cosine']*turn['length'], turn['length']])
        maximum=max(maximum, float(np.max(abs(expected-np.array([advance,length])))))
        assert length>0. and (advance>0.)==(turn['cosine']>0.)
        angles.append(float(np.degrees(np.arccos(advance/length))))
    assert maximum<1.e-12
    assert json.loads((case/'OrientationRun.txt.ProcessClosure.json').read_text('utf-8-sig'))['Passed']
    identity = json.loads((lab/'docs/regression/CodeUpdate.json').read_text('utf-8-sig'))
    assert identity['Compiled'] and 'TOTAL_CONCRETE_CAPACITY_EXECUTION: passed=1; failed=0' in (case/'OrientationRun.txt').read_text('utf-8-sig')
    return dict(angles=angles, maximum_absolute_error=maximum, workbook_sha256=identity['WorkbookSHA256'])


def TestMain():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--reference',type=Path,required=True)
    parser.add_argument('--runs',type=Path,required=True)
    parser.add_argument('--out',type=Path,required=True)
    parser.add_argument('--cases',nargs='+',required=True)
    parser.add_argument('--refined',nargs='*',default=[])
    parser.add_argument('--excel',type=Path)
    args=parser.parse_args()
    args.out.mkdir(parents=True,exist_ok=False)
    case=args.reference/'Cold'
    result=TestTransition(args.reference,args.out)
    result['series']={}
    original=REPLAY['TestColdFields'](case)
    for name in args.cases:
        run=args.runs/name
        proof=json.loads((run/'Proof.json').read_bytes())
        assert all(hashlib.sha256((case/file).read_bytes()).hexdigest()==digest for file,digest in proof['source'].items())
        fields=np.load(run/'Accepted.npy')
        records=original[:proof['prefix']]+[(f[:60],1.,f[-1],row) for f,row in zip(fields,proof['records'],strict=True)]
        for field,row in zip(fields,proof['records'],strict=True):
            assert field[-1]==row['factor']
        result['series'][name]=REPLAY['TestReplay'](args.out/name,case,records)
    for name in args.refined:
        run=args.runs/name
        proof=json.loads((run/'Subdivision.json').read_bytes())
        assert all(hashlib.sha256((case/file).read_bytes()).hexdigest()==digest for file,digest in proof['source'].items())
        records=list(original[:proof['prefix']])
        for segment in proof['segments']:
            for substep,attempt in enumerate(segment['substeps'], 1):
                if 'verified' in attempt:
                    field=np.load(run/f"Segment{segment['index']}Part{substep}.npy")
                    assert field[-1]==attempt['verified']['factor']
                    records.append((field[:60],1.,field[-1],attempt['verified']))
        result['series'][name]=REPLAY['TestReplay'](args.out/name,case,records)
    if args.excel:
        result['excel']=TestExcelOrientation(args.reference,args.excel,result['reference_turns'])
    (args.out/'Audit.json').write_text(json.dumps(result,indent=2),encoding='utf-8')
    print('Проверено серий:',len(result['series']), 'ошибки производных:',
          result['mixed_directional_derivative_relative'],result['history_derivative_relative'])


if __name__=='__main__':
    TestMain()
