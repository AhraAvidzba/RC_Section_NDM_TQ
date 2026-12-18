"""ДЛЯ ТЕСТОВ. Повторяет постпиковые поля и сравнивает локальные плоскости продолжения."""

import argparse
from hashlib import sha256
import os
from pathlib import Path
import re
from runpy import run_path
import struct
from zipfile import ZIP_DEFLATED, ZipFile, Path as Entry

import numpy as np
from scipy.linalg import cholesky


HERE = Path(__file__).resolve().parent
MINIMAX = run_path(str(HERE/'Test-CoupledInterruptedMinimax.py'))
AUDIT = MINIMAX['AUDIT']
QA = AUDIT['QA']
READ = AUDIT['READ']
COMMON = (*AUDIT['OPERATORS'], QA['FILES'][0])
EVIDENCE = ('InputToResults.json', 'GeometryReadback.json', 'TestAcceptedBranch.bin',
            'Attempts.csv', 'RC_Section_NDM_execution_report.txt')


def pack(archive, reference, series, mask, mode='full'):
    """Записывает принятые поля и сверенные операторы того же сечения без копии книги."""
    plan = READ(series/'Inputs.json')
    record = next(row for row in READ(series/'Latest.json') if row['mask']==mask and row['mode']==mode)
    folder = series/record['folder']
    raw,origin = (READ(path/'InputToResults.json') for path in (folder,reference))
    shape = plan['geometry']
    check_geometry = AUDIT['SINGLES']['test_geometry']
    assert check_geometry(READ(folder/'GeometryReadback.json'))==check_geometry(READ(reference/'GeometryReadback.json'))
    assert plan['points']==100 and plan['limits']==QA['STANDARD'] and raw['source'].lower()==plan['source_sha256']
    for data in (raw,origin):
        QA['MATRIX']['check_limits'](data,plan['limits'])
        assert data['geometryFixture']==shape and data['actualForcePointCount']==raw['actualForcePointCount']
    assert raw['hoopSpacing']==origin['hoopSpacing'] and raw['mask']==mask
    assert record['status']==raw['strength'][2][51]
    with ZipFile(archive,'x',ZIP_DEFLATED,compresslevel=5) as z:
        z.write(series/'Inputs.json','Inputs.json')
        QA['write_record'](z,'Run.json',record)
        for name in COMMON:
            z.write(reference/name,name)
        for name in EVIDENCE:
            z.write(folder/name,name)


def replay(sec, law, witness, ops, states, before, direction):
    """Сверяет весь префикс с полной weak-невязкой, реакциями и шестью силами."""
    errors = []
    uses = []
    for fraction,factor,*field in states:
        field = np.array(field)
        assert 0.<=fraction<=1. and factor>=0.
        stress = law.material.response(sec.b@field,accept=True)
        error = AUDIT['residual'](sec,ops,field,fraction*before+factor*direction,stress)
        trial = witness.evaluate(field)
        use = {'concrete':witness.verify_leader(trial),**law.material.steel_criteria()}
        witness.commit(trial)
        assert max(error.values())<=1.+1.e-8 and max(use.values())<=1.
        uses.append(use)
        errors.append(error)
    return errors,uses


def probe(sec, law, witness, ops, states, before, direction):
    """Сравнивает фазовые плоскости и заданную нагрузку с полной проверкой пробных полей."""
    end = states[-1,1]
    recent = np.array([law.coordinates(row[2:]) for row in states[-4:]])
    lengths = [law.norm(delta) for delta in np.diff(recent,axis=0)]
    load_scale = max(abs(np.diff(states[-4:,1])))
    if min(lengths)<=0. or load_scale<=0. or law.norm(recent[-1]-recent[0])<=0.:
        return {},[]
    balance = MINIMAX['LocalBalance'](sec,law,ops,states,before,direction,load_scale=load_scale)
    step_scale = float(np.median(lengths))
    slopes = np.diff(states[-4:,1])/lengths
    balance.transform *= step_scale/balance.last_length
    zero = np.zeros(len(balance.axis)+1)
    _,anchor_error,anchor_use,anchor_steel = balance.check(zero,witness)
    at_anchor = dict(equilibrium=anchor_error,concrete=anchor_use,**anchor_steel,
                     field_steps_per_mille=lengths,load_slopes=slopes.tolist())
    delta = 2.e-5*np.eye(len(zero))
    jacobian = np.column_stack([(balance.equations(d)-balance.equations(-d))/(4.e-5) for d in delta])
    _,singular,right = np.linalg.svd(jacobian,full_matrices=False)
    tangent = right[-1,:-1].copy()
    tangent_norm = np.linalg.norm(tangent)
    if tangent_norm<=1.e-12:
        return at_anchor,[]
    tangent /= tangent_norm
    if tangent@balance.axis<0.:
        tangent *= -1.
    orientations = (('last',balance.axis),('window',balance.window),('tangent',tangent))
    rows = []
    part = .5
    load_increment = part*(end-states[-2,1])/load_scale
    controls = [(name,np.r_[axis,0.],part,np.r_[axis*part,load_increment]) for name,axis in orientations]
    if load_increment!=0.:
        controls.append(('load',np.r_[np.zeros(len(balance.axis)),1.],load_increment,
                         np.r_[balance.axis*part,load_increment]))
    if min(slopes)*max(slopes)>0.:
        scaled_increment = part*step_scale*float(np.median(slopes))/load_scale
        controls.append(('scaled_load',np.r_[np.zeros(len(balance.axis)),1.],scaled_increment,
                         np.r_[balance.axis*part,scaled_increment]))
    for name,normal,target,guess in controls:
        corrected,steps = MINIMAX['correction'](balance,guess,normal,target)
        _,error,use,steel = balance.check(corrected,witness)
        closest = float(np.linalg.norm(corrected[:-1]))
        factor = float(end+load_scale*corrected[-1])
        phase = abs(float(normal@corrected-target))
        forward = float(balance.axis@corrected[:-1])
        accepted = (factor>=0. and phase<1.e-8 and closest<=2.*part
                    and forward>0. and max(error.values())<=1. and max(use,*steel.values())<=1.)
        rows.append(dict(orientation=name,lambda_value=factor,equilibrium=error,concrete=use,**steel,
                         phase_error=phase,distance=closest,forward=forward,
                         singular_ratio=float(singular[-1]/singular[0]),
                         accepted=bool(accepted),corrections=len(steps)))
    return at_anchor,rows


def inspect(source, prefix=None, trial=False, forward_step=None, from_terminal=False):
    folder = Entry(source)
    plan,record,raw = (READ(folder/name) for name in ('Inputs.json','Run.json','InputToResults.json'))
    assert plan['limits']==QA['STANDARD'] and raw['geometryFixture']==plan['geometry']
    mode = record['mode']
    assert mode in ('full','peak') and raw['full']==(mode=='full')
    assert raw['mask']==record['mask'] and raw['mask'] in plan['masks']
    assert raw['source'].lower()==plan['source_sha256']
    assert raw['searchSeconds']==record['budget']==(240 if mode=='full' else 120)
    assert raw['dropPercent']==(None if mode=='full' else 5.)
    row = raw['strength'][2]
    assert row[29]=='OK' and row[51]==record['status']
    if row[51] in ('TimeOut','NumFail'):
        assert row[37:44]==[None]*7 and row[50] is None
    QA['MATRIX']['check_limits'](raw,plan['limits'])
    QA['check_material'](folder,plan['limits'],plan['geometry'])
    ops = run_path(str(HERE/'Test-CoupledCompositeMyQx.py'))['test_operators']()
    ops['OPS'].logFile(os.devnull,'-noEcho')
    grid = ops['DATA']['read_grid'](folder/QA['FILES'][0])
    sec = ops['REBALANCE']['Operator'](folder/AUDIT['OPERATORS'][0],grid)
    material,limit = ops['DATA']['read_material'](folder/AUDIT['OPERATORS'][1])
    before,direction = AUDIT['load_parts'](raw,record['mask'])
    law = ops['Equilibrium'](sec,material,limit,direction,False)
    witness = ops['CompressionWitness'](ops['OPS'],sec,material,limit)
    binary = (folder/'TestAcceptedBranch.bin').read_bytes()
    count,dofs = struct.unpack_from('<ii',binary)
    assert dofs==sec.n
    states = np.frombuffer(binary,'<f8',offset=8).reshape(count,dofs+2)
    n = count if prefix is None else prefix
    assert 4<=n<=count and np.isfinite(states).all()
    states = states[:n]
    errors,uses = replay(sec,law,witness,ops,states,before,direction)
    assert states[-1,0]==1.
    peak = max(row[1] for row in states if row[0]==1.)
    if prefix is None and record['status']=='OK':
        assert row[37]==record['factor']==peak
    result = dict(geometry=plan['geometry'],mask=record['mask'],source=plan['source_sha256'],
                  workbook_status=record['status'],count=n,peak=float(peak),
                  final_factor=float(states[-1,1]),max_equilibrium=max(max(e.values()) for e in errors),
                  history=[dict(factor=float(row[1]),fraction=float(row[0]),**error,**use)
                           for row,error,use in zip(states,errors,uses)])
    if trial:
        if states[-1,1]==0.:
            result['near_origin'] = MINIMAX['ORIGIN']['check_near_origin'](
                sec,law,witness,ops,states,before,direction,strict=False)
        else:
            result['restart'],result['probes'] = probe(sec,law,witness,ops,states,before,direction)
    if forward_step is not None:
        index = n-1 if from_terminal else int(np.argmax(np.where(states[:,0]==1.,states[:,1],-np.inf)))
        assert 1<=index and states[index-1,0]==1. and states[index-1,1]<states[index,1]
        minimum_field_step = 0.
        if from_terminal:
            recent = np.array([law.coordinates(row[2:]) for row in states[-4:]])
            metric = cholesky(law.metric,lower=False)
            lengths = np.linalg.norm(np.diff(recent,axis=0)@metric.T,axis=1)
            minimum_field_step = float(np.median(lengths))
            assert minimum_field_step>0.
        else:
            assert index<n-1
            law = ops['Equilibrium'](sec,material,limit,direction,False)
            witness = ops['CompressionWitness'](ops['OPS'],sec,material,limit)
            replay(sec,law,witness,ops,states[:index+1],before,direction)
        key = 'rising_from_terminal' if from_terminal else 'rising_from_peak'
        result[key] = MINIMAX['ORIGIN']['check_rising_path'](
            sec,law,witness,ops,states,index,before,direction,forward_step,minimum_field_step=minimum_field_step)
    return result


def check_peak_support(source, reference, result):
    """Сверяет неизменность ветви и нижнюю оценку спада из двух проверенных равновесий."""
    passing,original = Entry(source),Entry(reference)
    passing_raw,original_raw = (READ(f/'InputToResults.json') for f in (passing,original))
    for key in ('geometryFixture','steelLimits','compressionLimit','hoopSpacing','loadsAtPoint','offset',
                'mask','actualForcePointCount','searchSeconds','dropPercent','full'):
        assert passing_raw[key]==original_raw[key]
    assert not passing_raw['full'] and result['workbook_status']=='OK'
    assert READ(original/'Run.json')['status']=='NumFail'
    assert all((passing/name).read_bytes()==(original/name).read_bytes() for name in COMMON)
    after,before = [(f/'TestAcceptedBranch.bin').read_bytes() for f in (passing,original)]
    n,dofs = struct.unpack_from('<ii',after)
    assert struct.unpack_from('<ii',before)[1]==dofs and after[8:]==before[8:len(after)]
    states = np.frombuffer(after,'<f8',offset=8).reshape(n,dofs+2)
    peak_index = int(np.argmax(np.where(states[:,0]==1.,states[:,1],-np.inf)))
    report = (passing/'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    pattern = (r'После пика ([\d.E+\-]+) достигнуто ([\d.E+\-]+)\. Неопределённости равновесий '
               r'([\d.E+\-]+) и ([\d.E+\-]+)\. Опорное равновесие (\d+), lambda '
               r'([\d.E+\-]+), неопределённость ([\d.E+\-]+)\.')
    matched = re.search(pattern,report)
    assert matched is not None
    peak,tail,peak_error,tail_error,index,support,support_error = map(float,matched.groups())
    assert index==peak_index and states[peak_index-1,0]==1.
    np.testing.assert_allclose([peak,tail,support], [result['peak'],result['final_factor'],states[peak_index-1,1]],
                               atol=1.e-10,rtol=0.)
    lower,upper_tail = support-support_error,tail+tail_error
    drop = 100.*(lower-upper_tail)/lower
    assert lower>1. and drop>=passing_raw['dropPercent']
    return dict(shared_prefix=n,point=int(index),support=support,lower=lower,tail_upper=upper_tail,
                drop_percent_lower=drop,support_error=support_error,peak_error=peak_error,
                peak_minus_lower_percent=100.*(peak-lower)/peak)


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('output',type=Path)
    parser.add_argument('--pack',nargs=2,type=Path,metavar=('REFERENCE','SERIES'))
    parser.add_argument('--mask',type=int)
    parser.add_argument('--mode',choices=('full','peak'),default='full',help='Режим собираемого опыта Excel.')
    parser.add_argument('--prefix',type=int)
    parser.add_argument('--probe',action='store_true')
    parser.add_argument('--forward-step',type=float,help='Диагностический шаг увеличения λ от сохранённой вершины.')
    parser.add_argument('--from-terminal',action='store_true',help='Продолжать от последнего принятого поля на подъёме.')
    parser.add_argument('--peak-support-reference',type=Path,help='Архив исходной ветви для сверки нижней опоры пика.')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    if args.forward_step is not None and not 0.<args.forward_step<float('inf'):
        parser.error('Шаг увеличения λ должен быть положительным и конечным.')
    if args.from_terminal and args.forward_step is None:
        parser.error('Для продолжения от последнего поля укажите --forward-step.')
    if args.pack:
        if args.mask is None:
            parser.error('Укажите маску нагрузки для сборки.')
        pack(args.archive,*args.pack,args.mask,args.mode)
    with ZipFile(args.archive) as source:
        output = inspect(source,args.prefix,args.probe,args.forward_step,args.from_terminal)
        if args.peak_support_reference:
            with ZipFile(args.peak_support_reference) as reference:
                output['peak_support'] = check_peak_support(source,reference,output)
    QA['MATRIX']['write_json'](args.output,output)
    print(output['geometry'],output['mask'],output['count'],output['peak'],
          output['final_factor'],output['max_equilibrium'])
