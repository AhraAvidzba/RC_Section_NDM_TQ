"""ДЛЯ ТЕСТОВ. Независимые локальные поправки от последнего равновесия при TimeOut."""

import argparse
from hashlib import sha256
import os
from pathlib import Path
from runpy import run_path
from zipfile import ZIP_DEFLATED, ZipFile, Path as Entry

import numpy as np
from scipy.linalg import cholesky, solve_triangular
from scipy.optimize import linprog


HERE = Path(__file__).resolve().parent
ORIGIN = run_path(str(HERE/'Test-CoupledPathOrigin.py'))
AUDIT = ORIGIN['AUDIT']
QA = ORIGIN['QA']
READ = ORIGIN['READ']
COMMON = ORIGIN['COMMON']


def pack(archive, reference, run, mask):
    """Сверяет геометрию обеих книг с источником операторов и материалами."""
    plan = READ(run/'Inputs.json')
    shape = plan['geometry']
    reference_data = READ(reference/'InputToResults.json')
    geometry = AUDIT['SINGLES']['test_geometry']
    points = geometry(READ(reference/'GeometryReadback.json'))
    assert plan['limits']==QA['STANDARD'] and reference_data['geometryFixture']==shape
    with ZipFile(archive,'x',ZIP_DEFLATED,compresslevel=8) as z:
        z.write(run/'Inputs.json','Inputs.json')
        for name in (*AUDIT['OPERATORS'],QA['FILES'][0]):
            z.write(reference/name,name)
        for mode in QA['MODES']:
            folder = run/f'{mode}-{mask:02d}-1'
            raw = READ(folder/'InputToResults.json')
            QA['MATRIX']['check_limits'](raw,plan['limits'])
            assert geometry(READ(folder/'GeometryReadback.json'))==points
            assert raw['source'].lower()==plan['source_sha256'] and raw['geometryFixture']==shape and raw['mask']==mask
            for name in COMMON:
                z.write(folder/name,f'{mode}/{name}')
            z.write(folder.with_suffix('.json'),f'{mode}/Run.json')


class LocalBalance:
    """Нормирует механические координаты по последнему шагу, исключает реакции линейных связей."""

    def __init__(self, sec, law, operators, states, before, direction, load_scale=None):
        self.sec, self.law, self.operators = sec, law, operators
        self.before, self.direction = before, direction
        self.origin = law.coordinates(states[-1,2:])
        metric = cholesky(law.metric,lower=False)
        previous = metric@(self.origin-law.coordinates(states[-2,2:]))
        window = metric@(self.origin-law.coordinates(states[-4,2:]))
        self.last_length = float(np.linalg.norm(previous))
        self.axis = previous/self.last_length
        self.window = window/np.linalg.norm(window)
        self.transform = solve_triangular(metric,np.eye(len(metric)))*self.last_length
        self.factor = states[-1,1]
        self.load_step = self.factor-states[-2,1] if load_scale is None else load_scale
        assert self.last_length>0. and self.load_step>0.
        self.tol = operators['tolerance'](before+self.factor*direction,sec)
        self.reactions = sec.g[:,sec.physical:]*sec.row_scale[:,None]
        self.reaction_inverse = np.linalg.pinv(self.reactions)
        self.weak_projection = np.eye(sec.n)-self.reactions@self.reaction_inverse

    def evaluate(self, z):
        f = np.zeros(self.sec.n)
        f[:self.sec.physical] = self.law.basis@(self.origin+self.transform@z[:-1])
        target = self.before+(self.factor+self.load_step*z[-1])*self.direction
        stress = self.law.material.response(self.sec.b@f)
        derivative = (stress[2]-stress[0])/(2*self.operators['HALF_STATION'])
        weak = (self.sec.g@f-self.sec.l@target+np.einsum('pcd,pc->d',self.sec.w,stress[1])
                +np.einsum('pcd,pc->d',self.sec.v,derivative))*self.sec.row_scale
        force = np.einsum('npc,pc->n',self.sec.integrate,stress[1])
        return f,target,stress,weak,force

    def equations(self, z):
        _,target,_,weak,force = self.evaluate(z)
        return np.r_[self.weak_projection@weak,(force-target)/self.sec.scale]/self.tol

    def check(self, z, witness):
        field,target,stress,weak,_ = self.evaluate(z)
        field[self.sec.physical:] = -self.reaction_inverse@weak
        ratio = AUDIT['residual'](self.sec,self.operators,field,target,stress)
        concrete = witness.verify_leader(witness.evaluate(field))
        return field,ratio,concrete,self.law.material.steel_criteria()


def correction(balance, seed, normal, target):
    """На каждой итерации минимизирует бесконечную норму линеаризованной невязки в ограниченной окрестности."""
    z = seed.copy()
    shifts = np.eye(len(z))*2.e-5
    radius = 0.07
    trace = []
    for _ in range(22):
        residual = balance.equations(z)
        phase = float(normal@z-target)
        current = max(abs(residual))
        if current<.92 and abs(phase)<1.e-9:
            break
        matrix = np.column_stack([(balance.equations(z+d)-balance.equations(z-d))/4.e-5 for d in shifts])
        feasible = linprog(np.r_[np.zeros(len(z)),1.],np.c_[np.vstack((matrix,-matrix)),-np.ones(2*len(residual))],
                           np.r_[-residual,residual],np.r_[normal,0.][None,:],[-phase],
                           bounds=[(-radius,radius)]*len(z)+[(0.,None)],method='highs',options={'time_limit':2.})
        if not feasible.success:
            break
        trial = z+feasible.x[:-1]
        actual = max(abs(balance.equations(trial)))
        trace.append(dict(before=current,after=actual,linear=float(feasible.fun),radius=radius))
        if actual<current:
            z = trial
            radius = min(.15,radius*1.35)
        else:
            radius *= .35
        if radius<2.e-6:
            break
    return z,trace


def inspect(source):
    folder = Entry(source)
    plan = READ(folder/'Inputs.json')
    raw = READ(folder/'full/InputToResults.json')
    assert plan['points']==100 and plan['limits']==QA['STANDARD']
    assert raw['geometryFixture']==plan['geometry'] and raw['mask'] in plan['masks']
    for mode in QA['MODES']:
        case = READ(folder/mode/'InputToResults.json')
        record = READ(folder/mode/'Run.json')
        row = case['strength'][2]
        assert case['source'].lower()==plan['source_sha256'] and record['status']==row[51]=='TimeOut'
        assert row[29]=='OK' and row[37:44]==[None]*7 and row[50] is None
        assert case['searchSeconds']==(240 if mode=='full' else 120)
        assert all(case[k]==raw[k] for k in ('geometryFixture','steelLimits','compressionLimit','loadsAtPoint','offset','mask'))
    QA['check_material'](folder,plan['limits'],plan['geometry'])
    ops = run_path(str(HERE/'Test-CoupledCompositeMyQx.py'))['test_operators']()
    ops['OPS'].logFile(os.devnull,'-noEcho')
    grid = ops['DATA']['read_grid'](folder/QA['FILES'][0])
    sec = ops['REBALANCE']['Operator'](folder/AUDIT['OPERATORS'][0],grid)
    material,limit = ops['DATA']['read_material'](folder/AUDIT['OPERATORS'][1])
    before,direction = AUDIT['load_parts'](raw,raw['mask'])
    law = ops['Equilibrium'](sec,material,limit,direction,False)
    witness = ops['CompressionWitness'](ops['OPS'],sec,material,limit)
    states = ORIGIN['read_states'](folder/'full',sec.n)
    np.testing.assert_array_equal(states,ORIGIN['read_states'](folder/'peak',sec.n))
    assert states[-1,0]==1. and max(states[:,1])==states[-1,1]
    ratio = 0.
    for s in states:
        field = s[2:]
        stress = law.material.response(sec.b@field,accept=True)
        eq = AUDIT['residual'](sec,ops,field,s[0]*before+s[1]*direction,stress)
        ratio = max(ratio,*eq.values())
        assert ratio<=1.+1.e-8
        witness.commit(witness.evaluate(field))

    balance = LocalBalance(sec,law,ops,states,before,direction)
    zero = np.zeros(len(balance.origin)+1)
    _,initial,concrete,steel = balance.check(zero,witness)
    candidates = []
    for mode,normal,parts in (('load',np.r_[np.zeros(len(zero)-1),1.],(0.,)),
                              ('last',np.r_[balance.axis,0.],(.02,.05,.1))):
        for part in parts:
            seed = zero.copy()
            if mode=='last':
                seed[:-1] = part*normal[:-1]
                seed[-1] = part
            trial,trace = correction(balance,seed,normal,part)
            field,error,use,reinforcement = balance.check(trial,witness)
            distance = float(np.linalg.norm(trial[:-1]))
            phase_error = float(normal@trial-part)
            local = (mode=='last' and abs(phase_error)<=1.e-8 and distance<=2.*part)
            candidates.append(dict(mode=mode,part=part,lambda_value=balance.factor+balance.load_step*trial[-1],
                                   phase_error=phase_error,distance_ratio=distance,equilibrium=error,concrete=use,
                                   **reinforcement,coordinates=field.tolist(),iterations=trace,
                                   accepted=bool(local and max(error.values())<=1. and max(use,*reinforcement.values())<=1.)))
    return dict(archive_sha256=sha256(Path(source.filename).read_bytes()).hexdigest(),
                geometry=plan['geometry'],mask=raw['mask'],source=plan['source_sha256'],states=len(states),
                lambda_value=balance.factor,last_field_distance_per_mille=balance.last_length,
                worst_history_residual=ratio,outgoing=dict(equilibrium=initial,concrete=concrete,**steel),
                candidates=candidates)


if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archive',type=Path)
    parser.add_argument('report',type=Path)
    parser.add_argument('--pack',type=Path,nargs=2,metavar=('REFERENCE','RUN'))
    parser.add_argument('--mask',type=int)
    args = parser.parse_args()
    if not __debug__:
        parser.error('Для проверок требуется Python без отключения assert.')
    if args.pack:
        if args.mask is None:
            parser.error('Укажите маску для сборки архива.')
        pack(args.archive,*args.pack,args.mask)
    with ZipFile(args.archive) as source:
        result = inspect(source)
    QA['MATRIX']['write_json'](args.report,result)
    print(result['states'],result['lambda_value'],
          [(s['lambda_value'],s['accepted'],max(s['equilibrium'].values())) for s in result['candidates']])
