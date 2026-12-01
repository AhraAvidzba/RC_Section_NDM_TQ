"""Независимый локальный поиск Xc с точным исключением калибровочных переменных и множителя нагрузки."""
import argparse
from copy import copy
import json
import os
from pathlib import Path
from runpy import run_path
import struct
import time

import numpy as np
from scipy.linalg import null_space
from scipy.optimize import least_squares, root


here=Path(__file__).resolve().parent
fixture=run_path(str(here/'Test-CoupledHoopMaterial.py'))
driver=fixture['driver']


class MaterialRoot:
    def __init__(self, case, *, history_file=None, prefix=None):
        native=case/'Cold/Native'
        history=json.loads((case/'NativeEvidence.json').read_bytes())['runs']['Cold']['longest_accepted']
        path=native/history['file']
        assert driver['sha'](path)==history['sha256']
        if history_file is not None:
            path=native/history_file
        self.digest=driver['sha'](path)
        packet=driver['packets']['TestReadPacket'](path,b'NDMMAINHIST00003')
        self.count=int(packet[0][2])
        self.states=[np.r_[x,lam[1]] for x,lam in zip(packet[5::2],packet[4::2],strict=True)]
        if prefix is not None:
            assert 2<=prefix<=len(self.states)
            self.states=self.states[:prefix]
        self.base,self.direction=packet[1:3]
        api=driver['helpers']
        ctx=run_path(str(api/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](
            case/'Cold',self.count,native/'MainCapacity.Operators.csv')
        self.ctx=ctx
        ctx.TestForcePointCount=self.count
        ctx.ops.logFile(os.devnull,'-noEcho')
        self.tangent=run_path(str(api/'Native-TestASDForceContext.py'))['TestNativeJacobian']
        benchmark=run_path(str(here/'Test-CoupledDenseASDSpeed.py'))
        self.dense=run_path(str(here/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](
            ctx.op[:,:self.count],json.loads((case/'Cold/Input/MaterialContract.json').read_bytes()),
            json.loads((benchmark['lab']/'Adjusted.json').read_bytes()))
        self.limit=struct.unpack('<iddi',(case/'Cold/Input/PhysicalLimits.bin').read_bytes())[1]
        self.uses=[]
        for state in self.states:
            self.commit(state)
        amplitude=np.max(abs(ctx.op),axis=(0,1,2))
        assert np.all(amplitude[56:]==0) and np.all(ctx.g[56:,56:]==0) and np.all(ctx.L[56:]==0)
        assert np.all(ctx.w[:,:,56:]==0) and np.all(ctx.v[:,:,56:]==0)
        scales=.001/amplitude[:56]
        self.basis=scales[:,None]*null_space(ctx.g[56:,:56]*scales)
        columns=np.column_stack((ctx.g[:56,56:],-(ctx.L@self.direction)[:56]))
        self.left=null_space(columns.T).T
        self.recover=np.linalg.pinv(columns)
        assert self.basis.shape==(56,52) and self.left.shape==(51,56)
        np.testing.assert_allclose(self.recover@columns,np.eye(5),atol=1.e-10)
        weighted=(ctx.op[:,:,:,:56]*np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum())*
                  [1,1,1,.5,.5,.5])[None,:,:,None]).reshape(-1,56)
        self.metric=weighted.T@weighted
        self.origin=np.zeros(56)
        self.last_q=None
        self.linear_control=None
        self.calls=0
        self.matrices=0

    def commit(self,z):
        trial=self.dense.evaluate(z[:60])
        self.uses.append(trial[2][:,1].max()/self.limit)
        self.ctx.ResponseTest(z[:60],True)
        self.dense.commit(trial)

    def evaluate(self,q):
        if self.last_q is not None and np.array_equal(q,self.last_q):
            return self.res
        field=np.r_[self.origin+self.basis@q,np.zeros(4)]
        equations=self.ctx.EvaluateTest(field,0.,self.base,self.direction,np.zeros(60),0.,0.)[0][:56]
        z=self.recover@(-equations)
        self.state=np.r_[field[:56],z]
        trial=self.dense.evaluate(field)
        values=trial[2][:,1]
        self.point=int(np.argmax(values))
        if self.linear_control is None:
            control=values[self.point]-self.goal*self.limit
        else:
            row,target=self.linear_control
            control=row@field[:56]-target
        self.res=np.r_[self.left@equations,30000*control]
        self.last_q=q.copy()
        self.calls+=1
        return self.res

    def matrix(self,q):
        self.evaluate(q)
        tangent=self.tangent(self.ctx,self.state[:60])
        weak=self.left@tangent[:56,:56]@self.basis
        if self.linear_control is not None:
            return np.vstack((weak,30000*self.linear_control[0]@self.basis))
        idx=self.point
        local=copy(self.dense)
        local.op=np.eye(6)[None,:,:]
        for name in ('effective','measures','prior_strain'):
            setattr(local,name,getattr(self.dense,name)[idx:idx+1])
        B=self.dense.op[idx]
        epsilon=B@self.state[:60]
        h=1.e-9
        derivative=np.array([(local.evaluate(epsilon+d)[2][0,1]-local.evaluate(epsilon-d)[2][0,1])/(2*h)
                             for d in h*np.eye(6)])
        self.matrices+=1
        return np.vstack((weak,30000*derivative@B[:,:56]@self.basis))

    def modal_seeds(self, best, spacing):
        """Пробует соседние стороны почти вырожденной касательной без коммита материала."""
        _, singular, vectors = np.linalg.svd(self.matrix(best), full_matrices=False)
        for mode in (-1, -2):
            vector = vectors[mode]
            physical = self.basis @ vector
            length = np.sqrt(physical @ self.metric @ physical)
            for fraction in (.125, .5, 1.):
                for sign in (-1, 1):
                    offset = sign * fraction * spacing
                    yield (best + vector * (offset / length),
                           dict(mode=int(-mode), signed_spacing=sign*fraction,
                                singular_value=singular[mode], largest_singular_value=singular[0]))

    def search(self,goal,modal=False,guide=None):
        a,b=self.states[-2:]
        self.goal=goal
        self.last_q=None
        # Проецируем начало на точные условия калибровки.
        self.origin=self.basis@np.linalg.lstsq(self.basis,b[:56],rcond=None)[0]
        chord=b[:56]-a[:56]
        ds=np.sqrt(chord@self.metric@chord)
        growth=(goal-self.uses[-1])/(self.uses[-1]-self.uses[-2])
        seed=np.linalg.lstsq(self.basis,b[:56]+growth*chord-self.origin,rcond=None)[0]
        rows=[]
        best=seed
        least=np.inf
        def starts():
            if guide is not None:
                # Интерполяция даёт только прогноз. Каждая проба использует фактически принятую историю.
                for label, field in guide:
                    yield label, np.linalg.lstsq(self.basis,field[:56]-self.origin,rcond=None)[0], {}
            for method in ('hybr','trf','hybr-from-best'):
                yield method, best, {}
            if modal:
                # Все модальные прогнозы строятся вокруг одного минимума исходной невязки.
                for candidate, details in self.modal_seeds(best.copy(), ds):
                    yield 'modal-hybr', candidate, details

        for method, start, details in starts():
            if method=='trf':
                sol=least_squares(self.evaluate,start,jac=self.matrix,x_scale='jac',max_nfev=100,
                                  ftol=1.e-12,gtol=1.e-12,xtol=1.e-12)
            else:
                sol=root(self.evaluate,start,jac=self.matrix,method='hybr',options={'xtol':1.e-10,'maxfev':100})
            residual=self.evaluate(sol.x)
            if np.linalg.norm(residual)<least:
                best,least=sol.x,np.linalg.norm(residual)
            z=self.state.copy()
            ctx=self.ctx
            _,err,force,_=ctx.EvaluateTest(z[:60],z[-1],self.base,self.direction,np.zeros(60),0.,0.)
            station,point=divmod(self.point,self.count)
            xc=ctx.ops.NDTest('GetResponse',station*len(ctx.coords)+point+1,'equivalentTotalStrain')[1]
            use=xc/self.limit
            eps=np.einsum('spcd,d,pc->sp',ctx.op[:,self.count:],z[:60],ctx.axis[self.count:])
            limits=ctx.test_steel_contract['grades']
            tension,compression=(np.where(ctx.long,limits['A400'][side+'_limit'],limits['A240'][side+'_limit'])
                                 for side in ('tension','compression'))
            steel=abs(eps)/np.where(eps>=0,tension,compression)
            dx=z[:56]-b[:56]
            distance=np.sqrt(dx@self.metric@dx)
            advance=dx@self.metric@chord/ds
            local=advance>0 and distance<=3*min(advance,max(1.,growth)*ds)
            good=bool(local and z[-1]>0 and max(err[:3])<=1.e-6 and abs(goal-use)<1.e-7 and steel.max()<1.)
            rows.append(dict(method=method,status=int(sol.status),goal=goal,lambda_value=z[-1],native_Xc=xc,
                             concrete_use=use,hoop_use=steel[:,~ctx.long].max(),longitudinal_use=steel[:,ctx.long].max(),
                             normalized_errors_MPa=err[:3].tolist(),control_MPa=float(residual[-1]),distance=distance,
                             incoming_distance=ds,advance=advance,local=bool(local),accepted=good,
                             forces_N_Nmm=force.tolist(),station=int(station)-1,point=int(point)+1,**details))
            if good:
                self.commit(z)
                self.states.append(z)
                return rows,True
            self.last_q=None
        return rows,False


def run(steps,paced=False,product=False,modal=False,target=1.,coarse=False):
    folder = 'HoopRecoveryProduct_20261201' if product else ('HoopRecoveryPacing_20261201' if paced else 'HoopRecovery_20261201')
    out=driver['scratch']/folder
    case=fixture['case_path'](8,37.5,1,out)
    instance=MaterialRoot(case)
    initial=len(instance.states)
    record=dict(prefix=initial,history_sha256=instance.digest,steps=steps,target=target,trials=[])
    start=time.monotonic()
    try:
        if not instance.uses[-1] < target <= 1.:
            raise ValueError('Цель должна быть выше достигнутой деформации и не выше её предела.')
        if coarse:
            path=driver['scratch']/'HoopRecoveryPacing_20261201'
            reference=json.loads((path/'MaterialRoot2Modal.json').read_bytes())
            fields_file=path/'MaterialRoot2ModalFields.npz'
            assert reference['completed'] and reference['fields_sha256']==driver['sha'](fields_file)
            report=driver['repo']/'docs/reports/Coupled6DRecoveryPacingD8S37.5_2026-12-01.json'
            history=json.loads(report.read_bytes())
            packet=fixture['case_path'](8,37.5,1,path)/'Cold/Native'/history['history_file']
            assert driver['sha'](packet)==reference['history_sha256']
            previous=driver['packets']['TestReadPacket'](packet,b'NDMMAINHIST00003')
            ratios=[history['states'][-1]['concrete_use']]+[r['goal'] for r in reference['trials'] if r['accepted']]
            with np.load(fields_file,allow_pickle=False) as data:
                fields=np.vstack((np.r_[previous[-1],previous[-2][1]],data['states']))
            def interpolate(use):
                j=int(np.clip(np.searchsorted(ratios,use),1,len(ratios)-1))
                f=(use-ratios[j-1])/(ratios[j]-ratios[j-1])
                return fields[j-1]+f*(fields[j]-fields[j-1])
            record['predictor_fields_sha256']=reference['fields_sha256']
        for goal in np.linspace(instance.uses[-1],target,steps+1)[1:]:
            guide=None
            if coarse:
                predicted=interpolate(goal)
                guide=[('coarse-increment',instance.states[-1]+predicted-interpolate(instance.uses[-1])),
                       ('coarse-field',predicted)]
            attempts,accepted=instance.search(float(goal),modal,guide)
            record['trials'].extend(attempts)
            if not accepted:
                break
    finally:
        instance.ctx.CloseTest()
        name=f'MaterialRoot{steps}' + ('Modal' if modal else '')
        if target != 1.:
            name += 'Target' + str(target)
        if coarse:
            name += 'Guided'
        packet=out/(name+'Fields.npz')
        np.savez_compressed(packet,states=np.array(instance.states[initial:]))
        record.update(wall_s=time.monotonic()-start,calls=instance.calls,matrices=instance.matrices,
                      fields_sha256=driver['sha'](packet),completed=len(instance.states)==initial+steps)
        driver['write'](out/(name+'.json'),record)


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('steps',type=int,choices=(1,2,4,8))
    source=parser.add_mutually_exclusive_group()
    source.add_argument('--paced',action='store_true')
    source.add_argument('--product',action='store_true')
    parser.add_argument('--modal',action='store_true')
    parser.add_argument('--target',type=float,default=1.)
    parser.add_argument('--coarse',action='store_true')
    args=parser.parse_args()
    run(args.steps,args.paced,args.product,args.modal,args.target,args.coarse)
