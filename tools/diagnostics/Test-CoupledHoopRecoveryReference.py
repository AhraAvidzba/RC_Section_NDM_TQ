"""Независимое продолжение шестикомпонентного равновесия от последнего сохранённого поля."""
import argparse
import json
import os
from pathlib import Path
from runpy import run_path
import time

import numpy as np
from scipy.optimize import root


here = Path(__file__).resolve().parent
fixture = run_path(str(here/'Test-CoupledHoopMaterial.py'))
driver = fixture['driver']


def continue_branch(recovered=False, concrete_control=False, tangent_chart=False):
    out = driver['scratch']/'HoopRecovery_20261201'
    case = fixture['case_path'](8, 37.5, 1,out if recovered else fixture['lab'])
    evidence = json.loads((case/'NativeEvidence.json').read_bytes())['runs']['Cold']['longest_accepted']
    native = case/'Cold/Native'
    saved = native/evidence['file']
    assert driver['sha'](saved) == evidence['sha256']
    history = driver['packets']['TestReadPacket'](saved, b'NDMMAINHIST00003')
    loads = history[2]
    fields = history[5::2]
    assert len(fields) >= 32 and np.all(history[1] == 0)
    count = int(history[0][2])
    ctx = run_path(str(driver['helpers']/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](
        case/'Cold', count, native/'MainCapacity.Operators.csv')
    ctx.TestForcePointCount = count
    ctx.ops.logFile(os.devnull, '-noEcho')
    benchmark = run_path(str(here/'Test-CoupledDenseASDSpeed.py'))
    dense = run_path(str(here/'Test-CoupledDenseASDMeasures.py'))['DenseASDMeasures'](
        ctx.op[:, :count], json.loads((case/'Cold/Input/MaterialContract.json').read_bytes()),
        json.loads((benchmark['lab']/'Adjusted.json').read_bytes()))
    grades = ctx.test_steel_contract['grades']
    tension, compression = (np.where(ctx.long, grades['A400'][side+'_limit'], grades['A240'][side+'_limit'])
                            for side in ('tension', 'compression'))
    weight = np.sqrt(ctx.weights[:,None]/(3*ctx.weights.sum())*[1,1,1,.5,.5,.5])
    weighted = (ctx.op[:,:,:,:56]*weight[None,:,:,None]).reshape(-1,56)
    metric = weighted.T @ weighted
    from struct import unpack
    concrete_limit = unpack('<iddi',(case/'Cold/Input/PhysicalLimits.bin').read_bytes())[1]
    records, accepted = [], []
    name = 'ReferenceConcrete' if concrete_control else ('ReferenceRecovered' if recovered else 'Reference')
    if tangent_chart:
        name += 'Tangent'
        tangent = run_path(str(driver['helpers']/'Native-TestASDForceContext.py'))['TestNativeJacobian']
        scales = np.r_[.001/np.max(abs(ctx.op),axis=(0,1,2))[:56],np.ones(5)]
        load_column = -(ctx.L@loads)*np.r_[np.ones(56),np.full(4,30000.)]
    report = dict(initial_history_sha256=evidence['sha256'], initial_history_length=len(fields), trials=records)
    zero = history[1]
    began = time.monotonic()

    def material(x):
        trial = dense.evaluate(x)
        xc = trial[2][:,1]
        eps = np.einsum('spcd,d,pc->sp',ctx.op[:,count:],x,ctx.axis[count:])
        utilization = abs(eps)/np.where(eps>=0,tension,compression)
        return trial, np.array([xc.max()/concrete_limit, utilization[:,ctx.long].max(),
                                utilization[:,~ctx.long].max()])

    try:
        concrete_history = []
        for field in fields:
            trial = dense.evaluate(field)
            concrete_history.append(trial[2][:,1].max()/concrete_limit)
            dense.commit(trial)
            ctx.ResponseTest(field,True)
        a, b = [np.r_[field,factor[1]] for field,factor in zip(fields[-2:],history[4::2][-2:])]
        fraction = 1.
        upper = None
        while time.monotonic()-began < 210 and len(records)<45:
            delta = b-a
            last = delta[:56]
            spacing = np.sqrt(last@metric@last)
            row = np.r_[metric@last/spacing,np.zeros(4)]
            incoming_row = row.copy()
            step = spacing*fraction
            velocity = delta/spacing
            tangent_cos = None
            if tangent_chart:
                # После коммита отдельная оценка в направлении секущей задаёт сторону касательной.
                forecast = b+0.25*fraction*delta
                ctx.ResponseTest(forecast[:-1])
                system = np.zeros((61,61))
                system[:60,:60] = tangent(ctx,forecast[:-1])
                system[:60,-1] = load_column
                system[-1,:60] = row
                rhs = np.zeros(61)
                rhs[-1] = 1.
                v = scales*np.linalg.solve(system*scales,rhs)
                v /= np.sqrt(v[:56]@metric@v[:56])
                tangent_cos = float(incoming_row@v[:60])
                if tangent_cos>1./3:
                    velocity = v
                    row = np.r_[metric@v[:56],np.zeros(4)]
            target = row@b[:-1]+step
            endpoint = upper is not None
            if concrete_control:
                delta_use = concrete_history[-1]-concrete_history[-2]
                if delta_use<=0:
                    report['end'] = 'compression_stopped_increasing'
                    break
                goal = min(1.,concrete_history[-1]+fraction*delta_use)
                step = spacing*(goal-concrete_history[-1])/delta_use
                endpoint = goal==1
            def residual(z):
                equations = ctx.EvaluateTest(z[:-1],z[-1],zero,loads,row,target,0.)[0]
                if concrete_control:
                    equations[-1] = (dense.evaluate(z[:-1])[2][:,1].max()-goal*concrete_limit)*30000
                elif endpoint:
                    equations[-1] = (material(z[:-1])[1].max()-1)*concrete_limit*30000
                return equations
            seed = b+step*velocity
            if endpoint and not concrete_control:
                ratio = (1-previous_use)/(upper_use-previous_use)
                seed = b+ratio*(upper-b)
            if tangent_chart:
                def jacobian(q):
                    z = q*scales
                    ctx.ResponseTest(z[:-1])
                    jac = np.zeros((61,61))
                    jac[:60,:60]=tangent(ctx,z[:-1])
                    jac[:60,-1]=load_column
                    jac[-1,:60]=30000*row
                    if endpoint or concrete_control:
                        # Дифференцируется только уравнение активного ограничения, материал не фиксируется.
                        for k in range(56):
                            h = 1.e-6*scales[k]
                            plus, minus = z[:-1].copy(),z[:-1].copy()
                            plus[k]+=h
                            minus[k]-=h
                            top,bot=material(plus)[1],material(minus)[1]
                            up,low=(top[0],bot[0]) if concrete_control else (top.max(),bot.max())
                            jac[-1,k]=30000*concrete_limit*(up-low)/(2*h)
                    return jac*scales
                sol=root(lambda q:residual(q*scales),seed/scales,jac=jacobian,method='hybr',
                         options={'maxfev':95,'xtol':1.e-10,'factor':.15})
                sol.x=sol.x*scales
            else:
                sol = root(residual,seed,method='hybr',options={'maxfev':300,'xtol':1.e-9})
            z = sol.x
            trial, use = material(z[:-1])
            _,err,forces,_ = ctx.EvaluateTest(z[:-1],z[-1],zero,loads,row,target,0.)
            dx = z[:56]-b[:56]
            distance = np.sqrt(dx@metric@dx)
            advance = row[:56]@dx
            good = max(err[:3]) <= 1.e-6 and advance>0 and distance<=3*min(advance,step)
            if tangent_chart:
                good = good and incoming_row[:56]@dx>=distance/3
            if concrete_control:
                good = good and abs(use[0]-goal)<1.e-7 and max(use[1:])<1.
            elif endpoint:
                good = good and abs(use.max()-1)<1.e-7 and advance<=(row@(upper[:-1]-b[:-1]))*(1+1.e-7)
            else:
                good = good and err[3]<=1.e-6
            record = dict(lambda_value=z[-1],concrete_use=use[0],longitudinal_use=use[1],hoop_use=use[2],
                          equilibrium_MPa=err[:3].tolist(),control_MPa=float(residual(z)[-1]),
                          endpoint=bool(endpoint),local=bool(good),calls=sol.nfev,advance=advance,distance=distance)
            records.append(record)
            if tangent_chart:
                record.update(tangent_cos=tangent_cos,step=step,previous_spacing=spacing,
                              incoming_advance=incoming_row[:56]@dx,jacobians=sol.njev)
            if good and (endpoint or use.max()<=1):
                index = int(np.argmax(trial[2][:,1]))
                station,point = divmod(index,count)
                tag = station*(count+len(ctx.long))+point+1
                native_xc = ctx.ops.NDTest('GetResponse',tag,'equivalentTotalStrain')[1]
                assert abs(native_xc-trial[2][index,1])<1.e-9
                record.update(accepted=True,native_Xc=native_xc,critical_concrete_xy_mm=ctx.coords[point,:2].tolist(),
                              station=station-1,forces_N_Nmm=forces.tolist())
                accepted.append(z.copy())
                ctx.ResponseTest(z[:-1],True)
                dense.commit(trial)
                concrete_history.append(use[0])
                a,b = b,z
                if endpoint:
                    report['end'] = 'material'
                    break
                fraction = 1.
            elif good and not endpoint:
                previous_use = material(b[:-1])[1].max()
                upper,upper_use = z,use.max()
            else:
                upper = None
                fraction /= 2
                if fraction < 1./32:
                    report['end'] = 'unresolved'
                    break
    finally:
        ctx.CloseTest()
        report['wall_s'] = time.monotonic()-began
        report['accepted_count'] = len(accepted)
        packet = out/(name+'Fields.npz')
        np.savez_compressed(packet, states=np.array(accepted))
        report['fields_sha256'] = driver['sha'](packet)
        driver['write'](out/(name+'.json'),report)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--recovered', action='store_true')
    parser.add_argument('--concrete-control', action='store_true')
    parser.add_argument('--tangent-chart', action='store_true')
    args = parser.parse_args()
    continue_branch(args.recovered, args.concrete_control, args.tangent_chart)
