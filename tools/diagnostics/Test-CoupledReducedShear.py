"""ДЛЯ ТЕСТОВ. Исключает линейные координаты заданного сдвига и нагрузки перед поиском свободного поля."""
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct
from time import monotonic

import numpy as np
from scipy.linalg import null_space
from scipy.optimize import least_squares, root


LOCAL = run_path(str(Path(__file__).with_name('Test-CoupledShearCorrector.py')))


def TestSolve(folder, case, model, ctx, scale, shear, target, center, factor, radius, strain_step):
    """Держит средний сдвиг и проекцию сил вдоль заданной нагрузки с машинной точностью на каждой пробе."""
    a = shear*scale
    z = null_space(a[None,:])
    center = center+scale*a*((target-shear@center)/(a@a))
    field_basis = scale[:,None]*z
    d = (model.L@model.direction)*np.r_[np.ones(56), np.full(4,30000.)]
    perpendicular = null_space(d[None,:])
    assert field_basis.shape == (60,59) and perpendicular.shape == (60,59)
    calls = 0
    matrices = 0
    begin = monotonic()
    best = None
    score = float('inf')
    class TestAccepted(Exception):
        pass

    def residual(q):
        nonlocal calls, best, score
        if monotonic()-begin > 18.:
            raise TimeoutError
        calls += 1
        field = center+field_basis@q
        raw = model.TestEvaluate(field, factor)[0]
        value = factor+(d@raw)/(d@d)
        remaining, errors, tolerance, concrete, steel, _ = model.TestEvaluate(field, value)
        control = abs(shear@field-target)*30000.
        assert control < 1.e-8 and abs(d@remaining) < 1.e-8*(1.+np.linalg.norm(d)*np.linalg.norm(raw))
        current = max(errors)/tolerance
        if value > 0. and max(concrete,steel) <= 1. and current < score:
            score = current
            best = (field.copy(),value,errors,tolerance,concrete,steel,control)
            if current <= 1.:
                raise TestAccepted
        return perpendicular.T@remaining

    def jacobian(q):
        nonlocal matrices
        matrices += 1
        return perpendicular.T@LOCAL['SHEAR']['TestTangent'](model,center+field_basis@q,strain_step)@field_basis

    stage = 'HYBRJ'
    try:
        hybrid = root(residual, np.zeros(59), jac=jacobian, method='hybr', options=dict(xtol=1.e-10,maxfev=100,factor=radius))
        stage = 'TRF'
        least_squares(residual,hybrid.x,jac=jacobian,method='trf',x_scale='jac',max_nfev=65,ftol=1.e-12,xtol=1.e-12,gtol=1.e-12)
        stop = 'NumericalStop'
    except TestAccepted:
        stop = 'Accepted'
    except TimeoutError:
        stop = 'TimeLimit'
    result = dict(radius=radius, strain_step=strain_step, stop=stop, phase=stage, calls=calls, matrices=matrices)
    if best is not None:
        field,value,errors,tolerance,concrete,steel,control = best
        _, native, forces, stress = ctx.EvaluateTest(field,value,model.offset,model.direction,shear,target,0.)
        assert np.allclose(native[:3],errors,rtol=1.e-7,atol=1.e-7) and np.max(abs(stress-model.TestResponse(field)[0])) < 1.e-6
        assert (value > 0. and max(native[:3]) <= tolerance and native[3] <= .0001 and max(concrete,steel) <= 1.) == (stop == 'Accepted')
        result.update(factor=float(value), residual_MPa=float(max(native[:3])), tolerance_MPa=float(tolerance),
                      control_MPa=float(native[3]), compression=float(concrete), steel=float(steel), resultants=forces.tolist())
        (folder/f'Reduced-{case}-{radius}-{strain_step}.bin').write_bytes(field.astype('<f8').tobytes())
    return result


def TestMain():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run',type=Path,required=True,help='Каталог сверки касательных с исходным прогнозом VBA.')
    parser.add_argument('--case',choices=('PathQx-4','PathQx-8','PathQy-4','PathQy-8'),required=True)
    args = parser.parse_args()
    LOCAL['MEMORY']()
    folder = args.run/args.case
    cfg = args.run/'Cold'/args.case.split('-')[0]
    limits = struct.unpack('<7d',(cfg/'ReadBack.bin').read_bytes())
    packet = (folder/'SpatialArc.bin').read_bytes()
    width,count,seeded = struct.unpack_from('<iii',packet)
    assert width == 60 and seeded == 1
    fields = np.frombuffer(packet,'<f8',offset=44).reshape(count+1,60)[:count]
    matrix_packet = np.frombuffer((folder/'ShearMatrix_1.bin').read_bytes(),'<f8')
    factor = matrix_packet[0]
    seed = matrix_packet[1:61]
    shear = matrix_packet[61:121]
    target, = struct.unpack('<d',(folder/'ShearLinearization.bin').read_bytes())
    model = LOCAL['SHEAR']['TestModel'](folder,cfg)
    ctx = LOCAL['SHEAR']['TestContext'](folder,limits)
    try:
        for field in fields:
            model.TestResponse(field,True)
            ctx.ResponseTest(field,True)
        data = []
        for radius in (.2,100.):
            for h in (2.e-10,2.5e-11):
                result = TestSolve(folder,args.case,model,ctx,model.scale[:60],shear,target,seed,factor,radius,h)
                data.append(result)
                print(args.case, radius, h, result['stop'], result.get('factor'), result.get('residual_MPa'),flush=True)
        (folder/'Reduced.json').write_text(json.dumps(data,indent=2)+'\n',encoding='utf-8')
    finally:
        ctx.CloseTest()


if __name__ == '__main__':
    TestMain()
