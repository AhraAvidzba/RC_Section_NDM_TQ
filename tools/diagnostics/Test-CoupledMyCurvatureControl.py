"""ДЛЯ ТЕСТОВ. Продолжает холодный префикс My по кривизне средней продольной деформации бетона."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
import shutil
from time import monotonic
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
TOOLS = ROOT/'tools/diagnostics'
ARCHIVE = ROOT/'docs/reports/Coupled6DPhysicalRestart_2026-12-02.zip'


def TestProjection(model):
    """Возвращает κу, умноженную на среднеквадратичное расстояние до оси, по взвешенной линейной аппроксимации εz."""
    weight = model.coords[:model.nc,2]
    x, y = model.x[:model.nc], model.y[:model.nc]
    plane = np.column_stack((x,y,np.ones_like(x)))
    fit = np.linalg.solve(plane.T@(weight[:,None]*plane),plane.T@(weight[:,None]*model.op[1,:model.nc,2]))
    return fit[0]*np.sqrt(weight@(x*x)/sum(weight))


def TestBarProjection(model, field, limits):
    """Фиксирует станцию продольного стержня с наибольшим использованием в исходном поле."""
    bars = model.nc + np.flatnonzero(model.long)
    operators = np.einsum('sbcd,bc->sbd',model.op[:,bars],model.axis[bars])
    strain = operators@field
    usage = abs(strain)/np.where(strain>=0.,limits[1],limits[0])
    station, index = np.unravel_index(usage.argmax(),usage.shape)
    return operators[station,index],dict(station=int(station)-1,point=int(bars[index])+1,
                                         strain=float(strain[station,index]),use=float(usage[station,index]))


def TestPredict(model, projection, target, secant, factor, previous_length, tangent, movement):
    """Исправляет собственную секущую по линеаризации всех уравнений. Ограничивает длину только добавочной поправки."""
    scale = model.scale[:60]
    matrix = np.zeros((61,61))
    matrix[:60,:60] = tangent(model,secant)*scale
    matrix[:60,60] = -(model.L@model.direction)*np.r_[np.ones(56),np.full(4,30000.)]
    matrix[60,:60] = 30000.*projection*scale
    residual = np.r_[model.TestEvaluate(secant,factor)[0],30000.*(projection@secant-target)]
    norms = np.linalg.norm(matrix,axis=0)
    if not np.all(norms > 0.):
        return secant,factor,0.
    direction,_,rank,_ = np.linalg.lstsq(matrix/norms,-residual,rcond=None)
    if rank != 61:
        return secant,factor,0.
    correction = direction/norms
    length = np.linalg.norm(movement(scale*correction[:60]))
    if length > previous_length:
        correction *= previous_length/length
    return secant+scale*correction[:60],factor+correction[60],float(length/previous_length)


def TestReplay(work, proof, model, ctx, projection, coordinates, record):
    """Повторяет принятую историю из сохранённых полей и сверяет все усилия, материал и заданную кривизну."""
    for i, row in enumerate(proof['records'],1):
        if not row['accepted']:
            continue
        path, = (work/f'Trial{i:03}').glob('Reduced-*.bin')
        field = np.fromfile(path,'<f8')
        assert len(field)==60 and 30000.*abs(projection@field-row['target'])<=.0001
        state,coordinates = record(ctx,model,field,row['factor'],model.offset,model.direction,
                                   (.018,.025,.001),projection,coordinates)
        assert state==row['verified']
    for endpoint in proof.get('zero_checks',[]):
        if 'verified' in endpoint:
            assert endpoint['accepted']
            field = np.load(work/'Zero.npy')
            state,coordinates = record(ctx,model,field,0.,model.offset,model.direction,
                                       (.018,.025,.001),projection,coordinates)
            assert state==endpoint['verified'] and state['max_error_MPa']<=1.e-6
    print('Проверено полей после префикса:',sum(r['accepted'] for r in proof['records']),
          'Дополнительная нулевая точка:',any('verified' in r for r in proof.get('zero_checks',[])),flush=True)


def main():
    """Повторяет собственный префикс VBA, контролирует траекторию и независимо проверяет каждый принятый шаг."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--folder',type=Path,required=True)
    parser.add_argument('--step',type=float,help='Начальное приращение выбранной безразмерной меры.')
    parser.add_argument('--measure',choices=('curvature','bar'),default='curvature',
                        help='Нормированная кривизна или осевая деформация наиболее использованного продольного стержня.')
    parser.add_argument('--span',type=float,default=.0001)
    parser.add_argument('--prefix',type=int,default=80,help='Количество принятых состояний холодной истории для возобновления.')
    parser.add_argument('--cold-case',type=Path,help='Каталог холодной проверки PathMy с записью полей, траектории и фактических материалов.')
    parser.add_argument('--seconds',type=float,default=170.)
    parser.add_argument('--tangent',action='store_true',help='Корректировать секущий прогноз касательной равновесия и кривизны.')
    parser.add_argument('--zero',action='store_true',help='Проверить окончание положительного пути при λ = 0, если оно в пределах последнего шага.')
    parser.add_argument('--metric',choices=('tensor','scaled'),default='tensor',
                        help='Тензорная метрика трёх станций либо контрольная норма масштабированных неизвестных.')
    parser.add_argument('--replay',action='store_true',help='Проверить поля и историю из распакованного архива.')
    args = parser.parse_args()
    work = args.folder
    if args.replay:
        saved_proof = json.loads((work/'Results.json').read_bytes())
        args.prefix = saved_proof['prefix']
        args.measure = saved_proof.get('measure','curvature')
        args.metric = saved_proof.get('metric','tensor')
    elif args.step is None or not 0. < args.step <= args.span or not 20. <= args.seconds <= 240.:
        parser.error('Укажите положительный --step в пределах --span и бюджет 20–240 с.')
    work.mkdir(parents=True,exist_ok=args.replay)
    cap = run_path(str(TOOLS/'Test-CoupledASDStrainControl.py'))
    reader = run_path(str(TOOLS/'Test-CoupledVBARawCompression.py'))
    reduced = run_path(str(TOOLS/'Test-CoupledReducedShear.py'))
    shear = reduced['LOCAL']['SHEAR']
    sha = hashlib.sha256(ARCHIVE.read_bytes()).hexdigest()
    assert sha==json.loads(ARCHIVE.with_suffix('.json').read_bytes())['archive_sha256']
    if args.cold_case or (args.replay and 'cold_files' in saved_proof):
        source = work/'Cold'
        names = ('Input.bin','Limits.bin','ReadBack.bin','History.bin','LoadTrace.bin')
        if not args.replay:
            source.mkdir()
            for name in names:
                shutil.copyfile(args.cold_case/name,source/name)
        cold_files = {name:hashlib.sha256((source/name).read_bytes()).hexdigest() for name in names}
        if args.replay:
            assert cold_files == saved_proof['cold_files']
        assert np.fromfile(source/'Input.bin','<i4',count=1,offset=48)[0] == 3
        assert tuple(np.fromfile(source/'Limits.bin','<f8')) == (.018,.025,.001)
        model = shear['TestModel'](work,source)
        assert np.fromfile(source/'History.bin','<i4',count=1)[0] == 60
        saved = np.fromfile(source/'History.bin','<f8',offset=4).reshape(-1,60)
        saved_trace = np.fromfile(source/'LoadTrace.bin','<f8',offset=4).reshape(-1,2)
        assert len(saved) == len(saved_trace) == np.fromfile(source/'LoadTrace.bin','<i4',count=1)[0]
    else:
        cold_files = None
        with ZipFile(ARCHIVE) as archive:
            for name in archive.namelist():
                if name.startswith('Frozen/'):
                    archive.extract(name,work)
        folder = work/'Frozen'
        model = cap['TestFrozenASDReference'](folder/'Fixture')
        reader['TestApplyInputPath'](model,reader['TestCaseFolder'](folder))
        saved = np.load(folder/'FrozenFields.npy')
        saved_trace = np.load(folder/'FrozenTrace.npy')
    assert 5 <= args.prefix <= len(saved)
    fields = saved[:args.prefix]
    trace = saved_trace[:args.prefix]
    ctx = cap['TestCreateNativeContext'](model,0,work)
    model.fields, model.trace = fields,trace
    model.TestReset(0)
    repeated = []
    records = []
    started = monotonic()
    try:
        coord = np.zeros((3,model.nc,2))
        limits = (.018,.025,.001)
        bar = None
        if args.measure == 'bar':
            projection, bar = TestBarProjection(model,fields[-1],limits)
        else:
            projection = TestProjection(model)
        if args.metric == 'tensor':
            weight = model.coords[:,2]
            voigt = np.array([1.,1.,1.,.5,.5,.5])
            metric = (model.op*np.sqrt(weight[None,:,None,None]*voigt[None,None,:,None]/(3.*weight.sum()))).reshape(-1,60)
            assert np.all(metric[:,56:]==0.)
            def movement(field):
                """Вычисляет взвешенные деформации поля во всех физических точках и станциях."""
                return metric@field
        else:
            def movement(field):
                """Воспроизводит сравнительный вариант с нормированием коэффициентов поля."""
                return field/model.scale[:60]
        for field,(fraction,factor) in zip(fields,trace,strict=True):
            row,coord = shear['TestRecord'](ctx,model,field,factor,fraction*model.offset,model.direction,limits,projection,coord)
            repeated.append(row)
        if args.replay:
            assert saved_proof['source_sha256']==sha and repeated[-7:]==saved_proof['prefix_tail']
            TestReplay(work,saved_proof,model,ctx,projection,coord,shear['TestRecord'])
            return
        previous, current = fields[-2:]
        old, factor = trace[-2:,1]
        start = projection@current
        sign = np.sign(start-projection@previous)
        assert sign != 0 and np.all(sign*np.diff(fields[-5:]@projection) > 0)
        proof = dict(source_sha256=sha,initial_step=args.step,span=args.span,prefix=len(fields),
                     tangent=args.tangent,metric=args.metric,measure=args.measure,bar=bar,zero_checks=[],anchor_measure=float(start),direction=int(sign),prefix_tail=repeated[-7:],records=records,
                     cold_vba_limit_certified=False)
        if bar is None:
            proof['anchor_curvature_measure'] = float(start)
        if cold_files is not None:
            proof['cold_files'] = cold_files
        step = args.step
        covered = 0.
        reason = 'Исчерпано число шагов'
        for i in range(120):
            if monotonic()-started+19. >= args.seconds:
                reason = 'Остаток времени меньше бюджета одной поправки'
                break
            if args.zero and 0. < factor <= old-factor:
                field,endpoint = shear['TestTarget'](model,previous,current,old,factor,0.)
                endpoint['before_trial'] = i+1
                proof['zero_checks'].append(endpoint)
                if endpoint['accepted'] and sign*(projection@(field-current)) > 0.:
                    accepted,coord = shear['TestRecord'](ctx,model,field,0.,model.offset,model.direction,limits,projection,coord)
                    endpoint['verified'] = accepted
                    np.save(work/'Zero.npy',field)
                    covered = sign*(projection@field-start)
                    reason = 'Достигнута нулевая переменная нагрузка'
                    break
            desired = min(step,args.span-covered)
            ratio = sign*desired/(projection@(current-previous))
            prediction = current+ratio*(current-previous)
            trial_factor = factor+ratio*(factor-old)
            target = start+sign*(covered+desired)
            secant = prediction.copy()
            secant_length = np.linalg.norm(movement(secant-current))
            predicted_correction = 0.
            if args.tangent:
                prediction,trial_factor,predicted_correction = TestPredict(
                    model,projection,target,secant,trial_factor,secant_length,shear['TestTangent'],movement)
            sub = work/f'Trial{i+1:03}'
            sub.mkdir()
            name = 'Curvature' if bar is None else 'BarStrain'
            radius, h = .2,2.e-10
            row = reduced['TestSolve'](sub,name,model,ctx,model.scale[:60],projection,target,prediction,trial_factor,radius,h)
            row.update(target=target,requested=desired,accepted=False,tangent_correction_over_secant=predicted_correction)
            if row['stop']=='Accepted':
                field = np.fromfile(sub/f'Reduced-{name}-{radius}-{h}.bin','<f8')
                local = np.linalg.norm(movement(field-prediction))/max(np.linalg.norm(movement(prediction-current)),1.e-20)
                direction = np.dot(movement(field-current),movement(secant-current))
                row['correction_over_prediction'] = float(local)
                if local <= .75 and direction > 0. and row['factor'] >= 0.:
                    accepted,coord = shear['TestRecord'](ctx,model,field,row['factor'],model.offset,model.direction,limits,projection,coord)
                    row.update(accepted=True,verified=accepted)
                    previous,current = current,field
                    old,factor = factor,row['factor']
                    covered += desired
            records.append(row)
            proof.update(covered=covered,seconds=monotonic()-started)
            (work/'Results.json').write_text(json.dumps(proof,indent=2,ensure_ascii=False)+'\n',encoding='utf-8')
            print(i+1,row['accepted'],covered,row.get('factor'),row.get('compression'),flush=True)
            if row['accepted']:
                if max(accepted[k] for k in ('compression_use','bar_use','hoop_use')) >= .99:
                    reason = 'Окрестность ограничения материала'
                    break
                if covered >= args.span*(1.-1.e-12):
                    reason = 'Достигнуто заданное изменение управляющей деформации'
                    break
                step = min(1.5*desired,args.step)
            else:
                step = .5*desired
                if step < args.step/64.:
                    reason = 'Не подтверждён локальный шаг'
                    break
        proof.update(reason=reason,covered=covered,seconds=monotonic()-started,accepted=sum(r['accepted'] for r in records))
        (work/'Results.json').write_text(json.dumps(proof,indent=2,ensure_ascii=False)+'\n',encoding='utf-8')
        print(reason,proof['accepted'],covered,flush=True)
    finally:
        ctx.CloseTest()


if __name__ == '__main__':
    main()
