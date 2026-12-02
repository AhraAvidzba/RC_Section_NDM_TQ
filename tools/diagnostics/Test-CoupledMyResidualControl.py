"""ДЛЯ ТЕСТОВ. Сравнивает взвешенную коррекцию и минимакс на неизменной холодной истории My."""
import argparse
import hashlib
import json
from pathlib import Path
from runpy import run_path
from time import monotonic
from zipfile import ZipFile

import numpy as np
from scipy.optimize import least_squares, linprog


ROOT = Path(__file__).resolve().parents[2]
TOOLS = ROOT/'tools/diagnostics'
ARCHIVE = ROOT/'docs/reports/Coupled6DPhysicalRestart_2026-12-02.zip'


class TestAccepted(Exception):
    """Прерывает поправки при фактической приёмке текущей точки."""


class TestProblem:
    """Использует 60 уравнений, шесть фактических усилий и целевое сжатие на одной замороженной истории."""

    def __init__(self, model, station, point, target):
        """Привязывает одну материальную цель к точному состоянию после последнего принятого шага."""
        self.model, self.station, self.point, self.target = model, station, point, target
        self.start = np.r_[model.anchor, model.factor]
        self.weights = model.coords[:, 2]
        self.calls = 0

    def residual(self, q):
        """Нормирует каждую проверяемую величину на штатный допуск в физической точке."""
        self.calls += 1
        model = self.model
        field, factor = self.physical(q)
        net, _, _ = model.TestResponse(field)
        load = model.offset+factor*model.direction
        rhs = model.L@load
        weak = model.g@field-rhs+np.einsum('pcd,pc->d', model.w, net[1])
        weak += np.einsum('pcd,pc->d', model.v, (net[2]-net[0])/.002)
        weak[56:] *= 30000.
        axial = self.weights*net[1,:,2]
        sx, sy = self.weights*net[1,:,4], self.weights*net[1,:,5]
        forces = np.array([axial.sum(), model.y@axial, model.x@axial, model.x@sy-model.y@sx, sx.sum(), sy.sum()])
        tol = .0001+.001*np.max(abs(rhs[:56]))
        control = 30000.*(model.TestRawCompression(field)[self.station,self.point]-self.target)
        return np.r_[weak/tol,(forces-load)/(model.force_scales*tol),control/.0001]

    def physical(self, q):
        """Восстанавливает коэффициенты поля и множитель в исходных единицах."""
        candidate = self.start+self.model.scale*q
        return candidate[:60], candidate[60]

    def verify(self, q):
        """Сверяет групповые нормы с существующим независимым вычислением и проверяет допустимость материала."""
        field, factor = self.physical(q)
        _, errors, tol, concrete, steel, _ = self.model.TestEvaluate(field, factor)
        residual = self.residual(q)
        groups = [np.max(abs(residual[:56])), np.max(abs(residual[56:60])), np.max(abs(residual[60:66]))]
        assert np.allclose(groups, errors/tol, rtol=1.e-7, atol=1.e-7)
        return bool(factor > 0. and max(concrete,steel) <= 1. and np.max(abs(residual)) <= 1.)


def TestSolve(problem, seed, method, seconds):
    """Корректирует собственное начальное поле. Вес приёмки всех результатов сохраняется."""
    started = monotonic()
    initial = (seed-problem.start)/problem.model.scale
    best = initial.copy()
    score = float('inf')
    history = []
    initial_calls = problem.calls
    steps = 0

    def evaluate(q):
        """Останавливает отдельный опыт при истечении времени и учитывает вызовы отклика."""
        if monotonic()-started >= seconds:
            raise TimeoutError()
        return problem.residual(q)

    def sample(q):
        """Сохраняет собственное поле с лучшим выполнением наиболее нарушенной проверки."""
        nonlocal best,score
        r = evaluate(q)
        level = float(np.max(abs(r)))
        if level < score:
            score, best = level, q.copy()
            if level <= 1. and problem.verify(q):
                raise TestAccepted()
        return r

    def jacobian(q):
        """Дифференцирует полную нормированную систему в тех же координатах для обоих методов."""
        nonlocal steps
        steps += 1
        columns = []
        for i in range(len(q)):
            delta = np.zeros_like(q)
            delta[i] = 1.e-6
            columns.append((evaluate(q+delta)-evaluate(q-delta))/(2.e-6))
        return np.column_stack(columns)

    accepted = False
    reason = 'Исчерпаны поправки'
    try:
        if method == 'weighted':
            least_squares(sample,initial,jac=jacobian,x_scale='jac',max_nfev=100,
                          ftol=1.e-12,xtol=1.e-12,gtol=1.e-12)
        else:
            q = initial.copy()
            r = sample(q)
            radius = np.inf
            for _ in range(60):
                j = jacobian(q)
                scales = np.maximum(np.max(abs(j),axis=0),1.e-12)
                a = j/scales
                inequalities = np.column_stack((np.vstack((a,-a)),-np.ones(2*len(r))))
                objective = np.r_[np.zeros(len(q)),1.]
                if np.isinf(radius):
                    radius = max(1.,np.max(abs(r)))
                improved = False
                for _ in range(12):
                    fit = linprog(objective,A_ub=inequalities,b_ub=np.r_[-r,r],
                                  bounds=[(-radius,radius)]*len(q)+[(0.,None)],method='highs')
                    if not fit.success:
                        reason = fit.message
                        break
                    trial = q+fit.x[:-1]/scales
                    candidate = sample(trial)
                    actual = np.max(abs(r))-np.max(abs(candidate))
                    predicted = np.max(abs(r))-fit.fun
                    if actual > 0. and predicted > 0. and actual/predicted >= .05:
                        history.append([float(np.max(abs(candidate))),int(np.argmax(abs(candidate)))])
                        q, r = trial, candidate
                        if actual/predicted >= .75:
                            radius *= 2.
                        improved = True
                        break
                    radius *= .25
                if not improved:
                    reason = 'Исчерпан локальный радиус'
                    break
    except TestAccepted:
        accepted, reason = True, 'Выполнены все проверки'
    except TimeoutError:
        reason = 'Время'
    field, factor = problem.physical(best)
    residual = problem.residual(best)
    return np.r_[field,factor], dict(accepted=accepted,reason=reason,seconds=monotonic()-started,
            evaluations=problem.calls-initial_calls,jacobians=steps,normalized_max=float(np.max(abs(residual))),
            group_maxima=[float(np.max(abs(group))) for group in (residual[:56],residual[56:60],residual[60:66],residual[66:])],
            lambda_value=float(factor),steps=history)


def main():
    """Воспроизводит историю и сопоставляет два корректора при одинаковых целях и своих исходных полях."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--folder',type=Path,required=True)
    parser.add_argument('--seconds',type=float,default=24.)
    args = parser.parse_args()
    assert 0. < args.seconds <= 48.
    work = args.folder
    work.mkdir(parents=True,exist_ok=False)
    expected = json.loads(ARCHIVE.with_suffix('.json').read_bytes())['archive_sha256']
    assert hashlib.sha256(ARCHIVE.read_bytes()).hexdigest()==expected
    with ZipFile(ARCHIVE) as archive:
        for name in archive.namelist():
            if name.startswith(('Frozen/','Sequence/')):
                archive.extract(name,work)
    frozen = work/'Frozen'
    api = run_path(str(TOOLS/'Test-CoupledASDStrainControl.py'))
    reader = run_path(str(TOOLS/'Test-CoupledVBARawCompression.py'))
    model = api['TestFrozenASDReference'](frozen/'Fixture')
    reader['TestApplyInputPath'](model,reader['TestCaseFolder'](frozen))
    model.fields = np.load(frozen/'FrozenFields.npy')
    model.trace = np.load(frozen/'FrozenTrace.npy')
    model.TestReset(len(model.fields))
    original = json.loads((work/'Sequence/Proof.json').read_bytes())
    station, point = original['station']+1,original['point']-1
    base = np.r_[model.anchor,model.factor]
    with np.load(work/'Sequence/Tangent-0.225/Predictors.npz') as data:
        tangent = data['tangent']
    proof = dict(source_sha256=expected,prefix=len(model.fields),cold_limit_certified=False,records=[])
    for label,fraction,seed in [('Next',.225,tangent),('Full',1.,base)]:
        target = original['measure']+fraction*(original['target']-original['measure'])
        problem = TestProblem(model,station,point,target)
        for method in ('weighted','minimax'):
            folder = work/(label+'-'+method)
            folder.mkdir()
            candidate,row = TestSolve(problem,seed,method,args.seconds)
            np.save(folder/'Candidate.npy',candidate)
            if row['accepted']:
                row['native'] = api['TestVerifyNative'](model,len(model.fields),candidate[:60],candidate[60],station,point,folder)
                assert row['native']['passed'] and 30000.*abs(row['native']['native_coordinate'][1]-target) <= .0001
            row.update(target=target,method=method,case=label)
            proof['records'].append(row)
            (work/'Results.json').write_text(json.dumps(proof,indent=2,ensure_ascii=False)+'\n',encoding='utf-8')
            print(label,method,row['accepted'],row['normalized_max'],row['seconds'],flush=True)


if __name__ == '__main__':
    main()
