"""ДЛЯ ТЕСТОВ: холодное пространственное продолжение с конечным силовым прогнозом и затронутая регрессия."""
import argparse
from datetime import datetime
import json
from pathlib import Path
from runpy import run_path
from uuid import uuid4


ROOT = Path(__file__).resolve().parents[2]
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ')


def TestMain():
    """Сохраняет неуспехи как открытые проверки; холодный запуск не подменяется внешним полем или тёплой историей."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--cases', default='PathMx,NM,NMT,PathT,PathMxPeak')
    parser.add_argument('--workbook', type=Path, default=BASE/'CriteriaWorkbook_20261201/RC_Section_NDM_Criteria.xlsm')
    parser.add_argument('--material-step-factor', type=int, choices=(1, 2, 4), default=1)
    parser.add_argument('--newton-solver', type=Path, default=ROOT/'src/Solver/CCoupledNewtonSolver.cls')
    args = parser.parse_args()
    work = BASE/'NativeSpatialArc'/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'ForceGuidedContinuation-'+uuid4().hex[:8])
    work.mkdir()
    print(work, flush=True)
    patches = work/'Patches'
    patches.mkdir()
    for name in ('CConcreteCapacityHistoryTest.cls', 'modTestConcreteCapacityPaths.bas'):
        (patches/name).write_bytes((ROOT/'tests'/name).read_bytes())
    material_names = ('CCoupledASDFlow.cls', 'CCoupledASDTangent.cls', 'CCoupledConcreteBackbone.cls', 'CCoupledConcreteResponse.cls', 'CCoupledReinforcedResponse.cls')
    for name in material_names:
        (patches/name).write_bytes((ROOT/'src/Materials'/name).read_bytes())
    (patches/'CCoupledMaterialConstraint.cls').write_bytes((ROOT/'src/Solver/CCoupledMaterialConstraint.cls').read_bytes())
    api = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))
    api['prepare'].__globals__['MODULES'] += material_names+('CCoupledMaterialConstraint.cls',)
    controller = ROOT/'src/Solver/CCoupledDeformationContinuation.cls'
    if args.material_step_factor != 1:
        text = controller.read_text('utf-8')
        token = 'Private Const COMPRESSION_STEP_LIMIT_FACTOR As Double = 1#'
        assert text.count(token) == 1
        controller = patches/'CCoupledDeformationContinuation.cls'
        controller.write_text(text.replace(token, f'Private Const COMPRESSION_STEP_LIMIT_FACTOR As Double = {args.material_step_factor}#'), encoding='utf-8')
    book = api['prepare'](work, args.workbook,
        deformation_controller=controller,
        newton_solver=args.newton_solver, test_modules_dir=patches)
    catalog = json.loads((ROOT/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())
    proof = dict(source_book=str(args.workbook), source_book_sha256=api['digest'](args.workbook), material_step_factor=args.material_step_factor,
                 controller_sha256=api['digest'](controller), newton_sha256=api['digest'](args.newton_solver), cases={})
    for key in args.cases.split(','):
        record = api['run_case'](work, book, key, catalog['cases'][key], catalog['relative_capacity_tolerance'])
        proof['cases'][key] = record
        (work/'Proof.json').write_text(json.dumps(proof, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')
        print(key, {name: record[name] for name in ('has_ultimate', 'lambda', 'seconds', 'material_use', 'terminal_lambda', 'comment', 'failures')}, flush=True)
    if any(record['failures'] for record in proof['cases'].values()):
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
