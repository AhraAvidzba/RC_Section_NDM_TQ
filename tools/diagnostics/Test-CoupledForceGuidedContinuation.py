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
    args = parser.parse_args()
    work = BASE/'NativeSpatialArc'/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'ForceGuidedContinuation-'+uuid4().hex[:8])
    work.mkdir()
    print(work, flush=True)
    patches = work/'Patches'
    patches.mkdir()
    for name in ('CConcreteCapacityHistoryTest.cls', 'modTestConcreteCapacityPaths.bas'):
        (patches/name).write_bytes((ROOT/'tests'/name).read_bytes())
    for name in ('CCoupledASDFlow.cls', 'CCoupledConcreteBackbone.cls'):
        (patches/name).write_bytes((ROOT/'src/Materials'/name).read_bytes())
    api = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))
    api['prepare'].__globals__['MODULES'] += ('CCoupledASDFlow.cls', 'CCoupledConcreteBackbone.cls')
    book = api['prepare'](work, args.workbook,
        deformation_controller=ROOT/'src/Solver/CCoupledDeformationContinuation.cls',
        newton_solver=ROOT/'src/Solver/CCoupledNewtonSolver.cls', test_modules_dir=patches)
    catalog = json.loads((ROOT/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())
    proof = dict(source_book=str(args.workbook), source_book_sha256=api['digest'](args.workbook), cases={})
    for key in args.cases.split(','):
        record = api['run_case'](work, book, key, catalog['cases'][key], catalog['relative_capacity_tolerance'])
        proof['cases'][key] = record
        (work/'Proof.json').write_text(json.dumps(proof, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')
        print(key, {name: record[name] for name in ('has_ultimate', 'lambda', 'seconds', 'material_use', 'terminal_lambda', 'comment', 'failures')}, flush=True)
    if any(record['failures'] for record in proof['cases'].values()):
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
