"""ДЛЯ ТЕСТОВ: сравнивает короткий силовой доверительный резерв с закреплённой исходной версией."""
from datetime import datetime
import argparse
import json
from pathlib import Path
from runpy import run_path
import struct
import subprocess
from uuid import uuid4
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ')


def TestMain():
    """Проверяет разрешимую силовую точку, отказ входа и сохранность трёх ранее подтверждённых полных путей."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook', type=Path, default=BASE/'CriteriaWorkbook_20261201/RC_Section_NDM_Criteria.xlsm')
    parser.add_argument('--fixture', type=Path, default=ROOT/'tests/fixtures/CoupledFixedForceMx_20261202.zip')
    args = parser.parse_args()
    work = BASE/'NativeSpatialArc'/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'ForceTrustRegression-'+uuid4().hex[:8])
    work.mkdir()
    print(work, flush=True)
    baseline = work/'BaselineNewton.cls'
    baseline.write_bytes(subprocess.check_output(['git', 'show', '5d8e73e:src/Solver/CCoupledNewtonSolver.cls'], cwd=ROOT))
    origin = work/'InputFixture'
    origin.mkdir()
    with ZipFile(args.fixture) as fixture:
        for name in ('Input.bin', 'Limits.bin', 'SpatialArc.bin', 'FrozenLoad.bin', 'FrozenTolerance.bin', 'SourceHistory.npy'):
            (origin/name).write_bytes(fixture.read(name))
    api = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))
    catalog = json.loads(api['CATALOG'].read_bytes())
    variants = {}
    for label, solver in (('Baseline', baseline), ('Candidate', ROOT/'src/Solver/CCoupledNewtonSolver.cls')):
        branch = work/label
        patches = branch/'Patches'
        patches.mkdir(parents=True)
        for name in ('CConcreteCapacityHistoryTest.cls', 'modTestConcreteCapacityPaths.bas'):
            (patches/name).write_bytes((ROOT/'tests'/name).read_bytes())
        for name in ('CCoupledASDFlow.cls', 'CCoupledConcreteBackbone.cls'):
            (patches/name).write_bytes((ROOT/'src/Materials'/name).read_bytes())
        api['prepare'].__globals__['MODULES'] = ('CConcreteCapacityHistoryTest.cls', 'modTestConcreteCapacityPaths.bas',
                                               'CCoupledASDFlow.cls', 'CCoupledConcreteBackbone.cls')
        book = api['prepare'](branch, args.workbook,
            deformation_controller=ROOT/'src/Solver/CCoupledDeformationContinuation.cls', newton_solver=solver, test_modules_dir=patches)
        rows = {}
        for case in ('HigherLoad', 'KnownSmallStep', 'InvalidTolerance'):
            folder = branch/case
            folder.mkdir()
            for name in ('Input.bin', 'Limits.bin', 'SpatialArc.bin', 'FrozenLoad.bin', 'FrozenTolerance.bin', 'SourceHistory.npy'):
                (folder/name).write_bytes((origin/name).read_bytes())
            if case == 'KnownSmallStep':
                history = np.load(folder/'SourceHistory.npy')
                (folder/'FrozenLoad.bin').write_bytes(struct.pack('<d', history[-1, -1]+.00375))
                (folder/'FrozenTolerance.bin').write_bytes(struct.pack('<2d', 1.e-6, 1.e-10))
            if case == 'InvalidTolerance':
                (folder/'FrozenTolerance.bin').write_bytes(struct.pack('<2d', .0001, 0.))
            api['run_ps'](branch/'tools/build_workbook/Run-Audit03Watchdog.ps1', ['-SourceWorkbook', book,
                '-ReportPath', case+'/Probe.txt', '-Macro', 'modTestConcreteCapacityPaths.TestRunConcreteCapacityPath',
                '-MacroArgument1', folder, '-TimeoutSeconds', '120'], branch, folder/'Runner.log')
            assert json.loads((folder/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
            values = np.fromfile(folder/'FrozenLoadResult.bin', dtype='<f8')
            rows[case] = dict(solved=bool(values[0]), lambda_value=values[1], seconds=values[2], material=values[3],
                              steel=values[4], iterations=values[7], details=(folder/'FrozenLoadStatus.txt').read_text('utf-16').splitlines())
            print(label, case, {k: v for k, v in rows[case].items() if k != 'details'}, flush=True)
        for key in ('NM', 'NMT', 'PathT'):
            rows[key] = api['run_case'](branch, book, key, catalog['cases'][key], catalog['relative_capacity_tolerance'])
            print(label, key, rows[key]['lambda'], rows[key]['seconds'], rows[key]['failures'], flush=True)
        variants[label] = rows
        (work/'Results.json').write_text(json.dumps(variants, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')
    checks = {}
    checks['higher_load_recovered'] = not variants['Baseline']['HigherLoad']['solved'] and variants['Candidate']['HigherLoad']['solved']
    checks['invalid_input_rejected'] = all(not v['InvalidTolerance']['solved'] and v['InvalidTolerance']['iterations'] == 0. for v in variants.values())
    for key in ('KnownSmallStep', 'NM', 'NMT', 'PathT'):
        if key == 'KnownSmallStep':
            before = np.fromfile(work/'Baseline'/key/'FrozenLoadResult.bin', dtype='<f8')
            after = np.fromfile(work/'Candidate'/key/'FrozenLoadResult.bin', dtype='<f8')
            checks[key+'_exact_except_time'] = bool(np.array_equal(np.delete(before, 2), np.delete(after, 2)))
        else:
            checks[key+'_physical'] = not variants['Candidate'][key]['failures'] and not variants['Baseline'][key]['failures']
            before = np.fromfile(work/'Baseline'/key/'Result.bin', dtype='<f8')
            after = np.fromfile(work/'Candidate'/key/'Result.bin', dtype='<f8')
            checks[key+'_exact_except_time'] = bool(np.array_equal(np.delete(before, 5), np.delete(after, 5)))
            checks[key+'_history_exact'] = all((work/'Baseline'/key/name).read_bytes() == (work/'Candidate'/key/name).read_bytes()
                                             for name in ('History.bin', 'Status.txt'))
    (work/'Checks.json').write_text(json.dumps(checks, indent=2)+'\n', encoding='utf-8')
    print(checks, flush=True)
    if not all(checks.values()):
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
