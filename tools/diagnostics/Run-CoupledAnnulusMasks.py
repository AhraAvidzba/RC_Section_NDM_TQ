"""Запускает холодные расчёты путей кольца и оставляет поля для независимого повтора."""

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from hashlib import sha256
import json
from math import isclose
import re
from pathlib import Path
from runpy import run_path
import shutil
import subprocess
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
COMMON = run_path(str(HERE / 'Run-CoupledWorksheetForcePointMatrix.py'))
REPLAY = run_path(str(HERE / 'Test-CoupledAnnulusQy.py'))
REFERENCE = HERE.parents[1] / 'tests' / 'fixtures' / 'CircleOpening20261219.zip'
DRIVER = HERE / 'ASDNativeEnd' / 'Run-HollowExactGroupBranches.ps1'
CLEANUP = DRIVER.with_name('Remove-VerifiedNativeWorkbookCopy.ps1')
PUBLISHED_REACHED = re.compile(r'Достигнуто\s+λ\s*=\s*([+-]?\d+(?:[.,]\d+)?(?:[Ee][+-]?\d+)?)')
OPTIONS = (
    '-ConfigureWorksheetPath', '-UseCurrentSolverSources', '-UseCurrentColdPhaseCore',
    '-CoreWindowCorrection', '-CoreWindowContinuation', '-KeepStockPostTargetOrder', '-SkipSourceExport',
    '-Combine', '-ArcPlanes', '-ProjectedLoad', '-FollowPhase', '-AcceptedPhaseRadius',
    '-ArcMinimax', '-ArcCuts', '-DefectFraction', '.25', '-DefectStageShare', '.001',
    '-GrowthAfterCheapDefectStage', '-DefectGrowthAfterPeakOnly', '-PhaseSpan', '1.5', '-SlabProjectionReserve',
    '-RecomputeArcBasis', '-ReuseArcBasis', '-ArcSecantRepair', '-ArcDirectFirst', '-AdaptiveArcOrder',
    '-PhaseCalls', '180', '-PreferProjectedPhase', '-ColdWindowHandoff', '-ReturnToStockOnWindowFailure',
    '-WindowSlopeByFieldDistance', '-ProfileStockField', '-TraceTensilePhase', '-PostPeakArcGrowth',
    '-PhaseDirection', 'WindowThenLast', '-InitialPhasePermille', '.05', '-MaximumPhasePermille', '.25',
)


def verify_case(case, reference, mode, mask, budget, source_sha):
    """Сверяет путь, принятый множитель, критерий и выданные в Excel усилия."""
    data = json.loads((case / 'NativeRun.json').read_bytes())
    path = data['WorksheetPath']
    flags = [float(bool(mask & (1 << component))) for component in range(6)]
    assert data['SourceSHA256'] == source_sha and data['ReadOnly'] and data['SearchSeconds'] == budget
    assert path['Mask'] == mask and path['Flags'] == flags
    assert path['Loads'] == reference['loadsAtPoint'] and path['Offset'] == reference['offset']
    assert path['DropPercent'] == (None if mode == 'full' else 5.)
    latest = case / 'TestAcceptedBranch.bin'
    attempts = [latest, *sorted(case.glob('TestAcceptedBranchAttempt[0-9][0-9][0-9].bin'), reverse=True)]
    branches = []
    for candidate in attempts:
        rows = REPLAY['read_states'](candidate.read_bytes(), require_design=False)
        if not any(row[:2] == (1., 1.) for row in rows):
            continue
        branches.append((candidate.name, len(rows), max(row[1] for row in rows if row[0] == 1.)))
    assert branches, 'В сохранённых ветвях нет принятого заданного НДС.'
    name, fields, reached = branches[0]
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    plans = set(COMMON['QUADRATURE'].findall(report))
    assert plans == {('100', '100')}, plans
    duration = COMMON['CONFIRMED'].findall(report)
    if 'Strength' not in data:
        assert data.get('ExcelReadbackError') and 'Статус прямого НДС: OK' in report
        return dict(status='ReadbackUnavailable', reached=reached, fields=fields,
                    error=data['ExcelReadbackError'])
    strength = data['Strength']
    assert strength[29] == 'OK'
    status = strength[51]
    if status in ('TimeOut', 'NumFail'):
        assert all(value is None for value in [*strength[37:44], strength[50]])
        if status == 'TimeOut':
            matches = PUBLISHED_REACHED.findall(strength[1])
            if matches:
                published = float(matches[-1].replace(',', '.'))
                matching = next((branch for branch in branches if
                                 isclose(published, branch[2], rel_tol=1.e-12, abs_tol=1.e-6)), None)
                assert matching is not None, (
                    'Достигнутая нагрузка в Results не совпадает ни с одной сохранённой ветвью.', published, branches)
                name, fields, reached = matching
        return dict(status=status, comment=strength[1], reached=reached, fields=fields, branch_file=name)
    assert status == 'OK' and duration
    matching = next((branch for branch in branches if branch[2] == strength[37]), None)
    assert matching is not None, ('Предел Results отсутствует в сохранённых ветвях.', strength[37], branches)
    name, fields, reached = matching
    seconds = float(duration[-1].replace(',', '.'))
    assert 0. < seconds <= budget
    expected = [load * reached if active else load for load, active in zip(path['Loads'], flags, strict=True)]
    assert all(isclose(resultant, force, rel_tol=1.e-12, abs_tol=1.e-12)
               for resultant, force in zip(strength[38:44], expected, strict=True))
    if 'подтверждён спад 5%' in strength[1]:
        assert mode == 'peak'
        stop = 'drop'
    else:
        assert 'предел' in strength[1].lower() and 'Материальное ограничение' in report
        stop = 'material'
    return dict(status=status, criterion=stop, comment=strength[1], reached=reached,
                efforts=strength[38:44], seconds=seconds, fields=fields, branch_file=name)


def run_case(engine, source, diagnostic_plan, output, reference, mode, mask, digest, discard, driver=None):
    """Готовит отдельную копию только для чтения и после расчёта проверяет её протокол."""
    label = f'{mode}-{mask:02d}-1'
    budget = 240 if mode == 'full' else 120
    folder = output / label
    case = folder / 'Cases' / label
    wrapper = output / f'{label}.log'
    result = dict(mode=mode, mask=mask, budget=budget, case=f'{label}/Cases/{label}')
    source_bytes = source.stat().st_size
    if shutil.disk_usage(output).free <= source_bytes:
        return {**result, 'status': 'SpaceUnavailable', 'error': 'Недостаточно места для копии исходной книги.'}

    driver = DRIVER if driver is None else driver
    command = [engine, '-NoProfile', '-File', str(driver), '-Source', str(source), '-Output', str(folder),
               '-DiagnosticSources', str(diagnostic_plan / 'src'), '-Plan', str(diagnostic_plan),
               '-CaseName', label, '-SearchSeconds', str(budget), *OPTIONS]
    try:
        with wrapper.open('xb') as log:
            process = subprocess.run(command, stdout=log, stderr=subprocess.STDOUT, check=False,
                                     timeout=600, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        if process.returncode:
            raise RuntimeError(f'Тестовый процесс завершился с кодом {process.returncode}.')
        result.update(verify_case(case, reference, mode, mask, budget, digest))
    except (AssertionError, IndexError, KeyError, TypeError, ValueError, OSError, RuntimeError,
            subprocess.TimeoutExpired) as exc:
        result.update(status='HarnessError', error=str(exc) or 'Расчёт не прошёл контроль входов или результата.')
        return result

    if discard:
        remove = [engine, '-NoProfile', '-File', str(CLEANUP), '-Source', str(source),
                  '-SeriesRoot', str(output), '-CaseDirectory', str(case)]
        with wrapper.open('ab') as log:
            cleanup = subprocess.run(remove, stdout=log, stderr=subprocess.STDOUT, check=False,
                                     creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        result['copy_removed'] = cleanup.returncode == 0
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, required=True)
    parser.add_argument('--diagnostic-plan', type=Path, required=True)
    parser.add_argument('--use-plan-driver', action='store_true',
                        help='Читать штатные модули из копии плана, включая основной код фазового продолжения.')
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--masks', nargs='+', type=int, required=True)
    parser.add_argument('--mode', choices=('full', 'peak', 'both'), default='both')
    parser.add_argument('--workers', type=int, choices=(1, 2), default=2)
    parser.add_argument('--discard-verified-copy', action='store_true')
    args = parser.parse_args()
    if len(args.masks) != len(set(args.masks)) or not set(args.masks) <= set(range(1, 64)):
        parser.error('Маски должны быть различными числами от 1 до 63.')
    engine = shutil.which('pwsh')
    if engine is None:
        parser.error('Для запуска контрольных книг требуется PowerShell 7.')
    source = args.source.resolve(strict=True)
    plan = args.diagnostic_plan.resolve(strict=True)
    (plan / 'src').resolve(strict=True)
    driver = plan / 'tools' / 'diagnostics' / 'ASDNativeEnd' / DRIVER.name if args.use_plan_driver else DRIVER
    if not driver.is_file():
        parser.error(f'В копии плана отсутствует сценарий запуска: {driver}')
    digest = sha256(source.read_bytes()).hexdigest().upper()
    assert digest == REPLAY['SOURCE_SHA'], 'Требуется исходная книга контрольного кольца.'
    with ZipFile(REFERENCE) as data:
        reference = json.loads(data.read('AnnulusAll6Verified/full-63-1/InputToResults.json'))
    output = args.out.resolve()
    output.mkdir(parents=True, exist_ok=False)
    modes = ('full', 'peak') if args.mode == 'both' else (args.mode,)
    queue = [(mode, mask) for mask in args.masks for mode in modes]
    COMMON['write_json'](output / 'Inputs.json', dict(source=source.as_posix(), source_sha256=digest, points=100,
                            modes=modes, masks=args.masks, workers=args.workers, driver=driver.as_posix()))
    reports = {}
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        jobs = {pool.submit(run_case, engine, source, plan, output, reference, mode, mask, digest,
                            args.discard_verified_copy, driver): (mode, mask) for mode, mask in queue}
        for job in as_completed(jobs):
            key = jobs[job]
            row = reports[key] = job.result()
            COMMON['write_json'](output / 'Latest.json', [reports[item] for item in queue if item in reports])
            print(f'{key[0]} {key[1]:02d}: {row["status"]}, lambda={row.get("reached")}, {row.get("criterion", "")}', flush=True)
    assert sha256(source.read_bytes()).hexdigest().upper() == digest
    return int(any(row['status'] in {'HarnessError', 'ReadbackUnavailable', 'SpaceUnavailable'}
                   or row.get('copy_removed', True) is False for row in reports.values()))


if __name__ == '__main__':
    raise SystemExit(main())
