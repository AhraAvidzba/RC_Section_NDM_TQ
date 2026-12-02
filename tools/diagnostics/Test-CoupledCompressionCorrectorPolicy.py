"""ДЛЯ ТЕСТОВ: сравнивает частную политику корректора на двух собственных сохранённых историях My."""
import argparse
from datetime import datetime
import json
from pathlib import Path
from runpy import run_path
import shutil
import subprocess
from uuid import uuid4

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ/NativeSpatialArc')


def TestMemoryGate():
    """Проверяет общий запас перед новым Excel, включая независимые параллельные проверки."""
    code = '$m=Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory; @{ram=$m.AvailableMBytes; reserve=($m.CommitLimit-$m.CommittedBytes)/1GB}|ConvertTo-Json -Compress'
    memory = json.loads(subprocess.check_output(['powershell.exe', '-NoProfile', '-Command', code],
                                               creationflags=subprocess.CREATE_NO_WINDOW))
    assert memory['ram'] >= 7000 and memory['reserve'] >= 9.5, memory
    return memory


def TestMain():
    """Меняет только исходник Newton, сохраняет вход, старт, принятый материал и полный контроль результата."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--solver', type=Path, required=True)
    parser.add_argument('--book', type=Path, required=True)
    parser.add_argument('--probes', type=Path, nargs='+', required=True)
    parser.add_argument('--resume', type=Path, help='Продолжить сохранённую диагностическую проверку после проверки исходника и закрытия прежнего Excel.')
    args = parser.parse_args()
    folder = args.resume or BASE/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'CorrectorPolicy-'+uuid4().hex[:8])
    folder.mkdir(exist_ok=args.resume is not None)
    print(folder, flush=True)
    api = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))
    reader = run_path(str(ROOT/'tools/diagnostics/Test-CoupledVBARawCompression.py'))
    memory = [TestMemoryGate()]
    if args.resume is None:
        book = api['prepare'](folder, args.book, newton_solver=args.solver)
    else:
        assert api['digest'](folder/'src/CCoupledNewtonSolver.cls') == api['digest'](args.solver)
        book = folder/'docs/regression/Test.xlsm'
        update = json.loads((book.parent/'CodeUpdate.json').read_bytes())
        assert update['Compiled'] and update['WorkbookSHA256'].lower() == api['digest'](book)
        assert update['ProductionSHA256'].lower() == api['digest'](args.book), 'Исходная книга отличается от сохранённой диагностической сборки.'
    proof = dict(source_solver=str(args.solver), solver_sha256=api['digest'](args.solver),
                 source_book_sha256=api['digest'](args.book), external_fields_imported=False, records=[])
    for index, probe in enumerate(args.probes, 1):
        source = reader['TestCaseFolder'](probe)
        case_root = folder/f'Case{index}'
        case_root.mkdir(exist_ok=args.resume is not None)
        case = case_root/source.name
        case.mkdir(exist_ok=args.resume is not None)
        closure = case/'Probe.txt.ProcessClosure.json'
        if args.resume and (case/'Probe.txt').is_file():
            assert closure.is_file() and json.loads(closure.read_bytes())['Passed'], 'Прежний Excel ещё не подтверждён как закрытый.'
            assert (case/'ASDStrainResult.bin').is_file(), 'Нет сохранённого пакета; прежний расчёт не перезапускается скрыто.'
        for name in ('Input.bin', 'Limits.bin', 'SpatialArc.bin', 'ASDStrainControl.bin', 'Expected.json'):
            if args.resume and (case/name).is_file():
                assert (case/name).read_bytes() == (source/name).read_bytes(), name
            shutil.copyfile(source/name, case/name)
        for name in ('ControlSource.py', 'ResearchControlSource.py', 'FrozenFields.npy', 'FrozenTrace.npy'):
            path = probe/name
            if path.is_file():
                if args.resume and (case_root/name).is_file():
                    assert path.read_bytes() == (case_root/name).read_bytes(), name
                shutil.copyfile(path, case_root/name)
        if not (args.resume and (case_root/'Fixture').is_dir()):
            shutil.copytree(probe/'Fixture', case_root/'Fixture', ignore=shutil.ignore_patterns('__pycache__'))
        if not (args.resume and closure.is_file() and (case/'ASDStrainResult.bin').is_file()):
            memory.append(TestMemoryGate())
            api['run_ps'](folder/'tools/build_workbook/Run-Audit03Watchdog.ps1', ['-SourceWorkbook', book,
                '-ReportPath', case.relative_to(folder)/'Probe.txt', '-Macro', 'modTestConcreteCapacityPaths.TestRunConcreteCapacityPath',
                '-MacroArgument1', case, '-TimeoutSeconds', '170'], folder, case/'Runner.log')
        assert json.loads((case/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
        values = np.fromfile(case/'ASDStrainResult.bin', '<f8')
        assert values.ndim == 1 and len(values) == (74 if values[0] else 8) and np.isfinite(values).all()
        row = dict(source_probe=str(probe), prefix=source.name, solved=bool(values[0]), lambda_value=float(values[1]),
                   seconds=float(values[2]), iterations=int(values[7]),
                   source_input_sha256={name: api['digest'](case/name) for name in ('Input.bin', 'Limits.bin', 'SpatialArc.bin', 'ASDStrainControl.bin')})
        if row['solved']:
            result = reader['TestVerifyWarm'](case_root)
            assert result['passed']
            row['native_verified'] = True
        proof['records'].append(row)
        proof['memory_gates'] = memory
        (folder/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
        print(row, flush=True)
    if not all(row['solved'] for row in proof['records']):
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
