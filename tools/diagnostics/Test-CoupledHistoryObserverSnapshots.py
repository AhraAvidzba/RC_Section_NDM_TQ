"""ДЛЯ ТЕСТОВ. Проверяет неизменяемые снимки истории в скомпилированном Excel и исходный отрицательный контроль."""

import argparse
import json
from pathlib import Path
from runpy import run_path
import shutil
import subprocess


ROOT = Path(__file__).resolve().parents[2]
ORIGINAL_REVISION = 'd56ab29'


def run(book, work):
    work = work.resolve()
    work.mkdir()
    api = run_path(str(ROOT / 'tools/diagnostics/Run-CoupledCapacityRegression.py'))
    original = subprocess.check_output(
        ['git', 'show', ORIGINAL_REVISION + ':tests/CConcreteCapacityHistoryTest.cls'], cwd=ROOT)
    summary = []
    for label in ('Original', 'Snapshot'):
        source = work / (label + 'Source')
        source.mkdir()
        (source / 'CConcreteCapacityHistoryTest.cls').write_bytes(original if label == 'Original' else
            (ROOT / 'tests/CConcreteCapacityHistoryTest.cls').read_bytes())
        shutil.copyfile(ROOT / 'tests/modTestConcreteCapacityPaths.bas', source / 'modTestConcreteCapacityPaths.bas')
        root = work / label
        compiled = api['prepare'](root, book, test_modules_dir=source,
            extra_components=(ROOT / 'tests/modTestHistoryObserverSnapshots.bas',))
        target = root / 'Observer'
        target.mkdir()
        api['run_ps'](root / 'tools/build_workbook/Run-Audit03Watchdog.ps1',
            ['-SourceWorkbook', compiled, '-ReportPath', 'Observer/Watchdog.txt',
             '-Macro', 'modTestHistoryObserverSnapshots.TestHistoryObserverSnapshots',
             '-MacroArgument1', target, '-TimeoutSeconds', 65], root, target / 'Runner.log')
        closure = json.loads((target / 'Watchdog.txt.ProcessClosure.json').read_bytes())
        if not closure['Passed']:
            raise RuntimeError('Не подтверждено завершение собственного тестового Excel.')
        raw = (target / 'Probe.txt').read_bytes()
        result = raw.decode('utf-16' if raw[:2] in (b'\xff\xfe', b'\xfe\xff') else 'utf-8-sig').strip()
        expected = 'FAIL: Не сохранена ветвь до сокращения коллекции.' if label == 'Original' else 'PASS'
        if result != expected:
            raise AssertionError((label, result, expected))
        record = dict(label=label, expected=expected, output=result, process_closed=True)
        summary.append(record)
        print(record, flush=True)
    (work / 'Comparison.json').write_text(json.dumps(summary, indent=2, ensure_ascii=False) + '\n', 'utf-8')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('book', type=Path)
    parser.add_argument('work', type=Path)
    run(**vars(parser.parse_args()))
