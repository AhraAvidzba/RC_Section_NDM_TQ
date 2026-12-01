"""ДЛЯ ТЕСТОВ. Сверяет рабочие модули и шесть настроек в штатной книге и в сборке из исходников."""

import argparse
import hashlib
import json
from difflib import unified_diff
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[2]
PUBLIC = ROOT / 'workbook/output/RC_Section_NDM.xlsm'
PUBLICATION = ROOT / 'docs/reports/Coupled6DWorkingWorkbook_2026-12-01.json'
PUBLIC_ARCHIVE = ROOT / 'docs/reports/evidence/Coupled6DQuadrature_2026-11-28/PublicIntegration1947'


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def archived_function(name, member, archive_directory=PUBLIC_ARCHIVE):
    """Загружает сверенный сценарий из опубликованного комплекта доказательств."""
    files = json.loads((archive_directory / 'Files.json').read_bytes())['files']
    entry, = [f for f in files if f['path'] == f'workspace/tmp/material-consistency/{name}']
    with ZipFile(archive_directory / (entry.get('container') or entry['archive'])) as package:
        source = package.read(entry['entry'])
    if hashlib.sha256(source).hexdigest().upper() != entry['sha256']:
        raise ValueError(f'Нарушена целостность декодера {name}')
    namespace = {'__name__': '__archived__', '__file__': name}
    exec(compile(source, name, 'exec'), namespace)
    return namespace[member]


def compare(rebuilt, output):
    """Сопоставляет исполняемые модули с текстами на диске и проверяет схему сохраняемой книги."""
    import re

    decoder, body, read = archived_function('Inspect-TestResolutionVBA.py', 'TestHelpers')(ROOT)
    canonical = archived_function('Inspect-TestASDSourceMerge.py', 'TestCanonicalVBANumbers')
    settings = run_path(str(ROOT / 'tools/diagnostics/Test-CoupledSettingsParity.py'))
    receipt = json.loads(PUBLICATION.read_bytes())
    assert sha(PUBLIC) == receipt['workbook_SHA256']

    def modules(path):
        with ZipFile(path) as book:
            assert book.testzip() is None
            data = book.read('xl/vbaProject.bin')
        return read(decoder['TestContainer'](data))[1]

    def normalized_body(source, name):
        if re.search(r'(?im)^\s*Option Explicit\b', source):
            return canonical(body(source, name)[0])
        lines = [line.rstrip() for line in source.splitlines()
                 if line.strip() and not line.startswith('Attribute VB_')]
        if any(not line.lstrip().startswith("'") for line in lines):
            raise ValueError(f'В модуле {name} обнаружен исполняемый текст без Option Explicit')
        return '\n'.join(lines)

    live, fresh = modules(PUBLIC), modules(rebuilt)
    count = 0
    mismatches = []
    differences = {}
    released_differences = []
    additional = {}
    for path in sorted((ROOT / 'src').rglob('*')):
        if path.suffix not in ('.bas', '.cls'):
            continue
        name = path.stem
        count += 1
        source = path.read_text('utf-8-sig')
        expected = normalized_body(source, name)
        actual = normalized_body(fresh[name], name) if name in fresh else None
        saved = normalized_body(live[name], name) if name in live else None
        if actual != expected:
            mismatches.append(name)
            differences[name] = list(unified_diff(expected.splitlines(), (actual or '').splitlines(), n=1, lineterm=''))[:24]
        if name not in live and name in fresh:
            pattern = re.compile(r'\b' + re.escape(name) + r'\b', re.I)
            additional[name] = sorted(caller for caller, source_text in live.items() if pattern.search(source_text))
        elif saved != actual:
            released_differences.append(name)

    def workbook_schema(path):
        book = settings['TestReadBook'](path)
        return list(book[0]), settings['TestSchema'](book, ROOT / 'tools/build_workbook')

    tabs, schema = workbook_schema(rebuilt)
    before_tabs, before_schema = workbook_schema(PUBLIC)
    valid_schema = (tabs == before_tabs and schema == before_schema and len(schema['worksheet_defaults']) == 6
                    and schema['layout_matches'] and len(schema['help_targets']) == 6
                    and not schema['duplicate_keys'] and schema['catalog_defaults'] == schema['worksheet_defaults']
                    and all(v['direct_list'] and v['catalog_matches'] for v in schema['validation'].values()))
    changed_modules = {Path(p).stem for p in receipt['working_files'] if p.startswith('src/')}
    log = rebuilt.parent / 'Build.log'
    build_log = log.read_text('utf-8-sig', errors='replace') if log.exists() else ''
    completion = json.loads((rebuilt.parent / 'Completed.json').read_bytes())
    owner = json.loads((rebuilt.parent / 'BuildOwnership.json').read_bytes())
    if completion['Exit'] != 0 or Path(owner['OutputPath']).resolve() != rebuilt.resolve() or 'Workbook built:' not in build_log:
        raise ValueError('Журнал сборки не подтверждает создание указанной книги.')
    proof = dict(published_sha256=sha(PUBLIC), rebuilt_sha256=sha(rebuilt), working_module_count=count,
                 protected_and_test_components_in_fresh=len(fresh), protected_and_test_components_in_published=len(live),
                 missing_or_different_working_components=mismatches, different_working_components_vs_published=released_differences,
                 mismatching_source_lines=differences,
                 extra_working_components_in_fresh_and_callers_in_published=additional,
                 all_published_changes_match=not (changed_modules & (set(mismatches) | set(released_differences) | set(additional))),
                 build_files_SHA256={'tools/build_workbook/' + name:sha(ROOT / 'tools/build_workbook' / name)
                    for name in ('Build-Workbook.ps1','SettingsCatalog.ps1','WorkbookLayout.json','WorkbookLayout.ps1','CalculationPresentation.zip')},
                 build_seconds=completion['Elapsed'], build_excel_pid=owner['PID'], build_completed_UTC=completion['FinishedUTC'],
                 sheet_order=tabs, settings=schema, same_settings_and_layout=valid_schema,
                 build_log_sha256=sha(log) if log.is_file() else None,
                 build_process_records=[s.strip() for s in build_log.splitlines() if re.search(r'OWNED_EXCEL|compiled|COMPIL', s, re.I)][:12])
    proof['passed'] = bool(count and not mismatches and not released_differences and not any(additional.values())
                           and proof['all_published_changes_match'] and valid_schema)
    output.write_text(json.dumps(proof, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')
    print(json.dumps({k:proof[k] for k in ('passed', 'working_module_count', 'missing_or_different_working_components',
                                           'different_working_components_vs_published','same_settings_and_layout')}, ensure_ascii=True))
    if not proof['passed']:
        raise SystemExit(1)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('rebuilt', type=Path)
    parser.add_argument('output', type=Path)
    arguments = parser.parse_args()
    compare(arguments.rebuilt, arguments.output)
