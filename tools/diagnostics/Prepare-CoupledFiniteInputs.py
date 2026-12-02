"""ДЛЯ ТЕСТОВ. Собирает поправку проверки Double из фактической книги и существующей проверки многоугольника."""

import argparse
import hashlib
import json
from pathlib import Path
import re
from runpy import run_path
import shutil
from zipfile import ZIP_DEFLATED, ZipFile


ROOT = Path(__file__).resolve().parents[2]
LABS = Path('D:/CodexScratch/RC_Section_NDM_TQ')
PARENT = LABS / 'Gate1941ASDSpatialPeakCold_20261201'
DEST = LABS / 'Check1945ASDFiniteInputs_20261201'
BOOK = Path('docs/regression/Diagnostic.xlsm')
NAMES = ('modGeometryTypes', 'CPolygonSpec', 'CLoadMultiplierSearch', 'CUltimateStrainSearch', 'CCrackFormationCalculator')


def TestHash(path):
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def TestModules(path):
    api, _, read = run_path(str(ROOT / 'tmp/material-consistency/Inspect-TestResolutionVBA.py'))['TestHelpers'](ROOT)
    with ZipFile(path) as book:
        return read(api['TestContainer'](book.read('xl/vbaProject.bin')))[1]


def TestChange(sources):
    """Использует одну проверку поля порядка IEEE 754. Проверка положительности следует за проверкой представимости."""
    def once(source, pattern, replacement):
        result, count = re.subn(pattern, replacement, source, flags=re.MULTILINE | re.IGNORECASE | re.DOTALL)
        if count != 1:
            raise ValueError(f'Число совпадений {count} для {pattern}')
        return result

    polygon = sources['CPolygonSpec']
    types = re.search(r'^Private Type TDoubleValue\b.*?^End Type\nPrivate Type TDoubleWords\b.*?^End Type\n', polygon, re.M | re.S | re.I)
    finite = re.search(r"^'[^\n]*\n'[^\n]*\nPrivate Function Finite\(.*?^End Function\n", polygon, re.M | re.S | re.I)
    assert types and finite
    predicate = re.sub(r'\bFinite\b', 'IsFiniteDouble', finite[0], flags=re.I)
    predicate = re.sub(r'^Private Function', 'Public Function', predicate, flags=re.M | re.I)
    common = sources['modGeometryTypes']
    common = once(common, r'^(Public Const GEOM_PI\b)', lambda m: types[0] + '\n' + m[0])
    # Вставка перед шапкой первой функции оставляет исходные комментарии при своих функциях.
    insert = common.index('End Type', common.index('Public Type TGeometryProperties')) + len('End Type')
    common = common[:insert] + '\n\n' + predicate.rstrip() + common[insert:]
    common = once(common, r'^(        parsed = CDbl\(value\)\n)', lambda m: m[0] + '        If Not IsFiniteDouble(parsed) Then GoTo InvalidValue\n')
    common = once(common, r'^(    parsed = CDbl\(Replace\$\(text,[^\n]*\n)', lambda m: m[0] + '    If Not IsFiniteDouble(parsed) Then GoTo InvalidValue\n')
    sources['modGeometryTypes'] = common
    polygon = polygon.replace(types[0], '').replace(finite[0], '')
    sources['CPolygonSpec'] = re.sub(r'\bFinite\(', 'IsFiniteDouble(', polygon, flags=re.I)
    for name in ('CLoadMultiplierSearch', 'CUltimateStrainSearch'):
        sources[name] = once(sources[name], r'^(Private Function IsFiniteNumber\(ByVal value As Double\) As Boolean\n).*?^End Function',
                             lambda m: m[1] + '    IsFiniteNumber = IsFiniteDouble(value)\nEnd Function')
    name = 'CCrackFormationCalculator'
    sources[name] = once(sources[name], r'^    If mLambdaTolerance > 0# And mLambdaTolerance <= [^\n]+? Then Exit Sub$',
                         '    If IsFiniteDouble(mLambdaTolerance) Then\n        If mLambdaTolerance > 0# Then Exit Sub\n    End If')
    return sources


def TestStage():
    assert not DEST.exists() and TestHash(PARENT / BOOK) == 'C3035BF083DA9ADBA547770D782D5D23ACEBEA3E4754209B462B751BC66B835F'
    actual = TestModules(PARENT / BOOK)
    assert len(actual) == 282
    sources = {}
    names = {}
    for name in NAMES:
        files = [p for p in (ROOT / 'src').rglob(name + '.*') if p.suffix in ('.cls', '.bas')]
        assert len(files) == 1
        names[name] = files[0].name
        template = files[0].read_text('utf-8-sig')
        saved = actual[name].replace('\r\n', '\n')
        sources[name] = template[:template.index('Option Explicit')] + saved[saved.index('Option Explicit'):]
    changed = TestChange(sources)
    for folder in ('src', 'tests', 'Temp', 'Before', 'docs/regression', 'workbook/output'):
        (DEST / folder).mkdir(parents=True, exist_ok=True)
    for name, value in changed.items():
        (DEST / 'src' / names[name]).write_text(value, encoding='utf-8-sig', newline='\r\n')
    for target in (BOOK, Path('workbook/output/RC_Section_NDM.xlsm')):
        shutil.copyfile(PARENT / BOOK, DEST / target)
    shutil.copyfile(Path(__file__).with_name('Guard-IsolatedOffice.ps1'), DEST / 'Guard-IsolatedOffice.ps1')
    shutil.copytree(PARENT / 'tools', DEST / 'tools', ignore=shutil.ignore_patterns('__pycache__'))
    compiler = (PARENT / 'Compile-TestASDAutoRuntime.ps1').read_text('utf-8-sig')
    clause = '-ModuleNames @(' + ','.join(repr(n) for n in NAMES) + ')'
    compiler, count = re.subn(r'-ModuleNames @\([^\n]*?\)', clause, compiler)
    assert count == 1
    (DEST / 'Compile-TestASDAutoRuntime.ps1').write_text(compiler, encoding='utf-8-sig', newline='\r\n')
    prep = {'inputs': {p.relative_to(DEST).as_posix():TestHash(p) for p in (DEST / 'src').iterdir()}}
    (DEST / 'Preparation.json').write_text(json.dumps(prep, indent=2), encoding='utf-8')
    (DEST / 'ParentCodeUpdate.json').write_text(json.dumps(dict(WorkbookSHA256=TestHash(PARENT / BOOK))), encoding='utf-8')
    print(DEST)


def TestVerify():
    old, new = TestModules(PARENT / BOOK), TestModules(DEST / BOOK)
    assert set(old) == set(new) and len(new) == 282
    _, body, _ = run_path(str(ROOT / 'tmp/material-consistency/Inspect-TestResolutionVBA.py'))['TestHelpers'](ROOT)
    pin = json.loads((DEST / 'docs/regression/CodeUpdate.json').read_bytes())
    assert pin['Compiled'] and pin['WorkbookSHA256'] == TestHash(DEST / BOOK)
    for name in NAMES:
        source, = (DEST / 'src').glob(name + '.*')
        expected = body(source.read_text('utf-8-sig'), name)[0]
        got = body(new[name], name)[0]
        assert expected.casefold() == got.casefold(), name
        assert re.findall(r'"(?:[^"]|"")*"', got) == re.findall(r'"(?:[^"]|"")*"', expected), name
    for k in set(old).difference(NAMES):
        assert old[k].casefold() == new[k].casefold(), k
        assert re.findall(r'"(?:[^"]|"")*"', old[k]) == re.findall(r'"(?:[^"]|"")*"', new[k]), k
    data = dict(workbook_SHA256=pin['WorkbookSHA256'], all_components=len(new), edited=list(NAMES),
                all_other_components_preserved=True, literal_strings_checked=True)
    (DEST / 'SourceProof.json').write_text(json.dumps(data, indent=2), encoding='utf-8')
    print(data)


def TestPackage():
    original = LABS / 'Check1941MachineBounds_20261201'
    after = DEST / 'Native'
    before_result = json.loads((original / 'MachineBounds.json').read_bytes())
    after_result = json.loads((after / 'MachineBounds.json').read_bytes())
    assert before_result['native_cases'][-16] == '10,6,6,6' and not before_result['verified']
    assert after_result['native_cases'][-16] == '10,0,0,0,0' and after_result['verified']
    assert before_result['input_sha256'] == after_result['input_sha256']
    assert after_result['own_excel_closed'] and before_result['own_excel_closed']
    assert (after / 'PolygonRegression.txt').read_text('utf-8-sig').strip().endswith('TOTAL POLYGON SPEC: passed=52; failed=0')
    proof = json.loads((DEST / 'SourceProof.json').read_bytes())
    assert proof['workbook_SHA256'] == after_result['book_sha256'] == TestHash(DEST / BOOK)
    files = {'source/' + p.name:p for p in (DEST / 'src').iterdir()}
    for label, place in [('before', original), ('after', after)]:
        for path in place.iterdir():
            if path.is_file() and path.suffix != '.xlsm':
                files[f'{label}/{path.name}'] = path
    for name in ('CompileVariableOrder.log', 'CompileVariableOrderClosure.json', 'SourceProof.json', 'Preparation.json'):
        files['build/' + name] = DEST / name
    files['build/CodeUpdate.json'] = DEST / 'docs/regression/CodeUpdate.json'
    files['build/Diagnostic.xlsm'] = DEST / BOOK
    files['build/' + Path(__file__).name] = Path(__file__)
    folder = ROOT / 'docs/reports/evidence/Coupled6DQuadrature_2026-11-28/FiniteInputAndRoundoff'
    folder.mkdir(exist_ok=False)
    archive = folder / 'Proof.zip'
    hashes = {name: TestHash(path) for name, path in files.items()}
    with ZipFile(archive, 'x', compression=ZIP_DEFLATED, compresslevel=6) as out:
        for name, path in files.items():
            out.write(path, name)
    with ZipFile(archive) as check:
        assert check.testzip() is None and set(check.namelist()) == set(hashes)
        for name, expected in hashes.items():
            assert hashlib.sha256(check.read(name)).hexdigest().upper() == expected
    report = dict(confirmed=True, original=before_result, corrected=after_result, compiled=proof,
                  source_guard='CPolygonSpec finite binary64 exponent predicate', softening_or_force_tolerances_changed=False,
                  polygon_checks=52, before_workbook_in='SpatialPeakColdAndScalarVerification/Files.json',
                  archive=archive.relative_to(ROOT).as_posix(), archive_SHA256=TestHash(archive), files=hashes)
    path = ROOT / 'docs/reports/Coupled6DNativeNumberChecks_2026-12-01.json'
    path.write_text(json.dumps(report, indent=2, ensure_ascii=False) + '\n', encoding='utf-8')
    print('Verified', len(files), 'files. Archive SHA256', report['archive_SHA256'])


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action', choices=('stage', 'verify', 'package'))
    args = parser.parse_args()
    {'stage': TestStage, 'verify': TestVerify, 'package': TestPackage}[args.action]()
