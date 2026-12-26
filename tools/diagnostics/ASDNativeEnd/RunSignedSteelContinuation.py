"""Для тестов. Сравнивает остановку двух продолжений VBA с одной проверенной опоры My+Qy."""

import argparse
import csv
from hashlib import sha256
import json
from pathlib import Path
from shutil import disk_usage, which
from struct import pack, unpack_from
from subprocess import CREATE_NO_WINDOW, run
from zipfile import ZipFile

from RunSignedSteelReplay import OPTIONS, ROOT, SCRATCH, build_plan


def launch(args):
    """Восстанавливает заданный префикс и оставляет продолжение самому решателю."""
    if args.resolution_floor and not args.signed:
        raise ValueError('Проверка чувствительности требует знаковой оценки нагрузки.')
    source = args.source.resolve(strict=True)
    output = args.output.resolve()
    workspace = args.workspace.resolve(strict=True)
    assert source.is_relative_to(SCRATCH) and output.is_relative_to(SCRATCH) and not output.exists()
    assert disk_usage(SCRATCH).free >= 5_000_000_000
    if args.recorded_branch is None:
        fixture = ROOT/'tests/fixtures/CoupledASDCircle36NativeShortPlane20261226.zip'
        with ZipFile(fixture) as archive:
            raw = archive.read('ShortPlane13/TestAcceptedBranch.bin')
        assert 100 <= args.start_field <= 111
    else:
        raw = args.recorded_branch.resolve(strict=True).read_bytes()
    count, degree = unpack_from('<2i', raw)
    assert degree == 60 and len(raw) == 8+8*count*(degree+2)
    prefix_count = args.start_field
    assert 100 <= prefix_count <= count
    prefix = pack('<2i', prefix_count, degree) + raw[8:8+8*prefix_count*(degree+2)]
    seed = workspace/(output.name+'.bin')
    with seed.open('xb') as stream:
        stream.write(prefix)
    plan = workspace/(output.name+'-plan')
    build_plan(args.plan.resolve(strict=True), plan, continuation=True)
    driver = plan/'tools/diagnostics/ASDNativeEnd/Run-HollowExactGroupBranches.ps1'
    source_hash = sha256(source.read_bytes()).hexdigest().upper()
    command = [which('pwsh'), '-NoProfile', '-File', str(driver), '-Source', str(source), '-Output', str(output),
               '-DiagnosticSources', str(plan/'src'), '-Plan', str(plan), '-CaseName', 'full-36-1', '-SearchSeconds',
               str(args.seconds), *OPTIONS, '-ReplayWorksheetFieldsPath', str(seed), '-FollowRecordedWorksheet']
    if args.signed:
        command.append('-UseSignedSteelInRecordedContinuation')
    if args.resolution_floor:
        command.append('-UseSteelResolutionFloor')
    logfile = output.with_suffix('.log')
    with logfile.open('xb') as log:
        # Подготовка отдельного Excel и компиляция измеряются вне установленного срока решения.
        result = run(command, cwd=ROOT, timeout=args.seconds+300, check=False, stdout=log, stderr=log,
                     creationflags=CREATE_NO_WINDOW)
    if result.returncode:
        print(logfile.read_text(encoding='utf-8', errors='replace')[-2400:], flush=True)
        raise SystemExit(result.returncode)
    case = output/'Cases/full-36-1'
    protocol = json.loads((case/'NativeRun.json').read_bytes())
    assert protocol['ReadOnly'] and protocol['SourceSHA256'] == source_hash
    assert protocol['ReplayInputSHA256'] == sha256(prefix).hexdigest().upper() and protocol['WorksheetPath']['Mask'] == 36
    assert protocol['UseSignedSteelInRecordedContinuation'] == args.signed
    assert protocol['UseSteelResolutionFloor'] == args.resolution_floor
    assert sha256(source.read_bytes()).hexdigest().upper() == source_hash
    advanced = (case/'TestFollowedWorksheetBranch.bin').read_bytes()
    final_count, final_degree = unpack_from('<2i', advanced)
    assert final_degree == degree and final_count >= prefix_count and advanced[8:len(prefix)] == prefix[8:]
    with (case/'TestFollowedWorksheetMaterialEnd.tsv').open(encoding='ascii', newline='') as stream:
        terminal, = csv.DictReader(stream, delimiter='\t')
    with (case/'TestFollowedWorksheetSummary.tsv').open(encoding='cp1251', newline='') as stream:
        result, = csv.DictReader(stream, delimiter='\t')
    boundary = float(terminal['error']) / float(result['last']) if terminal['material_end'] == '1' else None
    print(json.dumps(dict(signed=args.signed, start_field=prefix_count, added=final_count-prefix_count,
                          material_end=terminal['material_end'],
                          material_error=boundary, use=terminal['use'], last=result['last'], peak=result['peak'],
                          confirmed=result['confirmed'], result_seconds=terminal['seconds'],
                          resolution_skips=int(terminal['resolution_skips']),
                          last_floor_ratio=float(terminal['last_floor_ratio'])), ensure_ascii=False), flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', required=True, type=Path)
    parser.add_argument('--plan', required=True, type=Path)
    parser.add_argument('--workspace', required=True, type=Path)
    parser.add_argument('--output', required=True, type=Path)
    parser.add_argument('--start-field', default=111, type=int, metavar='N')
    parser.add_argument('--recorded-branch', type=Path)
    parser.add_argument('--seconds', default=60, type=int, choices=range(1, 241), metavar='1–240')
    parser.add_argument('--signed', action='store_true')
    parser.add_argument('--resolution-floor', action='store_true')
    launch(parser.parse_args())
