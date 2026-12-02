"""ДЛЯ ТЕСТОВ. Сравнивает решения Excel при заданном среднем сдвиге с независимым продолжением."""
import argparse
from datetime import datetime
import json
from pathlib import Path
from runpy import run_path
import shutil
import struct
from tempfile import TemporaryDirectory
from uuid import uuid4
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
TOOLS = ROOT/'tools/diagnostics'
ARCHIVE = ROOT/'docs/reports/Coupled6DShearReturn_2026-12-02.zip'
BASE = Path('D:/CodexScratch/RC_Section_NDM_TQ/NativeSpatialArc')


def TestSchedule(source, case, parts, refine=False):
    """Передаёт только префикс состояний книги и уровни среднего сдвига, без будущих полей или множителей."""
    proof = json.loads((source/'Independent/Proof.json').read_bytes())
    interval = proof['workbook_refinement']
    start = interval['start_state']
    read = run_path(str(TOOLS/'Test-CoupledArchivedDirections.py'))['TestReadMatrix']
    fields = read(source/'History.bin', 60)[:start]
    trace = read(source/'LoadTrace.bin', 2)[:start]
    assert np.all(trace[-2:, 0] == 1.)
    first = proof['history'][start-1]['signed_mean_shear']
    targets = np.linspace(first, interval['final_target'], parts+1)[1:]
    (case/'SpatialArc.bin').write_bytes(struct.pack('<iii4d', 60, start, 0, 0., *trace[-2:, 1], 0.)+fields.tobytes())
    tolerances = struct.pack('<2d', 1.e-6, 1.e-8) if refine else b''
    (case/'MeanShearTargets.bin').write_bytes(struct.pack('<i', parts)+targets.astype('<f8').tobytes()+tolerances)
    for name in ('Input.bin', 'Limits.bin'):
        shutil.copyfile(source/name, case/name)
    return fields, targets, interval['trials'][str(parts)]


def TestCheck(source, case, parts, fields, targets, references):
    """Повторяет каждое принятое VBA-поле на независимой реализации материалов и интегрирования."""
    assert json.loads((case/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
    reason, count = (case/'MeanShearStatus.txt').read_text('utf-16').splitlines()
    count = int(count)
    assert 0 <= count <= parts and (reason == 'AllTargets') == (count == parts)
    independent = run_path(str(TOOLS/'Test-CoupledShearReturn.py'))
    (case/'Input').mkdir(exist_ok=True)
    model = independent['TestModel'](case, source)
    readback = struct.unpack('<7d', (source/'ReadBack.bin').read_bytes())
    ctx = independent['TestContext'](case, readback)
    result = dict(subdivisions=parts, prefix_states=len(fields), completed=count, stop=reason, steps=[])
    try:
        values = struct.unpack('<6dii5d', (case/'Input.bin').read_bytes())
        axis = values[6]-1
        shear = np.sign(values[axis])*np.average(ctx.op[1, :89, axis], weights=ctx.weights[:89], axis=0)
        for field in fields:
            model.TestResponse(field, True)
            ctx.ResponseTest(field, True)
        coords = model.state[2][:, :, :89].transpose(1, 2, 0).copy()
        previous, current = fields[-2:]
        before, last = struct.unpack_from('<2d', (case/'SpatialArc.bin').read_bytes(), 20)
        with np.load(source/'Independent/Fields.npz') as comparison:
            for i, packet in enumerate(sorted(case.glob('MeanShearStep_*.bin')), 1):
                assert packet.stem == f'MeanShearStep_{i:04d}'
                data = np.frombuffer(packet.read_bytes(), '<f8')
                assert i <= parts and len(data) in (8, 74) and np.isfinite(data).all()
                assert data[0] == int(len(data) == 74)
                row = dict(step=i, target=float(targets[i-1]), solved=bool(data[0]), accepted=i <= count,
                           seconds=float(data[2]), iterations=int(data[7]))
                result['steps'].append(row)
                if i > count:
                    row['vba_comment'] = packet.with_suffix('.txt').read_text('utf-16').splitlines()[0]
                    if row['solved']:
                        field, factor = data[14:], data[1]
                        _, errors, _, _, _, _ = model.TestEvaluate(field, factor)
                        row.update(factor=float(factor), max_error_MPa=float(max(errors)),
                                   shear_error_MPa=float(30000.*abs(shear@field-targets[i-1])))
                        if reason == 'ShearResidual':
                            assert row['shear_error_MPa'] > .0001 or shear@field <= shear@current
                    break
                assert row['solved']
                field, factor = data[14:], data[1]
                state, coords = independent['TestRecord'](ctx, model, field, factor, model.offset, model.direction,
                                                         readback[:3], shear, coords)
                row.update(state)
                row['shear_error_MPa'] = 30000.*abs(row['signed_mean_shear']-targets[i-1])
                assert row['shear_error_MPa'] <= .0001 and factor > 0.
                assert np.allclose(data[8:14], row['resultant_N_Nmm'], rtol=2.e-8, atol=.001)
                max_use = max(row['compression_use'], row['bar_use'], row['hoop_use'])
                assert abs(max_use-data[3]) < 1.e-8
                if i <= len(references) and references[i-1]['accepted']:
                    other = comparison[f'workbook_turn{parts}_{i}']
                    row['relative_lambda_difference'] = abs(factor/references[i-1]['factor']-1.)
                    row['relative_field_difference'] = np.linalg.norm(model.op@(field-other))/np.linalg.norm(model.op@(other-fields[-1]))
                previous, current, before, last = current, field, last, factor
        assert sum(row['accepted'] for row in result['steps']) == count
        if reason == 'NumFail':
            assert len(result['steps']) == count+1 and not result['steps'][-1]['solved']
        assert np.allclose(independent['TestReadCoordinates'](ctx), coords, atol=1.e-11, rtol=0.)
        if reason in ('NumFail', 'ShearResidual'):
            target = targets[count]
            ratio = (target-shear@current)/(shear@(current-previous))
            seed = current + ratio*(current-previous)
            initial_lambda = last + ratio*(last-before)
            attempt = dict(target=float(target), predicted_lambda=float(initial_lambda), accepted=False)
            result['independent_retry_same_history'] = attempt
            try:
                field, value, calls = independent['TestSolve'](model, seed, initial_lambda, shear, target)
            except TimeoutError:
                attempt['reason'] = 'TimeLimit'
            else:
                _, errors, bound, _, _, _ = model.TestEvaluate(field, value)
                control = 30000.*abs(shear@field-target)
                attempt.update(factor=float(value), calls=calls, max_error_MPa=float(max(errors)),
                               tolerance_MPa=float(bound), shear_error_MPa=float(control))
                if value > 0. and max(errors) <= bound and control <= .0001:
                    state, coords = independent['TestRecord'](ctx, model, field, value, model.offset, model.direction,
                                                             readback[:3], shear, coords)
                    attempt.update(state, accepted=True)
                    assert np.allclose(independent['TestReadCoordinates'](ctx), coords, atol=1.e-11, rtol=0.)
                packet = case/'IndependentTrial.bin'
                if packet.exists():
                    assert np.allclose(np.frombuffer(packet.read_bytes(), '<f8'), field, rtol=1.e-9, atol=1.e-12)
                else:
                    packet.write_bytes(field.astype('<f8').tobytes())
    finally:
        ctx.CloseTest()
    return result


def TestMain():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook', type=Path)
    parser.add_argument('--cases', nargs='+', choices=('PathQx','PathQy'), default=['PathQx','PathQy'])
    parser.add_argument('--refine', action='store_true', help='Уточнить исходные итерации и сохранить штатные допуски резерва.')
    parser.add_argument('--replay', type=Path, help='Повторить только независимую проверку сохранённого эксперимента.')
    args = parser.parse_args()
    api = run_path(str(TOOLS/'Run-CoupledCapacityRegression.py'))
    memory = run_path(str(TOOLS/'Test-CoupledMaterialPartition.py'))['TestFreeMemory']
    assert api['digest'](ARCHIVE) == json.loads(ARCHIVE.with_suffix('.json').read_bytes())['archive_sha256']
    work = args.replay or BASE/(datetime.now().strftime('%Y%m%d-%H%M%S-')+'VBAShearTurn-'+uuid4().hex[:8])
    if not args.replay:
        work.mkdir()
    print(work, flush=True)
    (work/'Temp').mkdir(exist_ok=True)
    with ZipFile(ARCHIVE) as archive:
        archive.extractall(work/'Archive')
    update = json.loads((work/'Archive/PathQx/CodeUpdate.json').read_bytes())
    source_book = args.workbook or Path(update['Workbook'])
    source_hash = update['WorkbookSHA256'].lower()
    proof = dict(source_sha256=source_hash, archive_sha256=api['digest'](ARCHIVE),
                 refine=args.refine, memory=[memory()], cases={})
    if not args.replay:
        assert api['digest'](source_book) == source_hash
        book = api['prepare'](work, source_book)
    certificate = json.loads((work/'docs/regression/CodeUpdate.json').read_bytes())
    assert certificate['Compiled'] and certificate['ProductionSHA256'].lower() == source_hash
    proof['compiled_sha256'] = certificate['WorkbookSHA256'].lower()
    for key in args.cases:
        source = work/'Archive'/key
        for parts in (4,8):
            name = f'{key}-{parts}'
            case = work/name
            if not args.replay:
                case.mkdir()
            # В режиме повтора новые ожидаемые входы сравниваются с фактическим протоколом Excel.
            if args.replay:
                with TemporaryDirectory(dir=work/'Temp') as scratch:
                    generated = Path(scratch)
                    fields, targets, references = TestSchedule(source, generated, parts, args.refine)
                    for path in generated.iterdir():
                        assert path.read_bytes() == (case/path.name).read_bytes(), path.name
            else:
                fields, targets, references = TestSchedule(source, case, parts, args.refine)
            proof['memory'].append(memory())
            if not args.replay:
                api['run_ps'](work/'tools/build_workbook/Run-Audit03Watchdog.ps1', [
                    '-SourceWorkbook', book, '-ReportPath', f'{name}/Probe.txt',
                    '-Macro', 'modTestConcreteCapacityPaths.TestRunConcreteCapacityPath',
                    '-MacroArgument1', case, '-TimeoutSeconds', '130'], work, case/'Runner.log')
                assert api['digest'](book) == proof['compiled_sha256']
            log = (case/'Probe.txt').read_text('utf-8-sig').splitlines()
            assert f"SOURCE_SHA256: {certificate['WorkbookSHA256']}" in log and 'SOURCE_UNCHANGED: True' in log
            result = TestCheck(source, case, parts, fields, targets, references)
            proof['cases'][name] = result
            output = work/('Proof-replayed.json' if args.replay else 'Proof.json')
            output.write_text(json.dumps(proof, indent=2, ensure_ascii=False)+'\n', encoding='utf-8')
            print(name, result['stop'], result['completed'], '/', parts, flush=True)


if __name__ == '__main__':
    TestMain()
