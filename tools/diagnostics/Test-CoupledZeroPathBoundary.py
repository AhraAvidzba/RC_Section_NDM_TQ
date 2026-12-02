"""Проверяет холодный поиск до нуля переменной нагрузки при пяти постоянных компонентах."""
import argparse
import io
import json
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[2]


def compare_fields(work, key):
    """Сверяет решение отдельного шага в книге с независимой разгрузкой в один и четыре шага."""
    import numpy as np

    tools = ROOT/'tools/diagnostics'
    source = work/key
    with ZipFile(ROOT/'docs/reports/Coupled6DShearReturn_2026-12-02.zip') as archive:
        for name in ('Input.bin', 'Limits.bin'):
            assert (source/name).read_bytes() == archive.read(key+'/'+name)
        for name, width in [('LoadTrace.bin', 2), ('History.bin', 60)]:
            data = (source/name).read_bytes()
            old = archive.read(key+'/'+name)
            assert data[4:-8*width] == old[4:]
        fields = np.fromfile(source/'History.bin', '<f8', offset=4).reshape(-1, 60)
        with np.load(io.BytesIO(archive.read(key+'/Independent/Fields.npz'))) as branches:
            reference = [branches['part1_step1'], branches['part4_step4']]
    model = run_path(str(tools/'Test-CoupledShearReturn.py'))['TestModel'](work/('HistoryAudit-'+key), source)
    weights = model.coords[:, 2]
    voigt = np.array([1., 1., 1., .5, .5, .5])
    metric = (model.op*np.sqrt(weights[None,:,None,None]*voigt[None,None,:,None]/(3.*weights.sum()))).reshape(-1, 60)
    differences = {}
    for parts, field in zip((1, 4), reference, strict=True):
        scale = np.linalg.norm(metric@(field-fields[-2]))
        relative = np.linalg.norm(metric@(fields[-1]-field))/scale
        differences[str(parts)] = float(relative)
    print(key, 'relative endpoint differences:', differences)
    (work/'EndpointComparison.json').write_text(json.dumps(differences, indent=2), encoding='utf-8')
    return differences


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook', type=Path, help='Исходная книга для холодного расчёта.')
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--case', choices=('PathQx', 'PathQy'), required=True)
    parser.add_argument('--fast-only', action='store_true', help='Повторить только пороги спада 99 и 5 процентов.')
    parser.add_argument('--as-built', action='store_true', help='Сохранить вычислительные модули переданной книги.')
    parser.add_argument('--compare', action='store_true', help='Сверить сохранённые поля после независимой проверки истории.')
    args = parser.parse_args()
    work = args.out.resolve()
    if args.compare:
        return int(max(compare_fields(work, args.case).values()) > .25)
    if args.workbook is None:
        parser.error('Для холодного расчёта укажите --workbook.')
    work.mkdir(parents=True, exist_ok=False)
    api = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))
    catalog = json.loads(api['CATALOG'].read_bytes())
    check_memory = run_path(str(ROOT/'tools/diagnostics/Test-CoupledMaterialPartition.py'))['TestFreeMemory']
    memory = {'compile': check_memory()}
    source = args.workbook.resolve(strict=True)
    controller = ROOT/'src/Solver/CCoupledDeformationContinuation.cls'
    components = [ROOT/'src/Common/modResultStatus.bas', ROOT/'src/Excel/modSectionSnapshot.bas',
                  ROOT/'src/Solver/CCoupledSectionAnalysis.cls']
    book = api['prepare'](work, source, None if args.as_built else controller,
                          extra_components=[] if args.as_built else components)
    manifest = dict(source=api['digest'](source), compiled=api['digest'](book), as_built=args.as_built,
                    modules={p.name: api['digest'](p) for p in (work/'src').iterdir()}, memory=memory)
    cases = catalog['cases']
    key = args.case
    checks = [(name, cases[name]) for name in (key, key+'99', key+'Peak')]
    if args.fast_only:
        checks = checks[1:]
    elif key == 'PathQx':
        checks.append(('NMT', cases['NMT']))
    if key == 'PathQx':
        checks.append(('PathMxPeak', cases['PathMxPeak']))
    else:
        checks.append(('PathMyPeak', cases['PathMyPeak']))
    records = {}
    for name, case in checks:
        memory[name] = check_memory()
        (work/'Manifest.json').write_text(json.dumps(manifest, indent=2), encoding='utf-8')
        record = api['run_case'](work, book, name, case, catalog['relative_capacity_tolerance'])
        record['result_code'] = (work/name/'ResultCode.txt').read_text('utf-16').strip()
        if name == key:
            data = (work/name/'LoadTrace.bin').read_bytes()
            trace = list(struct.iter_unpack('<2d', data[4:]))
            expected = (record['status'] == 'NumFail' and not record['has_ultimate']
                        and record['result_code'] == 'LOAD_PATH_RETURNED_TO_ZERO'
                        and len(trace) == struct.unpack_from('<i', data)[0]
                        and trace[-1] == (1., 0.) and trace[-2][1] > 0
                        and .0 < record['material_use'] < .99 and 'λ = 0' in record['comment'])
            record['boundary_verified'] = expected
        records[name] = record
        (work/'Results.json').write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding='utf-8')
        print(name, record['status'], record['result_code'], record['seconds'], record['comment'], flush=True)
    return int(any(row['failures'] or not row.get('boundary_verified', True) for row in records.values()))


if __name__ == '__main__':
    raise SystemExit(main())
