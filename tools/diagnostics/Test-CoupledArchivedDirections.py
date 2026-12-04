"""ДЛЯ ТЕСТОВ: сопоставляет холодный путь чистой нагрузки с архивом и независимо повторяет историю до конечного материала."""
import argparse
import hashlib
import json
import os
from pathlib import Path
from runpy import run_path
import struct
from zipfile import ZipFile

import numpy as np


ROOT = Path(__file__).resolve().parents[2]
ARCHIVES = ROOT/'docs/reports/evidence/Coupled6DQuadrature_2026-11-28'
CASES = {
    'PureQx225': ('FusedKernel', '6A01F1F52CBF2E62502EBB58E6E9D110A9C97DD736BDE28296E11FE27E69B7CF'),
    'PureQy225': ('FusedKernel', '79E033DD58AB7FBF0B837A3F2748E703E190A10B1C6A8390847FA2718559A64F'),
    'PureMyPlus150': ('FusedDirections', '9ADCB809ACE0231279D0D71969908575CF811C51ABA9D7115E5AECFA3F6CB7E3'),
    'PureMyMinus150': ('FusedDirections', 'A186009B5D04C26964E1EB399E335F3660617344E19510EED109BA17BD1DCB44'),
    'MyPlus': ('MyPlus', 'B862E792540207494C6F2B532B58CAD27A5E8983D2519D78746F60CD4FEEB1D1'),
    'MyMinus': ('MyMinus', '0B75DD1EF41CC67FF4FE41278B58BD7CAFDB512546AA4AE329C1EC6F3B70333C'),
}
MIRRORED = {'PureQxNegative225':'PureQx225', 'PureQyNegative225':'PureQy225'}


def TestPayload(collection, digest):
    """Читает по содержимому ранее проверенный архивный объект с учётом наследования каталогов."""
    manifest = ARCHIVES/collection/'Files.json'
    row = next(r for r in json.loads(manifest.read_bytes())['files'] if r['sha256'] == digest)
    with ZipFile(manifest.parent/row['archive']) as archive:
        data = archive.read(row['entry'])
    assert hashlib.sha256(data).hexdigest().upper() == digest
    return data


def TestReadReference(raw):
    """Сохраняет порядок шагов, доли постоянной нагрузки и все 60 компонент поля старшего формата."""
    assert raw[:16] == b'NDMMAINHIST00003'
    pos = 16

    def vector():
        nonlocal pos
        n, = struct.unpack_from('<i', raw, pos)
        assert 0 < n <= 10000
        result = np.frombuffer(raw, '<f8', count=n, offset=pos+4)
        pos += 4+8*n
        return result

    header, offset, direction, count = [vector() for _ in range(4)]
    assert tuple(header[:3]) == (60, 309, 289) and len(count) == 1 and int(count[0]) == count[0]
    states = [(vector(), vector()) for _ in range(int(count[0]))]
    assert pos == len(raw)
    return header, offset, direction, np.stack([s[0] for s in states]), np.stack([s[1] for s in states])


def TestReadMatrix(path, width):
    """Читает матрицу нового формата и проверяет размерность по фактической шапке."""
    raw = path.read_bytes()
    matrix = np.frombuffer(raw, '<f8', offset=4).reshape(-1, width)
    header, = struct.unpack_from('<i', raw)
    assert header == (width if width == 60 else len(matrix)) and np.isfinite(matrix).all()
    return matrix


def TestRefinedPayload(case, entry, digest):
    """Читает проверенную историю или операторы прямоугольника с шагом хомута 37,5 мм."""
    with ZipFile(ROOT/f'docs/reports/Coupled6DConcreteRefined{case}_2026-12-01.zip') as archive:
        data = archive.read('Cold/Native/'+entry)
    assert hashlib.sha256(data).hexdigest().upper() == digest
    return data


def TestNative(folder, fields, trace, offset, direction, header, refined, *, operator_file=None, force_points=225, boundary_points=None):
    """Проверяет равновесие на всех шагах, оба знака стали, хомут и необратимую конечную координату бетона."""
    helpers = folder/'NativeAudit'
    helpers.mkdir(exist_ok=True)
    with ZipFile(ROOT/'tests/fixtures/CoupledASDRawCompressionMx_20261202.zip') as archive:
        for name in archive.namelist():
            if name.startswith('Full/Fixture/NativeAudit/') and name.endswith('.py'):
                (helpers/Path(name).name).write_bytes(archive.read(name))
    inputs = folder/'Input'
    inputs.mkdir(exist_ok=True)
    for name, digest in [('MaterialContract', 'E9ED408E341BA8FD758319FDD963669F4C90C2EC28086D6DAD2E648A9A86D970'),
                         ('SteelContract', '87F37C3031DBA9B9826FAEEB13C97571B1293F8C4A3BC1BE37F322AB35410EF9')]:
        (inputs/(name+'.json')).write_bytes(TestPayload('FusedKernel', digest))
    operators = folder/'DenseOperators.csv'
    if operator_file is not None:
        if boundary_points is None or force_points < 1 or boundary_points < 0:
            raise ValueError('Для переданных операторов нужны числа силовых и граничных точек.')
        operators = operator_file
        nc = force_points + boundary_points
    elif refined:
        operators.write_bytes(TestRefinedPayload(refined, 'MainCapacity.Operators.csv',
                              '2FDE4350C25212C5B734DEB812057DBBCE95E10F72B7F149AE8F246FE4EEA3A5'))
        nc = 289
    else:
        operators.write_bytes(TestPayload('ArcAccuracy', 'EE175B7094ADC8646C63CCACA32AC377C33922393BE82A0F36E79F2436B4ED49'))
        nc = 567
    context = run_path(str(helpers/'Frozen-TestASDVariablePointContext.py'))['TestVariablePointContext'](folder, nc, operators)
    records = []
    try:
        assert np.count_nonzero(context.weights[:nc]) == force_points and len(context.long) == 20
        for field, (fraction, factor) in zip(fields, trace, strict=True):
            _, errors, actual, _ = context.EvaluateTest(field, factor, fraction*offset, direction, np.zeros(60), 0., 0.)
            bound = header[6]+header[7]*np.max(abs((context.L@(fraction*offset+factor*direction))[:56]))
            strain = np.einsum('spcd,d,pc->sp', context.op[:, nc:], field, context.axis[nc:])
            use = abs(strain)/np.where(context.long, np.where(strain >= 0., .025, .018), .02)
            if not (np.isfinite(errors).all() and np.isfinite(actual).all() and np.isfinite(use).all() and np.isfinite(bound) and bound > 0.):
                raise ValueError(f'Неконечное усилие, деформация или невязка в состоянии {len(records)+1}.')
            records.append(dict(factor=float(factor), errors_MPa=errors.tolist(), bound_MPa=float(bound),
                                computed_resultants=actual.tolist(), bar_use=float(use[:, context.long].max()),
                                hoop_use=float(use[:, ~context.long].max())))
            context.ResponseTest(field, True)
        saved = os.dup(2)
        try:
            with open(os.devnull, 'wb') as sink:
                os.dup2(sink.fileno(), 2)
                coords = np.array([context.ops.NDTest('GetResponse', s*(nc+20)+p+1, 'equivalentTotalStrain')
                                   for s in range(3) for p in range(nc)]).reshape(3, nc, 2)
        finally:
            os.dup2(saved, 2)
            os.close(saved)
        if not np.isfinite(coords).all():
            raise ValueError('Неконечная конечная деформация бетонной точки в OpenSees.')
        compression = float(coords[:, :, 1].max()/.0035)
        np.savez_compressed(folder/'Concrete.npz', coordinates=coords)
    finally:
        context.CloseTest()
    return records, compression


def TestMain():
    """Сравнивает принятые состояния по порядку; последнее равновесие само по себе не подтверждает предел."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--run', type=Path, required=True)
    parser.add_argument('--case', choices=(*CASES, *MIRRORED), required=True)
    parser.add_argument('--operators', type=Path, help='Экспорт фактической квадратуры испытанной книги с 225 силовыми и 64 граничными точками.')
    parser.add_argument('--audit-out', type=Path, help='Отдельный каталог для повтора на другом наборе граничных точек.')
    args = parser.parse_args()
    folder = args.run/args.case
    assert json.loads((folder/'Probe.txt.ProcessClosure.json').read_bytes())['Passed']
    raw = (folder/'Input.bin').read_bytes()
    load = struct.unpack_from('<6dii5d', raw)
    refined = args.case if args.case in ('MyPlus', 'MyMinus') else None
    assert load[7:10] == (15, 8., 37.5 if refined else 150.) and load[10:] == (0., 0., 0.) and not (folder/'Limits.bin').exists()
    reference_case = MIRRORED.get(args.case, args.case)
    assert load[6] == {'PureQx225': 5, 'PureQy225': 6}.get(reference_case, 3)
    if args.case == 'PureQx225':
        assert struct.unpack('<d', raw[96:]) == (300.,)
    else:
        assert len(raw) == 96
    collection, digest = CASES[reference_case]
    reference = TestRefinedPayload(refined, 'MainCapacityHistory.bin', digest) if refined else TestPayload(collection, digest)
    header, offset, direction, old_trace, old_fields = TestReadReference(reference)
    if args.case in MIRRORED:
        direction = -direction
    assert np.array_equal(direction, load[:6]) and np.all(offset == 0.)
    fields = TestReadMatrix(folder/'History.bin', 60)
    trace = TestReadMatrix(folder/'LoadTrace.bin', 2)
    assert len(fields) == len(trace) > 0
    shared = 0
    comparable_count = 0 if args.case in MIRRORED else min(len(fields), len(old_fields))
    for i in range(comparable_count):
        if fields[i].tobytes() != old_fields[i].tobytes() or trace[i].tobytes() != old_trace[i].tobytes():
            break
        shared += 1
    audit = args.audit_out or args.run/('ArchivedAudit-'+args.case)
    audit.mkdir(parents=True, exist_ok=args.audit_out is None)
    records, compression = TestNative(audit, fields, trace, offset, direction, header, refined,
                                      operator_file=args.operators, boundary_points=64 if args.operators else None)
    result = struct.unpack('<33d', (folder/'Result.bin').read_bytes())
    valid_states = all(max(row['errors_MPa']) <= row['bound_MPa'] and
                       max(row['bar_use'], row['hoop_use']) <= 1. for row in records) and compression <= 1.
    peak = int(np.argmax(trace[:, 1]))
    proof = dict(case=args.case, reference_history=digest, vba_has_ultimate=bool(result[0]), vba_lambda=result[1],
                 seconds=result[5], reference_count=len(old_fields), states=len(fields),
                 exact_prefix=shared if comparable_count else None, reference_case=reference_case,
                 first_different_state=shared+1 if shared < comparable_count else None,
                 native_states_passed=bool(valid_states), boundary_points=64 if refined or args.operators else 342, concrete_use=compression,
                 terminal_hoop_use=records[-1]['hoop_use'], terminal_lambda=records[-1]['factor'],
                 peak_state=peak+1, highest_accepted_lambda=trace[peak, 1], records=records)
    if args.operators:
        proof['operator_sha256'] = hashlib.sha256(args.operators.read_bytes()).hexdigest()
    if shared < comparable_count:
        proof['first_difference'] = dict(reference_lambda=float(old_trace[shared, 1]),
                                        current_lambda=float(trace[shared, 1]),
                                        max_field_coordinate_difference=float(np.max(abs(old_fields[shared]-fields[shared]))))
    if result[0]:
        result_index = peak if result[2] else len(trace)-1
        evidence = records[result_index]
        assert abs(result[1]-evidence['factor']) <= 1.e-10
        assert all(abs(a-b)/s <= evidence['bound_MPa'] for a,b,s in zip(evidence['computed_resultants'], result[8:14],
                   [header[3], header[3]*header[4], header[3]*header[4], header[3]*header[4], header[3], header[3]], strict=True))
        shear = load[6] in (5, 6)
        terminal_use = records[-1]['hoop_use'] if shear else compression
        assert result[23] == (1 if shear else 2) and .99 <= terminal_use <= 1.
        assert bool(result[2]) == shear and .99 <= result[20] <= 1. and records[-1]['bar_use'] < .99
        assert abs(records[-1]['factor']-result[25]) <= 1.e-10
        assert np.allclose(result[26:32], result[1]*direction, rtol=1.e-12, atol=1.e-10)
        proof['native_termination'] = 'hoop' if shear else 'concrete'
    catalog = json.loads((ROOT/'tests/fixtures/ConcreteCapacityPaths.json').read_bytes())
    if args.case in MIRRORED:
        single = run_path(str(ROOT/'tools/diagnostics/Test-CoupledSingleLoads.py'))
        case = single['single_cases']()[0][args.case]
    else:
        case = catalog['cases'][args.case]
    source = args.run/'Proof.json'
    if not source.exists():
        source = args.run/'Results.json'
    record = json.loads(source.read_bytes())['cases'][args.case]
    if 'inputs' in record:
        assert record['inputs'] == case
        record = record['result']
    assert [record[key] for key in ('has_ultimate', 'lambda', 'peak', 'limit_kind', 'material_flag', 'seconds')] == list(result[:6])
    assert record['actual'] == list(result[14:20]) and record['material_use'] == result[20] and record['terminal_lambda'] == result[25]
    proof['baseline'] = case['baseline']
    if refined:
        source = ROOT/'docs/reports'/f'Coupled6DConcreteRefined{refined}_2026-12-01.json'
        endpoint = json.loads(source.read_bytes())['exact_endpoint']
        assert endpoint['accepted'] and any(t['accepted'] and t['lambda_value'] == case['baseline'] for t in endpoint['trials'])
    evaluate = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))['evaluate']
    proof['regression_failures'] = evaluate(record, case, catalog['relative_capacity_tolerance'])
    (audit/'Proof.json').write_text(json.dumps(proof, indent=2)+'\n', encoding='utf-8')
    print(json.dumps({k:v for k,v in proof.items() if k != 'records'}, indent=2), flush=True)
    if not valid_states or proof['regression_failures']:
        raise SystemExit(1)


if __name__ == '__main__':
    TestMain()
