"""Проверка путей прямоугольника через реальные ячейки таблицы и связанный ASD-решатель Excel."""
import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import csv
import hashlib
import json
from pathlib import Path
import re
from runpy import run_path
import struct
from time import monotonic
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[2]
REGRESSION = run_path(str(ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'))
COMPONENTS = ('N', 'Mx', 'My', 'T', 'Qx', 'Qy')
MASK_MODULE = ROOT/'tests/modTestComponentLoadPaths.bas'
ALL_MASKS = tuple(range(1, 64))


def save(path, data):
    temporary = path.with_suffix('.tmp')
    temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2, allow_nan=False)+'\n', encoding='utf-8')
    temporary.replace(path)


def discard_completed_fixture(work, book, case_folder):
    """Освобождает копию завершённого прогона после сверки источника, владельца и пути."""
    report = case_folder/'Probe.txt'
    closure = json.loads(report.with_suffix('.txt.ProcessClosure.json').read_bytes())
    owner = json.loads(report.with_suffix('.txt.Ownership.json').read_bytes())
    identity = closure['Closure']['Identity']
    if not (closure['Passed'] and closure['ChildHasExited'] and closure['ChildExitCode'] == 0
            and closure['Closure']['FinalState']['State'] == 'Absent' and identity['Valid']
            and owner['VerifiedNewOwner'] and owner['BeforeWorkbookOpen'] and owner['ProcessName'] == 'EXCEL'
            and owner['PID'] == identity['PID'] and owner['StartTicksUTC'] == str(identity['Ticks'])):
        raise ValueError('Не подтверждено завершение процесса временной книги.')
    source_sha = REGRESSION['digest'](book)
    if owner['SourceSHA256'].lower() != source_sha:
        raise ValueError('Источник завершённой проверки не совпадает с диагностической книгой.')
    fixtures = [Path(line.removeprefix('FIXTURE: ')) for line in report.read_text(encoding='utf-8-sig').splitlines()
                if line.startswith('FIXTURE: ')]
    if len(fixtures) != 1:
        raise ValueError('Путь временной книги не определён однозначно.')
    fixture = fixtures[0]
    temp = work.resolve(strict=True)/'Temp'
    if (fixture.parent.parent != temp or fixture.name != 'RC_Section_NDM.xlsm'
            or not re.fullmatch(r'RC_NDM_ModeSuite_[0-9a-f]{32}', fixture.parent.name)
            or not fixture.is_file() or fixture.resolve(strict=True) != fixture
            or fixture == book.resolve(strict=True)):
        raise ValueError('В протоколе указан путь за пределами каталога копий этой серии.')
    info = dict(path=str(fixture), sha256=REGRESSION['digest'](fixture), bytes=fixture.stat().st_size,
                source_sha256=source_sha)
    fixture.unlink()
    return info


def run_mask(work, book, template, mask, mode, discard_fixture=False):
    name = '+'.join(label for i, label in enumerate(COMPONENTS) if mask & (1 << i))
    case = dict(template, path=64+mask, component_mask=mask, baseline=None,
                lambda_percent=2., reference_steel_MPa=[350.,400.,200000.])
    case.pop('peak', None)
    case.pop('material', None)
    case.pop('baseline_evidence', None)
    if mode == 'peak':
        case.update(drop_percent=5., stop='either')
    key = f'{mode}-{mask:02d}'
    row = dict(mask=mask, path=name, inputs=case, mode=mode)
    started = monotonic()
    try:
        result = REGRESSION['run_case'](work, book, key, case, .02)
        row.update(result)
        if not result['has_ultimate'] and (work/key/'ConfirmedLower.bin').is_file():
            row['confirmed_lower_lambda'], = struct.unpack('<d', (work/key/'ConfirmedLower.bin').read_bytes())
        # Один и тот же физический пример для каждого набора, включая девять именованных путей.
        # Значение из прежнего опыта допустимо сравнивать только при тех же материалах и критерии.
        row['numeric_reference_available'] = False
    except (OSError, RuntimeError, ValueError, struct.error) as error:
        row.update(status='HarnessError', failures=[str(error)])
    row['wall_seconds'] = monotonic()-started
    save(work/(key+'.json'), row)
    if discard_fixture and not row['failures']:
        try:
            row['discarded_fixture'] = discard_completed_fixture(work, book, work/key)
        except (OSError, KeyError, ValueError) as error:
            row['fixture_cleanup_note'] = str(error)
        save(work/(key+'.json'), row)
    return row


def summary(work, mode, rows, requested):
    ordered = sorted(rows.values(), key=lambda row: row['mask'])
    fields = ('mask','path','status','passed','lambda','confirmed_lower_lambda','terminal_lambda',
              'material_use','hoop_use','comment','seconds','wall_seconds','prior_lambda','lambda_change_percent',
              'solver_time_ratio','wall_time_ratio','stop_changed','regression_error','failures')
    output = work/(mode+'-results.csv')
    temporary = output.with_suffix('.tmp')
    with temporary.open('w', encoding='utf-8-sig', newline='') as stream:
        writer = csv.DictWriter(stream, fieldnames=fields, extrasaction='ignore')
        writer.writeheader()
        for row in ordered:
            writer.writerow(dict(row, passed=not row['failures'], failures=' | '.join(row['failures'])))
    temporary.replace(output)
    passed = sum(not row['failures'] for row in ordered)
    print(f'{mode}: завершено {len(ordered)}/{requested}, подтверждено {passed}', flush=True)


def scheduled_masks(priority_csv):
    """Меняет только порядок пуска. Входы и параметры поиска для каждой строки задаются общей матрицей."""
    if priority_csv is None:
        return list(ALL_MASKS)
    with priority_csv.open(encoding='utf-8-sig', newline='') as stream:
        reader = csv.DictReader(stream)
        columns = set(reader.fieldnames or ())
        if not {'mask', 'seconds'} <= columns or not columns.intersection(('passed', 'status')):
            raise ValueError('Для задания очереди нужны столбцы mask, seconds и passed или status.')
        prior = list(reader)
    masks = [int(row['mask']) for row in prior]
    if sorted(masks) != list(ALL_MASKS):
        raise ValueError('Для задания очереди нужны все 63 различные маски предыдущего прогона.')
    def priority(row):
        mask = int(row['mask'])
        if 'passed' in columns:
            if row['passed'] not in ('True', 'False'):
                raise ValueError(f'Некорректный признак passed для маски {mask}.')
            unconfirmed = row['passed'] == 'False'
        else:
            unconfirmed = row['status'] != 'OK'
        difficult = unconfirmed or mask in (16,32)
        return not difficult, -float(row['seconds'] or 0.), mask
    return [int(row['mask']) for row in sorted(prior, key=priority)]


def read_reference(source, mode, work, masks=ALL_MASKS):
    """Читает ранее проверенные расчёты того же режима и контролирует совпадение исходного тестового сечения."""
    names = [f'{mode}-{mask:02d}.json' for mask in masks]
    fixture_name = 'tests/modTestConcreteCapacityPaths.bas'
    if source.is_dir():
        fixture = (source/fixture_name).read_bytes()
        data = [(source/name).read_bytes() for name in names]
    else:
        with ZipFile(source) as archive:
            manifest = json.loads(archive.read('Manifest.json'))
            fixture_entry = 'Instrumentation/matrix/'+fixture_name
            payload = {name:archive.read(name) for name in [fixture_entry,*names]}
            for name, blob in payload.items():
                if hashlib.sha256(blob).hexdigest() != manifest[name]:
                    raise ValueError(f'В архиве сравнения повреждён {name}.')
            fixture = payload[fixture_entry]
            data = [payload[name] for name in names]
    if fixture.splitlines() != (work/fixture_name).read_bytes().splitlines():
        raise ValueError('Изменён тестовый модуль, который задаёт геометрию, арматуру и материалы контрольного сечения.')
    rows = {mask:json.loads(blob) for mask,blob in zip(masks, data, strict=True)}
    if any(row['mask'] != mask or row['mode'] != mode for mask,row in rows.items()):
        raise ValueError('В контрольных записях перепутаны номера путей или режимы остановки.')
    return rows, hashlib.sha256(b''.join(data)).hexdigest()


def compare_record(row, previous, tolerance):
    """Сравнивает λ с наблюдением Excel на том же примере; изменения времени сохраняет отдельно."""
    if row['inputs'] != previous['inputs']:
        raise ValueError(f"Изменены нагрузки, хомут, квадратура или критерии маски {row['mask']}.")
    for key in ('seconds','wall_seconds'):
        if row.get(key) is not None and previous.get(key,0.) > 0.:
            row['solver_time_ratio' if key == 'seconds' else 'wall_time_ratio'] = row[key]/previous[key]
    row['regression_error'] = ''
    if previous['failures']:
        return
    row['prior_lambda'] = previous['lambda']
    if row['failures']:
        row['regression_error'] = 'Ранее подтверждённый предел в текущем расчёте не подтверждён.'
        return
    change = row['lambda']/previous['lambda']-1.
    row['lambda_change_percent'] = 100.*change
    def stop_kind(record):
        if record['comment'].startswith('Первый пик: спад'):
            return 'drop'
        if record['terminal_kind'] == 2:
            return 'concrete'
        if record['hoop_use'] >= .99:
            return 'hoop'
        return 'steel_compression' if record['signed_bar_strain'] < 0 else 'steel_tension'
    row['stop_changed'] = stop_kind(row) != stop_kind(previous)
    if abs(change) > tolerance:
        row['regression_error'] = f'Отклонение от прежней λ превышает {100*tolerance:g} %.'


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook', type=Path, required=True)
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--mode', choices=('peak','full'), default='peak')
    parser.add_argument('--workers', type=int, default=2)
    selection = parser.add_mutually_exclusive_group()
    selection.add_argument('--priority-csv', type=Path, help='Запустить неподтверждённые в указанном CSV пути и отдельные Qx/Qy вначале.')
    selection.add_argument('--masks', type=int, nargs='+', metavar='1..63',
                           help='Выполнить поиск предела только для явно выбранных масок, в указанном порядке.')
    parser.add_argument('--compare', type=Path, help='Сравнить λ и время с проверенной матрицей того же режима в папке или архиве.')
    parser.add_argument('--prepared', action='store_true', help='Использовать уже инструментированную книгу из указанного каталога испытаний.')
    parser.add_argument('--resume', action='store_true', help='Продолжать с отсутствующих записей при точном совпадении контрольных сумм.')
    parser.add_argument('--discard-passing-fixtures', action='store_true',
                        help='Удалять временную копию после успешного расчёта и записи протоколов.')
    args = parser.parse_args()
    if args.workers < 1:
        parser.error('Число параллельных экземпляров должно быть положительным.')
    if args.masks and (len(args.masks) != len(set(args.masks)) or not set(args.masks) <= set(ALL_MASKS)):
        parser.error('Маски должны быть различными числами от 1 до 63.')
    work = args.out.resolve()
    source = args.workbook.resolve(strict=True)
    order = args.masks if args.masks is not None else scheduled_masks(args.priority_csv)
    if args.prepared:
        if source != work/'docs/regression/Test.xlsm':
            parser.error('Готовая диагностическая книга должна быть docs/regression/Test.xlsm в --out.')
        book = source
    else:
        work.mkdir(parents=True, exist_ok=args.resume)
        book = work/'docs/regression/Test.xlsm' if args.resume else REGRESSION['prepare'](work, source, extra_components=(MASK_MODULE,))
    config = dict(workbook_sha256=REGRESSION['digest'](source), test_book_sha256=REGRESSION['digest'](book),
                  fixture_sha256=REGRESSION['digest'](REGRESSION['CATALOG']),
                  runner_sha256=REGRESSION['digest'](Path(__file__)),
                  regression_sha256=REGRESSION['digest'](ROOT/'tools/diagnostics/Run-CoupledCapacityRegression.py'),
                  mask_module_sha256=REGRESSION['digest'](MASK_MODULE), mode=args.mode,
                  components=COMPONENTS, workers=args.workers)
    if args.discard_passing_fixtures:
        config['discard_passing_fixtures'] = True
    if args.priority_csv is not None:
        config.update(priority_source_sha256=REGRESSION['digest'](args.priority_csv), order=order)
    if args.masks is not None:
        config['masks'] = order
    if args.compare is not None:
        reference_masks = ALL_MASKS if args.masks is None else order
        reference, config['comparison_rows_sha256'] = read_reference(args.compare, args.mode, work, reference_masks)
    session = work/(args.mode+'-settings.json')
    if args.resume:
        previous = json.loads(session.read_bytes())
        if not any(work.glob(args.mode+'-[0-9][0-9]')) and previous.get('runner_sha256') != config['runner_sha256']:
            previous['runner_sha256'] = config['runner_sha256']
        if previous != json.loads(json.dumps(config)):
            raise RuntimeError('Книга, режим или проверяющий код изменены. Требуется отдельная контрольная серия.')
        save(session, config)
    elif session.exists():
        raise FileExistsError(session)
    else:
        save(session, config)
    # Полное перечисление проверяется до долгого испытания. Режим теста нельзя менять в ходе исполнения серии.
    report = work/(args.mode+'-trajectories.txt')
    if not args.resume:
        REGRESSION['run_ps'](work/'tools/build_workbook/Run-Audit03Watchdog.ps1', [
            '-SourceWorkbook',book,'-ReportPath',report.name,'-Macro','modTestComponentLoadPaths.TestAllComponentLoadPaths',
            '-TimeoutSeconds','90'],work,work/(args.mode+'-trajectories.log'))
    if not json.loads(report.with_suffix('.txt.ProcessClosure.json').read_bytes())['Passed']:
        raise RuntimeError('Остался незакрытый экземпляр предварительной проверки таблицы.')
    if 'TOTAL_COMPONENT_PATHS: passed=3031; failed=0' not in report.read_text(encoding='utf-8-sig'):
        raise RuntimeError('Не пройдена проверка 63 наборов, четырех значений λ, нулей и пустых ячеек.')
    catalog = json.loads(REGRESSION['CATALOG'].read_bytes())
    template = catalog['cases']['PathAll6']
    rows = {mask:json.loads((work/f'{args.mode}-{mask:02d}.json').read_bytes()) for mask in order
            if args.resume and (work/f'{args.mode}-{mask:02d}.json').is_file()}
    if args.resume:
        for mask in order:
            case_folder = work/f'{args.mode}-{mask:02d}'
            if mask not in rows and case_folder.exists():
                raise RuntimeError(f'В {case_folder} уже начат расчёт без окончательной записи. Проверьте протокол закрытия Excel перед повтором.')
    if args.compare is not None:
        for mask,row in rows.items():
            compare_record(row, reference[mask], catalog['relative_capacity_tolerance'])
            save(work/f'{args.mode}-{mask:02d}.json', row)
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futures = {pool.submit(run_mask, work, book, template, mask, args.mode, args.discard_passing_fixtures): mask
                   for mask in order if mask not in rows}
        for future in as_completed(futures):
            mask = futures[future]
            row = future.result()
            if args.compare is not None:
                compare_record(row, reference[mask], catalog['relative_capacity_tolerance'])
                save(work/f'{args.mode}-{mask:02d}.json', row)
            rows[mask] = row
            print(f"{row['path']}: {row['status']}, {row.get('lambda')}, {row.get('seconds')} с, {row['failures']}", flush=True)
            summary(work, args.mode, rows, len(order))
    if REGRESSION['digest'](book) != config['test_book_sha256']:
        raise RuntimeError('Диагностическая книга изменилась в ходе проверки.')
    if set(rows) != set(order):
        raise RuntimeError('Отсутствуют результаты выбранных путей.')
    return int(any(row['failures'] or row.get('regression_error') for row in rows.values()))


if __name__ == '__main__':
    raise SystemExit(main())
