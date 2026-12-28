"""Проверяет оба режима поиска предела из Config в сохранённых книгах Excel."""

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import shutil
import subprocess


DRIVER = Path(__file__).with_name('Test-CoupledWorksheetPeak.ps1')
COMPONENTS = ('N', 'Mx', 'My', 'T', 'Qx', 'Qy')
GEOMETRIES = ('Rectangle', 'CompositeRectangles', 'Circle', 'Annulus', 'PointedSection', 'HollowRectangle')
HARD_MASKS = (28, 32, 42, 48, 52, 60, 62)
STANDARD_LIMITS = dict(compressionLimit=.0035, planarCompressionLimit=.0035, steelLimits=[.025]*4)
CONFIRMED = re.compile(r'Поиск подтверждён за ([\d.,]+) с от начала')
CALCULATION = re.compile(r'Расчётное время связанного сочетания: ([\d.,]+) с из ([\d.,]+) с')
QUADRATURE = re.compile(r'Силовая квадратура: User; заданная цель (\d+); фактически силовых точек (\d+)')


def write_json(path, value):
    temporary = path.with_suffix('.tmp')
    temporary.write_text(json.dumps(value, ensure_ascii=False, indent=2, allow_nan=False) + '\n', 'utf-8')
    temporary.replace(path)


def check_limits(saved, expected):
    """Сверяет оба знака двух классов стали и два независимых предела бетона."""
    for key, value in expected.items():
        assert saved[key] == value, f'{key}: ожидалось {value}, получено {saved[key]}'


def run_case(engine, driver, source, digest, output, points, mode, mask, attempt,
             geometry='Rectangle', max_lambda=100):
    """Запускает отдельную копию Excel и проверяет результат после повторного открытия книги."""
    label = '+'.join(name for bit, name in enumerate(COMPONENTS) if mask & (1 << bit))
    folder = output / f'{mode}-{mask:02d}-{attempt}'
    budget = 240 if mode == 'full' else 120
    command = [engine, '-NoProfile', '-File', str(driver), '-Source', str(source), '-Folder', str(folder), '-Mask', str(mask),
               '-SearchSeconds', str(budget), '-ForcePointTarget', str(points), '-UseExactYieldRatio', '-MatrixCase',
               '-GeometryFixture', geometry, '-MaxLambda', str(max_lambda),
               '-CompressionLimit', str(STANDARD_LIMITS['compressionLimit'])]
    if mode == 'full':
        command.append('-Full')
    wrapper_log = output / (folder.name + '.log')
    with wrapper_log.open('xb') as log:
        process = subprocess.run(command, stdout=log, stderr=subprocess.STDOUT, check=False,
                                 env=dict(os.environ, TEMP=str(output), TMP=str(output)),
                                 creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    result = dict(mask=mask, path=label, mode=mode, attempt=attempt, status='HarnessError', confirmed=False,
                  budget=budget, points_target=points, return_code=process.returncode, folder=folder.name,
                  geometry=geometry, max_lambda=max_lambda)
    try:
        record = json.loads((folder / 'InputToResults.json').read_bytes())
        check_limits(record, STANDARD_LIMITS)
        row = record['strength'][2]
        assert record['source'].lower() == digest and record['mask'] == mask and record['full'] == (mode == 'full')
        assert record['forcePointTarget'] == points and record['integrationMode'] == 'User'
        assert record['maxLambda'] == max_lambda
        assert record.get('geometryFixture','Rectangle') == geometry
        assert record['dropPercent'] == (None if mode == 'full' else 5) and record['searchSeconds'] == budget
        report = (folder / 'RC_Section_NDM_execution_report.txt').read_bytes()
        encoding = 'utf-16' if report.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig'
        text = report.decode(encoding)
        plans = {(int(target), int(number)) for target, number in QUADRATURE.findall(text)}
        assert len(plans) == 1, 'Нужно одно число силовых точек в НДС и при поиске предела.'
        target, actual = plans.pop()
        assert target == points
        if geometry == 'Rectangle':
            assert actual == points
        else:
            assert .8 * points <= actual <= 1.2 * points
            assert record['actualForcePointCount'] == actual and record['directStatus'] == row[29]
        confirmed = CONFIRMED.findall(text)
        seconds = float(confirmed[-1].replace(',', '.')) if confirmed else None
        calculation = CALCULATION.findall(text)
        assert len(calculation) == 1, 'Нужен общий замер связанного сочетания с восстановлением полей.'
        calculation_seconds, reported_budget = (float(value.replace(',', '.')) for value in calculation[0])
        assert reported_budget == budget and calculation_seconds > 0., 'Отчёт использовал другой расчётный срок.'
        result.update(status=row[51], reason=row[34], factor=row[37], direct_status=row[29], efforts=row[38:44],
                      actual_points=[actual], seconds=seconds, calculation_seconds=calculation_seconds,
                      worksheet_seconds=record['duration'])
        if row[51] in ('TimeOut', 'NumFail'):
            assert all(value in (None,'') for value in [*row[37:44],row[50]]), 'Выведен неподтверждённый предел или запас.'
        result['physical_confirmation'] = (process.returncode == 0 and row[29] == 'OK' and row[51] == 'OK' and row[37] > 0
                                           and seconds is not None and 0 < seconds <= calculation_seconds)
        result['confirmed'] = result['physical_confirmation'] and calculation_seconds <= budget
        if row[51] == 'OK' and not result['physical_confirmation']:
            raise ValueError('Штатный результат Excel не прошёл контроль прямого расчёта, повторного чтения или времени события.')
    except (AssertionError, IndexError, KeyError, TypeError, ValueError, OSError) as exc:
        result.update(status='HarnessError', confirmed=False)
        result['error'] = str(exc) or 'Расчёт и повторно открытая книга не прошли сверку настроек или результата.'
        if process.returncode != 0 and b'0x80010100' in wrapper_log.read_bytes().lower():
            result['transient_excel_rpc'] = True
    write_json(output / (folder.name + '.json'), result)
    status_text = result['status']
    if result.get('physical_confirmation') and not result['confirmed']:
        status_text += ' (превышен расчётный срок)'
    print(f'{mode}/{mask:02d} #{attempt}, {status_text}, {result.get("factor")}, {result.get("seconds")}', flush=True)
    return result


def run_matrix(args):
    """Сохраняет результаты двух режимов и выполняет один последовательный повтор после таймаута или сбоя связи с Excel."""
    source = args.workbook.resolve(strict=True)
    digest = sha256(source.read_bytes()).hexdigest()
    args.out = args.out.resolve()
    args.out.mkdir(parents=True, exist_ok=False)
    driver = args.out / DRIVER.name
    shutil.copyfile(DRIVER, driver)
    geometry_reader = args.out / 'GeometryTables.ps1'
    shutil.copyfile(DRIVER.parent.parent / 'build_workbook' / geometry_reader.name, geometry_reader)
    modes = ('full', 'peak') if args.mode == 'both' else (args.mode,)
    masks = args.masks or (*HARD_MASKS, *(mask for mask in range(1, 64) if mask not in HARD_MASKS))
    queue = [(mode, mask) for mask in masks for mode in modes]
    geometry = getattr(args, 'geometry', 'Rectangle')
    max_lambda = getattr(args, 'max_lambda', None) or (100 if geometry == 'Rectangle' else 1024)
    write_json(args.out / 'Inputs.json', dict(source=source.as_posix(), source_sha256=digest, points=args.points,
                                             geometry=geometry, max_lambda=max_lambda, limits=STANDARD_LIMITS,
                                             modes=modes, masks=masks, workers=args.workers,
                                             driver_sha256=sha256(driver.read_bytes()).hexdigest(),
                                             geometry_reader_sha256=sha256(geometry_reader.read_bytes()).hexdigest()))
    engine = shutil.which('pwsh')
    if engine is None:
        raise RuntimeError('Для запуска контрольных книг требуется PowerShell 7.')
    latest = {}
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futures = {pool.submit(run_case, engine, driver, source, digest, args.out, args.points, mode, mask, 1,
                               geometry, max_lambda): (mode, mask)
                   for mode, mask in queue}
        for future in as_completed(futures):
            key = futures[future]
            latest[key] = future.result()
            write_json(args.out / 'Latest.json', [latest[key] for key in queue if key in latest])
    for mode, mask in queue:
        first = latest[(mode, mask)]
        over_budget = first.get('physical_confirmation') and not first['confirmed']
        if ((first['status'] == 'TimeOut' or over_budget) and args.workers > 1) or first.get('transient_excel_rpc'):
            latest[(mode, mask)] = run_case(engine, driver, source, digest, args.out, args.points, mode, mask, 2,
                                           geometry, max_lambda)
            write_json(args.out / 'Latest.json', [latest[key] for key in queue])
    assert sha256(source.read_bytes()).hexdigest() == digest, 'Исходная книга изменилась во время серии.'
    return int(any(not row['confirmed'] for row in latest.values()))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook', type=Path, required=True)
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--points', type=int, required=True, metavar='25..100000')
    parser.add_argument('--mode', choices=('full', 'peak', 'both'), default='both')
    parser.add_argument('--workers', type=int, default=2, choices=(1, 2))
    parser.add_argument('--masks', nargs='+', type=int)
    parser.add_argument('--geometry', choices=GEOMETRIES, default='Rectangle')
    parser.add_argument('--max-lambda', type=int, help='Техническая граница поиска, общая для всей серии.')
    args = parser.parse_args()
    if not 25 <= args.points <= 100000:
        parser.error('Целевое число силовых точек должно быть от 25 до 100000.')
    if args.max_lambda is not None and not 2 <= args.max_lambda <= 100000:
        parser.error('Техническая граница поиска должна быть от 2 до 100000.')
    if args.masks and (len(args.masks) != len(set(args.masks)) or not set(args.masks) <= set(range(1, 64))):
        parser.error('Маски должны быть различными числами от 1 до 63.')
    return run_matrix(args)


if __name__ == '__main__':
    raise SystemExit(main())
