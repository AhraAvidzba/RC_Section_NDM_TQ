"""Проверяет оба режима поиска предела из Config в сохранённых книгах Excel."""

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from hashlib import sha256
import json
from pathlib import Path
import re
import shutil
import subprocess


DRIVER = Path(__file__).with_name('Test-CoupledWorksheetPeak.ps1')
COMPONENTS = ('N', 'Mx', 'My', 'T', 'Qx', 'Qy')
HARD_MASKS = (28, 32, 42, 48, 52, 60, 62)
CONFIRMED = re.compile(r'Поиск подтверждён за ([\d.,]+) с от начала')
QUADRATURE = re.compile(r'Силовая квадратура: User; заданная цель (\d+); фактически силовых точек (\d+)')


def write_json(path, value):
    temporary = path.with_suffix('.tmp')
    temporary.write_text(json.dumps(value, ensure_ascii=False, indent=2, allow_nan=False) + '\n', 'utf-8')
    temporary.replace(path)


def run_case(engine, driver, source, digest, output, points, mode, mask, attempt):
    label = '+'.join(name for bit, name in enumerate(COMPONENTS) if mask & (1 << bit))
    folder = output / f'{mode}-{mask:02d}-{attempt}'
    budget = 240 if mode == 'full' else 120
    command = [engine, '-NoProfile', '-File', str(driver), '-Source', str(source), '-Folder', str(folder), '-Mask', str(mask),
               '-SearchSeconds', str(budget), '-ForcePointTarget', str(points), '-UseExactYieldRatio', '-MatrixCase']
    if mode == 'full':
        command.append('-Full')
    wrapper_log = output / (folder.name + '.log')
    with wrapper_log.open('xb') as log:
        process = subprocess.run(command, stdout=log, stderr=subprocess.STDOUT, check=False)
    result = dict(mask=mask, path=label, mode=mode, attempt=attempt, status='HarnessError', confirmed=False,
                  budget=budget, points_target=points, return_code=process.returncode, folder=folder.name)
    try:
        record = json.loads((folder / 'InputToResults.json').read_bytes())
        row = record['strength'][2]
        assert record['source'].lower() == digest and record['mask'] == mask and record['full'] == (mode == 'full')
        assert record['forcePointTarget'] == points and record['integrationMode'] == 'User'
        assert record['dropPercent'] == (None if mode == 'full' else 5) and record['searchSeconds'] == budget
        report = (folder / 'RC_Section_NDM_execution_report.txt').read_bytes()
        encoding = 'utf-16' if report.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig'
        text = report.decode(encoding)
        counts = {int(number) for target, number in QUADRATURE.findall(text) if int(target) == points}
        assert counts, 'Фактическое число силовых точек отсутствует в журнале.'
        confirmed = CONFIRMED.findall(text)
        seconds = float(confirmed[-1].replace(',', '.')) if confirmed else None
        result.update(status=row[51], reason=row[34], factor=row[37], direct_status=row[29], efforts=row[38:44],
                      actual_points=sorted(counts), seconds=seconds, worksheet_seconds=record['duration'])
        if row[51] in ('TimeOut', 'NumFail'):
            assert all(value is None for value in row[37:44]), 'Выведен неподтверждённый предел.'
        result['confirmed'] = (process.returncode == 0 and row[29] == 'OK' and row[51] == 'OK' and row[37] > 0
                               and counts == {points} and seconds is not None and seconds <= budget)
    except (AssertionError, KeyError, TypeError, ValueError, OSError) as exc:
        result['error'] = str(exc) or 'Расчёт и повторно открытая книга не прошли сверку настроек или результата.'
    write_json(output / (folder.name + '.json'), result)
    print(f'{mode}/{mask:02d} #{attempt}, {result["status"]}, {result.get("factor")}, {result.get("seconds")}', flush=True)
    return result


def run_matrix(args):
    source = args.workbook.resolve(strict=True)
    digest = sha256(source.read_bytes()).hexdigest()
    args.out.mkdir(parents=True, exist_ok=False)
    driver = args.out / DRIVER.name
    shutil.copyfile(DRIVER, driver)
    modes = ('full', 'peak') if args.mode == 'both' else (args.mode,)
    masks = args.masks or (*HARD_MASKS, *(mask for mask in range(1, 64) if mask not in HARD_MASKS))
    queue = [(mode, mask) for mask in masks for mode in modes]
    write_json(args.out / 'Inputs.json', dict(source=source.as_posix(), source_sha256=digest, points=args.points,
                                             modes=modes, masks=masks, workers=args.workers,
                                             driver_sha256=sha256(driver.read_bytes()).hexdigest()))
    engine = shutil.which('pwsh')
    if engine is None:
        raise RuntimeError('Для запуска контрольных книг требуется PowerShell 7.')
    latest = {}
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futures = {pool.submit(run_case, engine, driver, source, digest, args.out, args.points, mode, mask, 1): (mode, mask)
                   for mode, mask in queue}
        for future in as_completed(futures):
            key = futures[future]
            latest[key] = future.result()
            write_json(args.out / 'Latest.json', [latest[key] for key in queue if key in latest])
    if args.workers > 1:
        for mode, mask in queue:
            if latest[(mode, mask)]['status'] == 'TimeOut':
                latest[(mode, mask)] = run_case(engine, driver, source, digest, args.out, args.points, mode, mask, 2)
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
    args = parser.parse_args()
    if not 25 <= args.points <= 100000:
        parser.error('Целевое число силовых точек должно быть от 25 до 100000.')
    if args.masks and (len(args.masks) != len(set(args.masks)) or not set(args.masks) <= set(range(1, 64))):
        parser.error('Маски должны быть различными числами от 1 до 63.')
    return run_matrix(args)


if __name__ == '__main__':
    raise SystemExit(main())
