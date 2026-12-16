"""ДЛЯ ТЕСТОВ. Сравнение User25/50/225 только после успешных 63 × 2 расчётов User100 в Excel."""

import argparse
from hashlib import sha256
import json
import math
from pathlib import Path
from runpy import run_path
from statistics import median


MATRIX = Path(__file__).with_name('Run-CoupledWorksheetForcePointMatrix.py')
API = run_path(str(MATRIX))
MODES = ('full', 'peak')
LOADS = (-100., -8., 3., 1., 12., -9.)
WRITE = API['write_json']


def file_hash(path):
    return sha256(path.read_bytes()).hexdigest()


def require(condition, message):
    if not condition:
        raise ValueError(message)


def read(path):
    return json.loads(path.read_bytes())


def check_case(series, row, digest, points):
    """Сверяет протокол и фактическую строку Results после открытия сохранённой книги."""
    mode, mask = row['mode'], row['mask']
    budget = 240 if mode == 'full' else 120
    key = f"{mode}-{mask:02d}-{row['attempt']}"
    folder = series / key
    require(row['folder'] == key and read(series / (key + '.json')) == row, key + ' — некорректная попытка')
    require(row['confirmed'] is True and row['points_target'] == points and row['actual_points'] == [points]
            and row['status'] == row['direct_status'] == 'OK' and row['return_code'] == 0
            and 0 < row['seconds'] <= row['budget'] == budget, key + ' — требуется подтверждённый результат')
    record = read(folder / 'InputToResults.json')
    values = record['strength'][2]
    require(record['source'].lower() == digest and record['mask'] == mask and record['full'] == (mode == 'full')
            and record['integrationMode'] == 'User' and record['forcePointTarget'] == points
            and record['searchSeconds'] == budget and record['dropPercent'] == (None if mode == 'full' else 5)
            and record['compressionLimit'] == .001 and record['hoopSpacing'] == 37.5
            and (folder / 'Route.xlsm').is_file(), key + ' — не совпали условия опыта')
    factor = row['factor']
    require(values[29] == values[51] == 'OK' and values[37] == factor > 0 and math.isfinite(factor)
            and values[38:44] == row['efforts'], key + ' — отличается строка Results')
    for bit, load in enumerate(LOADS):
        target = load * (factor if (mask >> bit) & 1 else 1.)
        require(math.isclose(values[38 + bit], target, rel_tol=1.e-12, abs_tol=1.e-9), key + ' — нарушена маска')
    report = (folder / 'RC_Section_NDM_execution_report.txt').read_bytes()
    text = report.decode('utf-16' if report.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig')
    require(set(API['QUADRATURE'].findall(text)) == {(str(points), str(points))}, key + ' — другая квадратура')
    times = API['CONFIRMED'].findall(text)
    require(times and float(times[-1].replace(',', '.')) == row['seconds'], key + ' — другое время решателя')


def baseline(series):
    """Пропуск сравнения при неполном наборе, дубликатах или несопоставимых исходных данных."""
    inputs = read(series / 'Inputs.json')
    expected = {(mode, mask) for mask in range(1, 64) for mode in MODES}
    require(sorted(inputs['masks']) == list(range(1, 64)) and tuple(inputs['modes']) == MODES
            and inputs['points'] == 100 and inputs['workers'] == 2, 'Требуется полная парная серия User100')
    require(file_hash(Path(inputs['source'])) == inputs['source_sha256'], 'Изменилась исходная книга User100')
    driver = API['DRIVER']
    require(file_hash(driver) == inputs['driver_sha256'] == file_hash(series / driver.name), 'Изменился сценарий Excel')
    rows = read(series / 'Latest.json')
    index = {(row['mode'], row['mask']): row for row in rows}
    require(len(rows) == len(expected) and set(index) == expected, f'User100 завершено {len(index)} из 126')
    for row in rows:
        check_case(series, row, inputs['source_sha256'], 100)
    return inputs, index


def compare(reference, rows):
    """Сравнивает λ и время только при одинаковом пути и режиме. Повтор одного запуска отмечается отдельно."""
    results = []
    summary = {}
    for row in rows:
        source = reference[row['mode'], row['mask']]
        item = {name: row.get(name) for name in ('mask', 'path', 'mode', 'attempt', 'confirmed', 'status', 'reason',
                                                'actual_points', 'seconds', 'factor', 'error')}
        item.update(seconds100=source['seconds'], factor100=source['factor'], attempt100=source['attempt'])
        if row['confirmed']:
            item['change_percent'] = 100. * (row['factor'] / source['factor'] - 1.)
            item['paired_first_pass'] = source['attempt'] == row['attempt'] == 1
            item['speedup'] = source['seconds'] / row['seconds'] if row['seconds'] > 0 else None
        results.append(item)
    for mode in MODES:
        tested = [item for item in results if item['mode'] == mode]
        ok = [item for item in tested if item['confirmed']]
        pairs = [item for item in ok if item['paired_first_pass'] and item['speedup'] is not None]
        summary[mode] = dict(tested=len(tested), confirmed=len(ok), paired_first_pass=len(pairs),
                             faster=sum(item['speedup'] > 1 for item in pairs),
                             median_speedup=median(item['speedup'] for item in pairs) if pairs else None,
                             max_abs_change_percent=max((abs(item['change_percent']) for item in ok), default=None),
                             unconfirmed=[(item['path'], item['status']) for item in tested if not item['confirmed']])
    return dict(summary=summary, rows=results)


def execute(args):
    """Проверяет неизменность обычной квадратуры в экспериментальной сборке до серии 5 × 10."""
    inputs, reference = baseline(args.baseline)
    original, experiment = Path(inputs['source']), args.experiment.resolve(strict=True)
    require(file_hash(experiment) == args.sha256.lower(), 'Изменилась экспериментальная книга')
    require(original.resolve() != experiment, 'Для 50 фактических точек нужна отдельная сборка')
    args.out.mkdir(parents=True, exist_ok=False)
    WRITE(args.out / 'Baseline.json', dict(inputs=inputs, results=list(reference.values()), experiment_sha256=args.sha256,
                                          matrix_sha256=file_hash(MATRIX), comparison_sha256=file_hash(Path(__file__))))

    def run(folder, book, target, masks):
        require(file_hash(book) == (args.sha256.lower() if book == experiment else inputs['source_sha256']),
                'Изменилась книга перед запуском')
        require(file_hash(API['DRIVER']) == inputs['driver_sha256'], 'Изменился сценарий Excel')
        opts = argparse.Namespace(workbook=book, out=args.out / folder, points=target, masks=masks, workers=2, mode='both')
        API['run_matrix'](opts)  # Неудача отдельного пути должна остаться в отчёте, остальные сетки проверяются дальше.
        rows = read(opts.out / 'Latest.json')
        require(len(rows) == 2 * len(masks) and {(r['mode'], r['mask']) for r in rows} ==
                {(mode, mask) for mask in masks for mode in MODES}, 'Неполная серия ' + folder)
        for row in rows:
            if row['confirmed']:
                check_case(opts.out, row, read(opts.out / 'Inputs.json')['source_sha256'], target)
        report = compare(reference, rows)
        WRITE(args.out / (folder + '.json'), report)
        print(folder, report['summary'], flush=True)
        return rows

    control = run('Control100', experiment, 100, [22])
    equivalent = all(row['confirmed'] and math.isclose(row['factor'], reference[row['mode'], 22]['factor'],
                                                      rel_tol=1.e-10) for row in control)
    if not equivalent:
        WRITE(args.out / 'Skipped50.json', dict(reason='Контрольный путь на 100 точках не воспроизведён'))
    for points in (25, 50, 225):
        if points == 50 and not equivalent:
            continue
        run(f'User{points}', experiment if points == 50 else original, points, inputs['masks'])
    return 0 if equivalent else 1


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--baseline', type=Path, required=True)
    parser.add_argument('--experiment', type=Path, required=True)
    parser.add_argument('--sha256', required=True)
    parser.add_argument('--out', type=Path, required=True)
    return execute(parser.parse_args())


if __name__ == '__main__':
    raise SystemExit(main())
