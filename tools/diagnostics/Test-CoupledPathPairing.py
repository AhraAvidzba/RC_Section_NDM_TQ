"""ДЛЯ ТЕСТОВ. Сверяет принятые точки двух режимов ASD на каждом пути одной серии."""

import argparse
from collections import Counter
from itertools import takewhile
from pathlib import Path
from runpy import run_path
from xml.etree import ElementTree as ET
from zipfile import ZipFile


QA = run_path(str(Path(__file__).with_name('Test-CoupledStandardCampaign.py')))


def chart_points(book):
    """Читает обе координаты графика и отличает отдельный повтор от общей траектории."""
    curves = {}
    with ZipFile(book) as package:
        for file in package.namelist():
            if not file.startswith('xl/charts/chart') or not file.endswith('.xml'):
                continue
            for series in ET.fromstring(package.read(file)).findall('.//{*}scatterChart/{*}ser'):
                label = series.findtext('./{*}tx//{*}v')
                if label not in ('Нагружение', 'Поиск предела'):
                    continue
                assert label not in curves, book
                read = QA['CHECK']['test_read_series_values']
                curve = list(zip(read(series, 'xVal'), read(series, 'yVal'), strict=True))
                assert all(a[0] <= b[0] for a, b in zip(curve, curve[1:])), book
                curves[label] = curve
    (label, points), = curves.items()
    if label == 'Нагружение':
        assert any(y == 1 for _, y in points), book
    return label, points


def compare_pair(full, fast):
    """Не считает совпадение графиков доказательством идентичности внутренних полей."""
    (full_label, a), (fast_label, b) = full, fast
    n = sum(1 for _ in takewhile(lambda pair: pair[0] == pair[1], zip(a, b)))
    if full_label != 'Нагружение' or fast_label != 'Нагружение':
        kind = 'separate'
    elif n < min(len(a), len(b)):
        kind = 'diverged'
    elif len(a) == len(b):
        kind = 'identical'
    else:
        kind = 'fast_prefix' if len(a) > len(b) else 'full_prefix'
    return dict(relation=kind, common=n, full_count=len(a), fast_count=len(b),
                full_observed=max(y for _, y in a), fast_observed=max(y for _, y in b))


def restart_kind(folder):
    """Отмечает перезапуск, даже если на листе показана одна итоговая линия."""
    report = (folder/'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    if 'Независимый уточняющий повтор ASD с нулевой историей:' in report:
        return 'refined'
    if 'Независимый повтор ASD с нулевой историей:' in report:
        return 'physical'
    if 'Повтор ASD с нулевой историей' in report:
        return 'original'
    return None


def review(root, audit):
    """Связывает оба графика с проверенным исходом каждой маски, включая остановки по времени."""
    result = {}
    for shape in QA['SHAPES']:
        directory = root / shape
        expected = audit.get('equivalent_path_driver_sha256', {}).get(shape, audit['driver_sha256'])
        inputs = QA['plan'](directory, expected)
        assert inputs['source_sha256'] == audit['matrix_sha256'] and inputs['geometry'] == shape
        rows = QA['READ'](directory/'Latest.json')
        records = {(r['mode'], r['mask']): r for r in rows}
        assert len(rows) == len(records) == 126
        pairs = []
        for mask in range(1, 64):
            charts, statuses, restarts = [], [], {}
            for mode in ('full', 'peak'):
                record = records[mode, mask]
                checked = QA['path_case'](directory, record, inputs, shape, mode, mask)
                assert checked == audit['shapes'][shape]['paths_'+mode]['cases'][str(mask)]
                folder = directory/f"{mode}-{mask:02d}-{checked['attempt']}"
                charts.append(chart_points(folder/'Route.xlsm'))
                statuses.append(checked['status'])
                if kind := restart_kind(folder):
                    restarts[mode] = kind
            assert records['full', mask]['path'] == records['peak', mask]['path']
            pairs.append(dict(mask=mask, path=records['full', mask]['path'], full=statuses[0],
                              fast=statuses[1], restarts=restarts, **compare_pair(*charts)))
        counts = dict(Counter(r['relation'] for r in pairs))
        outcomes = dict(Counter(f"{r['full']}/{r['fast']}" for r in pairs))
        result[shape] = dict(counts=counts, outcomes=outcomes, pairs=pairs)
        print(shape, counts, outcomes, flush=True)
    return result


def repeat_cases(root, audit, folder):
    """Сверяет другой запуск отдельно, без замены ни одной строки исходной серии."""
    inputs = QA['plan'](folder, QA['READ'](folder/'Inputs.json')['driver_sha256'])
    shape = inputs['geometry']
    # В повторе допускается только сценарий этой серии или проверенный эквивалент из того же отчёта.
    accepted_drivers = {audit['driver_sha256'], *audit.get('equivalent_path_driver_sha256', {}).values()}
    assert inputs['driver_sha256'] in accepted_drivers
    rows = QA['READ'](folder/'Latest.json')
    assert sorted((r['mode'], r['mask']) for r in rows) == sorted(
        (mode, mask) for mode in inputs['modes'] for mask in inputs['masks'])
    result = []
    for record in rows:
        mode, mask = record['mode'], record['mask']
        new = QA['path_case'](folder, record, inputs, shape, mode, mask)
        current = folder/f"{mode}-{mask:02d}-{new['attempt']}"
        baseline = audit['shapes'][shape]['paths_full']['cases'][str(mask)]
        control = root/shape/f"full-{mask:02d}-{baseline['attempt']}"
        assert record['path'] == QA['READ'](control.with_suffix('.json'))['path']
        repeat = chart_points(current/'Route.xlsm')
        original = chart_points(control/'Route.xlsm')
        n = sum(1 for _ in takewhile(lambda p: p[0] == p[1], zip(original[1], repeat[1])))
        comparison = dict(shape=shape, mode=mode, mask=mask, path=record['path'],
                          source=inputs['source_sha256'], driver=inputs['driver_sha256'], outcome=new, repeat_curve=repeat[1],
                          baseline_full_curve=original[1], common_with_full=n, restart=restart_kind(current))
        if new['status'] == baseline['status'] == 'OK':
            comparison['change_from_full_percent'] = 100 * (new['factor']/baseline['factor']-1)
        result.append(comparison)
        print(shape, mode, mask, new, n, flush=True)
    return result


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('root', type=Path)
    parser.add_argument('audit', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--repeat', type=Path, action='append',
                        help='Сверить только отдельные повторы с полными путями уже проверенной серии.')
    args = parser.parse_args()
    if not __debug__:
        parser.error('Требуется Python с включёнными проверками assert.')
    audit = QA['READ'](args.audit)
    if args.repeat:
        result = [row for folder in args.repeat for row in repeat_cases(args.root, audit, folder)]
    else:
        result = review(args.root, audit)
    QA['DRIVER']['write_json'](args.output, result)
