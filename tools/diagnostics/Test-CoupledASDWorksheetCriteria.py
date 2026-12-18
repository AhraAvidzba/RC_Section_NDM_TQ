"""ДЛЯ ТЕСТОВ. Сверяет траектории и критерии остановки в сохранённых книгах матрицы контрольного прямоугольника."""

import argparse
from collections import Counter
from contextlib import ExitStack
from hashlib import sha256
import math
from pathlib import Path, PurePosixPath
import re
from runpy import run_path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile


NUMBER = r'[+-]?\d+(?:[.,]\d+)?(?:[Ee][+-]?\d+)?'
MATERIAL = re.compile(
    rf'Материал (\d+), точка (\d+), станция (-?\d+), использование ({NUMBER}), ошибка lambda ({NUMBER})\. '
    rf'Определяющая мера ({NUMBER}), физический предел ({NUMBER})\.(?=\s|$)'
)
DROP = re.compile(
    rf'После пика ({NUMBER}) достигнуто ({NUMBER})\. Неопределённости равновесий ({NUMBER}) и ({NUMBER})\.(?=\s|$)'
)
SUPPORT = re.compile(
    rf'Опорное равновесие (\d+), lambda ({NUMBER}), неопределённость ({NUMBER})\.(?=\s|$)'
)


def test_load_comparison():
    """Подключает общую сверку входов, Results и времени из сценария матрицы."""
    return run_path(str(Path(__file__).with_name('Run-CoupledASDPointComparison.py')))


def test_read_series_values(series, field):
    """Извлекает точки прямо из кэша chart XML и проверяет порядок индексов Excel."""
    cached = series.findall(f'./{{*}}{field}//{{*}}pt')
    assert all(int(item.get('idx')) == i for i, item in enumerate(cached))
    values = [float(item.findtext('{*}v')) for item in cached]
    assert values and all(map(math.isfinite, values))
    return values


def test_read_chart(path, *, independent_retry=False):
    """Проверяет общий график либо раздельные ветви документированного повтора."""
    charts = []
    with ZipFile(path) as book:
        for name in book.namelist():
            if not name.startswith('xl/charts/chart') or not name.endswith('.xml'):
                continue
            root = ET.fromstring(book.read(name))
            for chart in root.findall('.//{*}scatterChart'):
                series = {item.findtext('./{*}tx//{*}v'): item for item in chart.findall('./{*}ser')}
                if 'Нагружение' in series or (independent_retry and 'Поиск предела' in series):
                    charts.append((chart, series))
    assert len(charts) == 1, (path, 'График нагружения отсутствует или продублирован')
    chart, series = charts[0]
    assert chart.find('./{*}scatterStyle').get('val') == 'smoothMarker'
    separate = 'Нагружение' not in series
    assert 'Заданное НДС (λ = 1)' in series
    peak_label, = (label for label in series if label and label.startswith('Максимум (λ = '))
    assert peak_label.endswith(')')
    peak_caption = float(peak_label.split(' = ')[1][:-1].replace(',', '.'))
    curves = {}
    for label, item in series.items():
        x, y = [test_read_series_values(item, axis) for axis in ('xVal', 'yVal')]
        assert len(x) == len(y)
        curves[label] = list(zip(x, y))
    design, = curves['Заданное НДС (λ = 1)']
    peak, = curves[peak_label]
    assert math.isclose(peak_caption, peak[1], rel_tol=0., abs_tol=.00050001)
    if not separate:
        assert len(series) == 3 and design in curves['Нагружение']
        return curves['Нагружение'], design, peak
    required = {'Заданные усилия','Поиск предела','Заданное НДС (λ = 1)',peak_label}
    optional = {'Заданные усилия · постоянная часть','Поиск предела · постоянная часть'}
    assert required<=set(curves)<=required|optional and design in curves['Заданные усилия']
    assert all(0.<=x and math.isfinite(y) for points in curves.values() for x,y in points)
    assert all(a[0]<=b[0] for points in curves.values() for a,b in zip(points,points[1:]))
    curve = curves['Поиск предела']
    fixed = curves.get('Поиск предела · постоянная часть',[])
    if fixed:
        assert all(0.<=y<=1. for _,y in fixed) and fixed[-1][1]==1.
        assert fixed[-1][0]==curve[0][0] and curve[0][1]==0.
        curve = [(x,0.) for x,_ in fixed[:-1]]+curve
    return curve, design, peak


def test_resultant_properties(path):
    """Читает сохранённые компоненты равновесия двух состояний на Results."""
    with ZipFile(path) as book:
        root = ET.fromstring(book.read('xl/workbook.xml'))
        sheet, = (item for item in root.findall('.//{*}sheet') if item.get('name') == 'Results')
        relation, = (value for name, value in sheet.attrib.items() if name.endswith('}id'))
        links = ET.fromstring(book.read('xl/_rels/workbook.xml.rels'))
        location, = (item.get('Target') for item in links if item.get('Id') == relation)
        target = location.lstrip('/') if location.startswith('/') else str(PurePosixPath('xl') / location)
        address, = (item.text for item in root.findall('.//{*}definedName') if item.get('name') == 'rngNDMSectionProperties')
        assert address == 'Results!$S$156', address
        strings = [''.join(t.text or '' for t in entry.findall('.//{*}t'))
                   for entry in ET.fromstring(book.read('xl/sharedStrings.xml'))]
        rows = ET.fromstring(book.read(target)).findall('.//{*}row')
        values = {}
        for row in rows:
            i = int(row.get('r'))
            if i <= 156:
                continue
            key = row.find(f'./{{*}}c[@r="U{i}"]')
            if key is None or key.get('t') != 's':
                continue
            key = strings[int(key.findtext('{*}v'))]
            if '.Equilibrium.' not in key:
                continue
            cell = row.find(f'./{{*}}c[@r="V{i}"]')
            value = cell.findtext('{*}v')
            assert key not in values, key
            values[key] = strings[int(value)] if cell.get('t') == 's' else float(value)
        return values


def test_saved_equilibrium(path, loads, limit, area_mm2=300. * 500., offset_mm=(15., -20.), area_rel_tol=1.e-13):
    """Сверяет шестикомпонентный перенос и невязки, не вызывая формул книги."""
    properties = test_resultant_properties(path)
    diagnostics = {}
    for state, actions in (('StrengthState', loads), ('CapacityState', limit)):
        if actions is None:
            continue
        prefix = f'State.{state}.Equilibrium.'
        def value(key):
            return properties[prefix + key]

        assert value('Reference') == 'ConcreteMeshCentroid'
        area, lever = value('ResidualArea') * 1.e6, value('ResidualLength')
        assert math.isclose(area, area_mm2, rel_tol=area_rel_tol) and lever > 0.
        n, mx, my, torsion, qx, qy = actions
        # Для переноса к центру сечения преобразуем смещения из мм в м.
        x, y = (value * .001 for value in offset_mm)
        center = (n, mx + y * n, my + x * n, torsion + x * qy - y * qx, qx, qy)
        normalized, restored = [], []
        for component, expected in zip(('N', 'Mx', 'My', 'T', 'Qx', 'Qy'), center, strict=True):
            target = value('Target.' + component)
            assert math.isclose(target, expected, rel_tol=1.e-12, abs_tol=1.e-12), (state, component)
            actual = value('Restored.' + component)
            absolute = abs(actual - target)
            if component in ('Mx', 'My', 'T'):
                stress = absolute * 1.e6 / (area * lever)
            else:
                stress = absolute * 1.e3 / area
            assert math.isclose(value('AbsoluteResidual.' + component), absolute, rel_tol=1.e-10, abs_tol=1.e-11)
            assert math.isclose(value('NormalizedResidual.' + component), stress, rel_tol=1.e-10, abs_tol=1.e-12)
            normalized.append(stress)
            restored.append(actual)
        assert math.isclose(value('MaxNormalizedResidual'), max(normalized), rel_tol=1.e-10, abs_tol=1.e-12)
        diagnostics[state] = dict(target_center=center, restored_center=restored, area_mm2=area,
                                  length_mm=lever, max_normalized_mpa=max(normalized))
    return diagnostics


def test_termination(record, report, curve, peak):
    """Сверяет физическое ограничение или спад и интервал численной неопределённости."""
    if record['reason'] == 'Максимум нагрузки на прослеженной ветви':
        detail, = MATERIAL.findall(report)
        kind, point, station = map(int, detail[:3])
        use, error, measure, limit = (float(value.replace(',', '.')) for value in detail[3:])
        end = curve[-1][1]
        assert kind in (1, 2, 3) and point > 0 and station in (-1, 0, 1)
        assert .99 <= use <= 1. and limit > 0. and math.isclose(abs(measure) / limit, use, rel_tol=1.e-11)
        assert 0. <= error <= .02 * end + 1.e-12
        if kind == 2:
            assert limit == record.get('compressionLimit', .001)
        return dict(reason='material', limit_kind=kind, point=point, station=station, utilization=use,
                    strain=measure, strain_limit=limit, lambda_error=error, end_lambda=end)
    assert record['mode'] == 'peak' and record['reason'] == 'Первый максимум нагрузки, подтверждённый спадом lambda на 5%'
    detail, = DROP.findall(report)
    reported_peak, after, peak_error, after_error = (float(value.replace(',', '.')) for value in detail)
    assert math.isclose(reported_peak, peak, rel_tol=1.e-13)
    assert math.isclose(after, curve[-1][1], rel_tol=1.e-13)
    assert min(after, after_error, peak_error) >= 0.
    lower = peak - peak_error
    support = {}
    if 'Опорное равновесие' in report:
        detail, = SUPPORT.findall(report)
        position = int(detail[0])
        load,error = (float(value.replace(',', '.')) for value in detail[1:])
        # Номер в протоколе начинается с единицы. Требуется сосед до первого достижения пика.
        assert position >= 3 and position == next(i for i,(_,value) in enumerate(curve) if value == peak)
        assert math.isclose(curve[position-1][1],load,rel_tol=1.e-13)
        assert 0. < error < load and lower < load-error <= peak
        assert after + after_error > .95 * lower
        if lower <= 0.:
            assert peak - (load-error) <= .02 * peak + 1.e-12
        lower = load-error
        support = dict(support_point=position, support_factor=load, support_error=error)
    assert lower > 0. and after + after_error <= .95 * lower + 1.e-12
    return dict(reason='drop', end_lambda=after, observed_drop_percent=100. * (1. - after / peak),
                certified_drop_percent=100. * (1. - (after + after_error) / lower),
                peak_error=peak_error, end_error=after_error, **support)


def test_case(comparison, series, inputs, record):
    """Проверяет значения двух маркеров и принятый путь относительно журнала и Results."""
    comparison['check_case'](series, record, inputs['source_sha256'], inputs['points'])
    folder = series / record['folder']
    curve, design, peak = test_read_chart(folder / 'Route.xlsm')
    direct_index = curve.index(design)
    direct = curve[:direct_index + 1]
    assert len(direct) > 1 and design[1] == 1.
    assert 0. < direct[0][1] and all(a[1] < b[1] for a, b in zip(direct, direct[1:]))
    assert 0. <= curve[0][0] and all(a[0] <= b[0] for a, b in zip(curve, curve[1:]))
    assert peak in curve and peak[1] == max(y for _, y in curve)
    assert math.isclose(peak[1], record['factor'], rel_tol=1.e-13)
    report = (folder / 'RC_Section_NDM_execution_report.txt').read_bytes()
    text = report.decode('utf-16' if report.startswith((b'\xff\xfe', b'\xfe\xff')) else 'utf-8-sig')
    details = test_termination(record, text, curve, peak[1])
    equilibrium = test_saved_equilibrium(folder / 'Route.xlsm', comparison['LOADS'], record['efforts'])
    return dict(folder=record['folder'], mode=record['mode'], mask=record['mask'], curve=curve, equilibrium=equilibrium,
                direct_index=direct_index, peak_index=curve.index(peak), **details)


def test_audit(series, require_complete=False):
    """Сверяет общую часть до λ = 1 по маскам и полную ветвь до критерия быстрого останова."""
    comparison = test_load_comparison()
    inputs = comparison['read'](series / 'Inputs.json')
    results = comparison['read'](series / 'Latest.json')
    evidence, unconfirmed, failures = {}, [], []
    design = None
    for row in results:
        key = (row['mode'], row['mask'])
        if not row['confirmed']:
            unconfirmed.append((row['folder'], row['status']))
            continue
        try:
            item = test_case(comparison, series, inputs, row)
            direct = item['curve'][:item['direct_index'] + 1]
            if design is None:
                design = direct
            assert direct == design, 'Разный участок пропорционального нагружения до λ = 1'
            assert key not in evidence, 'Повторён ключ маски и режима'
            evidence[key] = item
        except (AssertionError, BadZipFile, KeyError, TypeError, ValueError, OSError) as exc:
            failures.append((row['folder'], str(exc) or 'Расхождение графика, Results или критерия'))
    pairs = 0
    for mask in sorted({mask for _, mask in evidence}):
        full, peak = (evidence.get((mode, mask)) for mode in ('full', 'peak'))
        if full is None or peak is None:
            continue
        common = min(len(full['curve']), len(peak['curve']))
        if full['curve'][:common] != peak['curve'][:common] or len(peak['curve']) > len(full['curve']):
            failures.append((mask, 'Быстрый режим не воспроизводит начальный участок полного'))
        elif peak['reason'] == 'material' and full['curve'] != peak['curve']:
            failures.append((mask, 'Причина остановки по материалу совпала, но траектории различаются'))
        else:
            pairs += 1
    if require_complete:
        expected = {(mode, mask) for mode in ('full', 'peak') for mask in range(1, 64)}
        if set(evidence) != expected or pairs != 63 or len(results) != 126:
            failures.append(('matrix', 'Для полной проверки требуется 126 подтверждённых траекторий и 63 пары'))
    summary = dict(tested=len(results), checked=len(evidence), matching_pairs=pairs,
                   criteria={mode: dict(Counter(item['reason'] for item in evidence.values() if item['mode'] == mode))
                             for mode in ('full', 'peak')},
                   max_normalized_mpa={state: max((item['equilibrium'][state]['max_normalized_mpa']
                                                  for item in evidence.values()), default=None)
                                       for state in ('StrengthState', 'CapacityState')},
                   unconfirmed=unconfirmed, failures=failures)
    return dict(inputs=inputs, summary=summary, cases=list(evidence.values()))


def test_native_resultants(reference, fixture, case, history):
    """Воспроизводит историю в независимом материале и сверяет усилия двух сохранённых состояний."""
    import numpy as np

    bridge = reference['BRIDGE']
    create = bridge['REFERENCE']['API']['REPLAY']['CONTROL']['TestCreateNativeContext']
    unit = np.array([1.e3, 1.e6, 1.e6, 1.e6, 1.e3, 1.e3])
    flags = np.array([bool(case['mask'] & (1 << component)) for component in range(6)])
    loads = reference['LOADS']
    stops = {case['direct_index']: 'StrengthState', case['peak_index']: 'CapacityState'}
    assert len(stops) == 2, 'Контрольные состояния должны быть раздельны'
    evidence = {}
    with TemporaryDirectory() as work:
        model, _, _, _ = bridge['TestFixture'](fixture, Path(work))
        model.offset = reference['TestTransfer'](loads * ~flags)
        model.direction = reference['TestTransfer'](loads * flags)
        native = create(model, 0, Path(work) / 'Native')
        try:
            for index, row in enumerate(history[:max(stops) + 1]):
                fraction, factor = row[:2]
                field = row[2:]
                if index in stops:
                    state = stops[index]
                    saved = case['equilibrium'][state]
                    offset = fraction * model.offset
                    np.testing.assert_allclose(np.array(saved['target_center']) * unit, offset + factor * model.direction,
                                               rtol=1.e-13, atol=1.e-7)
                    _, _, actual, _ = native.EvaluateTest(field, factor, offset, model.direction, np.zeros(60), 0., 0.)
                    error = (actual - np.array(saved['restored_center']) * unit) / model.force_scales
                    norm = float(np.max(np.abs(error)))
                    assert norm <= 1.e-7, (case['folder'], state, norm)
                    evidence[state] = dict(native_center=(actual / unit).tolist(), max_difference_mpa=norm)
                native.ResponseTest(field, True)
        finally:
            native.CloseTest()
    return evidence


def test_reference_traces(evidence, native_resultants=False):
    """Воспроизводит обе оси из полей, для которых уже выполнена независимая проверка материала."""
    import numpy as np

    fixtures = Path(__file__).resolve().parents[2] / 'tests' / 'fixtures'
    baseline = fixtures / 'CoupledASDRampFirstMatrix_20261216.zip'
    revised = fixtures / 'CoupledASDRampTargets_20261216.zip'
    assert sha256(baseline.read_bytes()).hexdigest() == '2b84565c8f6ec7fc4baebcd21617f0e3b8b85260e57144c649ec9edb55803c14'
    assert sha256(revised.read_bytes()).hexdigest() == 'ed555478f4e954d24a56623610e23d84f331659b3c52c8facb0472334251d15e'
    assert evidence['inputs']['points'] == 100
    axis = run_path(str(Path(__file__).with_name('Test-CoupledASDLoadChartAxis.py')))
    metric = axis['TestMetric']()
    changed = {('full', 26): 'StepOrderedMxTQx', ('full', 32): 'StepOrderedQy', ('full', 50): 'StepOrderedMxQxQy'}
    summary = dict(matched=0, matched_points=0, revised_reference=0, x_abs_error=0., lambda_abs_error=0.)
    with ExitStack() as context:
        original = context.enter_context(ZipFile(baseline))
        replacement = context.enter_context(ZipFile(revised))
        fixture = context.enter_context(ZipFile(axis['BRIDGE']['SOURCE'])) if native_resultants else None
        for case in evidence['cases']:
            key = case['mode'], case['mask']
            tag = f'{key[0]}-{key[1]:02d}-1'
            archive = replacement if key in changed else original
            raw = archive.read(changed.get(key, tag) + '/TestFirstPass.bin')
            fields = axis['API']['TestFields'](raw)
            expected = np.column_stack((axis['TestCoordinates'](fields, metric), fields[:, 1]))
            observed = np.array(case['curve'])
            if expected.shape != observed.shape:
                evidence['summary']['failures'].append((case['folder'], 'Другая длина контрольной траектории'))
                continue
            if not np.allclose(expected, observed, rtol=1.e-12, atol=1.e-14):
                evidence['summary']['failures'].append((case['folder'], 'Отличаются координаты контрольной траектории'))
                continue
            dx, dy = np.max(np.abs(expected - observed), axis=0)
            summary['x_abs_error'] = max(summary['x_abs_error'], float(dx))
            summary['lambda_abs_error'] = max(summary['lambda_abs_error'], float(dy))
            summary['matched'] += 1
            summary['matched_points'] += len(observed)
            summary['revised_reference'] += int(key in changed)
            if fixture is not None:
                try:
                    case['native_resultants'] = test_native_resultants(axis['API'], fixture, case, fields)
                except (AssertionError, KeyError, ValueError, RuntimeError) as failure:
                    evidence['summary']['failures'].append((case['folder'], str(failure) or 'Расхождение усилий OpenSees'))
        if fixture is not None:
            comparisons = [pair for case in evidence['cases'] for pair in case.get('native_resultants', {}).values()]
            summary['native_resultant_states'] = len(comparisons)
            summary['native_resultant_max_difference_mpa'] = max((pair['max_difference_mpa'] for pair in comparisons),
                                                                  default=None)
    evidence['summary']['reference_traces'] = summary


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--series', required=True, type=Path)
    parser.add_argument('--report', type=Path)
    parser.add_argument('--complete', action='store_true')
    parser.add_argument('--reference', action='store_true',
                        help='Сверить координаты с независимо проверенными историями контрольного прямоугольника на 100 точках')
    parser.add_argument('--native-resultants', action='store_true',
                        help='Независимо восстановить в OpenSees усилия в точках заданного НДС и максимума')
    args = parser.parse_args()
    evidence = test_audit(args.series, args.complete)
    if args.reference or args.native_resultants:
        test_reference_traces(evidence, args.native_resultants)
    if args.report:
        test_load_comparison()['WRITE'](args.report, evidence)
    print(evidence['summary'])
    return int(bool(evidence['summary']['failures']))


if __name__ == '__main__':
    raise SystemExit(main())
