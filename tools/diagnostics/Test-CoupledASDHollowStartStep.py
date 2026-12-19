"""ДЛЯ ТЕСТОВ. Сверяет два холодных поиска Mx+Qy и равновесия от общей истории."""

from pathlib import Path
from runpy import run_path
from shutil import copyfile
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import numpy as np


BALANCED = run_path(str(Path(__file__).with_name('Test-CoupledASDBalancedPhase.py')))
GUIDE, NATIVE = (BALANCED[key] for key in ('GUIDE', 'NATIVE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowStartStep20261219.zip')
ROOT = 'Hollow34StepEconomy20261219'
ORIGINAL = Path('tests/fixtures/CoupledStandardHollowMxQyScale20261218.zip')
OPERATORS = Path('tests/fixtures/CoupledStandardHollowMask21Output20261218.zip')


def extract_known(archive, prefix, destination, names):
    """Извлекает только перечисленные исходные записи материалов и полей."""
    destination.mkdir(parents=True, exist_ok=True)
    with ZipFile(archive) as source:
        for name in names:
            (destination / name).write_bytes(source.read(f'{prefix}/{name}'))


def verify_run(case, build_path, reference, audit):
    """Проверяет связь с исходной книгой, статус и историю подтверждённых усилий."""
    row, = GUIDE['read'](case.parent / 'Latest.json')
    raw = GUIDE['read'](case / 'InputToResults.json')
    build = GUIDE['read'](build_path)
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert raw['geometryFixture'] == 'HollowRectangle' and raw['mask'] == row['mask'] == 34
    assert raw['actualForcePointCount'] == 100 and raw['compressionLimit'] == .0035 and raw['steelLimits'] == [.025] * 4
    assert raw['full'] and row['budget'] == raw['searchSeconds'] == 240 and row['direct_status'] == 'OK'
    assert row['status'] == 'TimeOut' and not row['confirmed'] and raw['strength'][2][37:44] == [None] * 7
    fields, indicators = GUIDE['CTRL']['verify_material'](case, reference, audit)
    print(f'{case.parents[1].name}. {len(fields)} полей, максимум λ = {max(fields[:, 1]):.9f}, '
          f'сжатие в конце {indicators[-1][0]:.6%}.')
    return fields


def verify_first_attempt(root, case, reference, audit):
    """Сохраняет отдельно поля до перезаписи журналом штатного повтора."""
    first = root / 'InitialAttempt'
    first.mkdir()
    copyfile(case / 'TestFirstAttemptBranch.bin', first / 'TestAcceptedBranch.bin')
    for name in ('InputToResults.json', 'GeometryReadback.json'):
        copyfile(case / name, first / name)
    fields, indicators = GUIDE['CTRL']['verify_material'](first, reference, audit)
    assert len(fields) == 35 and abs(fields[-1, 1] - 31.7473891971932) < 1.e-10
    assert abs(indicators[-1][0] - .05718336) < 1.e-8
    times = np.loadtxt(case / 'TestAdvanceTime.csv', delimiter=',', ndmin=2)
    split = np.flatnonzero(np.diff(times[:, 0]) < 0.)
    assert len(split) == 1
    assert times[split[0], 0] == 35 and times[split[0], 1] > 31.
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Первая попытка: NumFail' in report and 'Прямоугольный резерв: принято 0 из 7' in report
    return fields, times


def verify_common_fork(engine, original, reference, historical, current):
    """Пересчитывает два соседних поля от одного и того же принятого префикса."""
    np.testing.assert_array_equal(historical[:32], current[:32])
    api = engine['A']
    inputs = tuple(api['PAIR']['load_states'](original, reference, 32)[1:])
    model = engine['T']['model'](inputs)
    points = [model.coordinates(fields[32, 2:], fields[32, 1]) for fields in (historical, current)]
    base = model.coordinates(current[31, 2:], current[31, 1])
    directions = [(point - base)[:model.n] for point in points]
    ratio = np.linalg.norm(directions[1]) / np.linalg.norm(directions[0])
    assert 4.8 < ratio < 4.9
    for point in points:
        result = api['inspect'](model, point)
        assert max(*result['equilibrium'].values(), result['concrete'], result['hoop'], result['longitudinal']) <= 1.
        print(f'Общий префикс 32. λ = {result["factor"]:.9f}, '
              f'слабая невязка {result["equilibrium"]["weak"]:.6f} допуска.')
    print(f'Отношение физических длин первых различных шагов {ratio:.6f}.')


def verify_extension(engine, case, reference, record, prior=()):
    """Повторяет каждое продолжение с собственной неизменной предысторией."""
    data = GUIDE['read'](record)
    assert data['mask'] == 34 and data['phase'] == data['selection'] == 'current'
    assert data['resumed_fields'] == len(prior)
    api = engine['A']
    inputs = tuple(api['PAIR']['load_states'](case, reference, data['index'])[1:])
    for row in prior:
        inputs = api['commit'](inputs, row)
    assert inputs[-1][-1, 1] == data['start']
    accepted = []
    for row in data['trials']:
        if not row['accepted']:
            continue
        assert row['length'] <= 2. * row['width'] and row['cosine'] >= .5
        # Допуск фазы взят из TestCompressionEnvelope.check и не относится к силовым невязкам.
        assert abs(row['controlled'] - row['target']) <= 1.e-5
        inputs = api['commit'](inputs, row)
        accepted.append(row)
    assert inputs[-1][-1, 1] == data['end']
    print(f'{record.stem}. Дополнительных равновесий {len(accepted)}, конечное λ = {data["end"]:.9f}.')
    return accepted


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, ARCHIVE)
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        reference = root / 'HollowReference'
        original = root / 'Previous'
        extract_known(OPERATORS, 'Reference', reference, ('TestHollowGrid100.bin', 'TestHollowEquations.bin',
                                                         'TestHollowMaterial.bin', 'GeometryReadback.json'))
        extract_known(ORIGINAL, 'Trace', original, ('TestAcceptedBranch.bin', 'GeometryReadback.json', 'InputToResults.json'))
        historical, _ = GUIDE['CTRL']['verify_material'](original, reference, audit)
        pilot = root / ROOT
        case = pilot / 'Stock/full-34-1'
        repeated = verify_run(case, pilot / 'Stock/CodeUpdate.json', reference, audit)
        first, times = verify_first_attempt(root, case, reference, audit)
        normalized_case = pilot / 'Normalized/Cases/full-34-1'
        normalized = verify_run(normalized_case, pilot / 'Normalized/docs/regression/CodeUpdate.json', reference, audit)
        design = np.flatnonzero(first[:, 1] == 1.)
        assert len(design) == 1 and design[0] == 11
        np.testing.assert_array_equal(first[:12], repeated[:12])
        assert len(repeated) == 46 and len(normalized) == 58
        np.testing.assert_array_equal(repeated, normalized[:len(repeated)])
        fast_times = np.loadtxt(normalized_case / 'TestAdvanceTime.csv', delimiter=',', ndmin=2)
        offset = times[times[:, 0] == 46., 3].item() - fast_times[fast_times[:, 0] == 46., 3].item()
        assert 160. < offset < 180.
        print(f'Поле 46 получено раньше на {offset:.3f} с.')
        verify_common_fork(engine, original, reference, historical, first)
        experiments = pilot / 'Normalized'
        late = verify_extension(engine, normalized_case, reference, experiments / 'CurrentCompressionContinuation.json')
        scaled = verify_extension(engine, normalized_case, reference, experiments / 'RowNormCurrentCompressionContinuation.json')
        earlier = verify_extension(engine, normalized_case, reference, experiments / 'EarlierCurrentCompressionContinuation.json')
        assert len(late) == 2 and len(scaled) == 1 and len(earlier) == 3
        assert earlier[-1]['factor'] > max(normalized[:, 1])
        extended = verify_extension(engine, normalized_case, reference, experiments / 'ExtendedCurrentCompressionContinuation.json', earlier)
        minimax = verify_extension(engine, normalized_case, reference, experiments / 'MinimaxCurrentCompressionContinuation.json',
                                   earlier + extended)
        assert len(extended) == len(minimax) == 2 and minimax[-1]['factor'] > extended[-1]['factor']
        assert max(row['equilibrium']['weak'] for row in minimax) < .9


if __name__ == '__main__':
    main()
