"""ДЛЯ ТЕСТОВ. Воспроизводит распределённую меру и равновесия после общего префикса ASD."""

import argparse
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


TOOLS = Path(__file__).parent
PREVIOUS = run_path(str(TOOLS / 'Test-CoupledASDMaterialCertificate.py'))
GUIDE, NATIVE, CASE = (PREVIOUS[name] for name in ('GUIDE', 'NATIVE', 'CASE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardDistributedPhase20261219.zip')
PILOT = 'Circle49DistributedPhase60C_20261219'
CONTROL = 'Circle49SpatialPhase60Control_20261219'
SINGLE = 'Circle49DistributedPhase60B_20261219'
SHARED = 60


def distributed_drive(dense, strain, weights):
    """Вычисляет четвёртую среднюю по текущему драйву до необратимого максимума."""
    previous_strain, effective, coordinates = dense.state
    kernel = dense.kernel
    trial = effective + np.einsum('ij,...j->...i', kernel.D, strain - previous_strain)
    tensor = np.empty((*trial.shape[:-1], 3, 3))
    for k, (i, j) in enumerate(kernel.components):
        tensor[..., i, j] = tensor[..., j, i] = trial[..., k]
    values = np.minimum(np.linalg.eigvalsh(tensor[..., :dense.nc, :, :]), 0.)
    mean = values.mean(axis=-1)
    q = np.sqrt(1.5 * np.sum((values - mean[..., None])**2, axis=-1))
    equivalent = (3. * kernel.alpha * mean + q + 3. * values[..., -1]) / ((1. - kernel.alpha) * kernel.E)
    prior = coordinates[1, :, :dense.nc]
    curve = kernel.curves[1]
    drive = equivalent + prior - curve.value(prior, curve.effective) / kernel.E
    return float(np.sqrt(np.sqrt(np.sum(np.maximum(drive, 0.)**4 * weights[None, :]))))


def verify_distributed(case, reference, audit, fields):
    """Сверяет среднюю деформацию до пробы и её фактическое значение в принятом поле."""
    rows = np.loadtxt(case / 'TestDistributedPhase.csv', delimiter=',', ndmin=2)
    assert rows.shape[1] == 13
    assert np.all(rows[:, 9] <= rows[:, 8]) and np.all(rows[:, 10] <= rows[:, 9])
    assert np.all(rows[:, 12] >= rows[:, 11]) and np.all(rows[1:, 11] >= rows[:-1, 12])
    assert rows[0, 0] == SHARED and np.all(rows[:, 1] > 0.)
    vector = audit['PAIR']['VECTOR']
    _, section, _, dense, offset, direction, _ = vector['prepare'](case, reference)
    weights = np.asarray(section.points)[:dense.nc, 2]
    weights = weights / (3. * sum(weights))
    deviation = []
    for i, state in enumerate(fields[:int(max(rows[:, 0])) + 1]):
        fraction, factor, *coordinates = state
        strain = section.b @ np.array(coordinates)
        upcoming = rows[rows[:, 0] == i + 1]
        accepted = rows[(rows[:, 0] == i) & (rows[:, 9] == 1)]
        if len(accepted):
            recorded, = accepted
            measured = distributed_drive(dense, strain, weights)
            if not recorded[10]:
                error = abs(measured - recorded[3])
                tolerance = audit['OPS']['tolerance'](fraction * offset + factor * direction, section) / dense.kernel.E
                assert error <= tolerance
                deviation.append(error)
            np.testing.assert_allclose(factor, recorded[4], rtol=2.e-14)
            assert recorded[5] <= 1. and recorded[6] <= 2. * recorded[1]
            assert recorded[7] >= .5 * max(recorded[1], recorded[6])
        dense.response(strain, accept=True)
        if len(upcoming):
            measured = distributed_drive(dense, strain, weights)
            np.testing.assert_allclose(upcoming[:, 2], measured, atol=1.e-10, rtol=0.)
    assert deviation
    print(f'Распределённая поправка. Проб {len(rows)}, принятых {int(sum(rows[:, 9]))}, '
          f'затрачено {sum(rows[:, 12] - rows[:, 11]):.3f} с, отклонение от цели до {max(deviation):.3g}.')
    return rows


def inspect_baseline(case, reference, audit, states):
    """Проверяет монотонность выбранной координаты на уже пройденной контрольной ветви."""
    _, section, _, dense, _, _, _ = audit['PAIR']['VECTOR']['prepare'](case, reference)
    weights = np.asarray(section.points)[:dense.nc, 2]
    weights = weights / (3. * sum(weights))
    increases = decreases = opposite = 0
    previous_strain = None
    previous_use = 0.
    for i, row in enumerate(states):
        strain = section.b @ row[2:]
        if i >= SHARED:
            initial = distributed_drive(dense, previous_strain, weights)
            target = distributed_drive(dense, strain, weights)
        dense.response(strain, accept=True)
        use = float(dense.raw_compression.max() / dense.limit)
        if i >= SHARED:
            if target - initial > 1.e-10:
                increases += 1
            if target - initial < -1.e-10:
                decreases += 1
                opposite += use - previous_use > 1.e-8
        previous_strain, previous_use = strain, use
    print(f'Контрольная ветвь после префикса: рост распределённой меры на {increases} шагах, '
          f'снижение на {decreases}, в том числе {opposite} при росте предельного использования бетона.')
    assert (increases, decreases, opposite) == (34, 22, 5)


def verify_run(source, label, reference, audit, baseline):
    """Проверяет входы, штатный результат и все принятые материальные состояния."""
    case = source / label / CASE
    outcome, = GUIDE['read'](case.parent / 'Latest.json')
    raw = GUIDE['read'](case / 'InputToResults.json')
    build = GUIDE['read'](case.parents[1] / 'docs/regression/CodeUpdate.json')
    assert build['Compiled'] and not build['ProductionChanged'] and raw['source'].lower() == build['WorkbookSHA256'].lower()
    assert raw['mask'] == outcome['mask'] == 49 and raw['searchSeconds'] == outcome['budget'] == 240
    assert raw['geometryFixture'] == 'Circle' and raw['actualForcePointCount'] == 100
    assert raw['full'] and raw['compressionLimit'] == .0035 and raw['steelLimits'] == [.025] * 4
    assert outcome['direct_status'] == 'OK'
    fields, indicators = GUIDE['CTRL']['verify_material'](case, reference, audit)
    np.testing.assert_array_equal(fields[:SHARED], baseline[:SHARED])
    if outcome['confirmed']:
        assert outcome['status'] == 'OK' and outcome['factor'] == max(fields[:, 1]) and 0. < outcome['seconds'] <= 240.
        factor = outcome['factor']
        np.testing.assert_allclose(outcome['efforts'], np.asarray(raw['loadsAtPoint']) * [factor, 1., 1., 1., factor, factor],
                                   atol=1.e-9, rtol=0.)
    else:
        assert outcome['status'] in {'TimeOut', 'NumFail'} and raw['strength'][2][37:44] == [None] * 7
    seconds = outcome['seconds']
    time = f'{seconds:.3f} с' if seconds is not None else f'{outcome["worksheet_seconds"]:.3f} с с выводом'
    print(f'{label}. {outcome["status"]}, {time}, полей {len(fields)}, '
          f'максимальная λ {max(fields[:, 1]):.9f}, последнее сжатие {indicators[-1][0]:.5%}.')
    return case, outcome, fields, indicators


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREVIOUS['ARCHIVE'])
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        cold = root / PREVIOUS['COLD'] / CASE
        baseline = GUIDE['SENS']['DATA']['ORDER']['fields'](cold)
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root
        control_case, control, control_fields, indicators = verify_run(source, CONTROL, reference, audit, baseline)
        assert control['confirmed'] and control['factor'] == max(baseline[:, 1])
        assert len(control_fields) == len(baseline) == 116
        np.testing.assert_array_equal(control_fields[:-1], baseline[:-1])
        score = PREVIOUS['MATERIAL']['PROBE']['terminal_score'](control_case, reference, engine, control_fields)
        assert .99 <= indicators[-1][0] <= 1. and score['ratio'] <= .02
        print(f'Независимая оценка нагрузки в материальной точке {score["ratio"]:.5%}.')
        case, pilot, fields, _ = verify_run(source, PILOT, reference, audit, baseline)
        assert pilot['status'] == 'TimeOut' and not pilot['confirmed']
        attempts = verify_distributed(case, reference, audit, fields)
        assert len(attempts) == 11 and np.count_nonzero(attempts[:, 9]) == 2
        single = source / SINGLE / CASE
        single_result, = GUIDE['read'](single.parent / 'Latest.json')
        assert single_result['status'] == 'NumFail' and not single_result['confirmed']
        assert 'λ = 0' in single_result['reason']
        single_attempts = np.loadtxt(single / 'TestDistributedPhase.csv', delimiter=',', ndmin=2)
        np.testing.assert_array_equal(single_attempts[:, :11], attempts[:, :11])
        inspect_baseline(control_case, reference, audit, control_fields)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с опытным прогоном.')
    main(parser.parse_args().source)
