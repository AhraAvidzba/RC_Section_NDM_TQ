"""ДЛЯ ТЕСТОВ. Сверяет производную материального прогноза и результаты продолжения."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


ROOT = Path(__file__).parent
CONTINUATION = run_path(str(ROOT / 'Test-CoupledASDHollowMaterialContinuation.py'))
COORDINATE = CONTINUATION['COORDINATE']
STUDY, WINDOW, SOURCE, CHECKPOINT, PREFIX = (
    CONTINUATION[key] for key in ('STUDY', 'WINDOW', 'SOURCE', 'CHECKPOINT', 'PREFIX'))
BENCHMARK = 'HollowWindowAnalyticalArcGradient82Benchmark20261220'
ANALYTICAL = 'HollowWindowResume82AnalyticalArc20261220'


def verify_benchmark(pilot, records):
    """Сверяет значения материальной координаты и производные на общих прогнозах."""
    case = pilot / BENCHMARK / 'Cases/full-34-1'
    passport = STUDY['GUIDE']['read'](case / 'NativeRun.json')
    assert passport['AnalyticalMaterialArcGradient'] and passport['BenchmarkMaterialArcGradient']
    gradient = np.loadtxt(case / 'TestAnalyticalArcGradient.csv', delimiter=',', ndmin=2)
    assert gradient.shape == (3, 10)
    np.testing.assert_array_equal(gradient[:, 1], np.full(3, 7.))
    np.testing.assert_array_equal(gradient[:, 2], gradient[:, 3])
    assert np.max(gradient[:, 4]) < 1.e-6
    assert np.all(gradient[:, 8] > 0) and np.all(gradient[:, 5:7] > 0)
    np.testing.assert_array_equal(gradient[:, 7], gradient[:, 8] + gradient[:, 9])
    original = pilot / COORDINATE['BASELINE'] / 'Cases/full-34-1/TestWindowMaterialCoordinate.csv'
    original_rows = np.loadtxt(original, delimiter=',', ndmin=2)
    np.testing.assert_array_equal(original_rows[:, :2], records[:, :2])
    np.testing.assert_array_equal(original_rows[:, 5:7], records[:, 5:7])
    np.testing.assert_allclose(original_rows[:, [2, 4, 9, 10, 13, 16]], records[:, [2, 4, 9, 10, 13, 16]],
                               atol=1.e-8, rtol=0.)
    print(f'Парный замер градиентов. Разность до {max(gradient[:, 4]):.3g}, '
          f'разности {sum(gradient[:, 5]):.3f} с, аналитика {sum(gradient[:, 6]):.3f} с.')


def verify_continuation(case, states, reference):
    """Сверяет ту же историю, сохраняя физическую проверку при различии численных траекторий."""
    passport = STUDY['GUIDE']['read'](case / 'NativeRun.json')
    assert passport['AnalyticalMaterialArcGradient'] and not passport['BenchmarkMaterialArcGradient']
    workload = np.loadtxt(case / 'TestWindowMaterialContinuation.csv', delimiter=',', ndmin=2)
    assert workload.shape[1] == 16
    counts = workload[workload[:, 14] > 0., 14:16]
    assert len(counts) and np.all(np.diff(counts, axis=0) >= 0.) and counts[-1, 1] > 0.
    accepted = workload[workload[:, 10] == 2.]
    assert len(accepted) >= 1
    first, = accepted[accepted[:, 0] == PREFIX]
    np.testing.assert_allclose(first[11], states[PREFIX, 1], atol=1.e-10, rtol=0.)
    np.testing.assert_allclose(states[PREFIX: PREFIX + 3], reference[PREFIX: PREFIX + 3], atol=1.e-7, rtol=0.)
    print(f'Продолжение. Аналитических градиентов {int(counts[-1, 0])}, '
          f'разностных резервов {int(counts[-1, 1])}, '
          f'первая последовательность поправок {first[13] - first[12]:.3f} с.')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    packet = CHECKPOINT['prepare_checkpoint'](CHECKPOINT['ARCHIVE'], SOURCE, PREFIX)
    with TemporaryDirectory() as working:
        root = Path(working)
        group, initial, ref = STUDY['load_study'](root)
        pilot = root / STUDY['HOLLOW']['BASE']['PILOT']
        prefix = WINDOW['read_field_trace'](pilot / SOURCE / 'Cases/full-34-1/TestAcceptedBranch.bin')[:PREFIX]
        benchmark_state = group['ARC']['original_history'](initial, ref, 48)
        records = COORDINATE['verify_probe'](pilot, BENCHMARK, prefix, packet, group, benchmark_state)
        verify_benchmark(pilot, records)
        state = group['ARC']['original_history'](initial, ref, 48)
        case, states, _ = CONTINUATION['verify_run'](pilot, ANALYTICAL, prefix, packet, group, state, True)
        reference = WINDOW['read_field_trace'](pilot / CONTINUATION['FORECAST'] / 'Cases/full-34-1/TestAcceptedBranch.bin')
        verify_continuation(case, states, reference)


if __name__ == '__main__':
    main()
