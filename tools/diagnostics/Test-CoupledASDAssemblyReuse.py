"""ДЛЯ ТЕСТОВ. Сверяет два способа сокращения работы силовой сборки ASD."""

from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


GUIDE = run_path(str(Path(__file__).with_name('Test-CoupledASDGuidedContraction.py')))
RESIDUAL = 'PointedForceResidualAllReads20261219'
COMPACT = 'PointedCompactBranch20261219'
BASELINE = 'PointedGuidedGate20261219'
FULL = 'PointedGuidedGate20261219/PointedFull59/full-59-1'


def verify_residual(case):
    """Проверяет число совпадений, направление повторного чтения и полное сравнение сил."""
    log = np.loadtxt(case / 'TestForceResidual.tsv', ndmin=2)
    assert log.shape[1] == 9
    assert np.all(np.diff(log[:, 4:9], axis=0) >= 0.)
    assert np.all(log[:, 6] <= log[:, 5]) and np.all(log[:, 5] <= log[:, 4])
    np.testing.assert_array_equal(log[:, 5], log[:, 7])
    reads, hits, from_tangent, checks, seconds = log[-1, 4:]
    assert reads == 1237 and hits == checks == 72 and from_tangent == 9
    print(f'Невязки {hits:.0f}/{reads:.0f}, из касательной {from_tangent:.0f}, поиск {seconds:.4f} с')


def verify_compact(case):
    """Сверяет накопленные пробы и выборку прямых сравнений с обычным обновлением ASD."""
    log = np.loadtxt(case / 'TestCompactBranch.tsv', ndmin=2)
    assert log.shape[1] == 4 and np.all(np.diff(log[:, 2:], axis=0) >= 0.)
    probes, checks = log[-1, 2:]
    assert probes > 10000 and probes // 128 <= checks <= probes // 128 + 48
    source = (case.parents[1] / 'src/CCoupledConcreteResponse.cls').read_text(encoding='utf-8-sig')
    assert source.count('ElseIf compactBranch Then') == 2 and 'If True Then\n' in source
    print(f'Материальные пробы {probes:.0f}, полных сверок {checks:.0f}')


def compare_cost(baseline, candidate, name):
    """Выводит сравнение совпадающих по истории вызовов до исчерпания общего срока."""
    previous = np.loadtxt(baseline / 'TestGuidedHybrid.tsv', ndmin=2)
    current = np.loadtxt(candidate / 'TestGuidedHybrid.tsv', ndmin=2)
    size = min(len(previous), len(current))
    np.testing.assert_array_equal(previous[:size, :10], current[:size, :10])
    a = np.loadtxt(baseline / 'TestFieldSteps.tsv', ndmin=2)
    b = np.loadtxt(candidate / 'TestFieldSteps.tsv', ndmin=2)
    count = min(len(a), len(b))
    np.testing.assert_array_equal(a[:count, :5], b[:count, :5])
    print(f'{name}, одинаковых вызовов {size}, время корректоров '
          f'{previous[:size, 10].sum():.3f} и {current[:size, 10].sum():.3f} с, '
          f'состояние {int(a[count - 1, 1])} через {a[count - 1, -1]:.3f} и {b[count - 1, -1]:.3f} с')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for label in ('GuidedContraction', 'PointedFullGuided', 'ASDAssemblyReuse'):
            GUIDE['BAND']['EVENT']['load_evidence'](root, f'CoupledStandard{label}20261219.zip')
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        ref = root / GUIDE['REF']
        full = GUIDE['SENS']['DATA']['ORDER']['fields'](root / FULL)
        baseline = root / BASELINE / 'Cases/peak-59-1'
        for name, verify in ((RESIDUAL, verify_residual), (COMPACT, verify_compact)):
            case = root / name / 'Cases/peak-59-1'
            row, states, _ = GUIDE['verify'](case, root, audit, ref, 'PointedSection', 59, 'peak')
            assert row['status'] == 'TimeOut' and len(states) >= 49
            np.testing.assert_array_equal(states, full[:len(states)])
            verify(case)
            compare_cost(baseline, case, name)


if __name__ == '__main__':
    main()
