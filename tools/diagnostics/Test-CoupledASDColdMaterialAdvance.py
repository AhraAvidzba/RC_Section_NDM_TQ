"""ДЛЯ ТЕСТОВ. Повторяет холодный ход и уточнение материальной точки на общей истории ASD."""

import argparse
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory

import numpy as np


PREVIOUS = run_path(str(Path(__file__).with_name('Test-CoupledASDMaterialCertificate.py')))
DIP = run_path(str(Path(__file__).with_name('Test-CoupledASDCircleDipSubsteps.py')))
GUIDE, NATIVE, CASE, MATERIAL = (PREVIOUS[name] for name in ('GUIDE', 'NATIVE', 'CASE', 'MATERIAL'))
ARCHIVE = Path('tests/fixtures/CoupledStandardColdMaterialAdvance20261219.zip')
COLD = 'Circle49ColdWideAdvance20261219'
CENTERED = 'Circle49MaterialCenteredSlab20261219'


def verify(source, name, reference, audit, engine, warm, warm_fields):
    """Проверяет тип запуска, сохранённый путь и критерий в последнем равновесии."""
    case, outcome, fields, material, probes = PREVIOUS['read_native'](source, name, reference, audit)
    build = case.parents[1]
    continuation = (build / 'src/CCoupledFieldContinuation.cls').read_text(encoding='utf-8-sig')
    newton = (build / 'src/CCoupledNewtonSolver.cls').read_text(encoding='utf-8-sig')
    assert ('TestLoadCondensedPrefix' in continuation) == (name == CENTERED)
    assert (build / 'docs/regression/CondensedPrefix.bin').exists() == (name == CENTERED)
    assert 'testDrive' in newton and ('testRemainderDerivative' in newton) == (name == COLD)
    if name == CENTERED:
        prefix = (build / 'docs/regression/CondensedPrefix.bin').read_bytes()
        assert int.from_bytes(prefix[:4], 'little') == 91
        assert prefix[4:] == (case / 'TestAcceptedBranch.bin').read_bytes()[4:len(prefix)]
    assert outcome['confirmed'] and outcome['efforts'] == warm['efforts']
    assert len(fields) == 105
    np.testing.assert_array_equal(fields, warm_fields)
    peak = float(np.max(fields[:, 1]))
    print(f'{name}. {outcome["status"]}, {outcome["seconds"]:.3f} с, {len(fields)} полей, '
          f'λ пика {peak:.9f}, материальных поправок {len(probes)}.')
    score = MATERIAL['PROBE']['terminal_score'](case, reference, engine, fields)
    assert .99 <= material[-1][0] <= 1. and score['ratio'] <= .02
    print(f'  λ последнего равновесия {fields[-1, 1]:.9f}, сжатие {material[-1][0]:.5%}, '
          f'оценка нагрузки {score["ratio"]:.5%}.')


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        NATIVE['load_runs'](root, PREVIOUS['ARCHIVE'])
        reference = root / 'Singles/Circle/full/Tplus'
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        _, warm, warm_fields, _, _ = PREVIOUS['read_native'](root, PREVIOUS['ADVANCE'], reference, audit)
        if source is None:
            NATIVE['load_runs'](root, ARCHIVE)
            source = root
        for name in (COLD, CENTERED):
            verify(source, name, reference, audit, engine, warm, warm_fields)
        DIP['verify'](root, source / COLD / 'DipSubsteps.json', engine, reference)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с исходными прогонами.')
    main(parser.parse_args().source)
