"""ДЛЯ ТЕСТОВ. Сверяет полный и быстрый поиск по двенадцати одиночным нагрузкам кольца."""

import argparse
from contextlib import ExitStack
import json
from math import isclose
import os
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile

import numpy as np


HERE = Path(__file__).resolve().parent
CONTINUATION = run_path(str(HERE / 'Run-CoupledAnnulusExternalContinuation.py'))
FIXTURES = CONTINUATION['REFERENCE'].parent
ORIGINAL = FIXTURES / 'CoupledAnnulusIsolatedNative20261220.zip'
SHEAR = FIXTURES / 'CoupledAnnulusIsolatedShear20261220.zip'
OPPOSITE = FIXTURES / 'CoupledAnnulusOppositeShear20261220.zip'
FAST = FIXTURES / 'CoupledAnnulusSingleLoadModes20261220.zip'
MATERIAL_CASES = ('Nplus', 'Nminus', 'Mxplus', 'Mxminus', 'Myplus', 'Myminus', 'Tplus', 'Tminus')
SHEAR_CASES = (
    (SHEAR, 'Qxplus', 'QxPeak12'),
    (SHEAR, 'Qyminus', 'QyPeak9'),
    (OPPOSITE, 'Qxminus', 'QxminusPeak'),
    (OPPOSITE, 'Qyplus', 'QyplusPeak'),
)


def read_case(archive, case, mode, proof):
    """Сверяет опубликованный результат с принятыми равновесиями и причиной остановки."""
    run = json.loads(archive.read(f'{case}/NativeRun.json'))
    path = run['WorksheetPath']
    _, direction = CONTINUATION['isolated_load_path'](run, np.zeros(2))
    expected_mode = 5. if mode == 'fast' else None
    expected_budget = 120 if mode == 'fast' else 240
    assert path['DropPercent'] == expected_mode and run['SearchSeconds'] == expected_budget
    rows = CONTINUATION['REPLAY']['read_states'](archive.read(f'{case}/TestAcceptedBranch.bin'))
    report = archive.read(f'{case}/RC_Section_NDM_execution_report.txt').decode('utf-16')
    assert 'фактически силовых точек 100' in report
    assert [row[1] for row in rows] == [field['factor'] for field in proof]
    assert max(field['ratio'] for field in proof) <= 1.
    peak = max(row[1] for row in rows if row[0] == 1.)
    strength = run.get('Strength')
    if strength is None:
        assert run.get('ExcelReadbackError') and 'Статус прямого НДС: OK' in report
        assert 'Статус несущей способности: TimeOut' in report
        status = 'TimeOut'
    else:
        assert strength[29] == 'OK'
        status = strength[51]
    if status == 'TimeOut':
        assert mode == 'full' and (strength is None or strength[37:44] == [None] * 7)
        stop = 'time'
    else:
        assert status == 'OK' and strength[37] == peak
        target = peak * np.array(path['Loads'])
        np.testing.assert_allclose(strength[38:44], target, atol=1.e-10, rtol=1.e-12)
        if 'подтверждён спад 5%' in strength[1]:
            assert mode == 'fast' and rows[-1][1] <= .95 * peak
            stop = 'drop'
        else:
            assert .99 <= max(proof[-1]['material'].values()) <= 1.
            stop = 'material'
    return rows, direction, dict(stop=stop, peak=peak, fields=len(rows),
                                 peak_force=float(max(abs(peak * np.asarray(path['Loads'])))),
                                 terminal_material=max(proof[-1]['material'].values()))


def compare_modes(fast_path):
    """Сравнивает принятые поля до остановки быстрого режима и итоговые усилия."""
    pairs = [(ORIGINAL, case, fast_path, case) for case in MATERIAL_CASES]
    pairs.extend((archive, case, archive, fast_case) for archive, case, fast_case in SHEAR_CASES)
    with ExitStack() as stack:
        paths = {path for full_path, _, peak_path, _ in pairs for path in (full_path, peak_path)}
        archives = {path: stack.enter_context(ZipFile(path)) for path in paths}
        proofs = {path: json.loads(archive.read('OpenSeesReplay.json')) for path, archive in archives.items()}
        result = {}
        for full_path, case, peak_path, fast_case in pairs:
            full_rows, full_load, full = read_case(archives[full_path], case, 'full', proofs[full_path][case])
            fast_rows, fast_load, fast = read_case(archives[peak_path], fast_case, 'fast', proofs[peak_path][fast_case])
            np.testing.assert_array_equal(full_load, fast_load)
            assert len(fast_rows) <= len(full_rows)
            np.testing.assert_allclose(fast_rows, full_rows[:len(fast_rows)], atol=1.e-12, rtol=1.e-12)
            if fast['stop'] == 'material':
                assert full['stop'] == 'material' and isclose(fast['peak'], full['peak'], rel_tol=1.e-12)
            rebound = None
            if fast['stop'] == 'drop' and full['peak'] > fast['peak']:
                crest = next(i for i, row in enumerate(full_rows) if isclose(row[1], fast['peak'], rel_tol=1.e-12))
                recovery = next(i for i in range(crest + 1, len(full_rows))
                                if full_rows[i][1] > fast['peak'] * (1. + 1.e-12))
                bottom = min(range(crest, recovery), key=lambda i: full_rows[i][1])
                rebound = dict(first_peak_field=crest + 1, bottom_field=bottom + 1, recovery_field=recovery + 1,
                               bottom_lambda=full_rows[bottom][1], drop=1. - full_rows[bottom][1] / fast['peak'])
            result[case] = dict(full=full, fast=fast, exact_prefix=fast_rows == full_rows[:len(fast_rows)],
                                peak_gap=1. - fast['peak'] / full['peak'], rebound=rebound)
    return result


def resultant_partition():
    """Пересобирает усилие из бетона и арматуры с вычетом замещённого бетона."""
    witness = CONTINUATION['OPERATORS']['test_operators']()
    witness['OPS'].logFile(os.devnull, '-noEcho')
    grid, material, limit, section = CONTINUATION['read_isolated_operators'](witness)
    with ZipFile(ORIGINAL) as archive:
        return {case: partition_case(witness, grid, material, limit, section, archive, case)
                for case in ('Nplus', 'Myplus', 'Tplus')}


def partition_case(witness, grid, material, limit, section, archive, case):
    passport = json.loads(archive.read(f'{case}/NativeRun.json'))
    _, direction = CONTINUATION['isolated_load_path'](passport, grid[1])
    states = CONTINUATION['REPLAY']['read_states'](archive.read(f'{case}/TestAcceptedBranch.bin'))
    component, = np.flatnonzero(direction)
    units = 1000. if component in (0, 4, 5) else 1.e6
    law = witness['Equilibrium'](section, material, limit, direction)
    points = section.nc
    steel = section.steel['hoop'] == 0
    yield_strain = section.steel['curve'][steel, 3, 0]
    trace = []
    try:
        for index, (_, factor, *field) in enumerate(states, 1):
            strains = section.b @ np.asarray(field)
            stress = law.material.response(strains)
            contributions = np.einsum('pc,pc->p', section.integrate[component], stress[1])
            applied = factor * direction[component]
            assert abs(contributions.sum() - applied) / section.scale[component] <= witness['tolerance'](
                factor * direction, section)
            long_strain = np.einsum('pc,pc->p', strains[1, points:][steel], section.steel['axis'][steel])
            trace.append(dict(index=index, lam=factor, applied=applied / units,
                              concrete=contributions[:points].sum() / units, steel_net=contributions[points:].sum() / units,
                              steel_max_strain=float(max(long_strain)), steel_yield_use=float(max(long_strain / yield_strain))))
            law.material.response(strains, accept=True)
    finally:
        witness['OPS'].wipe()
    return trace


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--fast', type=Path, default=FAST)
    parser.add_argument('--output', type=Path)
    parser.add_argument('--partition-output', type=Path)
    args = parser.parse_args()
    results = compare_modes(args.fast)
    for case, record in results.items():
        print(case, record['fast']['stop'], record['full']['stop'], f"{record['peak_gap']:.6%}", record['exact_prefix'])
    if args.output:
        args.output.write_text(json.dumps(results, indent=2, allow_nan=False) + '\n', encoding='utf-8')
    if args.partition_output:
        trace = resultant_partition()
        args.partition_output.write_text(json.dumps(trace, indent=2, allow_nan=False) + '\n', encoding='utf-8')


if __name__ == '__main__':
    main()
