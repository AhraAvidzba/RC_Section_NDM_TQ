"""ДЛЯ ТЕСТОВ. Сверяет три координаты продолжения на сохранённой истории ASD."""

from pathlib import Path
from runpy import run_path
from struct import iter_unpack, unpack
from tempfile import TemporaryDirectory

import numpy as np


ROOT = Path(__file__).parent
CONTRACTION = run_path(str(ROOT / 'Test-CoupledASDHollowWindowContraction.py'))
STUDY, WINDOW, SOURCE = (CONTRACTION[key] for key in ('STUDY', 'WINDOW', 'COLD_INITIAL'))
CHECKPOINT = CONTRACTION['CHECKPOINT']
DISTRIBUTED = run_path(str(ROOT / 'Test-CoupledASDDistributedPhase.py'))['distributed_drive']
BASELINE = 'HollowWindowMaterialCoordinate82Current20261220'
REFINED = 'HollowWindowMaterialArcRefined82Current20261220'
WINDOW_SEED = 'HollowWindowMaterialArcSeed82Current20261220'
PREFIX = 82


def irreversible_drive(dense, strain, weights):
    """Читает изменение обеих историй бетона и пластической деформации стали."""
    _, trial = dense.kernel.SingleTest(strain, dense.state)
    concrete = trial[2][:, :, :dense.nc] - dense.state[2][:, :, :dense.nc]
    axial = np.einsum('spc,pc->sp', strain[:, dense.nc:], dense.axis)
    relative = dense.es * (axial - dense.plastic) - dense.back
    hardening = np.where(relative > dense.fyt, dense.ht, dense.hc)
    steel = (relative - np.clip(relative, dense.fyc, dense.fyt)) / (dense.es + hardening)
    return np.sqrt(np.sum(concrete**2 * weights[:dense.nc]) + np.sum(steel**2 * weights[dense.nc:]))


def verify_probe(pilot, label, prefix, packet, group, state):
    """Проверяет все найденные поля, включая отклонённые по продвижению."""
    area = pilot / label
    case = area / 'Cases/full-34-1'
    passport = STUDY['GUIDE']['read'](case / 'NativeRun.json')
    assert passport['ProbeWindowMaterialCoordinate'] and passport['SearchSeconds'] == 120
    assert passport['PhaseCalls'] == 48 and passport['ReadOnly'] and passport['ResumeAcceptedWindow']
    assert passport.get('RefineMaterialArcPhase', False) == (label == REFINED)
    assert passport.get('FinishMaterialArcWithWindow', False) == (label == WINDOW_SEED)
    assert passport['Strength'][29] == 'OK' and passport['Strength'][51] == 'NumFail'
    assert all(value is None for value in [*passport['Strength'][37:44], passport['Strength'][50]])
    assert (area / 'docs/regression/CondensedPrefix.bin').read_bytes() == packet[0]
    assert (area / 'docs/regression/WindowCheckpoint.bin').read_bytes() == packet[1]
    np.testing.assert_array_equal(WINDOW['read_field_trace'](case / 'TestAcceptedBranch.bin'), prefix)
    arc = group['ARC']
    WINDOW['take_fields'](arc, state, prefix)
    section, law, dense, offset, direction, _, _ = state
    anchor, previous = prefix[-1, 2:], prefix[-2, 2:]
    last_length = law.norm(law.coordinates(anchor) - law.coordinates(previous)) / 1000.
    point_weights = np.asarray(section.points)[:, 2]
    weights = point_weights / (3. * sum(point_weights[:dense.nc]))
    before = DISTRIBUTED(dense, section.b @ anchor, weights[:dense.nc])
    rows = np.loadtxt(case / 'TestWindowMaterialCoordinate.csv', delimiter=',', ndmin=2)
    assert rows.shape[1] == 21 and np.all(rows[:, 20] >= rows[:, 19])
    _, _, nominal, *_ = unpack('<2id3idi', packet[1])
    np.testing.assert_allclose(rows[:, 2], nominal * .5 * 2.**rows[:, 0], rtol=1.e-13)
    ready = rows[rows[:, 5] == 1.]
    saved = list(iter_unpack('<iid' + 'd' * (2 * len(anchor)), (case / 'TestWindowMaterialFields.bin').read_bytes()))
    assert len(ready) == len(saved)
    for row in rows:
        width = row[2]
        seed = anchor + (width / last_length) * (anchor - previous)
        strain = section.b @ seed
        expected = [before, DISTRIBUTED(dense, strain, weights[:dense.nc]), irreversible_drive(dense, strain, weights)]
        np.testing.assert_allclose(row[11:14], expected, atol=1.e-10, rtol=0.)
    for row, raw in zip(ready, saved, strict=True):
        trial, mode, factor, *packed = raw
        field, phase = np.array(packed).reshape(2, len(anchor))
        np.testing.assert_allclose([trial, mode, factor], row[[0, 1, 4]], atol=1.e-10, rtol=0.)
        checked = arc['CHECK']['verify_trial'](section, law, dense, field, offset + factor * direction)
        assert checked['accepted'] and max(checked['equilibrium'].values()) <= 1.
        use = max(checked[key] for key in ('concrete', 'hoop', 'longitudinal'))
        np.testing.assert_allclose(use, row[7], atol=1.e-8, rtol=0.)
        assert row[8] <= 1.
        np.testing.assert_allclose(max(checked['equilibrium'].values()), row[8], atol=1.e-5, rtol=0.)
        strain = section.b @ field
        compression = DISTRIBUTED(dense, strain, weights[:dense.nc])
        irreversible = irreversible_drive(dense, strain, weights)
        np.testing.assert_allclose([compression, irreversible], row[15:17], atol=1.e-10, rtol=0.)
        length = law.norm(law.coordinates(field) - law.coordinates(anchor)) / 1000.
        forward = phase @ (field - anchor)
        np.testing.assert_allclose([length, forward], row[9:11], atol=1.e-12, rtol=0.)
        width = row[2]
        fits = 0. < length <= 2. * width and max(width, .5 * length) - 1.e-12 <= forward <= 1.5 * width + 1.e-12
        assert bool(row[6]) == fits
        print(f'{label}, ширина {1000. * width:.6f} ‰, фаза {mode}, '
              f'λ = {factor:.9f}, продвижение {1000. * forward:.6f} ‰, окно {fits}.')
    return rows


def main():
    """Воспроизводит сравнение Solver VBA на одном неподвижном материальном префиксе."""
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    packet = CHECKPOINT['prepare_checkpoint'](CHECKPOINT['ARCHIVE'], SOURCE, PREFIX)
    with TemporaryDirectory() as working:
        group, initial, ref = STUDY['load_study'](Path(working))
        pilot = Path(working) / STUDY['HOLLOW']['BASE']['PILOT']
        prefix = WINDOW['read_field_trace'](pilot / SOURCE / 'Cases/full-34-1/TestAcceptedBranch.bin')[:PREFIX]
        control, refined, seeded = [
            verify_probe(pilot, label, prefix, packet, group, group['ARC']['original_history'](initial, ref, 48))
            for label in (BASELINE, REFINED, WINDOW_SEED)
        ]
    for comparison in (refined, seeded):
        np.testing.assert_allclose(comparison[comparison[:, 1] < 3, :19], control[:, :19], atol=1.e-9, rtol=0.)
    corrections = refined[refined[:, 1] == 3]
    assert len(corrections) == 3
    assert np.all(corrections[:, 14] > corrections[:, 13])
    assert np.all(corrections[:, 6] == 0.)
    forecasts = seeded[seeded[:, 1] == 3]
    assert len(forecasts) == 3
    before = control[control[:, 1] == 2]
    factor = prefix[-1, 1]
    predicted = factor + before[:, 2] / before[:, 10] * (before[:, 4] - factor)
    np.testing.assert_allclose(forecasts[:, 3], predicted, atol=1.e-10, rtol=0.)
    np.testing.assert_array_equal(forecasts[:, 5:7], [[1., 1.], [1., 1.], [0., 0.]])
    assert forecasts[1, 17] == 2.
    assert control[(control[:, 0] == 1) & (control[:, 1] == 0), 5].item() == 0.


if __name__ == '__main__':
    main()
