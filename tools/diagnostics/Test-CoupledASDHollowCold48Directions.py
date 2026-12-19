"""ДЛЯ ТЕСТОВ. Сверяет геометрию выхода с раннего плато Mx+Qy и повторяет найденные поля."""

from pathlib import Path
from runpy import run_path
from struct import iter_unpack
from tempfile import TemporaryDirectory

import numpy as np
from scipy.linalg import null_space


TEST = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowWindow104Directions.py')))
WINDOW, PROGRESS, BASE, PREPARE, NATIVE, GUIDE = (TEST[key] for key in ('WINDOW', 'P', 'BASE', 'PREPARE', 'NATIVE', 'GUIDE'))
FIXTURES = Path('tests/fixtures')
ARCHIVE = FIXTURES / 'CoupledStandardHollowCold48_20261219.zip'


def read_probes(case, field_size, name='TestPhaseDirections.bin'):
    """Восстанавливает пробное поле и фазовую строку без их принятия в историю."""
    data = (case / name).read_bytes()
    return {index: (factor, np.array(values).reshape(2, field_size))
            for index, factor, *values in iter_unpack('<id'+'d'*(2*field_size), data)}


def verify_angles(arc, state, probes, reference):
    """Различает отсутствие решения и геометрическое исключение известного равновесия."""
    section, law, dense, offset, direction, prefix, _ = state
    anchor = prefix[-1, 2:]
    center = law.coordinates(anchor)
    older = law.coordinates(prefix[-16, 2:])
    window_length = law.norm(center-older)
    expected = ((.5120085624, .3809447427, .3558744251),
                (.5610298041, .6361477461, .4105094768))
    for row, angles in zip(reference, expected, strict=True):
        field, factor = np.array(row['field']), row['factor']
        verified = arc['CHECK']['verify_trial'](section, law, dense, field, offset+factor*direction)
        assert verified['accepted'] and max(verified['equilibrium'].values()) <= 1.
        trial = law.coordinates(field)
        length = law.norm(trial-center)
        window = (law.norm(trial-older)**2-window_length**2-length**2)/(2.*window_length*length)
        last = 1000.*(probes[4][1][1]@(field-anchor))/length
        tangent = 1000.*(probes[7][1][1]@(field-anchor))/length
        np.testing.assert_allclose((window, last, tangent), angles, atol=1.e-8, rtol=0.)
        assert tangent < .5 <= window
        print(f'λ = {factor:.9f}. Косинусы окна, секущей и касательной {window:.4f}, {last:.4f}, {tangent:.4f}.')


def verify_finite_reference(group, state, records):
    """Повторяет касательную при конечном прогнозе и проверяет найденный отклик."""
    section, law, dense, offset, direction, fields, _ = state
    model, scale = PROGRESS['compression_model'](group, section, law, dense, offset, direction, fields)
    incoming = model.b.axis.copy()
    gauge = null_space(model.b.reactions[:section.physical].T)
    accepted = [row for row in records if row['accepted']]
    assert len(accepted) == 1
    row, = accepted
    assert row['width'] == .18 and row['fraction'] == .5
    width = row['width']/scale
    probe = np.r_[width*row['fraction']*incoming, 0.]
    matrix = gauge.T @ model.mechanical_jacobian(probe)[:section.physical]
    _, singular, right = np.linalg.svd(matrix, full_matrices=True)
    axis = right[-1, :-1]/np.linalg.norm(right[-1, :-1])
    axis *= np.sign(axis@incoming)
    np.testing.assert_allclose(axis, row['axis'], atol=1.e-8, rtol=0.)
    np.testing.assert_allclose(singular[-1], row['sigmaMin'], atol=1.e-8, rtol=1.e-9)
    model.b.axis = axis
    model.material_jacobian = lambda x, index: np.r_[axis, 0.]
    model.phase_value = lambda x, index: float(axis@x[:-1])
    point = int(model.indices[0])
    coordinates = model.coordinates(np.array(row['field']), row['factor'])
    checked = model.check(coordinates, width, width, point)
    PROGRESS['verify_mechanics'](checked, row)
    assert checked['concrete'] > .29
    print(f'Независимая конечная касательная. λ = {row["factor"]:.9f}, сжатие {checked["concrete"]:.6%}.')


def verify_window_predictions(pilot, prefix, arc, state, reference):
    """Проверяет фактическую фазу оконного прогноза при отказе поправки."""
    label = 'HollowCold48WindowNominalDirections'
    rows = TEST['verify_probe'](pilot, label, prefix, arc, state, 0, (0,))
    assert len(rows) == 3 and np.all(rows[:, 1] == 0.)
    case = pilot / label / 'Cases/full-34-1'
    predictions = read_probes(case, prefix.shape[1]-2, 'TestPhasePredictions.bin')
    law = state[1]
    anchor = prefix[-1, 2:]
    phase = predictions[1][1][1]
    for row in rows:
        factor, tensors = predictions[int(row[0])]
        field, direction = tensors
        np.testing.assert_array_equal(direction, phase)
        np.testing.assert_allclose(factor, row[3], atol=1.e-10, rtol=0.)
        advance = phase @ (field-anchor)
        length = law.norm(law.coordinates(field)-law.coordinates(anchor))
        np.testing.assert_allclose([advance, length/1000.], row[2], atol=1.e-12, rtol=0.)
    for row, width in zip(reference, rows[1:, 2], strict=True):
        advance = phase @ (np.array(row['field'])-anchor)
        assert abs(advance/width-1.) < .006


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for archive in (PREPARE['EXPERIMENT'], PROGRESS['ARCHIVE'], WINDOW['PRIOR']['ARCHIVE'], ARCHIVE):
            NATIVE['load_runs'](root, archive)
        reference = root / 'HollowReference'
        BASE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', reference, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        group = PREPARE['load_group_code'](root / 'Checks')
        arc = group['ARC']
        initial = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        pilot = root / BASE['PILOT']
        state = arc['original_history'](initial, reference, 48)
        prefix = state[-2]
        label = 'HollowCold48PhaseDirections'
        rows = TEST['verify_probe'](pilot, label, prefix, arc, state, 6, (1, 2))
        np.testing.assert_array_equal(rows[:, 5], np.repeat([0., 1.], [3, 6]))
        probes = read_probes(pilot / label / 'Cases/full-34-1', prefix.shape[1]-2)
        previous = GUIDE['read'](root / 'Independent/Projected/ProjectedRefine.json')
        verify_angles(arc, state, probes, previous)
        verify_window_predictions(pilot, prefix, arc, state, previous)
        fields, accepted, status = WINDOW['verify_vba_case'](
            arc, arc['original_history'](initial, reference, 48), pilot, 'HollowCold48TangentFollow', 48, 240)
        assert len(fields) == 81 and status == 'TimeOut'
        assert max(fields[:, 1]) < 116. and np.ptp(accepted[:, 6]) == 0.
        assert set(accepted[:, 12]) == {2.}
        state = arc['original_history'](initial, reference, 48)
        native_finite = TEST['verify_probe'](pilot, 'HollowCold48FiniteTangentDirections', prefix, arc, state, 0, (4,))
        assert len(native_finite) == 3 and np.all(native_finite[:, 1] == 4.)
        verify_finite_reference(group, arc['original_history'](initial, reference, 48),
                                GUIDE['read'](root / 'Independent/Finite48/FiniteTangent.json'))


if __name__ == '__main__':
    main()
