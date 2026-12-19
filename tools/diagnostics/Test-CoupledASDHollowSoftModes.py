"""ДЛЯ ТЕСТОВ. Сверяет знаки эффективных напряжений и пробы слабого режима."""

import argparse
from pathlib import Path
import re
from runpy import run_path
from struct import unpack_from
from tempfile import TemporaryDirectory

import numpy as np
from scipy.linalg import null_space


NATIVE = run_path(str(Path(__file__).with_name('Test-CoupledASDHollowNativeCompression.py')))
PREPARE, GUIDE = (NATIVE[key] for key in ('PREPARE', 'GUIDE'))
ARCHIVE = Path('tests/fixtures/CoupledStandardHollowSoftModes20261219.zip')
REFINE = run_path(str(Path(__file__).with_name('ASDNativeEnd') / 'Refine-HollowCompressionBranches.py'))


def effective_spectrum(section, dense, field):
    """Читает признаки знаковых ветвей упругого прогноза на трёх станциях."""
    prior, effective, _ = dense.state
    strain = section.b @ field
    predictor = effective + np.einsum('ij,...j->...i', dense.kernel.D, strain - prior)
    predictor = predictor[:, :section.nc]
    tensor = np.empty((*predictor.shape[:-1], 3, 3))
    for k, (i, j) in enumerate(dense.kernel.components):
        tensor[..., i, j] = tensor[..., j, i] = predictor[..., k]
    return np.linalg.eigvalsh(tensor)


def forecast_data(model, section, dense, plan, anchor, point, label):
    """Сравнивает старт с контрольным полем независимо от его использования в корректоре."""
    _, degrees, count, _, _, _, _, load, witness_load = unpack_from('<4i5d', plan)
    forecast, witness = np.frombuffer(plan[56+16*count:], dtype='<f8').reshape((2, degrees))
    first, last = (effective_spectrum(section, dense, field) for field in (forecast, witness))
    mismatch = np.count_nonzero((first > 0) != (last > 0))
    started = np.count_nonzero((first > 0) != (anchor > 0))
    initial = model.coordinates(forecast, load)
    expected = model.coordinates(witness, witness_load)
    basis, _, matrix = PREPARE['phase_basis'](model, initial, point)
    gradient = model.material_jacobian(initial, point)
    np.testing.assert_allclose(gradient @ basis, 0., rtol=0., atol=1.e-12)
    _, singular, right = np.linalg.svd(matrix @ basis, full_matrices=False)
    difference = expected - initial
    tangent_difference = np.linalg.lstsq(basis, difference, rcond=None)[0]
    components = right @ tangent_difference
    energy = components @ components
    share = (components[-1] ** 2) / energy
    residual = float(max(abs(model.evaluate(initial)[4])))
    distance = model.b.law.norm(model.b.law.coordinates(forecast) - model.b.law.coordinates(witness))
    print(f'{label}. Расхождений знаков с опорным полем {mismatch}, с принятым {started}, '
          f'число обусловленности {singular[0] / singular[-1]:.5g}, доля слабого режима {share:.6f}, '
          f'невязка прогноза {residual:.6f}, расстояние до опорного поля {distance:.6f} ‰.')
    return mismatch


def audit_anchor_direction(model, section, dense, group, point, measure_scale):
    """Сравнивает касательную и две стороны отклика при сохранённой истории."""
    origin = np.zeros(model.size)
    left = null_space(model.b.reactions[:section.physical].T).T
    jacobian = left @ model.mechanical_jacobian(origin)[:section.physical]
    norms = np.linalg.norm(jacobian, axis=0)
    scales = np.r_[np.ones(model.n), np.median(norms[:model.n]) / norms[-1]]
    initial = left @ model.evaluate(origin)[4][:section.physical]
    initial_phase = model.phase_value(origin, point)
    gradient = model.material_jacobian(origin, point) / measure_scale
    matrix = np.column_stack((np.vstack((jacobian, gradient)) * scales, np.r_[initial, -1.]))
    _, _, right = np.linalg.svd(matrix, full_matrices=True)
    direction = right[-1] * np.sign(right[-1, -1])

    def changes(increment):
        x = increment * direction[:-1] * scales
        field, _, _, _, residual, _ = model.evaluate(x)
        spectrum = effective_spectrum(section, dense, field)
        active = []
        for mode, curve in enumerate(dense.kernel.curves):
            excursion, _ = group['TANGENT']['equivalent_trial'](dense.kernel, curve, mode, spectrum)
            history = dense.state[2][mode, :, :section.nc]
            active.append(excursion > curve.value(history, curve.effective) / dense.kernel.E)
        mechanical = left @ residual[:section.physical] - initial * (1. - increment * direction[-1])
        phase = (model.phase_value(x, point) - initial_phase) / measure_scale - increment * direction[-1]
        return np.r_[mechanical, phase], spectrum, np.asarray(active)

    step = 1.e-6
    positive, positive_spectrum, positive_active = changes(step)
    negative, negative_spectrum, negative_active = changes(-step)
    sign_changes = np.count_nonzero((positive_spectrum > 0) != (negative_spectrum > 0))
    activity_changes = np.count_nonzero(positive_active != negative_active, axis=(1, 2))
    tangent_error = np.linalg.norm(matrix @ direction)
    forward = np.linalg.norm(positive) / step
    backward = np.linalg.norm(negative) / step
    assert tangent_error < 1.e-8 and 2217. < forward < 2219. and 6.9 < backward < 7.2
    assert sign_changes == 0
    np.testing.assert_array_equal(activity_changes, [15, 219])
    print(f'У принятого поля. Производная по касательной {tangent_error:.3g}, '
          f'две односторонние производные {forward:.6f} и {backward:.6f}. '
          f'Смена знаков {sign_changes}, смена активности растяжения и сжатия {activity_changes.tolist()}.')


def verify_terminal_residual(case, expected_ratio):
    """Сравнивает конечную слабую невязку VBA с её собственным допуском."""
    lines = (case / 'TestHollowCompressionMethod.tsv').read_text(encoding='cp1251').splitlines()
    ratios = []
    for line in lines[1:]:
        residual = re.search(r'невязка, МПа: ([0-9.E+-]+)', line, re.IGNORECASE)
        tolerance = re.search(r'допуск=([0-9.E+-]+)', line, re.IGNORECASE)
        assert residual and tolerance
        ratios.append(float(residual[1]) / float(tolerance[1]))
    assert len(ratios) == 2
    np.testing.assert_allclose(ratios, expected_ratio, atol=.001, rtol=0.)
    print(f'Конечная слабая невязка VBA {ratios[0]:.6f} допуска.')


def main(source=None):
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        GUIDE['SENS']['load'](root)
        for archive in (PREPARE['EXPERIMENT'], NATIVE['ARCHIVE']):
            PREPARE['NATIVE']['load_runs'](root, archive)
        old = root / NATIVE['PILOT']
        if source is None:
            PREPARE['NATIVE']['load_runs'](root, ARCHIVE)
            source = root / NATIVE['PILOT']
        reference = root / 'HollowReference'
        NATIVE['HOLLOW']['extract_known'](PREPARE['OPERATORS'], 'Reference', reference, (
            'TestHollowGrid100.bin', 'TestHollowEquations.bin', 'TestHollowMaterial.bin', 'GeometryReadback.json'))
        group = PREPARE['load_group_code'](root / 'Checks')
        normalized = root / 'Hollow34StepEconomy20261219/Normalized/Cases/full-34-1'
        arc = group['ARC']
        section, law, dense, offset, direction, states, _ = arc['original_history'](normalized, reference, 48)
        coarse, axis, rate, _ = arc['build'](section, law, dense, offset, direction, states, 'window')
        model = group['CurrentCompressionGroup'](coarse.b, dense, explicit_reactions=False)
        model.b.axis = axis
        model.set_group(np.zeros(model.size), np.r_[axis, rate], 6, 'current')
        anchor = effective_spectrum(section, dense, states[-1, 2:])
        point = int(model.indices[0])
        mismatches = []
        for label, folder in (('Secant', 'docs/regression'), ('Damped', 'Damped/Plan'), ('Damped2', 'Damped2/Plan')):
            plan = (old / folder / 'HollowCompressionProbe.bin').read_bytes()
            mismatches.append(forecast_data(model, section, dense, plan, anchor, point, label))
        assert mismatches == [198, 258, 255]
        start = (old / 'docs/regression/HollowCompressionProbe.bin').read_bytes()
        *_, before, aim, _, _ = unpack_from('<4i5d', start)
        audit_anchor_direction(model, section, dense, group, point, (aim - before) / dense.limit)
        experiments = (('SoftPlus', 3.104), ('SoftMinus', 3.058), ('NearBalance', 1.00239))
        for label, expected_ratio in experiments:
            plan = (source / label / 'Plan/HollowCompressionProbe.bin').read_bytes()
            forecast_data(model, section, dense, plan, anchor, point, label)
            _, fields = NATIVE['verify_case'](
                source, label, old / 'docs/regression/CodeUpdate.json', group, section, law, dense,
                offset, direction, states, plan, expected_modes=(0, 7, 8))
            assert set(fields) == {0}
            verify_terminal_residual(source / label / 'full-34-1', expected_ratio)
        near = GUIDE['read'](source / 'NearBalance/Plan/Forecast.json')
        check = arc['CHECK']['verify_trial'](
            section, law, dense, np.asarray(near['field']), offset + near['factor'] * direction)
        assert not check['accepted']
        np.testing.assert_allclose(
            [check['equilibrium']['weak'], check['equilibrium']['force']], [1.002609, 1.001319], atol=2.e-6, rtol=0.)
        reproduced = REFINE['refine'](
            model, model.coordinates(np.asarray(near['field']), near['factor']),
            1.5, near['controlled'], point, PREPARE, group['TANGENT'])
        final = GUIDE['read'](source / 'BranchLimited/Plan/Balanced.json')
        np.testing.assert_allclose(reproduced['factor'], final['factor'], rtol=1.e-8)
        assert reproduced['accepted'] and max(reproduced['equilibrium'].values()) <= 1.
        plan = (source / 'BranchLimited/Plan/HollowCompressionProbe.bin').read_bytes()
        _, fields = NATIVE['verify_case'](
            source, 'BranchLimited', old / 'docs/regression/CodeUpdate.json', group, section, law, dense,
            offset, direction, states, plan, expected_modes=(0, 7, 8), proof_name='WorkbookReadback.json')
        np.testing.assert_allclose(fields[0][0], final['factor'], rtol=2.e-14)
        np.testing.assert_array_equal(fields[0][1], final['field'])


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, help='Каталог с результатами частного опыта.')
    main(parser.parse_args().source)
