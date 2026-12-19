"""ДЛЯ ТЕСТОВ. Сверяет касательную и самостоятельно уточнённое VBA поле с OpenSeesPy."""

from hashlib import sha256
from pathlib import Path
from runpy import run_path
from struct import unpack_from
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import json

import numpy as np


INVARIANT = run_path(str(Path(__file__).with_name('Test-CoupledASDBasisInvariantDrop.py')))
DROP, GUIDE = INVARIANT['DROP'], INVARIANT['GUIDE']
ARCHIVE = Path('tests/fixtures/CoupledStandardNativeCondensation20261219.zip')


def load_runs(root, path=ARCHIVE):
    """Проверяет хеши численных записей и извлекает наблюдения Excel."""
    with ZipFile(path) as archive:
        expected = json.loads(archive.read('SHA256.json'))
        assert set(archive.namelist()) == set(expected) | {'SHA256.json'}
        for name, digest in expected.items():
            path = root / name
            data = archive.read(name)
            assert path.is_relative_to(root) and '..' not in path.parts
            assert sha256(data).hexdigest() == digest
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(data)
    return sorted({root / Path(name).parts[0] for name in expected})


def read_modes(path):
    """Читает размеры и массивы в порядке VBA, формируя обычную матрицу Якоби."""
    data = path.read_bytes()
    step, weak, size, factor, error, width, tolerance = unpack_from('<iiidddd', data)
    values = np.frombuffer(data, dtype='<f8', offset=44)
    lengths = [size - 1, size**2, size - 1, weak**2, size * weak, weak**2, weak**2, size * weak, weak]
    assert values.size == sum(lengths)
    residual, tangent, phase, metric, basis, columns, left, right, singular = np.split(values, np.cumsum(lengths[:-1]))
    return (step, weak, size, factor, error, width, tolerance, residual,
            tangent.reshape((size, size)), phase, metric.reshape((weak, weak), order='F'),
            basis.reshape((size, weak), order='F'), columns.reshape((weak, weak), order='F'),
            left.reshape((weak, weak), order='F'), right.reshape((size, weak), order='F'), singular)


def verify_modes(case, model, states):
    """Сверяет нулевую фазу, связи, метрическую длину и мягкое подпространство."""
    step, weak, size, factor, error, width, tolerance, residual, tangent, phase, metric, basis, columns, left, right, singular = (
        read_modes(case / 'TestCondensedModes.bin'))
    assert step == 52 and size == model.s.n + 1 and weak == model.s.physical and factor == states[step - 1, 1]
    assert tolerance > 0. and error > 0.
    field = states[step - 1, 2:]
    native_move = field[:weak] - states[step - 2, 2:weak + 2]
    assert abs(width - np.sqrt(native_move @ metric @ native_move)) < 1.e-12
    assert np.max(abs(phase @ basis[:-1])) < 1.e-12
    assert np.max(abs(tangent[weak:-1] @ basis)) < 1.e-11
    np.testing.assert_allclose((tangent @ basis)[:weak], columns, rtol=1.e-8, atol=1.e-7)
    np.testing.assert_allclose(left.T @ left, np.eye(weak), rtol=0., atol=3.e-10)
    np.testing.assert_allclose(tangent[:weak] @ right, left * singular, rtol=1.e-9, atol=1.e-7)

    origin = model.coordinates(field, factor)
    phase_py, _, left_py, strength_py = INVARIANT['prepare'](model, origin, np.eye(model.n))
    metric_scale = np.sqrt((model.physical.T @ metric @ model.physical)[0, 0])
    assert abs(width / np.linalg.norm(origin[:model.n]) - metric_scale) < 1.e-12
    np.testing.assert_allclose(phase[:weak] @ model.physical / metric_scale, phase_py[:model.n], rtol=0., atol=1.e-11)
    physical = np.linalg.lstsq(model.physical, basis[:weak], rcond=None)[0]
    converted = np.vstack((physical, basis[-1], basis[weak:-1] / model.reaction_scale[:, None]))
    independent = model.mechanical_jacobian(origin)[:weak] @ converted * model.b.tol
    assert np.linalg.norm(columns - independent) < 1.e-8 * np.linalg.norm(columns)
    np.testing.assert_allclose(singular / singular[-1], strength_py[::-1] / strength_py[0], rtol=2.e-5, atol=2.e-10)
    np.testing.assert_allclose(left[:, :9] @ left[:, :9].T, left_py[:, -9:] @ left_py[:, -9:].T, rtol=0., atol=1.e-6)
    np.testing.assert_allclose(residual[:weak], model.evaluate(origin)[4][:weak] * model.b.tol, rtol=0., atol=5.e-12)
    soft, iterations, phase_error = unpack_from('<iid', (case / 'TestCondensedStrong.bin').read_bytes())
    assert soft == 9 and iterations > 0 and abs(phase_error) <= 1.e-10
    return step, origin, phase_py[:model.n]


def verify_result(pilot, root, engine, audit, reference, full_case, states, expected, expected_support=41):
    """Сверяет загруженные в Excel результаты и проверяет найденный отклик на той же истории."""
    case = pilot / 'Cases/peak-59-1'
    prefix = pilot / 'docs/regression/CondensedPrefix.bin'
    if prefix.exists():
        # При воспроизведении снимок входной истории не пишется повторно на лист.
        (case / 'TestAcceptedBranch.bin').write_bytes(prefix.read_bytes())
    row, fields, _ = GUIDE['verify'](case, root, audit, reference, 'PointedSection', 59, 'peak')
    np.testing.assert_array_equal(fields, states[:len(fields)])
    assert row['actual_points'] == [100]
    if row['status'] == 'TimeOut':
        assert not row['confirmed'] and row['factor'] is None
        assert all(value is None for value in row['efforts'])
        print(pilot.name, 'TimeOut', len(fields), 'полей')
        return
    assert row['status'] == 'OK' and row['confirmed'] and row['seconds'] <= 120.
    assert row['factor'] == expected['factor'] and row['efforts'] == expected['efforts']
    api = engine['A']
    inputs = api['make'](full_case, reference, len(fields) - 1)
    model = engine['T']['model'](inputs)
    step, origin, phase = verify_modes(case, model, states)
    count, reached, error, support, lower, started, end = np.loadtxt(case / 'TestCondensedAutoDrop.tsv')
    assert count == len(fields) == step and 3 <= support <= DROP['peak_position'](states[:step]) + 1
    if expected_support is not None:
        assert support == expected_support
    assert 0. < started < end <= row['seconds'] < end + .1
    assert reached + error < .95 * lower
    path = case / 'TestCondensedAutoDrop.bin'
    if path.exists():
        data = path.read_bytes()
        index, size, factor, estimate = unpack_from('<iidd', data)
        field = np.frombuffer(data, dtype='<f8', offset=24)
        assert index == count and field.size == size == model.s.n
        assert abs(factor - reached) < 1.e-10 and abs(estimate - error) < 1.e-10
        trial = model.coordinates(field, factor)
        width = np.linalg.norm(origin[:model.n])
        assert abs(phase @ (trial[:model.n] - origin[:model.n])) < 1.e-9
        assert np.linalg.norm((trial - origin)[:model.n]) <= .5 * width
        candidate = api['inspect'](model, trial)
        assert DROP['valid_state'](candidate, width)
        independent = sum(DROP['SENSITIVITY']['sensitivity'](model, trial, phase)[4])
        assert abs(independent - error) < 2.e-4
        assert len(api['commit'](inputs, dict(candidate, accepted=True))[-1]) == step
    else:
        assert pilot.name == 'PointedCondensedAutoReplay20261219'
    print(f'{pilot.name} OK {row["seconds"]:.3f} с, λ после коррекции {reached:.8f} ± {error:.6f}')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        GUIDE['BAND']['EVENT']['load_evidence'](root, 'CoupledStandardPointedFullGuided20261219.zip')
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        reference = root / GUIDE['REF']
        full = root / DROP['FULL']
        states = GUIDE['SENS']['DATA']['ORDER']['fields'](full)
        expected, = GUIDE['read'](full.parent / 'Latest.json')
        for pilot in load_runs(root):
            verify_result(pilot, root, engine, audit, reference, full, states, expected)


if __name__ == '__main__':
    main()
