"""ДЛЯ ТЕСТОВ. Сверяет холодный поиск Excel и независимую проверку уточнённого поля."""

from hashlib import sha256
from pathlib import Path
from runpy import run_path
from struct import unpack_from
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import json

import numpy as np


CONDENSED = run_path(str(Path(__file__).with_name('Test-CoupledASDCondensedDrop.py')))
GUIDE = CONDENSED['GUIDE']
DATA = Path('tests/fixtures/CoupledStandardNativeCondensedWitness20261219.zip')


def load_native(root):
    """Проверяет целостность архива и извлекает журналы без книг Excel."""
    with ZipFile(DATA) as archive:
        hashes = json.loads(archive.read('SHA256.json'))
        assert set(archive.namelist()) == set(hashes) | {'SHA256.json'}
        for name, expected in hashes.items():
            path = root / name
            data = archive.read(name)
            assert path.is_relative_to(root) and '..' not in path.parts
            assert sha256(data).hexdigest() == expected
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(data)


def verify_window(pilot, root, audit, reference, full_fields):
    """Проверяет границу времени опыта с дополнительными снимками."""
    case = pilot / 'Cases/peak-59-1'
    result, states, _ = GUIDE['verify'](case, root, audit, reference, 'PointedSection', 59, 'peak')
    assert result['status'] == 'TimeOut' and len(states) == 48
    assert not result['confirmed'] and result['factor'] is None and all(x is None for x in result['efforts'])
    np.testing.assert_array_equal(states, full_fields[:len(states)])
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Точных восстановлений материального префикса: 2/2' in report
    assert 'Проверено готовое правое плечо' not in report
    print(f'{pilot.name}: {result["status"]}, {len(states)} точных полей, готовое плечо не проверялось')


def verify_native(pilot, root, engine, audit, reference, full_case, full_fields, full_result):
    """Проверяет сохранённый результат, пространственную поправку и разделение нагрузок."""
    case = pilot / 'Cases/peak-59-1'
    result, states, _ = GUIDE['verify'](case, root, audit, reference, 'PointedSection', 59, 'peak')
    assert result['status'] == 'OK' and result['confirmed'] and 0. < result['seconds'] <= 120.
    assert 'спадом lambda на 5%' in result['reason']
    assert result['factor'] == full_result['factor']
    np.testing.assert_array_equal(result['efforts'], full_result['efforts'])

    data = (pilot / 'docs/regression/CondensedWitness.bin').read_bytes()
    magic, count, dof = unpack_from('<4sii', data)
    assert magic == b'SCD1' and count == len(states) == 52 and dof == states.shape[1] - 2
    original = np.frombuffer(data, dtype='<f8', offset=12).reshape(count + 1, dof + 2)
    np.testing.assert_array_equal(original[:-1], states)
    np.testing.assert_array_equal(states, full_fields[:count])
    fraction, factor, *field = original[-1]
    assert fraction == 1.

    status, *record = (case / 'TestCondensedWitness.tsv').read_text(encoding='cp1251').strip().split('\t')
    index, peak, native_factor, error, support, support_factor, support_error, change, angle, start, end = map(float, record)
    assert status == 'OK' and index == count and abs(peak - result['factor']) < 1.e-10
    assert abs(native_factor - factor) < 1.e-10 and support == 41
    assert abs(support_factor - states[int(support) - 1, 1]) < 1.e-10
    assert 0. <= change <= .5 and .5 <= angle <= 1.
    assert 0. < start < end <= result['seconds'] < end + .1
    upper = factor + error
    lower = support_factor - support_error
    assert error > 0. and support_error > 0. and .95 * lower > upper

    api = engine['A']
    inputs = api['make'](full_case, reference, count - 1)
    model = engine['T']['model'](inputs)
    coords = model.coordinates(field, factor)
    origin = model.coordinates(states[-1, 2:], states[-1, 1])
    width = np.linalg.norm(origin[:model.n])
    row = api['inspect'](model, coords)
    assert CONDENSED['valid_state'](row, width)
    assert abs(np.linalg.norm(coords[:model.n] - origin[:model.n]) / width - change) < 1.e-9
    assert abs(model.b.axis @ (coords[:model.n] - origin[:model.n])) <= 1.e-10
    terms = CONDENSED['SENSITIVITY']['sensitivity'](model, coords)[4]
    assert abs(sum(terms) - error) < 2.e-5
    assert len(api['commit'](inputs, dict(row, accepted=True))[-1]) == count
    separate_support, separate_lower, _ = CONDENSED['left_support'](engine, full_case, reference, states, upper)
    assert separate_support == 39 and .95 * separate_lower > upper
    report = (case / 'RC_Section_NDM_execution_report.txt').read_text(encoding='utf-16')
    assert 'Проверено готовое правое плечо' in report and 'Точных восстановлений материального префикса:' in report
    print(f'{pilot.name}: λ={peak:.8f}, верхняя граница после пика {upper:.6f}, '
          f'нижняя опора {lower:.6f}, поиск {result["seconds"]:.3f} с, проверка {end - start:.3f} с')


def main():
    if not __debug__:
        raise SystemExit('Запустите Python с включёнными проверками assert.')
    with TemporaryDirectory() as working:
        root = Path(working)
        engine = GUIDE['SENS']['load'](root)
        GUIDE['BAND']['EVENT']['load_evidence'](root, 'CoupledStandardPointedFullGuided20261219.zip')
        audit = run_path(str(root / 'Checks/Replay-HollowMask21RecordedBranch20261218.py'))
        reference = root / GUIDE['REF']
        full_case = root / CONDENSED['FULL']
        full_fields = GUIDE['SENS']['DATA']['ORDER']['fields'](full_case)
        full_result, = GUIDE['read'](full_case.parent / 'Latest.json')
        load_native(root)
        verify_native(root / 'PointedCondensedWitness20261219', root, engine, audit, reference,
                      full_case, full_fields, full_result)
        verify_window(root / 'PointedCondensedWindow20261219', root, audit, reference, full_fields)


if __name__ == '__main__':
    main()
