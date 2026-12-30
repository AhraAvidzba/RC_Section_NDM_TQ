"""Проверяет пакетную сборку ASD по сохранённым матрицам VBA и порядку сложения вкладов."""

import argparse
import ctypes
from hashlib import sha256
import json
from pathlib import Path
from struct import Struct, pack
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[2]
FIXTURE = ROOT / 'tests/fixtures/CoupledAnnulusAssemblyCombinedX8720261222.zip'
I4, D, WORD = ctypes.c_int32, ctypes.c_double, ctypes.c_uint16
WIDE = ctypes.sizeof(ctypes.c_void_p) == 8


class Variant(ctypes.Structure):
    _fields_ = [('kind', WORD), ('padding', WORD * 3), ('datum', ctypes.c_int64)]
    if WIDE:
        _fields_.append(('extra', ctypes.c_int64))


def packets(payload):
    """Читает размеры, операторы, тензоры и эталон из ранее зафиксированного бинарного формата."""
    position = 0

    def read(format_string):
        nonlocal position
        layout = Struct('<' + format_string)
        values = layout.unpack_from(payload, position)
        position += layout.size
        return values

    while position < len(payload):
        call, point, count, stride, gradient, weight = read('5id')
        active = [read('2i') for _ in range(count)]
        operators = [read('2i2d') for _ in range(52)]
        shape = read('16d')
        tensors = list(zip(*(read('3d') for _ in range(36)), strict=True))
        before = read(f'{stride * stride}d')
        read(f'{count * 10 + 16}d')  # Архивные промежуточные проекции не являются входом библиотеки.
        expected = read(f'{stride * stride}d')
        yield dict(call=call, point=point, stride=stride, active=active, gradient=gradient, weight=weight,
                   operators=operators, shape=shape, tensors=tensors, before=before, expected=expected)


def bind_kernel(library):
    """Использует тот же Windows ABI, что VBA, включая упакованные адреса массивов."""
    callback = ctypes.WinDLL(str(library.resolve(strict=True)))
    symbol = 'NdmAssemblePointsV1' if WIDE else '_NdmAssemblePointsV1@68'
    entry = ctypes.cast(getattr(callback, symbol), ctypes.c_void_p).value
    dispatcher = ctypes.WinDLL('oleaut32').DispCallFunc
    variant_pointer = ctypes.POINTER(Variant)
    dispatcher.argtypes = [ctypes.c_void_p, ctypes.c_size_t, I4, WORD, ctypes.c_uint32, ctypes.POINTER(WORD),
                           ctypes.POINTER(variant_pointer), variant_pointer]
    dispatcher.restype = I4

    def invoke(args):
        assert callback._handle  # Объект DLL живёт столько же, сколько указатель на функцию.
        variants = [Variant(20 if WIDE and not isinstance(arg, int) else 3, (WORD * 3)(),
                            arg if isinstance(arg, int) else ctypes.addressof(arg)) for arg in args]
        kinds = (WORD * len(args))(*(argument.kind for argument in variants))
        pointers = (variant_pointer * len(args))(*(ctypes.pointer(argument) for argument in variants))
        result = Variant()
        status = dispatcher(None, entry, 4, 3, len(args), kinds, pointers, ctypes.byref(result))
        assert status == 0 and result.kind == 3, (status, result.kind)
        return I4(result.datum).value

    return invoke


def batch(rows, selected, before):
    n = len(rows)
    stride = rows[0]['stride']
    gradient = rows[0]['gradient']
    assert all(r['stride'] == stride and r['gradient'] == gradient for r in rows)
    assert all([c[:2] for c in r['operators']] == [c[:2] for c in rows[0]['operators']] for r in rows)
    active = (I4 * n)(*(len(r['active']) for r in rows))
    local, global_ = ((I4 * (52 * n))(*(value for r in rows for value in
                     [*(pair[axis] for pair in r['active']), *([0] * (52 - len(r['active'])))])) for axis in (0, 1))
    first, second = ((I4 * 52)(*(o[i] for o in rows[0]['operators'])) for i in (0, 1))
    weights = (D * n)(*(r['weight'] for r in rows))
    operators = (D * (104 * n))(*(value for r in rows for o in r['operators'] for value in o[2:4]))
    shapes = (D * (16 * n))(*(value for r in rows for value in r['shape']))
    tangents = [(D * (36 * len(selected)))(*(value for i in selected for value in rows[i - 1]['tensors'][j]))
                for j in range(3)]
    return [len(selected), n, stride, gradient, (I4 * len(selected))(*selected), active, local, global_, first, second,
            weights, operators, shapes, *tangents, (D * (stride * stride))(*before)]


def run(library):
    invoke = bind_kernel(library)
    with ZipFile(FIXTURE) as source:
        payload = source.read('Captured58/TestNativeAssemblyRounding.bin')
    rows = list(packets(payload))
    elements = 0
    for row in rows:
        args = batch([row], [1], row['before'])
        assert invoke(args) == 1
        assert bytes(args[-1]) == pack(f'<{len(row["expected"])}d', *row['expected']), (row['call'], row['point'])
        elements += len(row['expected'])

    batches = skipped = continued = 0
    for first in range(0, len(rows) - 5, 6):
        sample = rows[first:first + 6]
        for selected in ([1, 2, 3, 4, 5, 6], [1, 3, 6]):
            separately = sample[0]['before']
            for point in selected:
                one = batch([sample[point - 1]], [1], separately)
                assert invoke(one) == 1
                separately = tuple(one[-1])
            together = batch(sample, selected, sample[0]['before'])
            assert invoke(together) == 1 and bytes(together[-1]) == bytes(one[-1])
            if len(selected) == 6:
                first_batch = batch(sample, selected[:3], sample[0]['before'])
                assert invoke(first_batch) == 1
                next_batch = batch(sample, selected[3:], first_batch[-1])
                assert invoke(next_batch) == 1 and bytes(next_batch[-1]) == bytes(together[-1])
                batches += 1
                continued += 1
            else:
                skipped += 1
        for defect in ('order', 'count'):
            invalid = batch(sample, [1, 2, 3, 4, 5, 6], sample[0]['before'])
            before = bytes(invalid[-1])
            if defect == 'order':
                invalid[4][-1] = 1
            else:
                invalid[5][-1] = 53
            assert invoke(invalid) == 0 and bytes(invalid[-1]) == before
    return dict(bits=64 if WIDE else 32, archive_sha256=sha256(FIXTURE.read_bytes()).hexdigest(),
                input_sha256=sha256(payload).hexdigest(), library_sha256=sha256(library.read_bytes()).hexdigest(),
                exact_matrices=len(rows), elements=elements, exact_batches=batches, skipped_points=skipped,
                continued_batches=continued, rejected_without_mutation=2 * batches)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('library', type=Path)
    parser.add_argument('--output', type=Path)
    args = parser.parse_args()
    result = json.dumps(run(args.library), indent=2)
    if args.output:
        with args.output.open('x', encoding='utf-8') as file:
            file.write(result + '\n')
    print(result)
