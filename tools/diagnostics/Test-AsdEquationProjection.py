"""Проверяет проекцию ASD по независимому округлению и атомарность отказов Windows ABI."""

import argparse
import ctypes
from fractions import Fraction
from pathlib import Path
from random import Random
from runpy import run_path
from struct import pack, unpack


ABI = run_path(str(Path(__file__).with_name('Test-AsdAssemblyKernel.py')))
Variant, I4, WORD, WIDE = (ABI[name] for name in ('Variant', 'I4', 'WORD', 'WIDE'))
DOUBLE = ctypes.c_double


def extended_round(value):
    """Округляет точное рациональное значение к 64-разрядной значащей части x87."""
    if not value:
        return value
    numerator, denominator = abs(value.numerator), value.denominator
    exponent = numerator.bit_length() - denominator.bit_length()
    below = numerator < denominator << exponent if exponent >= 0 else numerator << -exponent < denominator
    shift = 63 - exponent + int(below)
    normalized_n = numerator << shift if shift >= 0 else numerator
    normalized_d = denominator if shift >= 0 else denominator << -shift
    rounded, remainder = divmod(normalized_n, normalized_d)
    if 2 * remainder > normalized_d or (2 * remainder == normalized_d and rounded % 2 == 1):
        rounded += 1
    if value < 0:
        rounded = -rounded
    return Fraction(rounded, 1 << shift) if shift >= 0 else Fraction(rounded << -shift)


def accumulate(total, weight, value, divisor=None):
    term = extended_round(Fraction(weight) * Fraction(value))
    if divisor is not None:
        term = extended_round(term / Fraction(divisor))
    return float(extended_round(Fraction(total) + term))


def divide(value, divisor):
    return float(extended_round(Fraction(value) / Fraction(divisor))) if value else value


def reference(physical, size, columns, force_tol, control_tol, raw, tangent, right, first, last, projector, forces):
    """Вычисляет исходный порядок слагаемых по столбцовому расположению VBA."""
    residual = []
    matrix = []
    used_rows = (*range(physical), size-1)
    reduced = {}
    for row in used_rows:
        values = []
        for column in range(columns):
            value = 0.
            for degree in range(first[column]-1, last[column]):
                value = accumulate(value, tangent[row*size+degree], right[column*size+degree])
            values.append(value)
        reduced[row] = values
    for row in range(physical+6):
        weights = (projector[i*physical+row] for i in range(physical)) if row < physical \
            else (forces[(row-physical)*physical+i] for i in range(physical))
        total, result_row = 0., [0.]*columns
        for i, weight in enumerate(weights):
            total = accumulate(total, weight, raw[i], force_tol)
            if weight:
                result_row = [accumulate(value, weight, term, force_tol)
                              for value,term in zip(result_row,reduced[i],strict=True)]
        residual.append(total)
        matrix.extend(result_row)
    residual.append(divide(raw[-1],control_tol))
    matrix.extend(divide(value,control_tol) for value in reduced[size-1])
    return pack(f'<{len(residual)}d',*residual), pack(f'<{len(matrix)}d',*matrix)


def connect(path):
    dll = ctypes.WinDLL(str(path.resolve(strict=True)))
    name = 'NdmProjectEquationsV1' if WIDE else '_NdmProjectEquationsV1@76'
    entry = ctypes.cast(getattr(dll,name),ctypes.c_void_p).value
    dispatch = ctypes.WinDLL('oleaut32').DispCallFunc
    pointer = ctypes.POINTER(Variant)
    dispatch.argtypes = [ctypes.c_void_p,ctypes.c_size_t,I4,WORD,I4,ctypes.POINTER(WORD),ctypes.POINTER(pointer),pointer]
    dispatch.restype = I4

    def invoke(arguments):
        assert dll._handle
        envelopes = []
        for argument in arguments:
            if isinstance(argument,float):
                kind,payload = 5,unpack('<q',pack('<d',argument))[0]
            elif isinstance(argument,int):
                kind,payload = 3,argument
            else:
                kind = 20 if WIDE else 3
                payload = 0 if argument is None else ctypes.addressof(argument)
            envelopes.append(Variant(kind,(WORD*3)(),payload))
        types = (WORD*len(arguments))(*(item.kind for item in envelopes))
        pointers = (pointer*len(arguments))(*(ctypes.pointer(item) for item in envelopes))
        reply = Variant()
        assert dispatch(None,entry,4,3,len(arguments),types,pointers,ctypes.byref(reply)) == 0
        assert reply.kind == 3
        return reply.datum & 0xFFFFFFFF

    return invoke


def run(path):
    invoke = connect(path)
    generator = Random(48592)

    def doubles(count):
        return [(generator.random()-.5) * 2.**generator.randint(-17,11) if generator.randrange(4) else 0.
                for _ in range(count)]

    def vector(values):
        return (DOUBLE*len(values))(*values)

    compared = failures = 0
    for physical in (2,4,7,12,16):
        size = physical+3
        columns = physical-1
        for state in range(4):
            first = [max(1,generator.randrange(1,size)) for _ in range(columns)]
            last = [generator.randrange(start,size+1) for start in first]
            if state == 0:
                first[-1],last[-1] = size+1,0
            force_tol = .000711 + generator.random()*3.
            control_tol = .37 + generator.random()*5.
            raw, tang = doubles(size), doubles(size*size)
            if state == 1:
                raw[-1] = -0.
            right, proj, forces = doubles(size*columns), doubles(physical*physical), doubles(physical*6)
            expected_residual, expected_matrix = reference(physical,size,columns,force_tol,control_tol,
                                    raw,tang,right,first,last,proj,forces)
            rows = physical+7
            args = [physical,size,columns,1,force_tol,control_tol,vector(raw),vector(tang),vector(right),
                    (I4*columns)(*first),(I4*columns)(*last),vector(proj),vector(forces),
                    vector([113.]*rows),vector([64.]*(rows*columns)),vector([17.]*(size*columns)),size*columns]
            assert invoke(args) == 1
            assert bytes(args[13]) == expected_residual and bytes(args[14]) == expected_matrix
            compared += rows + rows*columns
            reading = args.copy()
            reading[3] = 0
            reading[7:11] = [None]*4
            reading[13:17] = [vector([14.]*rows),None,None,0]
            assert invoke(reading) == 1 and bytes(reading[13]) == expected_residual
            compared += rows
            unchanged = tuple(map(bytes,args[13:16]))
            for index,replacement in ((3,-1),(4,0.),(5,float('nan')),(6,None),(14,None),(16,size*columns-1),
                                      (10,(I4*columns)(*[size+1]*columns))):
                bad = args.copy()
                bad[index] = replacement
                assert invoke(bad) == 0
                assert tuple(map(bytes,args[13:16])) == unchanged
                failures += 1
    print(f'{compared} значений совпали побайтно. В {failures} отказах выходы не изменились.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('library', type=Path)
    run(parser.parse_args().library)
