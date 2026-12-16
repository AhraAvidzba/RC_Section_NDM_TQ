"""ДЛЯ ТЕСТОВ. Сравнение принятых полей в сохранённых опытах ASD без Excel и каталогов прогона."""
from hashlib import sha256
from pathlib import Path
from struct import unpack_from
import re
from zipfile import ZipFile

import numpy as np


ARCHIVES = {
    "ColdSecants": "ec655c66f6faeb97d1bb850382ae7e6a55f1623d9696119461576be4d223e620",
    "ConstraintRestart": "d01e07eefcc9b48c0b09fb60b5d620a6e04ff889976bdf958e0ffdd16004fbe2",
    "FollowControls": "b049d1146e589993ecd9d2cfb902ea5d75ff9b170c02ae5ee73fcdfd94a2047b",
}


def TestReadBranch(archive, case):
    """Читает первый запуск от нуля, включая постоянную часть, и сверяет длины полей и нагрузок."""
    stem = case + "/Branches/Branch0001."
    values = archive.read(stem + "History.bin")
    loads = archive.read(stem + "LoadTrace.bin")
    width, = unpack_from("<i", values)
    count, = unpack_from("<i", loads)
    assert width == 60 and count > 0
    fields = np.frombuffer(values, "<f8", offset=4).reshape(count, width)
    trace = np.frombuffer(loads, "<f8", offset=4).reshape(count, 2)
    assert np.isfinite(fields).all() and np.isfinite(trace).all()
    return fields, trace


def TestStrainMetric(points, operators):
    """Восстанавливает все три тензора из девяти строк деформаций и весов исходной квадратуры."""
    concrete, total = unpack_from("<ii", points)
    columns, rows = unpack_from("<ii", operators)
    assert (concrete, total, columns, rows) == (164, 184, 61, 9 * total)
    area = np.frombuffer(points, "<f8", offset=8).reshape(total, 3)[:, 2]
    raw = np.frombuffer(operators, "<f8", offset=8).reshape(total, 9, columns)
    assert np.count_nonzero(area[:concrete]) == 100 and np.all(raw[:, :, 56:] == 0.)
    tensors = np.empty((3, total, 6, 60))
    for component, lower, upper in ((0, 0, 0), (1, 1, 1), (2, 3, 4), (3, 2, 2), (4, 5, 6), (5, 7, 8)):
        tensors[0, :, component] = raw[:, lower, :60]
        tensors[2, :, component] = raw[:, upper, :60]
    # В этих файлах крайние строки заданы при z/L = ±1. В рабочем расчёте станции расположены при ±0,001.
    tensors[1] = (tensors[0] + tensors[2]) / 2.
    increment = .001 * (tensors[2] - tensors[0]) / 2.
    tensors[0] = tensors[1] - increment
    tensors[2] = tensors[1] + increment
    # Квадрат инженерного сдвига входит в свёртку тензоров с коэффициентом 1/2.
    weights = area[:, None] * np.array([1., 1., 1., .5, .5, .5]) / (3. * area.sum())
    return (tensors * np.sqrt(weights)[None, :, :, None]).reshape(-1, 60)


def TestCompare(first, second, metric, step):
    """Отделяет побайтный общий префикс от близости физических полей и измеряет шаг от указанной точки."""
    (a, la), (b, lb) = first, second
    size = min(len(a), len(b))
    length = next((i for i in range(size) if a[i].tobytes() != b[i].tobytes()
                   or la[i].tobytes() != lb[i].tobytes()), size)
    i = step - 1
    assert 0 < i < size - 1 and np.all(la[i:i+2, 0] == 1.) and np.all(lb[i:i+2, 0] == 1.)
    norm = np.linalg.norm
    print(f"Общих состояний {length}, шаг {step} → {step+1}, разность полей до шага "
          f"{norm(metric @ (a[i] - b[i])):.5g}, длины {norm(metric @ (a[i+1] - a[i])):.6g} "
          f"и {norm(metric @ (b[i+1] - b[i])):.6g}, λ {la[i+1, 1]:.7f} и {lb[i+1, 1]:.7f}")
    return length


def TestCompareColdSecants():
    """Проверяет только указанную редакцию численных опытов. Нового физического предела не устанавливает."""
    directory = Path(__file__).resolve().parents[2] / "tests" / "fixtures"
    branches = {}
    geometry = set()
    for tag, digest in ARCHIVES.items():
        path = directory / f"CoupledASD{tag}_20261216.zip"
        assert sha256(path.read_bytes()).hexdigest() == digest
        with ZipFile(path) as archive:
            for name in archive.namelist():
                if name.endswith("/Branches/Branch0001.History.bin"):
                    key = name.split("/Branches/")[0]
                    assert key not in branches
                    branches[key] = TestReadBranch(archive, key)
                if name.endswith("/Inputs/Operators.bin"):
                    geometry.add((archive.read(name.removesuffix("Operators.bin") + "Points.bin"), archive.read(name)))
    assert len(geometry) == 1
    metric = TestStrainMetric(*geometry.pop())
    # В каждой из двух независимых проб сверяем норму окна, последнего и принятого шага с прямым выводом VBA.
    probes = directory / "CoupledASDStep38MyQx_20261216.zip"
    assert sha256(probes.read_bytes()).hexdigest() == "e3b744fff84ccb67878aafbcb1093f992cca23e418699f38c5060240c3a07d13"
    with ZipFile(probes) as archive:
        for case in ("Cross20BMonotoneSecant", "Cross20BMatchedSecant"):
            fields = np.frombuffer(archive.read(case + "/History.bin"), "<f8", offset=4).reshape(38, 60)
            assert fields[:37].tobytes() == branches["MonotoneSecantFull20"][0][:37].tobytes()
            log = archive.read(case + "/FrozenFollow.txt").decode("utf-16")
            observed = {key: float(value.replace(",", ".")) for key, value in
                        re.findall(r"(span|last|moved)=([0-9.,Ee+-]+)", log)}
            measured = [np.linalg.norm(metric @ (fields[i] - fields[j])) for i, j in ((36, 33), (36, 35), (37, 36))]
            np.testing.assert_allclose(measured, [observed[key] for key in ("span", "last", "moved")],
                                       rtol=1.e-11, atol=1.e-16)
            print(case, "Длина шага в VBA и по трём станциям совпадает", measured[-1])
    pairs = [
        ("LegacyTangentFull20", "MonotoneSecantFull20", 37, 34),
        ("cold/Full16", "ReserveSecantFull16", 49, 49),
        ("cold/Full16", "MonotoneSecantFull16", 49, 58),
        ("ReserveSecantFull44", "MonotoneSecantFull44", 46, 50),
        ("ReserveSecantFull50", "MonotoneSecantFull50", 49, 49),
        ("cold/Full48", "MonotoneSecantFull48", 53, 53),
        ("cold/Full32", "MonotoneSecantFull32", 66, 67),
    ]
    for left, right, step, expected in pairs:
        print(left, right)
        length = TestCompare(branches[left], branches[right], metric, step)
        assert length == expected
    assert len(branches["cold/Full32"][0]) == 68 and len(branches["MonotoneSecantFull32"][0]) == 67


if __name__ == "__main__":
    TestCompareColdSecants()
