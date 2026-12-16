"""ДЛЯ ТЕСТОВ. Сравнивает положительные квадратуры на аналитических сечениях в координатах порядка единицы."""

from math import cos, pi, sin, sqrt
from numpy import array, max as npmax, zeros
from numpy.polynomial.legendre import leggauss


def test_rectangle(x0, x1, y0, y1):
    """Точные интегралы 1, x, y, x², y² и xy для прямоугольника."""
    area = (x1 - x0) * (y1 - y0)
    x, y = (x0 + x1) / 2., (y0 + y1) / 2.
    return area * array([1., x, y, x*x + (x1-x0)**2 / 12., y*y + (y1-y0)**2 / 12., x*y])


def test_disk(x, y, radius):
    """Точные моменты полного круга относительно заданного начала."""
    return pi * radius**2 * array([1., x, y, x*x + radius**2/4., y*y + radius**2/4., x*y])


def test_rectangular_intervals(x0, x1, y0, y1):
    """Задаёт два аналитических многоугольника, включая вырез на границе."""
    return lambda x: [(y0, y1)] if x0 < x < x1 else []


def test_without(outer, inner):
    """Вычитает один внутренний или примыкающий к границе отрезок."""
    def test_intervals(x):
        result = outer(x)
        for low, high in inner(x):
            keep = []
            for a, b in result:
                if low >= b or high <= a:
                    keep.append((a, b))
                    continue
                if a < low:
                    keep.append((a, low))
                if high < b:
                    keep.append((high, b))
            result = keep
        return result

    return test_intervals


def test_circular_intervals(xc, yc, radius):
    """Находит точное пересечение вертикального среза с окружностью."""
    def test_intervals(x):
        distance = abs(x - xc)
        if distance >= radius:
            return []
        half = sqrt((radius - distance) * (radius + distance))
        return [(yc - half, yc + half)]

    return test_intervals


def test_rule(n, bands, get_intervals, mapped_arc):
    """Применяет вложенное правило Гаусса с положительными весами на точных отрезках."""
    nodes, gauss = leggauss(n)
    vertical_nodes, vertical_weights = leggauss(5)
    totals, count = zeros(6), 0
    for a, b in zip(bands, bands[1:]):
        mid, half = (b+a)/2., (b-a)/2.
        assert half > 0.
        for u, weight_x in zip(nodes, gauss):
            if mapped_arc:
                angle = pi*u/2.
                x, wx = mid + half*sin(angle), weight_x * half * pi/2. * cos(angle)
            else:
                x, wx = mid + half*u, weight_x*half
            for low, high in get_intervals(x):
                yhalf = (high-low)/2.
                assert wx > 0. and yhalf > 0.
                for v, weight_y in zip(vertical_nodes, vertical_weights):
                    y, w = (high+low)/2. + yhalf*v, yhalf * wx * weight_y
                    assert low < y < high and w > 0.
                    totals += w * array([1., x, y, x*x, y*y, x*y])
                    count += 1
    return totals, count


def test_shapes():
    outer = test_rectangular_intervals(-.6,.6,-1.,1.)
    opening = test_rectangular_intervals(-.595,.595,-.995,.995)
    notch = test_rectangular_intervals(-.44,.6,-.8,1.)
    disk = test_circular_intervals(0.,0.,1.)
    hole = test_circular_intervals(.07,.02,.89)
    return (
        ('L', [-.6,-.44,.6], test_without(outer, notch),
         test_rectangle(-.6,.6,-1.,1.) - test_rectangle(-.44,.6,-.8,1.), False),
        ('BoxThin', [-.6,-.595,.595,.6], test_without(outer, opening),
         test_rectangle(-.6,.6,-1.,1.) - test_rectangle(-.595,.595,-.995,.995), False),
        ('Circle', [-1.,1.], disk, test_disk(0.,0.,1.), True),
        ('RingEccentric', [-1.,.07-.89,.07+.89,1.], test_without(disk, hole),
         test_disk(0.,0.,1.) - test_disk(.07,.02,.89), True),
    )

def test_thin_compression_layer():
    """Проверяет чувствительность нелинейного интеграла при точной геометрической квадратуре."""
    nodes, gauss = leggauss(5)
    neutral_y = .99
    exact = (1. - neutral_y) ** 2   # Ширина 2 и линейный рост от нуля до 0,01.
    base = 2. * sum(w * max(y - neutral_y, 0.) for y, w in zip(nodes, gauss))
    height = (1. - neutral_y) / 2.
    split = 2. * sum(w * height * (height * (1. + y)) for y, w in zip(nodes, gauss))
    assert base == 0. and abs(split - exact) <= 1.e-16
    print(f'Thin compression layer: unsplit={base:.6g}, split at known boundary={split:.6g}, exact={exact:.6g}')


def main():
    for name, breaks, intervals, exact, curved in test_shapes():
        modes = (False, True) if curved else (False,)
        for mapped_arc in modes:
            for n in (5,8,12,16,24,32,48):
                approx, count = test_rule(n, breaks, intervals, mapped_arc)
                error = float(npmax(abs(approx - exact)) / exact[0])
                if n == 5 or error <= 1.e-7 or n == 48:
                    print(f'{name:14} {int(mapped_arc)} order={n:2d} nodes={count:5d} max error / area={error:.9g}')
                if error <= 1.e-7:
                    break
    test_thin_compression_layer()


if __name__ == '__main__':
    main()
