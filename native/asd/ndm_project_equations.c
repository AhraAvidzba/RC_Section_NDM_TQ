/* Силовая проекция ASD с порядком присваиваний и округлением VBA x86. */

#include <float.h>
#include <limits.h>
#include <stddef.h>

#define NDM_ACCUMULATE(value, left, right) do { \
    __asm__ volatile("fldl %1\n\tfmull %2\n\tfaddl %0\n\tfstpl %0" \
        : "+m"(value) : "m"(left), "m"(right) : "memory"); \
} while (0)

#define NDM_ACCUMULATE_SCALED(value, left, right, denominator) do { \
    __asm__ volatile("fldl %1\n\tfmull %2\n\tfdivl %3\n\tfaddl %0\n\tfstpl %0" \
        : "+m"(value) : "m"(left), "m"(right), "m"(denominator) : "memory"); \
} while (0)

#define NDM_DIVIDE(value, numerator, denominator) do { \
    __asm__ volatile("fldl %1\n\tfdivl %2\n\tfstpl %0" \
        : "=m"(value) : "m"(numerator), "m"(denominator) : "memory"); \
} while (0)

enum { force_components = 6 };

/* Умножает на правую проекцию только используемую строку исходной касательной. */
static void project_right_row(int row, int size, int columns, const double *tangent,
        const double *right, const int *first, const int *last, double *reduced)
{
    for (int j = 0; j < columns; ++j) {
        double value = 0.;
        for (int degree = first[j] - 1; degree < last[j]; ++degree) {
            NDM_ACCUMULATE(value, tangent[(size_t)row * size + degree], right[(size_t)j * size + degree]);
        }
        reduced[(size_t)row * columns + j] = value;
    }
}

/* Проверяет размерности и диапазоны до первой записи. Буфер принадлежит контексту VBA. */
__declspec(dllexport) int __stdcall NdmProjectEquationsV1(int physical, int size, int columns, int with_matrix,
        double force_tolerance, double control_tolerance, const double *raw, const double *tangent,
        const double *right, const int *first, const int *last, const double *projector, const double *forces,
        double *residual, double *matrix, double *reduced, int reduced_length)
{
    if (physical <= 0 || size <= physical || size >= INT_MAX - force_components - 1 ||
            columns <= 0 || columns > size || (with_matrix != 0 && with_matrix != 1) ||
            !(force_tolerance > 0. && force_tolerance <= DBL_MAX) ||
            !(control_tolerance > 0. && control_tolerance <= DBL_MAX) || !raw || !projector || !forces || !residual ||
            (size_t)size > (size_t)-1 / sizeof(double) / (size_t)size) {
        return 0;
    }
    if (with_matrix) {
        if (!tangent || !right || !first || !last || !matrix || !reduced || reduced_length < 0 ||
                (size_t)size * columns > (size_t)reduced_length) {
            return 0;
        }
        for (int j = 0; j < columns; ++j) {
            if (first[j] == size + 1 && last[j] == 0) {
                continue;
            }
            if (first[j] <= 0 || first[j] > last[j] || last[j] > size) {
                return 0;
            }
        }
    }

    unsigned short incoming_control;
    __asm__ volatile("fnstcw %0" : "=m"(incoming_control));
    const unsigned short control = (incoming_control & ~0x0f00u) | 0x0300u;
    __asm__ volatile("fldcw %0" : : "m"(control));
    for (int row = 0; row < physical + force_components; ++row) {
        residual[row] = 0.;
        for (int i = 0; i < physical; ++i) {
            const double weight = row < physical ? projector[(size_t)i * physical + row]
                                                : forces[(size_t)(row - physical) * physical + i];
            NDM_ACCUMULATE_SCALED(residual[row], weight, raw[i], force_tolerance);
        }
    }
    NDM_DIVIDE(residual[physical + force_components], raw[size - 1], control_tolerance);
    if (with_matrix) {
        for (int i = 0; i < physical; ++i) {
            project_right_row(i, size, columns, tangent, right, first, last, reduced);
        }
        project_right_row(size - 1, size, columns, tangent, right, first, last, reduced);
        for (int row = 0; row < physical + force_components; ++row) {
            double *output = matrix + (size_t)row * columns;
            for (int j = 0; j < columns; ++j) {
                output[j] = 0.;
            }
            for (int i = 0; i < physical; ++i) {
                const double weight = row < physical ? projector[(size_t)i * physical + row]
                                                    : forces[(size_t)(row - physical) * physical + i];
                if (weight != 0.) {
                    for (int j = 0; j < columns; ++j) {
                        NDM_ACCUMULATE_SCALED(output[j], weight, reduced[(size_t)i * columns + j], force_tolerance);
                    }
                }
            }
        }
        for (int j = 0; j < columns; ++j) {
            NDM_DIVIDE(matrix[(size_t)(physical + force_components) * columns + j],
                reduced[(size_t)(size - 1) * columns + j], control_tolerance);
        }
    }
    __asm__ volatile("fldcw %0" : : "m"(incoming_control));
    return 1;
}
