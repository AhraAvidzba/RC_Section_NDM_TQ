/* Полиномиальные проекторы ASD с точками округления VBA x86. */
#include <_mingw.h>
#include <float.h>
#include <math.h>
#include <string.h>

enum { principal = 3 };
#define M(array, a, b) ((array)[(a) + principal * (b)])
#define P(array, a, b, i) ((array)[(a) + principal * ((b) + principal * (i))])

/* Округляет значение там же, где обновляется отдельная переменная VBA. */
static double add_product(double value, double a, double b)
{
    double result;
    __asm__ volatile("fldl %2\n\tfmull %3\n\tfaddl %1\n\tfstpl %0"
        : "=m"(result) : "m"(value), "m"(a), "m"(b) : "memory");
    return result;
}

static double subtract_product(double value, double a, double b)
{
    double result;
    __asm__ volatile("fldl %2\n\tfmull %3\n\tfsubrl %1\n\tfstpl %0"
        : "=m"(result) : "m"(value), "m"(a), "m"(b) : "memory");
    return result;
}

/* Обе разности корней остаются в x87 до округления их произведения. */
static double eigenvalue_denominator(double value, double left, double right)
{
    double result;
    __asm__ volatile("fldl %1\n\tfsubl %2\n\tfldl %1\n\tfsubl %3\n\tfmulp %%st, %%st(1)\n\tfstpl %0"
        : "=m"(result) : "m"(value), "m"(left), "m"(right) : "memory");
    return result;
}

/* Проверяет знак, разделение корней, полноту и идемпотентность.
   При отказе выходной буфер остаётся доступен для расчёта VBA. */
__declspec(dllexport) int __stdcall NdmPrepareProjectorsV1(
        const double *stress, const double *values, double *projectors,
        double sign_gap_ratio, double principal_gap_ratio, double tolerance)
{
    if (!stress || !values || !projectors) {
        return 0;
    }
    unsigned char environment[28];
    unsigned short incoming;
    __asm__ volatile("fnstcw %0\n\tfnstenv %1\n\tfnclex" : "=m"(incoming), "=m"(environment) : : "memory");
    const unsigned short control = (incoming & ~0x0f00u) | 0x033fu;
    __asm__ volatile("fldcw %0" : : "m"(control));
    int passed = 0;
    if (!(sign_gap_ratio > 0. && sign_gap_ratio < 1. &&
            principal_gap_ratio > 0. && principal_gap_ratio < 1. && tolerance > 0. && tolerance < 1.)) {
        goto finished;
    }
    for (int component = 0; component < 6; ++component) {
        if (!(fabs(stress[component]) <= DBL_MAX)) {
            goto finished;
        }
    }
    double magnitude = 1.;
    for (int i = 0; i < principal; ++i) {
        const double absolute = fabs(values[i]);
        if (!(absolute <= DBL_MAX)) {
            goto finished;
        }
        if (absolute > magnitude) {
            magnitude = absolute;
        }
    }
    /* В полосе округления около переключения решение принимает штатная проверка VBA. */
    const double sign_gap = sign_gap_ratio * magnitude * (1. + 8. * DBL_EPSILON);
    const double principal_gap = principal_gap_ratio * magnitude * (1. + 8. * DBL_EPSILON);
    const double quality = tolerance * (1. - 8. * DBL_EPSILON);
    for (int i = 0; i < principal; ++i) {
        if (fabs(values[i]) <= sign_gap) {
            goto finished;
        }
        for (int j = i + 1; j < principal; ++j) {
            if (fabs(values[i] - values[j]) <= principal_gap) {
                goto finished;
            }
        }
    }
    const double tensor[9] = {stress[0], stress[3], stress[4], stress[3], stress[1], stress[5], stress[4], stress[5], stress[2]};
    double squared[9];
    for (int a = 0; a < principal; ++a) {
        for (int b = a; b < principal; ++b) {
            double value = 0.;
            for (int k = 0; k < principal; ++k) {
                value = add_product(value, M(tensor, a, k), M(tensor, k, b));
            }
            M(squared, a, b) = value;
        }
    }
    double data[27];
    for (int i = 0; i < principal; ++i) {
        const int j = (i + 1) % principal, k = (j + 1) % principal;
        const double denominator = eigenvalue_denominator(values[i], values[j], values[k]);
        volatile double sum = values[j] + values[k], product = values[j] * values[k];
        for (int a = 0; a < principal; ++a) {
            for (int b = a; b < principal; ++b) {
                volatile double value = subtract_product(M(squared, a, b), sum, M(tensor, a, b));
                if (a == b) {
                    value += product;
                }
                P(data, a, b, i) = value / denominator;
                P(data, b, a, i) = P(data, a, b, i);
            }
        }
    }
    for (int a = 0; a < principal; ++a) {
        for (int b = a; b < principal; ++b) {
            volatile double sum = 0.;
            for (int i = 0; i < principal; ++i) {
                sum += P(data, a, b, i);
            }
            if (a == b) {
                sum -= 1.;
            }
            if (!(fabs(sum) <= quality)) {
                goto finished;
            }
            for (int i = 0; i < principal; ++i) {
                double value = -P(data, a, b, i);
                for (int k = 0; k < principal; ++k) {
                    value = add_product(value, P(data, a, k, i), P(data, k, b, i));
                }
                if (!(fabs(value) <= quality)) {
                    goto finished;
                }
            }
        }
    }
    memcpy(projectors, data, sizeof(data));
    passed = 1;
finished:
    __asm__ volatile("fldenv %0" : : "m"(environment) : "memory");
    return passed;
}
