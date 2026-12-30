/* Сборка спектральной касательной ASD из подготовленных проекторов. */

#include <float.h>
#include <string.h>

enum { principal_count = 3, components = 6 };

/* Индексы повторяют порядок хранения VBA. Первое измерение непрерывно. */
#define P(array, a, b, i) ((array)[(a) + principal_count * ((b) + principal_count * (i))])
#define M(array, a, b) ((array)[(a) + principal_count * (b)])
#define F(array, a, b) ((array)[(a) + components * (b)])

/* Сохраняет промежуточную сумму в регистрах x87 до округления результата VBA. */
static double mixed_dot(double a, double x, double b, double y, double c, double z)
{
    double result;
    __asm__ volatile("fldl %1\n\tfmull %2\n\tfldl %3\n\tfmull %4\n\tfaddp %%st, %%st(1)"
        "\n\tfldl %5\n\tfmull %6\n\tfaddp %%st, %%st(1)\n\tfstpl %0"
        : "=m"(result) : "m"(a), "m"(x), "m"(b), "m"(y), "m"(c), "m"(z) : "memory");
    return result;
}

static double divided_difference(double na, double nb, double ia, double ib)
{
    double result;
    __asm__ volatile("fldl %1\n\tfsubl %2\n\tfldl %3\n\tfsubl %4\n\tfdivrp %%st, %%st(1)\n\tfstpl %0"
        : "=m"(result) : "m"(na), "m"(nb), "m"(ia), "m"(ib) : "memory");
    return result;
}

static double principal_sum(double first, double second, double third)
{
    double result;
    __asm__ volatile("fldl %1\n\tfaddl %2\n\tfaddl %3\n\tfstpl %0"
        : "=m"(result) : "m"(first), "m"(second), "m"(third) : "memory");
    return result;
}

static double add_product(double value, double a, double b)
{
    double result;
    __asm__ volatile("fldl %2\n\tfmull %3\n\tfaddl %1\n\tfstpl %0"
        : "=m"(result) : "m"(value), "m"(a), "m"(b) : "memory");
    return result;
}

static double add_symmetric_product(double value, double ratio, double ab, double ba)
{
    double result;
    __asm__ volatile("fldl %3\n\tfaddl %4\n\tfmull %2\n\tfaddl %1\n\tfstpl %0"
        : "=m"(result) : "m"(value), "m"(ratio), "m"(ab), "m"(ba) : "memory");
    return result;
}

/* При отказе выходной буфер остаётся доступен для штатной сборки VBA. */
__declspec(dllexport) int __stdcall NdmSpectralTangentV1(const double *elastic,
        const double *initial, const double *nominal,
        const double *jacobian, const double *projectors, double *tangent)
{
    if (!elastic || !initial || !nominal || !jacobian || !projectors || !tangent) {
        return 0;
    }
    for (int i = 0; i < principal_count; ++i) {
        if (!(initial[i] >= -DBL_MAX && initial[i] <= DBL_MAX) ||
                !(nominal[i] >= -DBL_MAX && nominal[i] <= DBL_MAX)) {
            return 0;
        }
        for (int j = 0; j < i; ++j) {
            if (initial[i] == initial[j]) {
                return 0;
            }
        }
    }
    unsigned short incoming_control;
    __asm__ volatile("fnstcw %0" : "=m"(incoming_control));
    const unsigned short control = (incoming_control & ~0x0f00u) | 0x0300u;
    __asm__ volatile("fldcw %0" : : "m"(control));

    double result[components * components];
    double ratios[9];
    for (int i = 0; i < 2; ++i) {
        for (int j = i + 1; j < principal_count; ++j) {
            M(ratios, i, j) = divided_difference(nominal[i], nominal[j], initial[i], initial[j]);
        }
    }
    for (int column = 0; column < components; ++column) {
        volatile double projected[27] = {0.0};
        volatile double principal_increment[3], derivative[9] = {0.0}, mixed[9];
        for (int b = 0; b < principal_count; ++b) {
            int component = b;
            if (column >= 3) {
                const int first = column == 5 ? 1 : 0;
                const int second = column - (column == 5 ? 3 : 2);
                if (b == first) { component = second; }
                else if (b == second) { component = first; }
                else { continue; }
            }
            const double coefficient = P(elastic, component, b, column);
            for (int i = 0; i < principal_count; ++i) {
                for (int a = 0; a < principal_count; ++a) {
                    P(projected, a, b, i) = P(projectors, a, component, i) * coefficient;
                }
            }
        }
        for (int i = 0; i < principal_count; ++i) {
            principal_increment[i] = principal_sum(P(projected, 0, 0, i), P(projected, 1, 1, i), P(projected, 2, 2, i));
        }
        for (int a = 0; a < principal_count; ++a) {
            for (int b = a; b < principal_count; ++b) {
                M(derivative, a, b) = 0.0;
            }
        }
        for (int i = 0; i < principal_count; ++i) {
            volatile double value = 0.0;
            for (int j = 0; j < principal_count; ++j) {
                value = add_product(value, M(jacobian, i, j), principal_increment[j]);
            }
            for (int a = 0; a < principal_count; ++a) {
                for (int b = a; b < principal_count; ++b) {
                    M(derivative, a, b) = add_product(M(derivative, a, b), value, P(projectors, a, b, i));
                }
            }
        }
        for (int i = 0; i < 2; ++i) {
            for (int j = i + 1; j < principal_count; ++j) {
                const double ratio = M(ratios, i, j);
                for (int b = 0; b < principal_count; ++b) {
                    for (int a = 0; a < principal_count; ++a) {
                        M(mixed, a, b) = mixed_dot(P(projected, a, 0, i), P(projectors, 0, b, j),
                            P(projected, a, 1, i), P(projectors, 1, b, j), P(projected, a, 2, i), P(projectors, 2, b, j));
                    }
                }
                for (int a = 0; a < principal_count; ++a) {
                    for (int b = a; b < principal_count; ++b) {
                        M(derivative, a, b) = add_symmetric_product(M(derivative, a, b), ratio, M(mixed, a, b), M(mixed, b, a));
                    }
                }
            }
        }
        for (int i = 0; i < principal_count; ++i) { F(result, i, column) = M(derivative, i, i); }
        F(result, 3, column) = M(derivative, 0, 1);
        F(result, 4, column) = M(derivative, 0, 2);
        F(result, 5, column) = M(derivative, 1, 2);
    }
    __asm__ volatile("fldcw %0" : : "m"(incoming_control));
    for (int i = 0; i < components * components; ++i) {
        if (!(result[i] >= -DBL_MAX && result[i] <= DBL_MAX)) {
            return 0;
        }
    }
    memcpy(tangent, result, sizeof(result));
    return 1;
}
