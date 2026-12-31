/* Пакетная кинематика сечения ASD с точками округления VBA x86. */
#include <_mingw.h>
#include <float.h>
#include <stddef.h>

enum { local_dof = 52, plane_dof = 4, stride = 9 };

static double add_product(double base, double a, double b)
{
    double result;
    __asm__ volatile("fldl %1\n\tfldl %2\n\tfmull %3\n\tfaddp %%st, %%st(1)\n\tfstpl %0"
        : "=m"(result) : "m"(base), "m"(a), "m"(b));
    return result;
}

static double add_pair(double base, double a, double b, double c, double d)
{
    double result;
    __asm__ volatile("fldl %1\n\tfldl %2\n\tfmull %3\n\tfaddp %%st, %%st(1)\n\t"
                     "fldl %4\n\tfmull %5\n\tfaddp %%st, %%st(1)\n\tfstpl %0"
        : "=m"(result) : "m"(base), "m"(a), "m"(b), "m"(c), "m"(d));
    return result;
}

/* Допустимый буфер содержит 6 центральных деформаций и производные zz, xz, yz на точку.
   Если вызов вернул 0, владелец буфера вычисляет все деформации обычной процедурой VBA. */
__declspec(dllexport) int __stdcall NdmPointStrainV1(int count, int field_count, int gradient_base, int only_weighted,
        const double *field, const double *x, const double *y, const double *weights, const double *operators,
        const int *active_count, const int *active_local, const int *active_global, double *strains)
{
    if (count < 1 || gradient_base < plane_dof || field_count < plane_dof * 2 ||
            gradient_base > field_count - plane_dof || (only_weighted != 0 && only_weighted != 1) ||
            (size_t)count > (size_t)-1 / (sizeof(double) * 2 * local_dof) ||
            !field || !x || !y || !weights || !operators || !active_count || !active_local || !active_global || !strains) {
        return 0;
    }
    unsigned char environment[28];
    unsigned short incoming;
    __asm__ volatile("fnstcw %0\n\tfnstenv %1\n\tfnclex" : "=m"(incoming), "=m"(environment) : : "memory");
    const unsigned short control = (incoming & ~0x0f00u) | 0x033fu;
    __asm__ volatile("fldcw %0" : : "m"(control));
    int success = 0;
    for (int point = 0; point < count; ++point) {
        if (only_weighted && weights[point] == 0.) {
            continue;
        }
        const double px = x[point], py = y[point];
        double *strain = strains + stride * point;
        const double *op = operators + (2 * local_dof) * point;
        const int *local = active_local + local_dof * point;
        const int *global = active_global + local_dof * point;
        const int slots = active_count[point];
        if (slots < plane_dof || slots > local_dof || (slots - plane_dof) % 3 != 0) {
            goto finished;
        }
        strain[0] = 0.;
        strain[1] = 0.;
        strain[2] = add_pair(field[0], py, field[1], px, field[2]);
        strain[3] = 0.;
        strain[4] = -py * field[3];
        strain[5] = px * field[3];
        for (int slot = plane_dof; slot < slots; slot += 3) {
            if (global[slot] <= plane_dof || global[slot] > gradient_base - 2 ||
                    local[slot] <= plane_dof || local[slot] > local_dof - 2) {
                goto finished;
            }
            const int degree = global[slot] - 1;
            const int index = 2 * (local[slot] - 1);
            const double gx = op[index], gy = op[index + 1];
            const double u = field[degree], v = field[degree + 1], w = field[degree + 2];
            strain[0] = add_product(strain[0], gx, u);
            strain[1] = add_product(strain[1], gy, v);
            strain[3] = add_pair(strain[3], gy, u, gx, v);
            strain[4] = add_product(strain[4], gx, w);
            strain[5] = add_product(strain[5], gy, w);
        }
        strain[6] = add_pair(field[gradient_base], py, field[gradient_base + 1], px, field[gradient_base + 2]);
        strain[7] = -py * field[gradient_base + 3];
        strain[8] = px * field[gradient_base + 3];
        for (int component = 0; component < stride; ++component) {
            if (!(strain[component] <= DBL_MAX && strain[component] >= -DBL_MAX)) {
                goto finished;
            }
        }
    }
    success = 1;
finished:
    __asm__ volatile("fldenv %0" : : "m"(environment) : "memory");
    return success;
}
