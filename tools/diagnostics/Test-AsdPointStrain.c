/* Проверяет геометрию, пропуск точек без веса и восстановление FPU библиотеки ASD x86. */
#include <float.h>
#include <stdio.h>
#include <string.h>
#include <windows.h>

typedef int (__stdcall *point_strain)(int, int, int, int, const double *, const double *, const double *,
        const double *, const double *, const int *, const int *, const int *, double *);

/* Выбирает режим, отличный от внутреннего режима вычислительной операции. */
static void set_control(unsigned short control)
{
    __asm__ volatile("fldcw %0" : : "m"(control));
}

/* Проверяет управляющее слово и маску накопленных исключений вызывающего потока. */
static unsigned short fpu_state(const int control)
{
    unsigned short value;
    if (control) {
        __asm__ volatile("fnstcw %0" : "=m"(value));
    } else {
        __asm__ volatile("fnstsw %0" : "=m"(value));
        value &= 0x3fu;
    }
    return value;
}

int main(int argc, char **argv)
{
    if (argc != 2) {
        return 2;
    }
    const HMODULE library = LoadLibraryA(argv[1]);
    if (!library) {
        return 3;
    }
    const point_strain compute = (point_strain)GetProcAddress(library, "_NdmPointStrainV1@52");
    if (!compute) {
        FreeLibrary(library);
        return 4;
    }
    const double x[] = {0.25, 0.}, y[] = {-0.5, 0.}, weight[] = {0.5, 0.};
    double field[] = {1., 2., 3., 4., 5., 6., 7., 8., 9., 10., 11.};
    double operators[208] = {0.};
    operators[8] = 0.125;
    operators[9] = -0.25;
    int activity[] = {7, 4};
    int local[104] = {1, 2, 3, 4, 5, 6, 7};
    int global[104] = {1, 2, 3, 4, 5, 6, 7};
    const double first[] = {0.625, -1.5, 0.75, -0.5, 2.875, -0.75, 6., 5.5, 2.75};
    double result[18], saved[18];
    for (int i = 0; i < 18; ++i) {
        result[i] = -999.;
    }
    memcpy(saved, result, sizeof(result));
    const unsigned short incoming = fpu_state(1);
    const unsigned short caller = (incoming & ~0x0f00u) | 0x0e00u;
    set_control(caller);
    const unsigned short exceptions = fpu_state(0);
    int code = 0;
    if (!compute(2, 11, 7, 1, field, x, y, weight, operators, activity, local, global, result) ||
            memcmp(first, result, sizeof(first)) || memcmp(result + 9, saved + 9, sizeof(first))) {
        code = 5;
    } else if (fpu_state(1) != caller || fpu_state(0) != exceptions) {
        code = 6;
    } else if (!compute(2, 11, 7, 0, field, x, y, weight, operators, activity, local, global, result) ||
            result[9 + 2] != 1. || result[9 + 6] != 8.) {
        code = 7;
    } else {
        memcpy(saved, result, sizeof(result));
        if (compute(2, 11, 7, 2, field, x, y, weight, operators, activity, local, global, result) ||
                compute(2, 4, 7, 1, field, x, y, weight, operators, activity, local, global, result) ||
                memcmp(saved, result, sizeof(result))) {
            code = 8;
        } else {
            global[4] = 400;
            const int invalid_index = compute(2, 11, 7, 1, field, x, y, weight, operators, activity, local, global, result);
            global[4] = 5;
            operators[8] = 16.;
            field[4] = DBL_MAX;
            if (invalid_index || compute(2, 11, 7, 1, field, x, y, weight, operators, activity, local, global, result) ||
                    fpu_state(1) != caller || fpu_state(0) != exceptions) {
                code = 9;
            }
        }
    }
    set_control(incoming);
    FreeLibrary(library);
    if (code) {
        fprintf(stderr, "Point-strain ABI check failed (%d)\n", code);
    } else {
        puts("Point-strain ABI, zero-weight points, and FPU restoration: OK");
    }
    return code;
}
