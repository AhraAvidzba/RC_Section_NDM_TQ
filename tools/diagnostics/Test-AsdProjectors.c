/* Проверяет спектральные проекторы ASD, контракт отказа и окружение FPU в Windows x86. */
#include <float.h>
#include <stdio.h>
#include <string.h>
#include <windows.h>

typedef int (__stdcall *prepare_projectors)(const double *, const double *, double *, double, double, double);

/* Выбирает режим, отличный от внутреннего режима вычислительной операции. */
static void set_control(unsigned short control)
{
    __asm__ volatile("fldcw %0" : : "m"(control));
}

/* Читает управляющее слово или признаки исключений вызывающего потока. */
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

/* Сверяет 27 коэффициентов со снимком VBA и проверяет запасной путь на особых входах. */
static int verify(prepare_projectors compute, const double *fixture)
{
    const double sign = 1.e-10, separation = 1.e-5, quality = 1.e-7;
    double result[27], saved[27];
    const unsigned short control = fpu_state(1), exceptions = fpu_state(0);
    if (!compute(fixture, fixture + 6, result, sign, separation, quality) ||
            memcmp(fixture + 9, result, sizeof(result))) {
        return 6;
    }
    if (fpu_state(1) != control || fpu_state(0) != exceptions) {
        return 7;
    }
    double tensor[] = {3., 2., -1., 0., 0., 0.};
    double roots[] = {3., 2., -1.};
    if (!compute(tensor, roots, result, sign, separation, quality)) {
        return 8;
    }
    for (int i = 0; i < 3; ++i) {
        for (int b = 0; b < 3; ++b) {
            for (int a = 0; a < 3; ++a) {
                if (result[a + 3 * (b + 3 * i)] != (a == b && a == i ? 1. : 0.)) {
                    return 9;
                }
            }
        }
    }
    memcpy(saved, result, sizeof(saved));
    tensor[1] = roots[1] = 3.e-10;
    if (compute(tensor, roots, result, sign, separation, quality)) {
        return 10;
    }
    tensor[1] = roots[1] = 3.;
    if (compute(tensor, roots, result, sign, separation, quality)) {
        return 11;
    }
    tensor[1] = roots[1] = 2.;
    tensor[0] = DBL_MAX;
    if (compute(tensor, roots, result, sign, separation, quality) ||
            compute(fixture, fixture + 6, result, sign, separation, 0.) ||
            compute(NULL, roots, result, sign, separation, quality) ||
            memcmp(saved, result, sizeof(saved))) {
        return 12;
    }
    if (fpu_state(1) != control || fpu_state(0) != exceptions) {
        return 13;
    }
    return 0;
}

/* Получает проверенную библиотеку и двоичный пример с полями VBA. */
int main(int argc, char **argv)
{
    if (argc != 3) {
        return 2;
    }
    FILE *source = fopen(argv[2], "rb");
    if (!source) {
        return 3;
    }
    double fixture[63];
    const size_t count = fread(fixture, sizeof(double), 63, source);
    fclose(source);
    if (count != 63) {
        return 3;
    }
    const HMODULE library = LoadLibraryA(argv[1]);
    if (!library) {
        return 4;
    }
    const prepare_projectors compute = (prepare_projectors)GetProcAddress(library, "_NdmPrepareProjectorsV1@36");
    if (!compute) {
        FreeLibrary(library);
        return 5;
    }
    const unsigned short incoming = fpu_state(1);
    set_control((incoming & ~0x0f00u) | 0x0e00u);
    const int code = verify(compute, fixture);
    set_control(incoming);
    FreeLibrary(library);
    if (code) {
        fprintf(stderr, "ASD projector verification failed (%d)\n", code);
    } else {
        puts("ASD projectors: 27 exact coefficients, three diagonal projectors, fallback and FPU restoration verified.");
    }
    return code;
}
