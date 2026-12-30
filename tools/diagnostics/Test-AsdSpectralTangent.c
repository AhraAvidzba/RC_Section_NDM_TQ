/* ДЛЯ ТЕСТОВ. Сверяет ABI x86 с ранее проверенной реализацией спектральной касательной. */

#include <float.h>
#include <math.h>
#include <stdint.h>
#include <stdio.h>
#include <string.h>
#include <windows.h>

typedef void (__stdcall *ReferenceTangent)(const double *, const double *, const double *,
        const double *, const double *, double *);
typedef int (__stdcall *SpectralTangent)(const double *, const double *, const double *,
        const double *, const double *, double *);

enum { principal = 3, components = 6, coefficients = components * components, cases = 1024 };

struct TangentInput {
    double elastic[principal * principal * components];
    double initial[principal];
    double nominal[principal];
    double jacobian[principal * principal];
    double projectors[principal * principal * principal];
};

static uint32_t sequence = 0x94b85ce1u;

static double sample(void)
{
    sequence = sequence * 1664525u + 1013904223u;
    return (double)(sequence >> 8) / 16777216.;
}

static void prepare(struct TangentInput *input, int index)
{
    const double shear = 5000. + 20000. * sample();
    const double lame = 7000. + 15000. * sample();
    memset(input, 0, sizeof(*input));
    for (int column = 0; column < principal; ++column) {
        for (int row = 0; row < principal; ++row) {
            input->elastic[9 * column + 4 * row] = lame + (row == column ? 2. * shear : 0.);
        }
    }
    const int first[] = {1, 2, 5};
    const int second[] = {3, 6, 7};
    for (int pair = 0; pair < principal; ++pair) {
        input->elastic[9 * (pair + 3) + first[pair]] = shear;
        input->elastic[9 * (pair + 3) + second[pair]] = shear;
    }
    const double alpha = 6. * sample();
    const double beta = 6. * sample();
    const double sa = sin(alpha), ca = cos(alpha), sb = sin(beta), cb = cos(beta);
    const double axes[][principal] = {{ca * cb, sa * cb, -sb}, {-sa, ca, 0.}, {ca * sb, sa * sb, cb}};
    const double gap = index % 8 == 0 ? 1.e-5 : .25 + 40. * sample();
    const double origin = -10. + 20. * sample();
    for (int i = 0; i < principal; ++i) {
        input->initial[i] = origin + (1 - i) * gap;
        input->nominal[i] = input->initial[i] * (.15 + .85 * sample());
        for (int j = 0; j < principal; ++j) {
            input->jacobian[i + principal * j] = .12 * (sample() - .5) + (i == j ? .25 : 0.);
            for (int k = 0; k < principal; ++k) {
                input->projectors[k + principal * (j + principal * i)] = axes[i][k] * axes[i][j];
            }
        }
    }
}

static int unchanged_on_rejection(SpectralTangent assemble, const struct TangentInput *input)
{
    double saved[coefficients], result[coefficients];
    for (int i = 0; i < coefficients; ++i) { saved[i] = (double)i + .625; }
    memcpy(result, saved, sizeof(result));
    double repeated[principal] = {input->initial[0], input->initial[0], input->initial[2]};
    if (assemble(NULL, input->initial, input->nominal, input->jacobian, input->projectors, result) ||
            assemble(input->elastic, repeated, input->nominal, input->jacobian, input->projectors, result)) {
        return 0;
    }
    /* Проверяет отказ и после выполнения вычислений при переполнении производной. */
    double excessive[principal * principal];
    for (int i = 0; i < principal * principal; ++i) { excessive[i] = DBL_MAX; }
    if (assemble(input->elastic, input->initial, input->nominal, excessive, input->projectors, result)) {
        return 0;
    }
    return memcmp(saved, result, sizeof(result)) == 0;
}

int main(int argc, char **argv)
{
    if (argc != 3) {
        fprintf(stderr, "Usage: Test-AsdSpectralTangent.exe <reference DLL> <package DLL>\n");
        return 1;
    }
    HMODULE previous = LoadLibraryA(argv[1]);
    HMODULE package = LoadLibraryA(argv[2]);
    ReferenceTangent reference = previous ? (ReferenceTangent)GetProcAddress(previous, "_NdmASDAssembleTangent@24") : NULL;
    SpectralTangent assemble = package ? (SpectralTangent)GetProcAddress(package, "_NdmSpectralTangentV1@24") : NULL;
    if (!reference || !assemble) {
        fprintf(stderr, "The x86 libraries or exported functions are missing.\n");
        return 1;
    }
    struct TangentInput input;
    for (int index = 0; index < cases; ++index) {
        double expected[coefficients], actual[coefficients];
        unsigned short incoming, outgoing;
        prepare(&input, index);
        reference(input.elastic, input.initial, input.nominal, input.jacobian, input.projectors, expected);
        __asm__ volatile("fnstcw %0" : "=m"(incoming));
        const int status = assemble(input.elastic, input.initial, input.nominal, input.jacobian, input.projectors, actual);
        __asm__ volatile("fnstcw %0" : "=m"(outgoing));
        if (status != 1 || incoming != outgoing || memcmp(expected, actual, sizeof(actual)) != 0) {
            fprintf(stderr, "Spectral tangent mismatch at input %d.\n", index + 1);
            return 1;
        }
    }
    if (!unchanged_on_rejection(assemble, &input)) {
        fprintf(stderr, "Rejected call changed the output or reported success.\n");
        return 1;
    }
    FreeLibrary(package);
    FreeLibrary(previous);
    printf("Matched %d coefficients in %d matrices. Three rejected calls preserved the output.\n",
           cases * coefficients, cases);
    return 0;
}
