/* Пространственная касательная ASD. Порядок операций и точки округления совпадают с VBA. */

#include <_mingw.h>
#include <stddef.h>

enum { components = 6, plane_dof = 4, local_dof = 52, shape_count = 16 };


/* Промежуточные операции выражения выполняются в регистрах x87.
   Двоичное округление до double происходит только там, где VBA записывает переменную. */
#define NDM_DOT(out, a, x, b, y) do { \
    const double ndm_a = (a), ndm_x = (x), ndm_b = (b), ndm_y = (y); \
    __asm__ volatile("fldl %1\n\tfmull %2\n\tfldl %3\n\tfmull %4\n\tfaddp %%st, %%st(1)\n\tfstpl %0" \
        : "=m"(out) : "m"(ndm_a), "m"(ndm_x), "m"(ndm_b), "m"(ndm_y) : "memory"); \
} while (0)

#define NDM_SUB_PRODUCT(out, value, a, b) do { \
    const double ndm_value = (value), ndm_a = (a), ndm_b = (b); \
    __asm__ volatile("fldl %1\n\tfldl %2\n\tfmull %3\n\tfchs\n\tfaddp %%st, %%st(1)\n\tfstpl %0" \
        : "=m"(out) : "m"(ndm_value), "m"(ndm_a), "m"(ndm_b) : "memory"); \
} while (0)

/* Сложение сохраняет расширенное вычисление до записи в Double, как в VBA x86. */
#define NDM_ADD(out, a, b) do { \
    const double ndm_a = (a), ndm_b = (b); \
    __asm__ volatile("fldl %1\n\tfaddl %2\n\tfstpl %0" \
        : "=m"(out) : "m"(ndm_a), "m"(ndm_b) : "memory"); \
} while (0)

/* Проецирует строку касательной и округляет взвешенный вклад в тех же местах, что VBA. */
static double project(const double *tensor, int component, int first, int second,
        double coefficient_first, double coefficient_second, double weight)
{
    const double a = tensor[component + first * components], b = tensor[component + second * components];
    double result;
    __asm__ volatile("fldl %1\n\tfmull %2\n\tfldl %3\n\tfmull %4\n\tfaddp %%st, %%st(1)\n\tfmull %5\n\tfstpl %0"
        : "=m"(result) : "m"(a), "m"(coefficient_first), "m"(b), "m"(coefficient_second), "m"(weight) : "memory");
    return result;
}

/* Добавляет вклад одной точки и восстанавливает режим округления вызывающего потока. */
static void assemble_point(int count, int stride, int gradient_base, double weight,
        const int *active_local, const int *active_global, const int *first_component, const int *second_component,
        const double *operators, const double *shape, const double *center_tangent, const double *strain_tangent,
        const double *slope_tangent, double *assembly)
{
    int columns[local_dof];
    double center[local_dof][components], gradient[local_dof][components], slope[plane_dof][components];
    if (count < plane_dof || count > local_dof) {
        return;
    }
    unsigned short incoming_control;
    __asm__ volatile("fnstcw %0" : "=m"(incoming_control));
    const unsigned short control = (incoming_control & ~0x0f00u) | 0x0300u;
    __asm__ volatile("fldcw %0" : : "m"(control));
    for (int b = 0; b < count; ++b) {
        const int degree = active_local[b] - 1;
        const int first = first_component[degree] - 1, second = second_component[degree] - 1;
        const double coefficient_first = operators[2 * degree], coefficient_second = operators[2 * degree + 1];
        columns[b] = active_global[b] - 1;
        for (int component = 0; component < components; ++component) {
            center[b][component] = project(center_tangent, component, first, second,
                    coefficient_first, coefficient_second, weight);
        }
        for (int component = 2; component < components; ++component) {
            gradient[b][component] = project(strain_tangent, component, first, second,
                    coefficient_first, coefficient_second, weight);
        }
    }
    for (int a = 0; a < plane_dof; ++a) {
        double *row = assembly + (active_global[a] - 1) * stride;
        double *gradient_row = assembly + (gradient_base + a) * stride;
        const int first = first_component[a] - 1, second = second_component[a] - 1;
        const double coefficient_first = operators[2 * a], coefficient_second = operators[2 * a + 1];
        const int normal = a < plane_dof - 1 ? 2 : 4, shear = a < plane_dof - 1 ? 3 : 5;
        for (int component = 2; component < components; ++component) {
            slope[a][component] = project(slope_tangent, component, first, second,
                    coefficient_first, coefficient_second, weight);
        }
        for (int b = 0; b < count; ++b) {
            double center_value, gradient_value;
            NDM_DOT(center_value, coefficient_first, center[b][normal], coefficient_second, center[b][shear]);
            NDM_ADD(row[columns[b]], row[columns[b]], center_value);
            NDM_DOT(gradient_value, coefficient_first, gradient[b][normal], coefficient_second, gradient[b][shear]);
            NDM_ADD(gradient_row[columns[b]], gradient_row[columns[b]], gradient_value);
        }
    }
    for (int a = 0; a < plane_dof; ++a) {
        double *row = assembly + (gradient_base + a) * stride;
        const int first = first_component[a] - 1, second = second_component[a] - 1;
        const double coefficient_first = operators[2 * a], coefficient_second = operators[2 * a + 1];
        for (int b = 0; b < plane_dof; ++b) {
            double value;
            NDM_DOT(value, coefficient_first, slope[b][first], coefficient_second, slope[b][second]);
            NDM_ADD(row[gradient_base + b], row[gradient_base + b], value);
        }
    }
    for (int a = plane_dof; a < count; a += 3) {
        const int degree = active_local[a] - 1;
        double *row_x = assembly + (active_global[a] - 1) * stride;
        double *row_y = row_x + stride, *row_z = row_y + stride;
        const double coefficient_first = operators[2 * degree], coefficient_second = operators[2 * degree + 1];
        const double shape_value = shape[(degree - plane_dof) / 3];
        for (int b = 0; b < count; ++b) {
            const int column = columns[b];
            volatile double value;
            double dot;
            NDM_DOT(dot, coefficient_first, center[b][0], coefficient_second, center[b][3]);
            NDM_ADD(value, row_x[column], dot);
            NDM_SUB_PRODUCT(row_x[column], value, shape_value, gradient[b][4]);
            NDM_DOT(dot, coefficient_second, center[b][1], coefficient_first, center[b][3]);
            NDM_ADD(value, row_y[column], dot);
            NDM_SUB_PRODUCT(row_y[column], value, shape_value, gradient[b][5]);
            NDM_DOT(dot, coefficient_first, center[b][4], coefficient_second, center[b][5]);
            NDM_ADD(value, row_z[column], dot);
            NDM_SUB_PRODUCT(row_z[column], value, shape_value, gradient[b][2]);
        }
        for (int b = 0; b < plane_dof; ++b) {
            const int column = gradient_base + b;
            NDM_SUB_PRODUCT(row_x[column], row_x[column], shape_value, slope[b][4]);
            NDM_SUB_PRODUCT(row_y[column], row_y[column], shape_value, slope[b][5]);
            NDM_SUB_PRODUCT(row_z[column], row_z[column], shape_value, slope[b][2]);
        }
    }
    __asm__ volatile("fldcw %0" : : "m"(incoming_control));
}

/* При ошибке входа оставляет накопитель нетронутым. Вклад точек добавляется в порядке очереди. */
__declspec(dllexport) int __stdcall NdmAssemblePointsV1(int count, int point_count, int stride, int gradient_base,
        const int *points, const int *active_count, const int *active_local, const int *active_global,
        const int *first_component, const int *second_component, const double *weights,
        const double *operators, const double *shape, const double *center, const double *derivative,
        const double *slope, double *assembly)
{
    if (count < 1 || count > point_count || gradient_base < plane_dof || stride < plane_dof ||
            gradient_base > stride - plane_dof || !points || !active_count || !active_local || !active_global ||
            !first_component || !second_component || !weights || !operators || !shape || !center ||
            !derivative || !slope || !assembly) {
        return 0;
    }
    int last = 0;
    for (int k = 0; k < count; ++k) {
        const int point = points[k];
        if (point <= last || point > point_count) {
            return 0;
        }
        last = point;
        const int active = active_count[point - 1];
        if (active < plane_dof || active > local_dof || (active - plane_dof) % 3 != 0) {
            return 0;
        }
        const size_t base = (size_t)(point - 1) * local_dof;
        for (int j = 0; j < active; ++j) {
            const int local = active_local[base + j];
            const int global = active_global[base + j];
            if (local < 1 || local > local_dof || global < 1 || global > gradient_base) {
                return 0;
            }
            if (j < plane_dof && (local != j + 1 || global != j + 1)) {
                return 0;
            }
            if (first_component[local - 1] < 1 || first_component[local - 1] > components ||
                    second_component[local - 1] < 1 || second_component[local - 1] > components) {
                return 0;
            }
            if (j >= plane_dof && (j - plane_dof) % 3 == 0) {
                if (local <= plane_dof || (local - plane_dof - 1) % 3 != 0 || global > gradient_base - 2 ||
                        active_local[base + j + 1] != local + 1 || active_local[base + j + 2] != local + 2 ||
                        active_global[base + j + 1] != global + 1 || active_global[base + j + 2] != global + 2) {
                    return 0;
                }
            }
        }
    }
    for (int k = 0; k < count; ++k) {
        const size_t point = (size_t)(points[k] - 1);
        const size_t base = point * local_dof;
        const size_t values = (size_t)k * components * components;
        assemble_point(active_count[point], stride, gradient_base, weights[point], active_local + base,
                active_global + base, first_component, second_component, operators + 2 * base,
                shape + point * shape_count, center + values, derivative + values, slope + values, assembly);
    }
    return 1;
}
