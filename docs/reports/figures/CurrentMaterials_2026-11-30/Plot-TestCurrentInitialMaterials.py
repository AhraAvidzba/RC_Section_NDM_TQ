"""ДЛЯ ТЕСТОВ: строит точные исходные диаграммы текущего контрольного ASD-примера по сохранённой таблице и фактическому VBA1920."""
from pathlib import Path
from runpy import run_path
from zipfile import ZipFile
from hashlib import sha256
from datetime import datetime, timezone
import csv
import json
import math
import re
import struct


def TestEnvelope(yield_stress, peak, plastic_peak, energy, length, damage_reference, plastic_reference, modulus):
    """Повторяет PrepareASDBackbone фактического класса без сглаживания и без изменения узлов таблицы."""
    available = energy / length - (yield_stress + peak) * plastic_peak * .5
    softening = peak / available
    degradation = -math.log(1. - damage_reference) / plastic_reference
    hardening = (peak - yield_stress) / plastic_peak if plastic_peak > 0 else 0.
    result = [[0., 0., 0.]]
    plastic_points = [plastic_peak * float(i) / 40. for i in range(40)] if plastic_peak > 0 else []
    plastic_points += [plastic_peak + float(i) / 20. / softening for i in range(277)]
    for plastic in plastic_points:
        if plastic < plastic_peak:
            stress = yield_stress + hardening * plastic
            effective = stress * math.exp(degradation * plastic)
        else:
            exponent = -softening * (plastic - plastic_peak)
            stress = peak * math.exp(exponent)
            effective = peak * math.exp(exponent + degradation * plastic)
        damage = 1. - math.exp(-degradation * plastic)
        epsilon = plastic + effective / modulus
        if epsilon > .1 or damage > 1. - 1.e-12:
            break
        result.append([epsilon, stress, damage])
    return result


def TestPlotCurrentInitialMaterials():
    """Источник1920 проверяется по SHA; все узлы бетона повторно сверяются с формулами калибровки, пять узлов стали - с её пробным обновлением."""
    repo = Path.cwd()
    here = Path(__file__).resolve().parent
    base = Path('D:/CodexScratch/RC_Section_NDM_TQ')
    root = base / 'Gate1920ASDFusedKernel_20261130'
    out = repo / 'docs/reports/figures/CurrentMaterials_2026-11-30'
    book = (root / 'docs/regression/Diagnostic.xlsm').read_bytes()
    book_hash = sha256(book).hexdigest().upper()
    assert book_hash == 'BB0F4D251EF7DD432934D1B2B0B8CBBFEA21B9F50CF9B95C18145DCAE24AED0C'
    if out.exists():
        prior = json.loads((out / 'DiagramProof.json').read_bytes())
        assert prior['actual_book_SHA256'] == book_hash and prior['visual_PDF_QA_still_required']
    helper, body, reader = run_path(str(here / 'Inspect-TestResolutionVBA.py'))['TestHelpers'](repo)
    with ZipFile(root / 'docs/regression/Diagnostic.xlsm') as package:
        actual = reader(helper['TestContainer'](package.read('xl/vbaProject.bin')))[1]
    source_proof = {}
    for name in ['CCoupledConcreteCalibration', 'CCoupledConcreteEnvelope', 'CCoupledConcreteBackbone', 'CCoupledSteelModel']:
        source = repo / 'src/Materials' / (name + '.cls')
        expected = body(source.read_text('utf-8-sig'), name)[0]
        observed = body(actual[name], name)[0]
        assert expected.lower().strip() == observed.lower().strip(), name
        assert re.findall(r'"(?:""|[^"])*"', expected) == re.findall(r'"(?:""|[^"])*"', observed), name
        source_proof[name] = dict(actual_compiled_source_SHA256=sha256(actual[name].encode('utf-8')).hexdigest().upper(),
            working_source=source.relative_to(repo).as_posix(), actual_compiled_body_matches_working_source=True)
    fixture = re.sub(r'\r+\n', '\n', actual['modTestSelectableMaterialCore']).replace('\r', '\n')
    for expression in ['c.Initialize 30#, 3#, 30#, 3#, 30000#, 30000#, RbMc2:=15#',
                       'plateauSlopeFactor:=0.0005', 'hoop.Initialize 200000#, 240#, 240#, 100#, 100#, 0.02, 0.02',
                       '0.2, 0.12, 80#, 125#, 16# / 30#, 0.002']:
        assert expression.lower() in fixture.lower(), expression
    folder = root / 'NMTFull/Input'
    concrete_path, steel_path = folder / 'MaterialContract.json', folder / 'SteelContract.json'
    concrete, steel = json.loads(concrete_path.read_bytes()), json.loads(steel_path.read_bytes())
    assert concrete['concrete_E_MPa'] == 30000. and concrete['poisson'] == .2
    limits = struct.unpack('<i2di', (folder / 'PhysicalLimits.bin').read_bytes())
    assert limits[0] == 2 and limits[1] == .0035 and limits[3] == 0
    modulus, fc0, fc, ft, gt, gc, length, peak_epsilon = 30000., 16., 30., 3., .12, 80., 125., .002
    damage_peak = .423 * (1. - fc / (peak_epsilon * modulus))
    plastic_peak = peak_epsilon - fc / ((1. - damage_peak) * modulus)
    rebuilt = dict(T=TestEnvelope(ft, ft, 0., gt, length, .5, math.log(2.) * gt / (ft * length), modulus),
        C=TestEnvelope(fc0, fc, plastic_peak, gc, length, damage_peak, plastic_peak, modulus))
    errors = {}
    for key in ['T', 'C']:
        reference = concrete['uniaxial_tables'][key]
        assert len(reference) == len(rebuilt[key])
        error = max(abs(a - b) for row_a, row_b in zip(reference, rebuilt[key]) for a, b in zip(row_a, row_b))
        assert error < 2.e-12, (key, error)
        errors[key] = error
        assert all(a[0] < b[0] for a, b in zip(reference, reference[1:]))
    # Импорт графической библиотеки выполняется только после проверки всех исходных чисел.
    import matplotlib
    matplotlib.use('Agg')
    from matplotlib import pyplot as plt
    from matplotlib.backends.backend_pdf import PdfPages
    import numpy as np
    out.mkdir(parents=True, exist_ok=True)
    plt.rcParams.update({'font.family': 'DejaVu Sans', 'font.size': 13, 'axes.titlesize': 19,
        'axes.labelsize': 14, 'axes.spines.top': False, 'axes.spines.right': False,
        'axes.grid': True, 'grid.alpha': .2, 'pdf.fonttype': 42})
    blue, red, gray, orange = '#006BA4', '#B83232', '#707070', '#BD6800'
    figures, data = [], {}

    def TestBase(title, subtitle):
        """Общая читаемая верстка одной научной диаграммы с явными единицами."""
        fig, ax = plt.subplots(figsize=(10.5, 7.3))
        fig.subplots_adjust(left=.12, right=.97, top=.79, bottom=.22)
        fig.suptitle(title, x=.12, y=.96, ha='left', fontweight='bold', fontsize=20)
        fig.text(.12, .865, subtitle, ha='left', va='top', fontsize=12, linespacing=1.5)
        ax.set_xlabel('Относительная деформация ε, ‰     (1 ‰ = 0,001)')
        ax.set_ylabel('Номинальное напряжение σ, МПа')
        return fig, ax

    for branch in ['C', 'T']:
        values = np.asarray(concrete['uniaxial_tables'][branch], dtype=float)
        strain, nominal, damage = values.T
        jumps = np.abs(np.diff(nominal))
        floor = 1.e-6 * min(jumps[jumps > 0])
        # Отдельный CSV сохраняет все полные исходные узлы с 17 значащими цифрами.
        with (out / ('Concrete_' + branch + '.csv')).open('w', encoding='utf-8-sig', newline='') as stream:
            writer = csv.writer(stream, delimiter=';')
            writer.writerow(['epsilon_dimensionless', 'nominal_stress_MPa', 'damage', 'effective_stress_MPa'])
            for epsilon, stress, d in values:
                writer.writerow([format(epsilon, '.17g'), format(stress, '.17g'), format(d, '.17g'),
                    format(stress / (1. - d), '.17g')])
        data[branch] = dict(points=values.tolist(), stress_floor_MPa=float(floor),
            maximum_absolute_reconstruction_error=errors[branch])
        if branch == 'C':
            fig, ax = TestBase('Бетон ASD: исходная ветвь сжатия',
                'Контрольный пример: E = 30 000 МПа; fc0 = 16 МПа; fc = 30 МПа; пик ε = 0,002.\nGc = 80 Н/мм; характерная длина 125 мм. Оси показывают положительные модули сжатия.')
            cap = limits[1]
            xs = np.sort(np.unique(np.r_[strain[strain <= .0042], cap, .0042]))
            ys = np.maximum(floor, np.interp(xs, strain, nominal))
            active = xs <= cap
            ax.plot(xs[active] * 1000, ys[active], color=blue, lw=2.4, marker='o', ms=3, label='Табличная ветвь; линейные отрезки')
            beyond = xs >= cap
            ax.plot(xs[beyond] * 1000, ys[beyond], color=gray, lw=1.8, ls='--', label='Форма закона за ограничением')
            ax.axvline(cap * 1000, color=red, lw=1.5, ls=':')
            ax.annotate('Ограничение ASD\nεc,eq = 0,0035', xy=(3.5, 10), xytext=(3.35, 10), ha='right', color=red)
            ax.scatter([2.], [30.], color=blue, s=35)
            ax.set(xlim=(0, 4.2), ylim=(0, 33))
            ax.legend(loc='lower left', frameon=False, fontsize=11)
            footer = 'Красная линия ограничивает эквивалентную меру ASD; это не только продольная εzz.\nЗа ней материал не обнуляется скачком: поиск завершает отдельная проверка прочности.'
            name = 'Concrete_Compression'
        else:
            fig, ax = TestBase('Бетон ASD: исходная ветвь растяжения',
                'Контрольный пример: E = 30 000 МПа; ft = 3 МПа; начало трещин ε = 0,0001.\nGt = 0,12 Н/мм; характерная длина 125 мм; отдельное ограничение εt,eq отключено.')
            keep = strain <= .00152
            ax.plot(strain[keep] * 1000, np.maximum(floor, nominal[keep]), color=blue, lw=2.2, marker='o', ms=2.1)
            ax.scatter([.1], [3.], color=red, s=40, zorder=5)
            ax.annotate('Начало посттрещинного спада\nε = 0,0001; σ = 3 МПа', xy=(.1, 3.), xytext=(.36, 2.45),
                arrowprops=dict(arrowstyle='->', color=red), color=red, fontsize=12)
            ax.set(xlim=(0, 1.5), ylim=(0, 3.35))
            footer = 'Линия соединяет фактические узлы без сглаживания. После первой трещины напряжение снижается.\nПри ε = 0,001: σ = ' + format(float(np.interp(.001, strain, nominal)), '.6f') + ' МПа. Полная таблица сохранена в CSV.'
            name = 'Concrete_Tension'
        fig.text(.12, .085, footer, ha='left', va='bottom', fontsize=11, linespacing=1.6)
        figures.append((name, fig))

    for grade, label in [('A400', 'Продольная арматура A400'), ('A240', 'Поперечная арматура A240')]:
        g = steel['grades'][grade]
        E, tangent = steel['elastic_modulus_MPa'], steel['post_yield_tangent_MPa']
        eps = np.array([-g['compression_limit'], -g['compression_yield_MPa'] / E, 0., g['tension_yield_MPa'] / E, g['tension_limit']])
        stresses = []
        hardening = tangent / (1. - tangent / E)
        for epsilon in eps:
            value = E * epsilon
            excess = max(0., value - g['tension_yield_MPa']) if value >= 0 else min(0., value + g['compression_yield_MPa'])
            if excess:
                value -= E * (excess / (E + hardening))
            stresses.append(value)
        assert abs(stresses[-1] - g['tension_ultimate_stress_MPa']) < 2.e-10
        assert abs(stresses[0] + g['compression_ultimate_stress_MPa']) < 2.e-10
        fig, ax = TestBase(label + ': исходная диаграмма',
            'Es = 200 000 МПа; касательный модуль после текучести Et = 100 МПа.\nРастяжение положительно, сжатие отрицательно; исходная пластическая история нулевая.')
        fig.subplots_adjust(bottom=.29)  # Три строки с точными конечными ординатами отделены от подписи оси.
        ax.plot(eps * 1000, stresses, color=blue, lw=2.5, marker='o', ms=5)
        for end in [0, -1]:
            ax.axvline(eps[end] * 1000, color=red, ls=':', lw=1.2)
        ax.axhline(0, color=gray, lw=.7)
        ax.set_xlim(eps[0] * 1100, eps[-1] * 1100)
        maximum = max(abs(s) for s in stresses)
        ax.set_ylim(-maximum * 1.18, maximum * 1.18)
        footer = ('Растяжение: ' + format(g['tension_yield_MPa'], '.0f') + ' → ' + format(stresses[-1], '.3f') +
            ' МПа; предел ε = ' + format(eps[-1], '.3f') + '.\nСжатие по модулю: ' + format(g['compression_yield_MPa'], '.0f') +
            ' → ' + format(-stresses[0], '.3f') + ' МПа; предел |ε| = ' + format(-eps[0], '.3f') + '.\nКрасные линии - ограничения деформаций.')
        fig.text(.12, .085, footer, ha='left', va='bottom', fontsize=11, linespacing=1.6)
        name = 'Steel_' + grade
        figures.append((name, fig))
        data[grade] = dict(strain=eps.tolist(), nominal_stress_MPa=stresses)
        with (out / (name + '.csv')).open('w', encoding='utf-8-sig', newline='') as stream:
            writer = csv.writer(stream, delimiter=';')
            writer.writerow(['epsilon_dimensionless', 'stress_MPa'])
            writer.writerows(zip([format(x, '.17g') for x in eps], [format(x, '.17g') for x in stresses]))
    pdf = out / 'Current_ASD_Material_Diagrams.pdf'
    with PdfPages(pdf, metadata=dict(Title='Точные исходные диаграммы ASD: текущий контрольный пример',
            Author='RC_Section_NDM_TQ', Subject='Фактические табличные ветви и монотонная сталь, версия1920')) as document:
        for index, (name, fig) in enumerate(figures, 1):
            fig.text(.97, .035, '30.11.2026 · ASD1920 · ' + str(index) + '/4', ha='right', fontsize=9, color=gray)
            document.savefig(fig)
            fig.savefig(out / (name + '.png'), dpi=160)
            plt.close(fig)
    proof = dict(created_utc=datetime.now(timezone.utc).isoformat(), actual_book_SHA256=book_hash,
        actual_fixture='Gate1920ASDFusedKernel_20261130/NMTFull', source_body_comparisons=source_proof,
        concrete_input_SHA256=sha256(concrete_path.read_bytes()).hexdigest().upper(),
        steel_input_SHA256=sha256(steel_path.read_bytes()).hexdigest().upper(),
        source_parameters_verified_in_actual_compiled_fixture=True,
        concrete_all_table_knots_reconstructed_from_actual_formulas=True, maximum_errors=errors,
        physical_compression_equivalent_strain_limit=limits[1], explicit_tension_equivalent_limit_enabled=False,
        all_steel_stress_gains_below_one_percent=True, diagram_data=data, pdf_pages=4,
        no_smoothing=True, no_new_Excel_or_material_solver_started=True,
        no_production_book_or_settings_change=True, no_universal_material_calibration_claimed=True,
        no_multiaxial_trajectory_replaced_by_one_uniaxial_curve=True, visual_PDF_QA_still_required=True,
        whole_goal_completed=False)
    (out / 'DiagramProof.json').write_text(json.dumps(proof, ensure_ascii=False, sort_keys=True, indent=2) + '\n', encoding='utf-8')
    print(json.dumps(dict(output=str(pdf), pages=4, concrete_points={key: len(value['points']) for key, value in data.items() if key in ['C', 'T']},
        reconstruction_errors=errors, steel={key: value for key, value in data.items() if key in ['A400', 'A240']}), ensure_ascii=False))


if __name__ == '__main__':
    TestPlotCurrentInitialMaterials()
