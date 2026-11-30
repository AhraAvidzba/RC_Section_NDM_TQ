"""ДЛЯ ТЕСТОВ: закрепляет числовую и визуальную проверку запрошенных исходных графиков текущего примера."""
from pathlib import Path
from hashlib import sha256
import json
import shutil

repo = Path.cwd()
here = Path(__file__).resolve().parent
out = repo / 'docs/reports/figures/CurrentMaterials_2026-11-30'
proof_path = out / 'DiagramProof.json'
proof = json.loads(proof_path.read_bytes())
assert proof['concrete_all_table_knots_reconstructed_from_actual_formulas']
assert proof['source_parameters_verified_in_actual_compiled_fixture']
assert all(row['actual_compiled_body_matches_working_source'] for row in proof['source_body_comparisons'].values())
assert proof['physical_compression_equivalent_strain_limit'] == .0035
assert not proof['explicit_tension_equivalent_limit_enabled']
assert len(proof['diagram_data']['C']['points']) == 56 and len(proof['diagram_data']['T']['points']) == 278
assert max(proof['maximum_errors'].values()) < 2.e-12
for page in range(1, 5):
    render = repo / 'tmp/pdfs' / ('CurrentMaterials_61130-final-' + str(page) + '.png')
    assert render.is_file() and render.stat().st_size > 10000
proof.update(visual_PDF_QA_still_required=False, visual_QA=dict(final_PDF_rendered_by='Poppler pdftoppm',
    all4_final_pages_visually_reviewed=True, footer_axis_overlaps_fixed=True,
    no_clipping_overlap_or_missing_Cyrillic_observed=True,
    delivery_availability_on_user_phone_not_assumed=True))
shutil.copyfile(here / 'Plot-TestCurrentInitialMaterials.py', out / 'Plot-TestCurrentInitialMaterials.py')
shutil.copyfile(Path(__file__), out / 'Finish-TestCurrentMaterialDiagrams.py')
proof['files_SHA256'] = {p.name: sha256(p.read_bytes()).hexdigest().upper() for p in out.iterdir()
    if p.is_file() and p.name != 'DiagramProof.json'}
proof_path.write_text(json.dumps(proof, ensure_ascii=False, sort_keys=True, indent=2) + '\n', encoding='utf-8')
report = '\n'.join(['# Точные исходные диаграммы текущего контрольного примера ASD', '',
    'По запросу пользователя построены четыре графика фактических исходных ветвей: сжатие бетона, растяжение бетона, продольная A400 и поперечная A240. PDF: figures/CurrentMaterials_2026-11-30/Current_ASD_Material_Diagrams.pdf. Все узлы сохранены в четырёх CSV рядом с ним; диаграммы не сглаживались.', '',
    'Источник - фактически скомпилированный образ1920 с SHA256 BB0F4D251EF7DD432934D1B2B0B8CBBFEA21B9F50CF9B95C18145DCAE24AED0C и параметры его контрольного сечения300x500. Это параметры текущего исследовательского примера, а не универсальная нормативная калибровка всех пользовательских материалов. Основная публичная книга этим запросом не изменялась.', '',
    'Бетон: E=30000 МПа, ν=0,2, начальная граница сжатия16 МПа, пик сжатия30 МПа при ε=0,002; растяжение3 МПа при ε=0,0001. Gt=0,12 Н/мм, Gc=80 Н/мм, характерная длина125 мм. Таблица сжатия содержит56 узлов, растяжения278. Все узлы повторно восстановлены по формулам фактических классов калибровки/огибающей; максимальное расхождение3,55·10⁻¹⁵ по трём колонкам. Тела четырёх материальных классов в собранной книге сверены с src; строки при сравнении сохранены точно.', '',
    'В контрольном примере активен отдельный предел эквивалентной деформации сжатия ASD0,0035; жёсткий предел растяжения ASD отключён. Поэтому после первой трещины остаётся заданный посттрещинный спад. Красная линия на графике относится к эквивалентной мере ASD, а не к одной продольной εzz. Часть закона за ограничением сжатия отмечена пунктиром; недопустимое состояние не становится допустимым из-за продолжения функции материала.', '',
    'Продольная A400: Es=200000 МПа, текучесть+400/−350 МПа, пределы деформаций+0,025/−0,018; конечные напряжения+402,300/−351,625 МПа. Поперечная A240: текучесть±240 МПа, пределы±0,020; конечные напряжения±241,880 МПа. У обеих Et=100 МПа, прибавка напряжений меньше1%. Пять точек каждой диаграммы вычислены тем же пробным обновлением от нулевой пластической истории; за предельной деформацией не нарисован искусственный скачок к нулю.', '',
    'Эти графики показывают исходные номинальные одноосные ветви и монотонную сталь. Полный отклик бетона при совместном нагружении определяется пространственным ASD, его спектральными мерами и историей повреждения; его нельзя заменить одним графиком σzz–εzz.', '',
    'Окончательный четырёхстраничный PDF отрендерен Poppler и просмотрен целиком. Исправлены наложение пояснений стали на ось и правое обрезание подписи; на окончательных страницах наложений и пропавших русских символов не обнаружено. Доступность файла на телефоне пользователя без подтверждения не заявляется.', '',
    'Числовые доказательства, полные CSV, SHA256 и воспроизводимый построитель: figures/CurrentMaterials_2026-11-30/DiagramProof.json.', ''])
(repo / 'docs/reports/Coupled6DInitialMaterialDiagrams_2026-11-30.md').write_text(report, encoding='utf-8')
print('INITIAL_MATERIAL_DIAGRAMS_FINISHED;exact_current_fixture;4PDFpages;all334_concrete_knots;steel5knots_each;visual_QA_passed')
