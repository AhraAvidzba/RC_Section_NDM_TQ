"""ДЛЯ ТЕСТОВ: читает окончательные таблицы Excel для независимого интегрального контроля отображаемых полей NMT."""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as E
from hashlib import sha256
import json
import re
import math


def TestReadDemoTables(path):
    """Читает фактические сохранённые ячейки ZIP-пакета без Excel и без расчётного ядра."""
    ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    with ZipFile(path) as package:
        shared = []
        if 'xl/sharedStrings.xml' in package.namelist():
            shared = [''.join(n.text or '' for n in si.findall('.//m:t', ns))
                      for si in E.fromstring(package.read('xl/sharedStrings.xml')).findall('m:si', ns)]
        names = {n.attrib['name']: n.text for n in E.fromstring(package.read('xl/workbook.xml')).findall('m:definedNames/m:definedName', ns)}
        # Порядок листов проверен нативным открытием; точную часть Results находим через связи пакета.
        relations = {n.attrib['Id']: n.attrib['Target'] for n in E.fromstring(package.read('xl/_rels/workbook.xml.rels'))}
        sheet = next(n for n in E.fromstring(package.read('xl/workbook.xml')).findall('m:sheets/m:sheet', ns) if n.attrib['name'] == 'Results')
        target = relations[sheet.attrib['{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id']]
        part = target.lstrip('/') if target.startswith('/') else 'xl/' + target
        cells = {}
        for cell in E.fromstring(package.read(part)).findall('m:sheetData/m:row/m:c', ns):
            node = cell.find('m:v', ns)
            value = node.text if node is not None else ''
            if cell.attrib.get('t') == 's':
                value = shared[int(value)]
            elif cell.attrib.get('t') == 'inlineStr':
                value = ''.join(n.text or '' for n in cell.findall('.//m:t', ns))
            cells[cell.attrib['r']] = value

    def TestColumn(index):
        """Преобразует числовой индекс столбца только для чтения пакета."""
        result = ''
        while index:
            index, remainder = divmod(index - 1, 26)
            result = chr(65 + remainder) + result
        return result

    tables = {}
    for name, width in [('rngNDMSectionGeometry', 18), ('rngNDMElementResults', 9), ('rngNDMCoupledFields', 10)]:
        match = re.search(r'!\$([A-Z]+)\$(\d+)', names[name])
        assert match
        column = 0
        for letter in match[1]:
            column = column * 26 + ord(letter) - 64
        row = int(match[2])
        headers = [cells.get(TestColumn(column + i) + str(row), '') for i in range(width)]
        records = []
        while cells.get(TestColumn(column) + str(row + 1), '') != '':
            row += 1
            records.append([cells.get(TestColumn(column + i) + str(row), '') for i in range(width)])
        tables[name] = dict(headers=headers, rows=records)
    return tables


def TestCheckDemoResultants():
    """Интегрирует сохранённые визуализируемые напряжения по элементам независимо от силовой квадратуры решателя."""
    path = Path('D:/CodexScratch/RC_Section_NDM_TQ/UserDemo1881_NMT_20261130/Ready/RC_Section_NDM_NMT_Demo.xlsm')
    tables = TestReadDemoTables(path)
    geometry = tables['rngNDMSectionGeometry']
    assert geometry['headers'][3:6] == ['X, mm', 'Y, mm', 'Area, m2']
    points = {row[1]: (float(row[3]), float(row[4]), float(row[5]) * 1e6, row[2]) for row in geometry['rows']}
    concrete = [point for point in points.values() if point[3] == 'Concrete']
    area = math.fsum(point[2] for point in concrete)
    center_x = math.fsum(point[0] * point[2] for point in concrete) / area
    center_y = math.fsum(point[1] * point[2] for point in concrete) / area
    assert len(points) == 244 and len(concrete) == 240 and area == 150000.
    assert center_x == 150. and center_y == 250.
    normal = {row[4]: float(row[7]) for row in tables['rngNDMElementResults']['rows'] if row[3] == 'StrengthState'}
    spatial = {row[4]: (float(row[5]), float(row[6])) for row in tables['rngNDMCoupledFields']['rows'] if row[3] == 'StrengthState'}
    assert points.keys() == normal.keys() == spatial.keys()
    contributions = [[] for _ in range(6)]
    for name, (px, py, element_area, kind) in points.items():
        x, y = px - center_x, py - center_y
        axial = normal[name] * element_area
        shear_x, shear_y = (value * element_area for value in spatial[name])
        for values, value in zip(contributions, [axial, axial*y, axial*x, x*shear_y-y*shear_x, shear_x, shear_y]):
            values.append(value)
    actual = [math.fsum(values) for values in contributions]
    expected = [-100000., 25000000., 5000000., 2000000., 0., 0.]
    errors = [a - b for a, b in zip(actual, expected)]
    relative = [abs(error) / abs(value) if value else None for error, value in zip(errors, expected)]
    result = dict(source_workbook=str(path), source_SHA256=sha256(path.read_bytes()).hexdigest().upper(),
        source='Saved Excel element geometry, normal stress and two shear stress components; no solver or Excel API called',
        concrete_area_mm2=area, concrete_centroid_mm=[center_x, center_y], concrete_elements=240, longitudinal_bars=4,
        component_order=['N', 'Mx', 'My', 'T', 'Qx', 'Qy'], expected_N_Nmm=expected, integrated_N_Nmm=actual,
        differences_N_Nmm=errors, relative_errors=relative, graphical_center_sample_not_original_force_quadrature=True,
        full60_equation_verification_not_claimed=True)
    print(json.dumps(result, ensure_ascii=False))
    assert max(relative[:4]) <= .02 and max(abs(error) for error in errors[4:]) <= 100., result
    result['displayed_strength_state_integral_check_passed'] = True
    Path('docs/reports/Coupled6DUserNMTDemoIndependent_2026-11-30.json').write_text(json.dumps(result, ensure_ascii=False, sort_keys=True, indent=2) + '\n', encoding='utf-8')


if __name__ == '__main__':
    TestCheckDemoResultants()
