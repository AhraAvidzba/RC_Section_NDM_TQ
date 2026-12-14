"""ДЛЯ ТЕСТОВ. Сверяет шесть предельных усилий и сохранённые поля Excel после повторного открытия книги."""

import argparse
import hashlib
import json
import math
from pathlib import Path
import re
import xml.etree.ElementTree as ET
import zipfile

NS={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
REL='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'


def test_column(address):
    """Переводит буквенный столбец адреса XML в индекс, не задавая раскладку листа."""
    result=0
    for letter in address:
        if letter.isdigit():
            break
        result=26*result+ord(letter)-ord('A')+1
    return result


def test_tables(book):
    """Читает непрерывные таблицы по актуальным именованным якорям из фактически сохранённого XLSM."""
    with zipfile.ZipFile(book) as archive:
        workbook=ET.fromstring(archive.read('xl/workbook.xml'))
        relationships=ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))
        links={node.attrib['Id']:node.attrib['Target'] for node in relationships}
        sheets={node.attrib['name']:links[node.attrib[REL]] for node in workbook.findall('s:sheets/s:sheet',NS)}
        names={node.attrib['name']:node.text for node in workbook.findall('s:definedNames/s:definedName',NS)}
        strings=[]
        if 'xl/sharedStrings.xml' in archive.namelist():
            strings=[''.join(node.itertext()) for node in ET.fromstring(archive.read('xl/sharedStrings.xml')).findall('s:si',NS)]
        cache={}
        result={}
        for key,width in (('rngNDMElementResults',9),('rngNDMCoupledFields',10)):
            formula=names[key]
            match=re.fullmatch(r"(?:'((?:[^']|'')+)'|([^!]+))!\$([A-Z]+)\$(\d+)(?::.*)?",formula)
            if not match:
                raise ValueError(f'Не распознан якорь {key}: {formula}.')
            sheet=(match[1] or match[2]).replace("''", "'")
            column=test_column(match[3]); first=int(match[4])
            if sheet not in cache:
                target=sheets[sheet]
                target=target.lstrip('/') if target.startswith('/') else 'xl/'+target
                tree=ET.fromstring(archive.read(target))
                cells={}
                for row in tree.findall('s:sheetData/s:row',NS):
                    for cell in row:
                        value=cell.find('s:v',NS)
                        text='' if value is None else value.text
                        if cell.attrib.get('t')=='s':
                            text=strings[int(text)]
                        elif cell.attrib.get('t')=='inlineStr':
                            inline=cell.find('s:is',NS)
                            text='' if inline is None else ''.join(inline.itertext())
                        cells[int(row.attrib['r']),test_column(cell.attrib['r'])]=text
                cache[sheet]=cells
            cells=cache[sheet]
            header=[cells.get((first,column+i),'') for i in range(width)]
            rows=[]
            current=first+1
            while cells.get((current,column),'')!='':
                rows.append(dict(zip(header,(cells.get((current,column+i),'') for i in range(width)),strict=True)))
                current+=1
            if not rows:
                raise AssertionError(f'Нет сохранённых строк {key}. Контроль предназначен для Excel-источника.')
            result[key]=rows
        return result


def test_published(workbook,report,expected_lambda,loads,mask,out):
    """Проверяет маску в точке приложения, статусы и пригодность полей обоих состояний для последующего экспорта."""
    data=json.loads(report.read_bytes())
    labels=data['strength'][1]
    row=data['strength'][2]
    column=lambda name:next(i for i,text in enumerate(labels) if text is not None and (text==name or text.startswith(name+',')))
    factor=float(row[column('λult')])
    if not math.isclose(factor,expected_lambda,rel_tol=1.e-10,abs_tol=1.e-10) or data['batch'][0][6]!='OK':
        raise AssertionError('Не опубликован ожидаемый подтверждённый предел.')
    expected=[value*(factor if mask&(1<<i) else 1.) for i,value in enumerate(loads)]
    actual=[float(row[column(name)]) for name in ('Nult','Mx,ult','My,ult','Tult','Qx,ult','Qy,ult')]
    if not all(math.isclose(a,b,rel_tol=1.e-10,abs_tol=1.e-8) for a,b in zip(actual,expected,strict=True)):
        raise AssertionError('Предельные усилия не соответствуют маске в точке приложения.')
    tables=test_tables(workbook)
    counts={}
    for key,rows in tables.items():
        state_rows={state:[item for item in rows if item['StateType']==state] for state in ('StrengthState','CapacityState')}
        ids=[{item['ElementID'] for item in state_rows[state]} for state in state_rows]
        if not ids[0] or ids[0]!=ids[1] or any(len(ids[i])!=len(state_rows[state]) for i,state in enumerate(state_rows)):
            raise AssertionError(f'Потеряны, повторены или не согласованы элементы двух состояний {key}.')
        counts[key]={state:len(values) for state,values in state_rows.items()}
        if key=='rngNDMCoupledFields':
            fields=('TauXZ, MPa','TauYZ, MPa','GammaXZ','GammaYZ','Warping, mm')
            for state,values in state_rows.items():
                if not all(math.isfinite(float(item[field])) for item in values for field in fields):
                    raise AssertionError(f'Непригодное пространственное поле {state}.')
            ordered=lambda state:sorted(state_rows[state],key=lambda item:item['ElementID'])
            if all(float(a[field])==float(b[field]) for a,b in zip(ordered('StrengthState'),ordered('CapacityState'),strict=True) for field in fields):
                raise AssertionError('Предельные пространственные поля повторяют исходное НДС.')
            if not max(abs(float(item['Warping, mm'])) for item in state_rows['CapacityState']):
                raise AssertionError('В контрольном пространственном состоянии отсутствует депланация.')
    out.mkdir(parents=True,exist_ok=False)
    for key,rows in tables.items():
        (out/(key+'.json')).write_text(json.dumps(rows,ensure_ascii=False)+'\n','utf-8')
    receipt=dict(passed=True,factor=factor,mask=mask,actual_loads=actual,expected_loads=expected,
        state_rows=counts,workbook_sha256=hashlib.sha256(workbook.read_bytes()).hexdigest(),
        scope='Saved Excel fields and published load-path result. Independent equilibrium is verified separately; AutoCAD is not exercised.')
    (out/'Proof.json').write_text(json.dumps(receipt,indent=2,ensure_ascii=False)+'\n','utf-8')
    print(json.dumps(receipt,ensure_ascii=False))


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workbook',type=Path,required=True)
    parser.add_argument('--report',type=Path,required=True)
    parser.add_argument('--expected-lambda',type=float,required=True)
    parser.add_argument('--loads',type=float,nargs=6,required=True)
    parser.add_argument('--mask',type=int,required=True)
    parser.add_argument('--out',type=Path,required=True)
    test_published(**vars(parser.parse_args()))
