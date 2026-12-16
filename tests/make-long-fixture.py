"""Create a disposable copy of the Mac sample for the full-length Excel test.

Run with Python 3. No Excel automation, user workbooks or third-party packages.
The case mirrors tests/browser/long-formula.mjs, including its long final cell.
"""
from pathlib import Path
from secrets import token_hex
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

root = Path(__file__).resolve().parents[1]
source = root / 'examples' / 'Debt-Model-Mac.xlsx'
out = root / '.trace-checks'
out.mkdir(exist_ok=True)
target = out / f'Formula Trace Long {token_hex(3).upper()}.xlsx'
sheet = 'Forecast cash flow (North East)'
refs = [f"'{sheet}'!$A${i}" for i in range(1, 199)]
formula = '=SUM(N("' + 'x' * 171 + '"),' + ','.join(refs) + ')'
last = '=198+' + '+'.join(['N("' + 'y' * 220 + '")'] * 6)
assert len(sheet) == 31 and len(formula) == 8192

ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ET.register_namespace('', ns)
ET.register_namespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')


def tag(name):
    return f'{{{ns}}}{name}'


def change(name, raw):
    if name not in {'xl/workbook.xml', 'docProps/app.xml',
                    'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml',
                    'xl/worksheets/sheet4.xml'}:
        return raw
    if name in {'xl/workbook.xml', 'docProps/app.xml'}:
        return raw.replace(b'Map example', sheet.encode('ascii'))
    xml = ET.fromstring(raw)
    if name == 'xl/worksheets/sheet1.xml':
        label = xml.find(".//{*}c[@r='A2']")
        label.clear()
        label.attrib.update(r='A2', t='inlineStr')
        ET.SubElement(ET.SubElement(label, tag('is')), tag('t')).text = '198 inputs'
        source_cell = xml.find(".//{*}c[@r='B2']")
        source_cell.set('s', '3')  # Existing bold pink style from Map example!E4.
        source_cell.find(tag('f')).text = formula[1:]
        source_cell.find(tag('v')).text = '19701'
    elif name == 'xl/worksheets/sheet2.xml':
        xml.find(".//{*}c[@r='B7']/{*}v").text = '19700'
    else:
        xml.find(tag('dimension')).set('ref', 'A1:A198')
        body = xml.find(tag('sheetData'))
        body.clear()
        for i in range(1, 199):
            row = ET.SubElement(body, tag('row'), r=str(i))
            cell = ET.SubElement(row, tag('c'), r=f'A{i}')
            if i in (1, 198):
                cell.set('s', '3')
            if i == 198:
                ET.SubElement(cell, tag('f')).text = last[1:]
            ET.SubElement(cell, tag('v')).text = str(i)
    return ET.tostring(xml, encoding='utf-8', xml_declaration=True)


with ZipFile(source) as sample, ZipFile(target, 'x', ZIP_DEFLATED) as copy:
    for part in sample.namelist():
        copy.writestr(part, change(part, sample.read(part)))
with ZipFile(target) as copy:
    assert copy.testzip() is None
    assert copy.read('xl/workbook.xml').count(sheet.encode('ascii')) == 1
    assert ET.fromstring(copy.read('xl/worksheets/sheet1.xml')).find(".//{*}c[@r='B2']/{*}f").text == formula[1:]
    assert ET.fromstring(copy.read('xl/worksheets/sheet4.xml')).find(".//{*}c[@r='A198']/{*}f").text == last[1:]
print(target)
