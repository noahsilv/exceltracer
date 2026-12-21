"""Build or verify a private, disposable outline test using only the Mac sample."""
from pathlib import Path
from secrets import token_hex
import sys
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

root = Path(__file__).resolve().parents[1]
sample = root / 'examples' / 'Debt-Model-Mac.xlsx'
long_name = 'Forecast cash flow (North East)'
titles = ['Summary', 'Inputs', 'Ops', long_name, 'Debt Model']
names = [('FX', 'Inputs!$F$4', None), ('Scale', 'Ops!$D$5', None),
         ('Volumes', 'Inputs!$D$5:$D$7', None), ('LocalRate', 'Ops!$E$9', '0'),
         ('FX', "'Debt Model'!$F$4", '4')]
sheets = [
    {'A1': 'Outline check', 'B1': 'Result',
     'A2': 'Grouped addition', 'B2': ('(Inputs!B5+Ops!C9)/FX/Scale', 80),
     'A3': 'Long location', 'B3': (f"('{long_name}'!F12+Inputs!B5)/FX/Scale", 100),
     'A4': 'Nested operands', 'B4': ('(Inputs!B5+(Ops!C9*FX))/Scale', 192),
     'A5': 'Named range', 'B5': ('SUM(Volumes)/Scale', 6),
     'A6': 'Local name', 'B6': ('LocalRate+FX', 5),
     'A7': 'Dependent of B2', 'B7': ('B2+10', 90),
     'A8': 'Workbook FX', 'B8': ('IF(TRUE,FX+FX+2,0)', 6)},
    {'A1': 'Inputs', 'A5': 'Base', 'B5': 1280, 'D5': 10, 'D6': 20, 'D7': 30, 'F4': 2},
    {'A1': 'Operations', 'C9': 320, 'D5': 10, 'E9': 3},
    {'A1': 'Forecast', 'F12': 720},
    {'A1': 'Debt Model', 'A8': 'Sheet FX', 'B8': ('IF(TRUE,FX+FX+2,0)', 12), 'F4': 5}]
ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ET.register_namespace('', ns)
ET.register_namespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')


def tag(s):
    return '{' + ns + '}' + s


def encode(tree):
    return ET.tostring(tree, encoding='utf-8', xml_declaration=True)


def build(path):
    with ZipFile(sample) as src, ZipFile(path, 'x', ZIP_DEFLATED) as out:
        book = ET.fromstring(src.read('xl/workbook.xml'))
        entries = book.find(tag('sheets'))
        assert len(entries) == 4
        rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        ET.SubElement(entries, tag('sheet'), {'sheetId': '5', f'{{{rel}}}id': 'rId8'})
        assert len(entries) == len(sheets)
        for entry, title in zip(entries, titles):
            entry.set('name', title)
        defined = ET.Element(tag('definedNames'))
        book.insert(list(book).index(entries)+1, defined)
        for name, location, scope in names:
            item = ET.SubElement(defined, tag('definedName'), name=name)
            if scope is not None:
                item.set('localSheetId', scope)
            item.text = location
        updates = {'xl/workbook.xml': encode(book)}
        for i, data in enumerate(sheets):
            sheet = ET.fromstring(src.read('xl/worksheets/sheet1.xml'))
            sheet.find(tag('dimension')).set('ref', 'A1:F12')
            if i:
                view = sheet.find('.//{*}sheetView')
                view.attrib.pop('tabSelected', None)
                view.find(tag('selection')).attrib.update(activeCell='A1', sqref='A1')
            body = sheet.find(tag('sheetData'))
            body.clear()
            for y in sorted({int(a[1:]) for a in data}):
                line = ET.SubElement(body, tag('row'), r=str(y))
                for a in sorted(a for a in data if int(a[1:]) == y):
                    cell = ET.SubElement(line, tag('c'), r=a)
                    value = data[a]
                    if isinstance(value, str):
                        cell.set('t', 'inlineStr')
                        if y == 1:
                            cell.set('s', '1')
                        ET.SubElement(ET.SubElement(cell, tag('is')), tag('t')).text = value
                        continue
                    if isinstance(value, tuple):
                        ET.SubElement(cell, tag('f')).text, value = value
                    if (i, a) in {(0, 'B2'), (1, 'B5'), (1, 'D6')}:
                        cell.set('s', '3')
                    ET.SubElement(cell, tag('v')).text = str(value)
            updates[f'xl/worksheets/sheet{i+1}.xml'] = encode(sheet)
        out.writestr('xl/worksheets/sheet5.xml', updates['xl/worksheets/sheet5.xml'])
        for file in src.namelist():
            content = updates[file] if file in updates else src.read(file)
            if file == 'xl/_rels/workbook.xml.rels':
                entry = f'<Relationship Id="rId8" Type="{rel}/worksheet" Target="worksheets/sheet5.xml"/>'
                content = content.replace(b'</Relationships>', entry.encode() + b'</Relationships>')
            if file == '[Content_Types].xml':
                item = (b'<Override PartName="/xl/worksheets/sheet5.xml" '
                        b'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
                content = content.replace(b'</Types>', item + b'</Types>')
            if file == 'docProps/app.xml':
                content = content.replace(b'<vt:i4>4</vt:i4>', b'<vt:i4>5</vt:i4>')
                content = content.replace(b'size="4"', b'size="5"')
                content = content.replace(b'</vt:vector></TitlesOfParts>',
                                          b'<vt:lpstr>Debt Model</vt:lpstr></vt:vector></TitlesOfParts>')
                for old, new in zip(['Cash Flow', 'Debt', 'Map example'], titles[1:]):
                    content = content.replace(f'>{old}<'.encode(), f'>{new}<'.encode())
            out.writestr(file, content)


def check(path):
    with ZipFile(path) as file:
        assert file.testzip() is None
        book = ET.fromstring(file.read('xl/workbook.xml'))
        assert [s.get('name') for s in book.find(tag('sheets'))] == titles
        # Excel sorts names and can compact style IDs on save.
        entries = [(n.get('name'), n.text, n.get('localSheetId')) for n in book.find(tag('definedNames'))]
        assert sorted(entries) == sorted(names)
        styles = ET.fromstring(file.read('xl/styles.xml'))
        fills = styles.find(tag('fills'))
        formats = styles.find(tag('cellXfs'))
        for i, data in enumerate(sheets):
            sheet = ET.fromstring(file.read(f'xl/worksheets/sheet{i+1}.xml'))
            assert not sheet.findall('.//{*}conditionalFormatting')
            for address, value in data.items():
                cell = sheet.find(f".//{{*}}c[@r='{address}']")
                if isinstance(value, tuple):
                    formula, value = value
                    assert cell.findtext(tag('f')) == formula
                if isinstance(value, int):
                    assert float(cell.findtext(tag('v'))) == value
                if (i, address) in {(0, 'B2'), (1, 'B5'), (1, 'D6')}:
                    fmt = formats[int(cell.get('s', '0'))]
                    fill = fills[int(fmt.get('fillId', '0'))]
                    assert fill.find('.//{*}fgColor').get('rgb') == 'FFF2D5E0'
    print('Checked eight formulas, five names, original fills and no preview rules.')


if __name__ == '__main__':
    directory = root / '.trace-checks'
    directory.mkdir(exist_ok=True)
    if len(sys.argv) == 1:
        target = directory / f'Formula Trace Outline {token_hex(3).upper()}.xlsx'
        build(target)
        print(target)
    else:
        target = Path(sys.argv[1]).resolve()
        assert target.parent == directory and target.name.startswith('Formula Trace Outline ')
    check(target)
