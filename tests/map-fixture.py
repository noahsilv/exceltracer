"""Generate or inspect a private, synthetic desktop Formula Map test workbook.

Run with no arguments to create a disposable copy. Pass the generated path
and "mapped", "unique", "blanks" or "clear" to verify a copy saved by Excel. This checks the
exact affected cells, stored formulas, existing styles and validation.
"""
from pathlib import Path
from secrets import token_hex
from sys import argv
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED
import re

root = Path(__file__).resolve().parents[1]
out = root / '.trace-checks'
NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
formulas = {'D8': "'Cash Flow'!B4", 'E8': 'SUM(1,2)'}
colors = {'unique':'FFC75C','across':'B7CDE7','down':'D9E5B3','both':'CDC5AA',
          'validation':'A7E8DA','number':'FFF98A','text':'E3EFF2','constant':'E3CAF4','sheet':'FFAB70'}
expected = dict(A1='text', A2='text', D2='number', E2='number', F2='number',
                A4='text', B4='number', D4='unique', E4='across', F4='across',
                A5='text', B5='validation', D5='down', E5='unique', F5='down',
                A6='text', B6='number', D6='down', E6='across', F6='both',
                A8='text', D8='sheet', E8='constant', F8='number')
for row in range(4,7):
    for col in 'DEF':
        cell = col + str(row)
        formulas[cell] = f'$B{row}'+('+' if cell=='E5' else '*')+col+'$2'


def sheet():
    rows = []
    def label(cell, value):
        return f'<c r="{cell}" s="1" t="inlineStr"><is><t>{value}</t></is></c>'
    def val(cell, value, style=0):
        return f'<c r="{cell}" s="{style}"><v>{value}</v></c>'
    def calc(cell, value):
        return f'<c r="{cell}" s="{3 if cell=="E5" else 0}"><f>{formulas[cell]}</f><v>{value}</v></c>'
    def line(n, *cells):
        rows.append(f'<row r="{n}">'+''.join(cells)+'</row>')
    line(1, label('A1','Map test  •  Ctrl+Shift+M'))
    line(2, label('A2','Unit price'), val('D2',3), val('E2',4), val('F2',5))
    for n, value in enumerate([10,12,13],4):
        line(n, label('A'+str(n),'Exception in E5' if n==5 else 'Copied row'),
             val('B'+str(n),value), *[calc(col+str(n),16 if col=='E' and n==5 else value*price)
                                        for col,price in zip('DEF',[3,4,5])])
    line(8, label('A8','Sheet / constant / input'), calc('D8',150),calc('E8',3),val('F8',42,3))
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{NS[1:-1]}">
<dimension ref="A1:F8"/><sheetViews><sheetView tabSelected="1" workbookViewId="0"><selection activeCell="E5" sqref="E5"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="21"/><cols><col min="1" max="1" width="31" customWidth="1"/><col min="2" max="6" width="12" customWidth="1"/></cols>
<sheetData>{''.join(rows)}</sheetData>
<conditionalFormatting sqref="D4:F6"><cfRule type="expression" dxfId="0" priority="1"><formula>$B4=13</formula></cfRule></conditionalFormatting>
<dataValidations count="1"><dataValidation type="whole" operator="between" allowBlank="1" sqref="B5"><formula1>1</formula1><formula2>99</formula2></dataValidation></dataValidations>
</worksheet>""".encode()


def create():
    out.mkdir(exist_ok=True)
    assert not out.is_symlink()
    target = out / f'Formula Trace Map {token_hex(3).upper()}.xlsx'
    with ZipFile(root/'examples'/'Debt-Model-Mac.xlsx') as base, ZipFile(target,'x',ZIP_DEFLATED) as book:
        for name in base.namelist():
            data=base.read(name)
            if name=='xl/worksheets/sheet1.xml':
                data=sheet()
            if name=='xl/styles.xml':
                data=data.replace(b'<dxfs count="0"/>',b'<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFAC88DF"/></patternFill></fill></dxf></dxfs>')
            book.writestr(name,data)
    return target


def expand(spec):
    for token in spec.replace('$','').split():
        a,_,b=token.partition(':')
        b=b or a
        assert re.fullmatch('[A-F][1-8]',a) and re.fullmatch('[A-F][1-8]',b)
        for r in range(int(a[1]),int(b[1])+1):
            for col in range(ord(a[0]),ord(b[0])+1):
                yield chr(col)+str(r)


def check(path, mode):
    if not __debug__:
        raise RuntimeError('Run without Python optimization so verification stays active')
    assert not out.is_symlink() and path.parent.resolve()==out.resolve() and not path.is_symlink()
    assert re.fullmatch('Formula Trace Map [A-F0-9]{6}[.]xlsx',path.name)
    with ZipFile(path) as book:
        xml=ET.fromstring(book.read('xl/worksheets/sheet1.xml'))
        styles=ET.fromstring(book.read('xl/styles.xml'))
    cells={c.get('r'):c for c in xml.iter(NS+'c')}
    assert cells['F8'].findtext(NS+'v')=='42'
    for key,formula in formulas.items():
        assert cells[key].findtext(NS+'f','').replace("'Cash Flow'",'Cash Flow')==formula.replace("'Cash Flow'",'Cash Flow'), key
    for key,color in [('A1','155541'),('E5','F2D5E0'),('F8','F2D5E0')]:
        xf=styles.find(NS+'cellXfs')[int(cells[key].get('s'))]
        fill=styles.find(NS+'fills')[int(xf.get('fillId'))]
        assert fill.find('.//'+NS+'fgColor').get('rgb').endswith(color), key
        assert styles.find(NS+'fonts')[int(xf.get('fontId'))].find(NS+'b') is not None
    valid=list(xml.iter(NS+'dataValidation'))
    assert len(valid)==1 and valid[0].get('sqref')=='B5' and valid[0].get('type')=='whole'
    assert [valid[0].findtext(NS+'formula'+n) for n in '12']==['1','99']
    mapped_cells={}
    map_priority={}
    existing_priority={}
    existing=[]
    priorities=set()
    for entry in xml.iter(NS+'conditionalFormatting'):
        for rule in entry.findall(NS+'cfRule'):
            formula=rule.findtext(NS+'formula','')
            priority=int(rule.get('priority'))
            assert priority not in priorities, 'Duplicate rule priorities'
            priorities.add(priority)
            style=styles.find(NS+'dxfs')[int(rule.get('dxfId'))]
            color=style.find('.//'+NS+'bgColor').get('rgb')[-6:]
            if formula.lstrip('=')=='"FormulaTrace.Map.030c881e"="FormulaTrace.Map.030c881e"':
                assert style.find(NS+'font/'+NS+'color').get('rgb')[-6:]=='000000', 'Unexpected ink'
                for cell in expand(entry.get('sqref')):
                    assert cell not in mapped_cells, cell
                    mapped_cells[cell]=color
                    map_priority[cell]=priority
            else:
                for cell in expand(entry.get('sqref')):
                    existing_priority[cell]=priority
                existing.append((entry.get('sqref'),formula,color))
    assert existing==[('D4:F6','$B4=13','AC88DF')],existing
    # Mac Excel can interleave the priorities of disjoint ranges on save.
    # Lower numbers take precedence. Only rules on the same cell compete.
    for cell in map_priority.keys() & existing_priority.keys():
        assert map_priority[cell]<existing_priority[cell], ('Map obscured by an older rule',cell)
    want={key:colors[kind] for key,kind in expected.items()}
    if mode=='clear':
        want={}
    elif mode=='unique':
        want={key:colors['unique'] for key in ('D4','E5','D8','E8')}
    elif mode=='blanks':
        for cell in expand('A1:F8'):
            want.setdefault(cell,'E8EDF2')
    else:
        assert mode=='mapped'
    assert mapped_cells==want,(mapped_cells,want)
    print(f'{len(mapped_cells)} mapped cells. Original formulas, fills, fonts, validation and rule intact.')


if __name__=='__main__':
    if not argv[1:]:
        target=create()
        check(target,'clear')
        print(target)
    elif len(argv)==3 and argv[2] in ('mapped','unique','blanks','clear'):
        check(Path(argv[1]),argv[2])
    else:
        raise SystemExit('Use no arguments, or the generated filename followed by mapped, unique, blanks or clear.')
