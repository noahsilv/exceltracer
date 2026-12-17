"""Additional synthetic cases for the native Excel preview save-and-restore test."""
from collections import Counter
from xml.etree import ElementTree as ET

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ET.register_namespace('', NS)


def tag(name):
    return '{' + NS + '}' + name


FORMULA = ("SUM(F8:H11)+SUM(J8:M11)+SUM(P28:Q29)+M33+N34+SUM(T36:V39)"
           "+AA8+AD17+SUM(Y30:Z31)+SUM(C55:J94)+'Cash Flow'!B4+Debt!B4")
# Four formats on the same trace. The untouched original styles are 0 through 3.
# Each tuple holds a fill, font, border and number format index.
FORMATS = [(2, 1, 1, 0), (4, 2, 1, 164), (5, 0, 0, 0), (6, 2, 0, 0)]
EXTRA_RULES = [('J8:L10', 'MOD(J8,3)=0', 0, True),
               ('AA8:AH27', 'AA8>150', 1, False),
               ('C55:J94', 'MOD(C55,7)=0', 1, False)]


def generated():
    for label, columns, first, height in [
            ('uniform', 'FGH', 8, 4),
            ('checkerboard', 'JKLM', 8, 4),
            ('spill', ('AA', 'AB', 'AC', 'AD', 'AE', 'AF', 'AG', 'AH'), 8, 20),
            ('legacy', 'YZ', 30, 2),
            ('large', 'CDEFGHIJ', 55, 40)]:
        for ri in range(height):
            for ci, column in enumerate(columns):
                value = ri * len(columns) + ci + 1
                if label == 'uniform':
                    style = 4
                elif label == 'checkerboard':
                    style = (3, 5, 6, 7)[ri] if (ri + ci) % 2 == 0 else 0
                elif label == 'spill':
                    style = (0, 3, 0, 5, 6, 0, 7, 0)[ci]
                    value += 100
                elif label == 'legacy':
                    style = (5, 0, 0, 6)[value - 1]
                else:
                    style = (0, 0, 4, 0, 5, 0, 6, 7)[(ri + ci) % 8]
                yield label, column + str(first + ri), value, style


def styles_xml(body):
    styles = ET.fromstring(body)
    fills, formats = styles.find(tag('fills')), styles.find(tag('cellXfs'))
    assert len(fills) == len(formats) == 4
    for kind, front, back in [('solid', {'rgb': 'FFFFE69B'}, {'indexed': '64'}),
                              ('darkGrid', {'rgb': 'FF0C7373'}, {'rgb': 'FFD5F5E3'}),
                              ('solid', {'theme': '4', 'tint': '0.4'}, {'indexed': '64'})]:
        fill = ET.SubElement(fills, tag('fill'))
        pattern = ET.SubElement(fill, tag('patternFill'), patternType=kind)
        ET.SubElement(pattern, tag('fgColor'), front)
        ET.SubElement(pattern, tag('bgColor'), back)
    fills.set('count', str(len(fills)))
    for fill, font, border, number in FORMATS:
        ET.SubElement(formats, tag('xf'), numFmtId=str(number), fontId=str(font),
                      fillId=str(fill), borderId=str(border), xfId='0', applyFill='1',
                      applyBorder='1', applyFont='1', applyNumberFormat='1')
    formats.set('count', str(len(formats)))
    return ET.tostring(styles, encoding='utf-8', xml_declaration=True)


def order(address):
    n = 0
    for ch in address:
        if ch.isdigit():
            break
        n = 26 * n + ord(ch) - 64
    return n


def sheet_xml(body, overlap=False):
    sheet = ET.fromstring(body)
    sheet.find(tag('dimension')).set('ref', 'A1:AH94')
    data = sheet.find(tag('sheetData'))
    rows = {int(row.get('r')): row for row in data}
    # One deliberately unrelated collapsed group must remain untouched.
    for r in [44, 45, 46]:
        rows[r] = ET.Element(tag('row'), r=str(r), **(
            {'hidden': '1', 'outlineLevel': '1'} if r < 46 else {'collapsed': '1'}))
    total = 286
    for label, address, value, style in generated():
        row = int(''.join(ch for ch in address if ch.isdigit()))
        if row not in rows:
            rows[row] = ET.Element(tag('row'), r=str(row))
        cell = ET.SubElement(rows[row], tag('c'), r=address)
        if style:
            cell.set('s', str(style))
        if address in ('AA8', 'Y30'):
            if address == 'AA8':
                cell.set('cm', '1')
                formula, ref = '_xlfn.SEQUENCE(20,8,101,1)', 'AA8:AH27'
            else:
                formula, ref = '{1,2;3,4}', 'Y30:Z31'
            ET.SubElement(cell, tag('f'), t='array', ref=ref).text = formula
        ET.SubElement(cell, tag('v')).text = str(value)
        if label != 'spill' or address in ('AA8', 'AD17'):
            total += value
    data[:] = [rows[key] for key in sorted(rows)]
    for row in data:
        row[:] = sorted(row, key=lambda c: order(c.get('r')))
    root = sheet.find(".//{*}c[@r='R35']")
    root.find(tag('f')).text = FORMULA
    root.find(tag('v')).text = str(total)
    for idx, (area, formula, dxf, stop) in enumerate(EXTRA_RULES, 3):
        block = ET.SubElement(sheet, tag('conditionalFormatting'), sqref=area)
        rule = ET.SubElement(block, tag('cfRule'), type='expression', priority=str(idx), dxfId=str(dxf))
        if stop:
            rule.set('stopIfTrue', '1')
        ET.SubElement(rule, tag('formula')).text = formula
    if overlap:
        # Use a marker in a cell outside the trace, independent of the rules
        # themselves. Deleting every one of these rules must fail verification.
        marker = ET.SubElement(rows[1], tag('c'), r='D1', t='n')
        ET.SubElement(marker, tag('v')).text = '9'

        def add(area, kind, priority, **attributes):
            block = ET.SubElement(sheet, tag('conditionalFormatting'), sqref=area)
            return ET.SubElement(block, tag('cfRule'), type=kind, priority=str(priority), **attributes)

        condition = add('J8:M11', 'cellIs', 6, dxfId='1', operator='greaterThan')
        ET.SubElement(condition, tag('formula')).text = '5'
        bars = ET.SubElement(add('D55:D94', 'dataBar', 7), tag('dataBar'))
        scale = ET.SubElement(add('AF8:AH27', 'colorScale', 8), tag('colorScale'))
        for node in (bars, scale):
            for kind in ('min', 'max'):
                ET.SubElement(node, tag('cfvo'), type=kind)
        ET.SubElement(bars, tag('color'), rgb='FF2488D5')
        ET.SubElement(scale, tag('color'), rgb='FFFCE997')
        ET.SubElement(scale, tag('color'), rgb='FF6BCAC0')
        icons = ET.SubElement(add('G55:G94', 'iconSet', 9), tag('iconSet'), iconSet='3Arrows')
        for threshold in ('0', '33', '67'):
            ET.SubElement(icons, tag('cfvo'), type='percent', val=threshold)
    return ET.tostring(sheet, encoding='utf-8', xml_declaration=True)


def verify_overlap(rules, styles):
    expected = [('J8:M11', 'cellIs'), ('D55:D94', 'dataBar'),
                ('AF8:AH27', 'colorScale'), ('G55:G94', 'iconSet')]
    assert [(area, rule.get('type')) for area, rule in rules] == expected, 'Overlapping rule priority changed'
    condition, bars, scale, icons = [r for _, r in rules]
    assert condition.get('operator') == 'greaterThan' and condition.findtext(tag('formula')) == '5'
    appearance = styles.find(tag('dxfs'))[int(condition.get('dxfId'))]
    assert appearance.find('.//{*}color').get('rgb') == 'FF9C0006'
    for rule, kind, expected_colors in [(bars, 'dataBar', ['FF2488D5']),
                                        (scale, 'colorScale', ['FFFCE997', 'FF6BCAC0'])]:
        node = rule.find(tag(kind))
        assert [a.get('type') for a in node.findall(tag('cfvo'))] == ['min', 'max'], kind
        assert [a.get('rgb') for a in node.findall(tag('color'))] == expected_colors, kind
    icon_set = icons.find(tag('iconSet'))
    assert icon_set.get('iconSet') == '3Arrows'
    assert [(v.get('type'), float(v.get('val'))) for v in icon_set.findall(tag('cfvo'))] == [
        ('percent', 0), ('percent', 33), ('percent', 67)]
    print('Overlapping cell condition, data bars, color scale and icons kept their scope and order.')


def verify_styles(cells, sheet, styles):
    # Compare the actual formatting, never Excel's renumbered style IDs.
    formats = styles.find(tag('cellXfs'))
    fills = styles.find(tag('fills'))
    fonts = styles.find(tag('fonts'))
    borders = styles.find(tag('borders'))
    numfmts = {f.get('numFmtId'): f.get('formatCode') for f in styles.find(tag('numFmts'))}
    expected = {0: ('none', None, False, False, False),
                3: ('solid', 'FFF2D5E0', True, True, False),
                4: ('solid', 'FF155541', True, True, False),
                5: ('solid', 'FFFFE69B', True, True, True),
                6: ('darkGrid', 'FF0C7373', False, False, False),
                7: ('solid', 'theme4', True, False, False)}
    counts = Counter()
    shaded = Counter()
    total = 286
    for label, address, value, style in generated():
        counts[label] += 1
        shaded[label] += int(style != 0)
        if label != 'spill' or address in ('AA8', 'AD17'):
            total += value
        cell = cells[address]
        assert float(cell.findtext(tag('v'))) == value, (address, 'changed value')
        xf = formats[int(cell.get('s', '0'))]
        pattern = fills[int(xf.get('fillId'))].find(tag('patternFill'))
        font = fonts[int(xf.get('fontId'))]
        edge = borders[int(xf.get('borderId'))].find(tag('bottom'))
        kind, color, bold, line, number = expected[style]
        assert pattern.get('patternType', 'none') == kind, (address, 'fill', pattern.attrib)
        if color == 'theme4':
            front = pattern.find(tag('fgColor'))
            assert front.get('theme') == '4' and abs(float(front.get('tint')) - 0.4) < 0.001, address
        elif color:
            assert pattern.find(tag('fgColor')).get('rgb') == color, (address, color)
        if style == 6:
            assert pattern.find(tag('bgColor')).get('rgb') == 'FFD5F5E3', address
        assert (font.find(tag('b')) is not None) == bold, (address, 'bold')
        if style == 4:
            assert font.find(tag('color')).get('rgb') == 'FFFFFFFF', (address, 'font')
        if line:
            assert edge.get('style') == 'medium' and edge.find(tag('color')).get('rgb') == 'FF0070C0', address
        else:
            assert not edge.get('style'), (address, 'border')
        if number:
            assert numfmts[xf.get('numFmtId')].replace('\\', '').replace('"', '') == '0.00x', address
        else:
            assert xf.get('numFmtId') == '0', (address, 'number format')
    assert float(cells['R35'].findtext(tag('v'))) == total, (total, cells['R35'].findtext(tag('v')))
    assert cells['R35'].findtext(tag('f')) == FORMULA
    for start, ref, expression in [('AA8', 'AA8:AH27', '_xlfn.SEQUENCE(20,8,101,1)'),
                                    ('Y30', 'Y30:Z31', '{1,2;3,4}')]:
        formula = cells[start].find(tag('f'))
        assert formula.get('t') == 'array' and formula.get('ref') == ref, (start, 'array')
        assert formula.text == expression, (start, 'formula')
    for i in (44, 45):
        row = sheet.find(f".//{{*}}row[@r='{i}']")
        assert row.get('hidden') == '1' and row.get('outlineLevel') == '1', i
    assert sheet.find(".//{*}row[@r='46']").get('collapsed') == '1'
    print(f"Verified {sum(counts.values())} additional cells, {sum(shaded.values())} originally shaded.")
    print(', '.join(f"{k} {shaded[k]}/{n} shaded" for k, n in counts.items()))
