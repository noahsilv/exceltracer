"""A small synthetic collaboration test. No workbook paths or account IDs are recorded."""
from xml.etree import ElementTree as ET


MARKER = 768492
SECOND_MARKER = 768493
SHEET = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<dimension ref="A1:I10"/>
<sheetViews><sheetView workbookViewId="0" tabSelected="1" zoomScale="100">
<selection activeCell="B2" sqref="B2"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<sheetData>
<row r="1"><c r="B1" t="inlineStr" s="1"><is><t>Start</t></is></c></row>
<row r="2"><c r="B2" s="3"><f>D4+E5+SUM(G4:H5)</f><v>15</v></c></row>
<row r="3"><c r="D3" t="inlineStr" s="1"><is><t>Spill</t></is></c>
<c r="G3" t="inlineStr" s="1"><is><t>Block</t></is></c></row>
<row r="4"><c r="D4" s="3" cm="1"><f t="array" ref="D4:E6">_xlfn.SEQUENCE(3,2)</f><v>1</v></c>
<c r="E4"><v>2</v></c><c r="G4" s="3"><v>1</v></c><c r="H4"><v>2</v></c></row>
<row r="5"><c r="D5"><v>3</v></c><c r="E5"><v>4</v></c>
<c r="G5"><v>3</v></c><c r="H5" s="3"><v>4</v></c></row>
<row r="6"><c r="D6"><v>5</v></c><c r="E6"><v>6</v></c></row>
<row r="9"><c r="I9" t="inlineStr" s="1"><is><t>Sync</t></is></c></row>
</sheetData>
<conditionalFormatting sqref="G4:H5">
<cfRule type="expression" dxfId="0" priority="1"><formula>G4=2</formula></cfRule>
<cfRule type="expression" dxfId="1" priority="2"><formula>G4=4</formula></cfRule>
</conditionalFormatting>
<drawing r:id="rId1"/>
</worksheet>'''

DRAWING = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<xdr:twoCellAnchor>
<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
<xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Existing shape"/><xdr:cNvSpPr/></xdr:nvSpPr>
<xdr:spPr><a:xfrm><a:off x="673100" y="1524000"/><a:ext cx="2019300" cy="381000"/></a:xfrm>
<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
<a:solidFill><a:srgbClr val="145642"/></a:solidFill><a:ln><a:noFill/></a:ln></xdr:spPr>
<xdr:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/>
<a:r><a:rPr sz="1100"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>Original shape</a:t></a:r>
</a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>'''

RELS = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>'''

DRAWING_TYPE = (b'<Override PartName="/xl/drawings/drawing1.xml" '
                b'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')


def add_shape(book):
    for name, data in [('xl/drawings/drawing1.xml', DRAWING),
                       ('xl/worksheets/_rels/sheet1.xml.rels', RELS)]:
        assert name not in book.namelist()
        ET.fromstring(data)
        book.writestr(name, data)


def verify_cloud(book, sheet, styles, synced):
    cells = {c.get('r'): c for c in sheet.findall('.//{*}c')}
    assert cells['B2'].findtext('{*}f') == 'D4+E5+SUM(G4:H5)'
    assert float(cells['B2'].findtext('{*}v')) == 15
    assert cells['D4'].find('{*}f').get('ref') == 'D4:E6'
    assert cells['D4'].findtext('{*}f') == '_xlfn.SEQUENCE(3,2)'
    for addresses in [('D4', 'E4', 'D5', 'E5', 'D6', 'E6'), ('G4', 'H4', 'G5', 'H5')]:
        for value, name in enumerate(addresses, 1):
            assert float(cells[name].findtext('{*}v')) == value, name
    if synced:
        marker = cells.get('I10')
        assert (marker is not None and marker.findtext('{*}v') == str(MARKER)), \
            'The web edit has not reached the downloaded workbook'
    else:
        assert 'I10' not in cells or len(cells['I10']) == 0
    second = cells.get('I11')
    if second is not None and second.find('{*}v') is not None:
        assert synced and second.findtext('{*}v') == str(SECOND_MARKER)
        print('Second web marker present at I11.')
    for where in ['B2', 'D4', 'G4', 'H5']:
        xf = styles.find('{*}cellXfs')[int(cells[where].get('s', '0'))]
        font = styles.find('{*}fonts')[int(xf.get('fontId'))]
        fill = styles.find('{*}fills')[int(xf.get('fillId'))]
        line = styles.find('{*}borders')[int(xf.get('borderId'))].find('{*}bottom')
        assert font.find('{*}b') is not None and fill.find('.//{*}fgColor').get('rgb') == 'FFF2D5E0', where
        assert line.get('style') == 'medium' and line.find('{*}color').get('rgb') == 'FF0070C0', where
    for where in ['E4', 'D5', 'E5', 'D6', 'E6', 'H4', 'G5']:
        xf = styles.find('{*}cellXfs')[int(cells[where].get('s', '0'))]
        assert int(xf.get('fillId', '0')) == 0 and int(xf.get('borderId', '0')) == 0, where
    rules = [(block.get('sqref'), rule) for block in sheet.findall('{*}conditionalFormatting')
             for rule in block.findall('{*}cfRule')]
    rules.sort(key=lambda pair: int(pair[1].get('priority')))
    assert len(rules) == 2, 'Unexpected conditional formatting'
    for index, (ref, rule) in enumerate(rules):
        assert ref == 'G4:H5' and rule.get('type') == 'expression'
        assert rule.get('priority') == str(index + 1) and rule.get('stopIfTrue', '0') == '0'
        assert rule.findtext('{*}formula') == ('G4=2', 'G4=4')[index]
        dxf = styles.find('{*}dxfs')[int(rule.get('dxfId'))]
        color = dxf.find('.//{*}color' if index else './/{*}bgColor')
        assert color.get('rgb') == ('FFE4D5FF', 'FF9C0006')[index]
    assert len(sheet.findall('{*}drawing')) == 1
    assert [n for n in book.namelist() if n.startswith('xl/drawings/') and n.endswith('.xml')] == ['xl/drawings/drawing1.xml']
    drawing = ET.fromstring(book.read('xl/drawings/drawing1.xml'))
    assert len(drawing) == 1 and len(drawing.findall('.//{*}sp')) == 1
    for key, pos in [('from', ('1', '8')), ('to', ('4', '10'))]:
        anchor = drawing.find('.//{*}' + key)
        assert (anchor.findtext('{*}col'), anchor.findtext('{*}row')) == pos
    assert drawing.find('.//{*}cNvPr').get('name') == 'Existing shape'
    assert drawing.find('.//{*}prstGeom').get('prst') == 'rect'
    assert drawing.find('.//{*}spPr/{*}solidFill/{*}srgbClr').get('val') == '145642'
    assert ''.join(n.text or '' for n in drawing.findall('.//{*}t')) == 'Original shape'
    print('Verified the spill, four existing fills, seven unfilled cells, borders, fonts, '
          'two conditional rules and one original drawing. ' +
          ('Verifiable marker present at I10.' if synced else 'I10 is empty.'))
