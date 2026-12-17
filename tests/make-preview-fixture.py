"""Write a disposable frozen-pane, spill and outline test, using only the synthetic Mac sample."""
from pathlib import Path
import sys
from secrets import token_hex
from zipfile import ZIP_DEFLATED, ZipFile
from xml.etree import ElementTree as ET

root = Path(__file__).resolve().parents[1]
if sys.argv[1:] not in ([], ['--stress'], ['--overlap'], ['--blank-links'], ['--autosave']):
    raise SystemExit('Expected no arguments, --stress, --overlap, --autosave or --blank-links')
autosave = '--autosave' in sys.argv
if autosave:
    import preview_cloud as cloud
blank = '--blank-links' in sys.argv
overlap = '--overlap' in sys.argv
stress = overlap or '--stress' in sys.argv
if stress:
    from preview_stress import sheet_xml, styles_xml
out = root / '.trace-checks'
out.mkdir(exist_ok=True)
if out.is_symlink():
    raise SystemExit('Expected a local .trace-checks directory')
target = out / f'Formula Trace Preview {token_hex(3).upper()}.xlsx'
blank_sheet = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="B2"/><sheetViews><sheetView tabSelected="1" workbookViewId="0">
<selection activeCell="B2" sqref="B2"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="17"/>
<sheetData><row r="2"><c r="B2"><f>D4+F7+SUM(H4:J5)</f><v>0</v></c></row></sheetData>
</worksheet>'''
sheet = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:V39"/>
<sheetViews><sheetView tabSelected="1" zoomScale="75" zoomScaleNormal="75" workbookViewId="0">
<pane xSplit="2" ySplit="3" topLeftCell="I24" activePane="bottomRight" state="frozen"/>
<selection pane="topRight" activeCell="I1" sqref="I1"/>
<selection pane="bottomLeft" activeCell="A24" sqref="A24"/>
<selection pane="bottomRight" activeCell="R35" sqref="R35"/>
</sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="18" outlineLevelRow="1" outlineLevelCol="1"/>
<cols><col min="1" max="19" width="11" customWidth="1"/>
<col min="20" max="21" width="11" customWidth="1" hidden="1" outlineLevel="1"/>
<col min="22" max="22" width="11" customWidth="1" collapsed="1"/></cols>
<sheetData>
<row r="1"><c r="A1" t="inlineStr" s="1"><is><t>Frozen</t></is></c><c r="B1" s="1"><v>75</v></c></row>
<row r="27"><c r="P27" t="inlineStr" s="1"><is><t>Block</t></is></c></row>
<row r="28"><c r="P28" s="3"><v>1</v></c><c r="Q28"><v>2</v></c></row>
<row r="29"><c r="P29"><v>3</v></c><c r="Q29" s="3"><v>4</v></c></row>
<row r="32"><c r="M32" t="inlineStr" s="1"><is><t>Spill</t></is></c></row>
<row r="33"><c r="M33" cm="1" s="3"><f t="array" ref="M33:N35">_xlfn.SEQUENCE(3,2)</f><v>1</v></c><c r="N33"><v>2</v></c></row>
<row r="34"><c r="M34"><v>3</v></c><c r="N34"><v>4</v></c><c r="R34" s="1" t="inlineStr"><is><t>Start</t></is></c></row>
<row r="35"><c r="M35"><v>5</v></c><c r="N35"><v>6</v></c>
<c r="R35" s="3"><f>M33+N34+SUM(P28:Q29)+SUM(T36:U38)+'Cash Flow'!B4+Debt!B4</f><v>286</v></c></row>
<row r="36" hidden="1" outlineLevel="1"><c r="T36"><v>1</v></c><c r="U36"><v>2</v></c></row>
<row r="37" hidden="1" outlineLevel="1"><c r="T37"><v>3</v></c><c r="U37" s="3"><v>4</v></c></row>
<row r="38" hidden="1" outlineLevel="1"><c r="T38"><v>5</v></c><c r="U38"><v>6</v></c></row>
<row r="39" collapsed="1"><c r="V39" t="inlineStr" s="1"><is><t>Group</t></is></c></row>
</sheetData>
<conditionalFormatting sqref="P28:Q29">
<cfRule type="expression" dxfId="0" priority="1"><formula>P28=2</formula></cfRule>
<cfRule type="expression" dxfId="1" priority="2"><formula>P28=4</formula></cfRule>
</conditionalFormatting>
</worksheet>'''
metadata = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">
<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1"
 pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1"
 assign="1" coerce="1" cellMeta="1"/></metadataTypes>
<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">
<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>
<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>'''
with ZipFile(root / 'examples' / 'Debt-Model-Mac.xlsx') as sample, ZipFile(target, 'x', ZIP_DEFLATED) as new:
    for item in sample.namelist():
        body = sample.read(item)
        if blank:
            if item == 'xl/worksheets/sheet1.xml':
                body = blank_sheet
        elif item == 'xl/worksheets/sheet1.xml':
            body = cloud.SHEET if autosave else sheet_xml(sheet, overlap) if stress else sheet
        elif item == 'xl/styles.xml':
            body = body.replace(b'<borders count="1">', b'<borders count="2">').replace(
                b'</borders>', b'<border><left/><right/><top/><bottom style="medium">'
                b'<color rgb="FF0070C0"/></bottom><diagonal/></border></borders>')
            body = body.replace(b'fillId="3" borderId="0"', b'fillId="3" borderId="1" applyBorder="1"')
            body = body.replace(b'<dxfs count="0"/>',
                b'<dxfs count="2"><dxf><fill><patternFill><bgColor rgb="FFE4D5FF"/></patternFill></fill></dxf>'
                b'<dxf><font><color rgb="FF9C0006"/></font></dxf></dxfs>')
            if stress:
                body = styles_xml(body)
        elif item == 'xl/workbook.xml':
            body = body.replace(b'name="Cash Flow"', b'name="Cash Flow" state="hidden"')
        elif item == 'xl/_rels/workbook.xml.rels':
            body = body.replace(b'</Relationships>',
                b'<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>')
        elif item == '[Content_Types].xml':
            if autosave:
                body = body.replace(b'</Types>', cloud.DRAWING_TYPE + b'</Types>')
            body = body.replace(b'</Types>', b'<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>')
        ET.fromstring(body)
        new.writestr(item, body)
    if not blank:
        if autosave:
            cloud.add_shape(new)
        ET.fromstring(metadata)
        new.writestr('xl/metadata.xml', metadata)
print(target)
