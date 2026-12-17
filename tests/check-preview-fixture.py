"""Check a disposable preview workbook saved after closing the trace in desktop Excel."""
from pathlib import Path
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile


def check(path, blank=False, autosave=False, synced=False):
    if not __debug__:
        raise RuntimeError('Run without Python optimization so the verification assertions remain active')
    sample = Path(path)
    folder = Path(__file__).resolve().parents[1] / '.trace-checks'
    if (folder.is_symlink() or sample.is_symlink() or sample.resolve().parent != folder.resolve()
            or not re.fullmatch(r"Formula Trace Preview [0-9A-F]{6}\.xlsx", sample.name)):
        raise ValueError("Expected a disposable workbook produced by make-preview-fixture.py")
    with ZipFile(sample) as book:
        for item in book.namelist():
            if item.endswith('.xml'):
                assert b'FormulaTracePreview_' not in book.read(item), f'Preview rule remains in {item}'
        main = ET.fromstring(book.read('xl/workbook.xml'))
        sheet = ET.fromstring(book.read('xl/worksheets/sheet1.xml'))
        styles = ET.fromstring(book.read('xl/styles.xml'))
        if autosave:
            from preview_cloud import verify_cloud
            verify_cloud(book, sheet, styles, synced)
            return
    if blank:
        assert sheet.find('.//{*}conditionalFormatting') is None, 'Unexpected conditional formatting'
        assert sheet.find('.//{*}drawing') is None, 'Unexpected drawing'
        cells = {c.get('r'): c for c in sheet.findall('.//{*}c')}
        assert cells['B2'].findtext('{*}f') == 'D4+F7+SUM(H4:J5)'
        assert float(cells['B2'].findtext('{*}v')) == 0
        for address, cell in cells.items():
            assert cell.get('s', '0') == '0', f'Unexpected formatting on {address}'
            if address != 'B2':
                assert not len(cell), f'Unexpected content in {address}'
        print('B2 formula intact. All eight references are empty, with no added formatting or drawing.')
        return
    assert main.find(".//{*}sheet[@name='Cash Flow']").get('state') == 'hidden'
    assert sheet.find('.//{*}pane').get('state') == 'frozen'
    view = sheet.find(".//{*}selection[@pane='bottomRight']")
    assert view.get('activeCell') == 'R35' and view.get('sqref') == 'R35', 'Escape did not return to R35'
    summary = sheet.find(".//{*}row[@r='39']")
    assert summary.get('collapsed') == '1' and summary.get('hidden') != '1'
    for r in range(33, 39):
        row = sheet.find(f".//{{*}}row[@r='{r}']")
        assert (row.get('hidden') == '1') == (r >= 36), f'Row {r} visibility changed'
        assert (row.get('outlineLevel') == '1') == (r >= 36), f'Row {r} outline changed'
    for n in range(18, 23):
        col = next(c for c in sheet.findall('.//{*}col') if int(c.get('min')) <= n <= int(c.get('max')))
        assert (col.get('hidden') == '1') == (n in (20, 21)), f'Column {n} visibility changed'
        assert (col.get('outlineLevel') == '1') == (n in (20, 21)), f'Column {n} outline changed'
        if n == 22:
            assert col.get('collapsed') == '1', 'Column group lost its collapsed indicator'
    cells = {c.get('r'): c for c in sheet.findall('.//{*}c')}
    assert cells['M33'].find('{*}f').get('ref') == 'M33:N35'
    assert cells['M33'].findtext('{*}f') == '_xlfn.SEQUENCE(3,2)'
    for value, name in enumerate(('M33', 'N33', 'M34', 'N34', 'M35', 'N35'), 1):
        assert float(cells[name].findtext('{*}v')) == value, name
    stress = 'AA8' in cells
    if stress:
        from preview_stress import EXTRA_RULES, verify_styles
        verify_styles(cells, sheet, styles)
    else:
        assert float(cells['R35'].findtext('{*}v')) == 286
    for where in ['M33', 'R35', 'P28', 'Q29', 'U37']:
        xf = styles.find('{*}cellXfs')[int(cells[where].get('s', '0'))]
        font = styles.find('{*}fonts')[int(xf.get('fontId'))]
        fill = styles.find('{*}fills')[int(xf.get('fillId'))]
        line = styles.find('{*}borders')[int(xf.get('borderId'))].find('{*}bottom')
        assert font.find('{*}b') is not None and fill.find('.//{*}fgColor').get('rgb') == 'FFF2D5E0', where
        assert line.get('style') == 'medium' and line.find('{*}color').get('rgb') == 'FF0070C0', where
    rules = [(block.get('sqref'), rule) for block in sheet.findall('{*}conditionalFormatting')
             for rule in block.findall('{*}cfRule')]
    expected = [('P28:Q29', 'P28=2', 0, False), ('P28:Q29', 'P28=4', 1, False)]
    if stress:
        expected.extend(EXTRA_RULES)
    rules.sort(key=lambda pair: int(pair[1].get('priority')))
    assert len(set(r.get('priority') for _, r in rules)) == len(rules), 'Ambiguous priorities'
    overlap = 'D1' in cells and cells['D1'].findtext('{*}v') == '9'
    count = len(expected) + (4 if overlap else 0)
    assert len(rules) == count, f'Expected {count} rules, found {len(rules)}'
    if overlap:
        from preview_stress import verify_overlap
        verify_overlap(rules[len(expected):], styles)
    for index, (area, rule) in enumerate(rules[:len(expected)]):
        ref, formula, appearance, stop = expected[index]
        assert area == ref and rule.get('type') == 'expression', (ref, area)
        assert rule.findtext('{*}formula') == formula, (ref, rule.findtext('{*}formula'))
        assert (rule.get('stopIfTrue', '0') == '1') == stop, (ref, 'stopIfTrue')
        dxf = styles.find('{*}dxfs')[int(rule.get('dxfId'))]
        color = dxf.find('.//{*}bgColor' if appearance == 0 else './/{*}color')
        assert color.get('rgb') == ('FFE4D5FF', 'FF9C0006')[appearance]
    print(f'No preview rules. All {len(rules)} original conditional rules, five pink cells, the spill, '
          'source value, collapsed groups and hidden sheet are intact.')


if __name__ == '__main__':
    if len(sys.argv) == 3 and sys.argv[1] == '--blank-links':
        check(sys.argv[2], blank=True)
    elif len(sys.argv) == 3 and sys.argv[1] in ('--autosave', '--synced'):
        check(sys.argv[2], autosave=True, synced=sys.argv[1] == '--synced')
    elif len(sys.argv) == 2:
        check(sys.argv[1])
    else:
        raise SystemExit('Usage: check-preview-fixture.py [--blank-links|--autosave|--synced] PATH')
