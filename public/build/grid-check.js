// Some Excel windows expose a canvas but no accessible headers on first
// open. Only for an active canvas verified by the Mac helper, ask Excel for
// row and column sizes. No screen coordinates or cell data are returned.
export function scaleStripe(sizes, zoom) {
    if (!Number.isInteger(zoom) || zoom < 10 || zoom > 400 ||
        sizes.some(n => !Number.isFinite(n) || n < 0 || n > 8192))
        return;
    // Mac Excel rounds each column and row separately at the current zoom.
    return sizes.map(n => n === 0 ? 0 : Math.max(1, Math.round(n * zoom / 100)));
}
export function matchesStripe(extent, header, sizes) {
    if (!sizes.length || !Number.isInteger(extent) || !Number.isInteger(header) ||
        header < 8 || header > 160 || header >= extent)
        return false;
    const stop = header + sizes.reduce((a, b) => a + b, 0);
    const last = sizes.slice().reverse().find(n => n > 0);
    // Excel includes the partial trailing cell in visibleRange.
    return !!last && stop >= extent - 2 && stop - last < extent + 2;
}
export async function measureGrid(ctx, scope, isCurrent) {
    const [x, y, w, h] = scope;
    const win = ctx.workbook.application.activeWindow;
    const view = win.visibleRange;
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    const props = 'left,top,width,height,rowIndex,columnIndex,rowCount,columnCount';
    const windowProps = 'zoom,showHeadings,split,freezePanes,showRightToLeft,usableWidth,usableHeight,showFormulas';
    win.load(windowProps);
    view.load(props);
    await ctx.sync();
    const zoom = win.zoom, firstRow = view.rowIndex, firstCol = view.columnIndex;
    const nx = view.columnCount, ny = view.rowCount;
    const supported = (value) => value.showHeadings && !value.split && !value.freezePanes &&
        !value.showRightToLeft && !value.showFormulas && Math.abs(value.usableWidth - w) <= 2 &&
        Math.abs(value.usableHeight - h) <= 2;
    if (!isCurrent() || !supported(win) ||
        ![firstRow, firstCol, nx, ny, zoom, w, h, x, y].every(Number.isSafeInteger) ||
        firstRow < 0 || firstCol < 0 || nx < 1 || nx > 192 || ny < 1 || ny > 256 ||
        (zoom !== 100 && (firstRow > 256 || firstCol > 128)))
        return;
    const sx = zoom === 100 ? firstCol : 0, sy = zoom === 100 ? firstRow : 0;
    const ws = Array.from({ length: nx + firstCol - sx }, (_, i) => {
        const cell = sheet.getRangeByIndexes(firstRow, sx + i, 1, 1);
        cell.load('width');
        return cell;
    });
    const hs = Array.from({ length: ny + firstRow - sy }, (_, i) => {
        const cell = sheet.getRangeByIndexes(sy + i, firstCol, 1, 1);
        cell.load('height');
        return cell;
    });
    // pointsToScreenPixels does not zoom cell distances on Mac. Use it only
    // for the sheet origin. Add rounded individual dimensions when scrolled.
    const left = win.pointsToScreenPixelsX(zoom === 100 ? view.left : 0);
    const top = win.pointsToScreenPixelsY(zoom === 100 ? view.top : 0);
    const again = ctx.workbook.application.activeWindow;
    const after = again.visibleRange;
    const before = [view.left, view.top, view.width, view.height, firstRow, firstCol, ny, nx];
    after.load(props);
    again.load(windowProps);
    await ctx.sync();
    if (!isCurrent() || again.zoom !== zoom || !supported(again) ||
        [after.left, after.top, after.width, after.height, after.rowIndex, after.columnIndex,
            after.rowCount, after.columnCount].some((n, i) => n !== before[i]))
        return;
    const cols = scaleStripe(ws.map(c => c.width), zoom);
    const rows = scaleStripe(hs.map(c => c.height), zoom);
    if (!cols || !rows)
        return;
    const dx = cols.splice(0, firstCol - sx).reduce((a, b) => a + b, 0);
    const dy = rows.splice(0, firstRow - sy).reduce((a, b) => a + b, 0);
    const headX = Math.round(left.value + dx - x), headY = Math.round(top.value + dy - y);
    if (!matchesStripe(w, headX, cols) || !matchesStripe(h, headY, rows))
        return;
    return [[w, h, headX, headY, firstCol + 1, firstRow + 1, zoom], cols, rows];
}
// Read only geometry on this Mac, never a sheet name, address, formula or
// cell value. The pane displays it only on a manual Check grid request.
export async function checkGrid() {
    if (!Office.context.requirements?.isSetSupported('ExcelApiDesktop', '1.1'))
        return 'Excel desktop window information is unavailable.';
    const round = (...n) => n.map(v => Math.round(v * 100) / 100).join(', ');
    try {
        return await Excel.run(async (ctx) => {
            const win = ctx.workbook.application.activeWindow;
            const view = win.visibleRange;
            const first = view.getCell(0, 0);
            const active = ctx.workbook.getActiveCell();
            const lines = [];
            const size = 'left,top,width,height';
            view.load(size);
            first.load(size);
            active.load(size);
            win.load('zoom,showHeadings,split,freezePanes,showRightToLeft');
            await ctx.sync();
            if (!win.showHeadings)
                return 'Headings are hidden. Restore them under View → Headings to retry.';
            lines.push('Headings on · ' + win.zoom + '%' + (win.freezePanes ? ' · frozen' : '') + (win.split ? ' · split' : '') +
                (win.showRightToLeft ? ' · right to left' : ''));
            lines.push('Visible size ' + round(view.width, view.height) + '. Corner ' + round(first.width, first.height) + '.');
            lines.push('Target offset ' + round(active.left - view.left, active.top - view.top) +
                ' and size ' + round(active.width, active.height) + '.');
            try {
                const x = [0, view.left, view.left + 72, active.left, active.left + active.width].map(v => win.pointsToScreenPixelsX(v));
                const y = [0, view.top, view.top + 72, active.top, active.top + active.height].map(v => win.pointsToScreenPixelsY(v));
                await ctx.sync();
                lines.push('Horizontal ' + round(...x.map(v => v.value)) + '.');
                lines.push('Vertical ' + round(...y.map(v => v.value)) + '.');
            }
            catch {
                lines.push('No screen conversion.');
            }
            try {
                win.load('left,top,width,height,usableWidth,usableHeight,splitHorizontal,splitVertical,view,scrollColumn,scrollRow,splitColumn,splitRow');
                await ctx.sync();
                lines.push('Window ' + round(win.left, win.top, win.width, win.height) + '.');
                lines.push('Usable ' + round(win.usableWidth, win.usableHeight) + '. Split ' + round(win.splitHorizontal, win.splitVertical) + '.');
                lines.push('Scroll ' + round(win.scrollColumn, win.scrollRow) + '. Frozen count ' + round(win.splitColumn, win.splitRow) + '.');
            }
            catch {
                lines.push('No window dimensions.');
            }
            return lines.join(' ');
        });
    }
    catch {
        return 'Excel could not report its layout. Finish editing and check again.';
    }
}
