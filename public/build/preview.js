// Ask Excel for the actual array, including when the user traces a child.
// Never infer its bounds from the surrounding values or their formatting.
export async function spillBounds(ctx, cells, properties) {
    const result = cells.slice();
    const probes = cells.flatMap((cell, i) => {
        if (cell.rowCount !== 1 || cell.columnCount !== 1 || !cell.hasSpill)
            return [];
        const parent = cell.getSpillParentOrNullObject();
        const spill = cell.getSpillingToRangeOrNullObject();
        spill.load(properties);
        return [{ i, parent, spill }];
    });
    if (!probes.length)
        return result;
    await ctx.sync();
    const children = probes.flatMap(({ i, parent, spill }) => {
        if (!spill.isNullObject)
            result[i] = spill;
        else if (!parent.isNullObject) {
            const range = parent.getSpillingToRangeOrNullObject();
            range.load(properties);
            return [{ i, range }];
        }
        return [];
    });
    if (children.length)
        await ctx.sync();
    for (const { i, range } of children)
        if (!range.isNullObject)
            result[i] = range;
    return result;
}
const axes = ['rowHidden', 'columnHidden'];
const properties = 'address,rowIndex,columnIndex,rowCount,columnCount,rowHidden,columnHidden';
const maxDetails = 512;
// A mixed range reports null, never assume it was uniformly hidden. Use
// a bounded, batched read of those individual rows/columns only. Touching
// an entire outline level would also open unrelated or nested groups.
function stripe(sheet, { axis, start, count }) {
    return axis === 'rowHidden' ? sheet.getRangeByIndexes(start, 0, count, 1) :
        sheet.getRangeByIndexes(0, start, 1, count);
}
async function hiddenSpans(ctx, sheet, ranges) {
    const indexes = { rowHidden: new Set(), columnHidden: new Set() };
    const checks = [];
    let limited = false;
    let budget = maxDetails;
    for (const range of ranges)
        for (const axis of axes) {
            if (range[axis] === false)
                continue;
            const start = axis === 'rowHidden' ? range.rowIndex : range.columnIndex;
            const count = axis === 'rowHidden' ? range.rowCount : range.columnCount;
            if (!Number.isInteger(start) || !Number.isInteger(count) || count > budget ||
                (range[axis] !== true && range[axis] !== null)) {
                limited = true;
                continue;
            }
            budget -= count;
            for (let index = start; index < start + count; index++) {
                if (range[axis] === true)
                    indexes[axis].add(index);
                else {
                    const cell = stripe(sheet, { axis, start: index, count: 1 });
                    cell.load(axis);
                    checks.push({ axis, index, cell });
                }
            }
        }
    if (checks.length)
        await ctx.sync();
    for (const { axis, index, cell } of checks)
        if (cell[axis] === true)
            indexes[axis].add(index);
    const spans = [];
    for (const axis of axes)
        for (const index of [...indexes[axis]].sort((a, b) => a - b)) {
            const last = spans[spans.length - 1];
            if (last?.axis === axis && last.start + last.count === index)
                last.count++;
            else
                spans.push({ axis, start: index, count: 1 });
        }
    return { spans, limited };
}
// One owner per workbook's shared runtime. All calls run on the pane's
// navigation queue. No visibility state, sheet names or values go to disk.
export class TraceVisibility {
    constructor() {
        this.skipped = '';
    }
    selection(target) {
        return this.spillAddress ? { ...target, previewAddress: this.spillAddress } : target;
    }
    get active() { return !!this.reveal; }
    get notice() {
        if (this.reveal)
            return 'Hidden cells shown · Close trace before saving';
        return this.skipped;
    }
    async prepare(target) {
        const prior = this.reveal?.target;
        if (prior && prior.sheetId === target.sheetId && prior.address === target.address)
            return;
        await this.restore();
        const addresses = target.address.split(',');
        if (addresses.length > 24) {
            this.skipped = 'Large selection · Hidden cells unchanged';
            return;
        }
        try {
            await Excel.run(async (ctx) => {
                const book = ctx.workbook;
                const sheet = book.worksheets.getItem(target.sheetId);
                const previous = book.worksheets.getActiveWorksheet();
                const cells = addresses.map(address => sheet.getRange(address));
                book.load('autoSave,readOnly');
                book.protection.load('protected');
                previous.load('id');
                sheet.load('visibility');
                sheet.protection.load('protected');
                for (const cell of cells)
                    cell.load(properties + ',hasSpill');
                await ctx.sync();
                const hidden = sheet.visibility === 'Hidden';
                const ranges = await spillBounds(ctx, cells, properties);
                if (ranges.some((r, i) => r !== cells[i])) {
                    const address = [...new Set(ranges.map(r => r.address.slice(r.address.lastIndexOf('!') + 1)))].join(',');
                    if (address.length <= 8192)
                        this.spillAddress = address;
                }
                if (!hidden && sheet.visibility === 'Visible' &&
                    ranges.every(r => r.rowHidden === false && r.columnHidden === false))
                    return;
                if (sheet.visibility !== 'Visible' && !hidden) {
                    this.skipped = 'Restricted sheet · Visibility unchanged';
                    return;
                }
                if (book.autoSave !== false || book.readOnly !== false || sheet.protection.protected !== false ||
                    book.protection.protected !== false) {
                    this.skipped = (book.autoSave ? 'AutoSave on' : 'Protected or read-only') + ' · Visibility unchanged';
                    return;
                }
                if (ranges.some(r => r.rowHidden !== false)) {
                    sheet.autoFilter.load('isDataFiltered');
                    sheet.tables.load('items/autoFilter/isDataFiltered');
                    await ctx.sync();
                    if (sheet.autoFilter.isDataFiltered !== false ||
                        sheet.tables.items.some(t => t.autoFilter.isDataFiltered !== false)) {
                        this.skipped = 'Filter active · Visibility unchanged';
                        return;
                    }
                }
                const { spans, limited } = await hiddenSpans(ctx, sheet, ranges);
                if (limited) {
                    this.skipped = 'Large selection · Hidden cells unchanged';
                    return;
                }
                if (!hidden && !spans.length)
                    return;
                // Record intent before the first write. Excel may apply only part
                // of a batch before rejecting a later command.
                this.reveal = { target, spans, returnTo: hidden ? previous.id : undefined };
                if (hidden)
                    sheet.visibility = 'Visible';
                for (const span of spans)
                    stripe(sheet, span)[span.axis] = false;
                await ctx.sync();
            });
        }
        catch {
            await this.restore();
            this.skipped = 'Could not reveal hidden cells';
        }
    }
    async restore() {
        this.skipped = '';
        this.spillAddress = undefined;
        const reveal = this.reveal;
        if (!reveal)
            return;
        try {
            await Excel.run(async (ctx) => {
                const sheets = ctx.workbook.worksheets;
                const sheet = sheets.getItemOrNullObject(reveal.target.sheetId);
                const active = sheets.getActiveWorksheet();
                sheet.load('visibility');
                if (reveal.returnTo)
                    active.load('id');
                await ctx.sync();
                if (sheet.isNullObject)
                    return;
                for (const span of reveal.spans)
                    stripe(sheet, span)[span.axis] = true;
                if (reveal.returnTo && sheet.visibility === 'Visible') {
                    // Excel cannot hide the active sheet. Leave a later manual
                    // selection on a different sheet alone.
                    if (active.id === reveal.target.sheetId)
                        sheets.getItem(reveal.returnTo).activate();
                    sheet.visibility = 'Hidden';
                }
                await ctx.sync();
            });
            if (this.reveal === reveal)
                this.reveal = undefined;
        }
        catch {
            // Keep the snapshot so the next close, selection or command can retry.
            throw Error('Could not restore hidden cells. Finish editing and press Esc again before saving.');
        }
    }
}
