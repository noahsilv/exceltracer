import { spillBounds } from './preview.js';
import { combineSelection, nameUses, sameAreas, validArea } from './rows.js';
// The manifest allows ExcelApi 1.13. RangeAreas.select arrived in 1.18.
export function canSelectAreas() {
    return Office.context.requirements.isSetSupported('ExcelApi', '1.18');
}
// Use Excel's actual direct relationships, not arbitrary text from a formula.
// A multi-area selection is confined to one worksheet and carries no formatting.
export function sheetHighlight(trace, focus, multi) {
    const first = trace.related.find(area => area.sheetId === focus?.sheetId) ?? trace.related[0];
    if (!first)
        return;
    const addresses = trace.related.filter(area => area.sheetId === first.sheetId).map(area => area.label);
    const joined = addresses.join(',');
    // Keep large selections within Excel's address length limit. Never truncate a range.
    const firstOnly = addresses.length > 1 && (!multi || joined.length > 8192);
    return { sheet: first.sheet, sheetId: first.sheetId, address: firstOnly ? first.label : joined,
        count: firstOnly ? 1 : addresses.length, firstOnly };
}
function localAddress(range) {
    return range.address.slice(range.address.lastIndexOf('!') + 1);
}
export function sameSelection(selection, ref) {
    return selection.worksheet.id === ref.sheetId &&
        sameAreas(selection.areas.items.map(localAddress).join(','), ref.previewAddress || ref.address);
}
// Never move a user's subsequent manual selection when the host hides the pane.
export async function stillSelected(ref) {
    return Excel.run(async (ctx) => {
        const selection = ctx.workbook.getSelectedRanges();
        selection.worksheet.load('id');
        selection.areas.load('items/address');
        await ctx.sync();
        return sameSelection(selection, ref);
    });
}
function isMissingRelationship(error) {
    return typeof error === 'object' && error !== null && 'code' in error && error.code === 'ItemNotFound';
}
// A formula, a nonempty value or a reference is not evidence of a direct
// relationship. Ask Excel for a count, never the values of the next level.
// Excel throws ItemNotFound at sync for an empty link set, so each count
// needs its own request. The pane schedules only rows in view, one at a time.
export async function hasTraceChildren(mode, ref, components) {
    try {
        return await Excel.run(async (ctx) => {
            const cell = ctx.workbook.worksheets.getItem(ref.sheetId).getRange(ref.address);
            if (components && mode === 'inputs') {
                cell.load('formulas');
                await ctx.sync();
                const formula = cell.formulas[0][0];
                if (typeof formula === 'string' && formula.startsWith('='))
                    return true;
            }
            const links = mode === 'inputs' ? cell.getDirectPrecedents() : cell.getDirectDependents();
            const count = links.ranges.getCount();
            await ctx.sync();
            return count.value > 0;
        });
    }
    catch (error) {
        // A busy or protected workbook is inconclusive. Right can still retry.
        return isMissingRelationship(error) ? false : undefined;
    }
}
// Query only names used by the formula, in batches. Worksheet scope wins,
// including a local constant shadowing a workbook-level range. An inaccessible
// name must never prevent Excel's direct reference list from opening.
async function resolveNames(ctx, owner, formula, sync) {
    const result = [];
    const uses = [...nameUses(formula)];
    if (!uses.length || !ctx.workbook.names || !owner.names)
        return result;
    for (let i = 0; i < uses.length; i += 64) {
        const requests = uses.slice(i, i + 64).map(([key, { name, sheet }]) => {
            const scope = sheet ? ctx.workbook.worksheets.getItem(sheet) : owner;
            const local = scope.names.getItemOrNullObject(name);
            const global = sheet ? undefined : ctx.workbook.names.getItemOrNullObject(name);
            local.load('type');
            global?.load('type');
            return { key, local, global };
        });
        await sync();
        const targets = [];
        for (const { key, local, global } of requests) {
            const item = local.isNullObject ? global : local;
            if (!item || item.isNullObject || item.type !== 'Range')
                continue;
            const range = item.getRangeOrNullObject();
            range.load('address,worksheet/id,worksheet/name');
            targets.push({ key, range });
        }
        if (!targets.length)
            continue;
        await sync();
        for (const { key, range } of targets) {
            if (range.isNullObject)
                continue;
            const address = localAddress(range);
            if (validArea(address))
                result.push({ key, address, sheet: range.worksheet.name, sheetId: range.worksheet.id });
        }
    }
    return result;
}
export async function inspect(mode, target, selectTarget = true, cancelled = () => false) {
    return Excel.run(async (context) => {
        // A large disjoint selection requires a separate query per area. Escape
        // must be able to cut the sequence short even when Excel returns no links.
        const check = () => { if (cancelled())
            throw Error('Trace cancelled.'); };
        const sync = async () => { await context.sync(); check(); };
        check();
        const workbook = context.workbook;
        const selection = target
            ? workbook.worksheets.getItem(target.sheetId).getRanges(target.address)
            : workbook.getSelectedRanges();
        selection.worksheet.load('id,name');
        selection.areas.load('items/address,items/rowCount,items/columnCount');
        await sync();
        const sources = selection.areas.items;
        const first = sources[0];
        const single = sources.length === 1 && first.rowCount === 1 && first.columnCount === 1;
        if (single) {
            first.load('text,formulas,hasSpill');
            await sync();
        }
        const expression = single ? first.formulas[0][0] : undefined;
        const trace = {
            sheetId: selection.worksheet.id, sheet: selection.worksheet.name,
            address: sources.map(localAddress).join(','),
            formula: typeof expression === 'string' && expression.startsWith('=') ? expression : '',
            value: single ? first.text[0][0] : sources.length === 1
                ? first.rowCount + ' × ' + first.columnCount : sources.length + ' selected areas',
            related: [], total: 0
        };
        const unique = new Map();
        if (single && first.hasSpill)
            trace.spill = true;
        for (const source of sources) {
            check();
            // Excel signals an empty result with ItemNotFound at sync. Isolate each query so
            // an unrelated selected cell cannot discard the other cells' dependencies.
            try {
                const links = mode === 'inputs' ? source.getDirectPrecedents() : source.getDirectDependents();
                links.ranges.load('items/address,items/rowCount,items/columnCount,items/worksheet/id,items/worksheet/name');
                await sync();
                for (const area of links.ranges.items)
                    unique.set(JSON.stringify([area.worksheet.id, area.address]), area);
            }
            catch (error) {
                if (!isMissingRelationship(error))
                    throw error;
            }
        }
        check();
        const areas = [...unique.values()];
        trace.total = areas.length;
        // Keep large blocks intact. Fetch display text only for the first cell of each visible area.
        const visible = areas.slice(0, 100);
        const previews = visible.map(area => {
            const firstCell = area.getCell(0, 0);
            firstCell.load('address,text,values');
            return firstCell;
        });
        if (previews.length)
            await sync();
        trace.related = areas.map((area, index) => {
            const preview = previews[index];
            const isBlock = area.rowCount > 1 || area.columnCount > 1;
            const label = localAddress(area);
            const leading = label.split(':')[0];
            const address = preview ? localAddress(preview) : /^\$?[A-Z]+$/i.test(leading) ? leading + '1'
                : /^\$?\d+$/.test(leading) ? 'A' + leading : leading;
            const value = preview?.text[0][0] || '';
            return {
                sheetId: area.worksheet.id, sheet: area.worksheet.name, address, label,
                value: preview && isBlock ? 'First cell ' + address + ' · ' + value : value,
                ...(!isBlock && typeof preview?.values?.[0][0] === 'number' ? { numeric: preview.values[0][0] } : {})
            };
        });
        if (!single)
            combineSelection(trace);
        if (mode === 'inputs' && trace.formula && trace.related.length) {
            try {
                const names = await resolveNames(context, selection.worksheet, trace.formula, sync);
                if (names.length)
                    trace.names = names;
            }
            catch {
                check(); // An optional lookup must not swallow an Escape request.
            }
        }
        if (target && selectTarget) {
            selection.worksheet.activate();
            if (sources.length > 1 && canSelectAreas())
                selection.select();
            else
                first.select();
            await sync();
        }
        return trace;
    });
}
// Excel often merges two adjacent inputs (e.g. B2+B3) into one returned
// area. Fetch only the single cells identified by the formula parser, in a
// single batch. Do not load an entire range just to populate a visible row.
export async function loadReferenceValues(rows) {
    const missing = rows.slice(0, 100).filter(row => row.value === undefined && row.ref &&
        /^\$?[A-Z]+\$?\d+$/i.test(row.ref.address));
    if (!missing.length)
        return;
    try {
        await Excel.run(async (ctx) => {
            const cells = missing.map(row => {
                const { sheetId, address } = row.ref;
                const cell = ctx.workbook.worksheets.getItem(sheetId).getRange(address);
                cell.load('text,values');
                return cell;
            });
            await ctx.sync();
            cells.forEach((cell, i) => {
                missing[i].value = cell.text[0][0];
                if (typeof cell.values?.[0][0] === 'number')
                    missing[i].numeric = cell.values[0][0];
            });
        });
    }
    catch {
        // Selection still retries the value and reports any per-cell access error.
    }
}
const geometry = 'left,top,width,height,rowIndex,columnIndex';
const desktopMac = () => !!Office.PlatformType && Office.context.platform === Office.PlatformType.Mac;
// Mac Excel's point-based ScrollIntoView can overshoot both axes at
// fractional zoom, e.g. R35 becomes invisible above and left of Z50.
// Use worksheet indices on the affected axes. Keep the rest of the
// viewport fixed, including cells in a frozen strip.
function scrollToFrame(win, view, frame) {
    const across = !view || frame.left < view.left || frame.left + frame.width > view.left + view.width;
    const down = !view || frame.top < view.top || frame.top + frame.height > view.top + view.height;
    if (!across && !down)
        return false;
    if (!view || !desktopMac()) {
        win.scrollIntoView(frame.left, frame.top, frame.width, frame.height);
        return true;
    }
    const x = frame.columnIndex, y = frame.rowIndex;
    const xFrozen = win.freezePanes && x < win.splitColumn;
    const yFrozen = win.freezePanes && y < win.splitRow;
    if (across && !xFrozen && Number.isInteger(x))
        win.scrollColumn = x + 1;
    if (down && !yFrozen && Number.isInteger(y))
        win.scrollRow = y + 1;
    return (across && !xFrozen) || (down && !yFrozen);
}
function fitsView(block, view) {
    return block.width > 0 && block.height > 0 && block.width <= view.width && block.height <= view.height;
}
// A docked pane can cover a cell on launch or after switching views.
// Scroll without reselecting or moving keyboard focus from the explorer.
export async function revealOpening(ref) {
    if (!Office.context.requirements.isSetSupported('ExcelApiDesktop', '1.1'))
        return;
    try {
        await Excel.run(async (ctx) => {
            const win = ctx.workbook.application.activeWindow;
            const view = win.visibleRange, selection = ctx.workbook.getSelectedRanges();
            selection.worksheet.load('id');
            selection.areas.load('items/address');
            const leading = (ref.previewAddress || ref.address).split(',')[0];
            const range = selection.worksheet.getRange(leading);
            const start = range.getCell(0, 0);
            const block = leading.includes(':') ? range : undefined;
            block?.load(geometry);
            start.load(geometry);
            view.load(geometry);
            if (desktopMac())
                win.load('freezePanes,splitColumn,splitRow');
            await ctx.sync();
            if (!sameSelection(selection, ref) || !start.width || !start.height)
                return;
            const frame = block && fitsView(block, view) ? block : start;
            if (scrollToFrame(win, view, frame))
                await ctx.sync();
        });
    }
    catch { /* No scroll API in this window. The native selection remains. */ }
}
export async function selectReference(ref, firstOnly = false) {
    return Excel.run(async (ctx) => {
        const sheet = ctx.workbook.worksheets.getItem(ref.sheetId);
        const display = firstOnly ? ref.address : ref.previewAddress || ref.address;
        const [leading, second] = display.split(',', 2);
        const leadingRange = sheet.getRange(leading);
        const first = (display === ref.address ? leadingRange : sheet.getRange(ref.address.split(',')[0])).getCell(0, 0);
        const range = firstOnly ? first : second && canSelectAreas() ? sheet.getRanges(display) : leadingRange;
        const canScroll = Office.context.requirements.isSetSupported('ExcelApiDesktop', '1.1');
        first.load(canScroll ? 'text,formulas,' + geometry + ',rowCount,columnCount,hasSpill' : 'text,formulas');
        sheet.activate();
        range.select();
        await ctx.sync();
        if (canScroll) {
            // Prefer the complete block when it fits. For oversized references
            // (including whole columns), keep the leading cell in view.
            try {
                const window = ctx.workbook.application.activeWindow;
                const visible = window.visibleRange;
                let frame = first;
                // Scrolling an already visible cell moves it to the corner on Mac,
                // hiding row labels and column headings that explain the reference.
                if (visible) {
                    if (desktopMac())
                        window.load('freezePanes,splitColumn,splitRow');
                    const block = !firstOnly && leading.includes(':');
                    visible.load(geometry);
                    if (block)
                        leadingRange.load(geometry);
                    await ctx.sync();
                    const bounds = block ? leadingRange : firstOnly || !first.hasSpill ? first :
                        (await spillBounds(ctx, [first], geometry))[0];
                    if (fitsView(bounds, visible))
                        frame = bounds;
                }
                if (scrollToFrame(window, visible, frame))
                    await ctx.sync();
            }
            catch {
                // The selection already succeeded. Some desktop windows cannot scroll (for example, a frozen pane).
            }
        }
        const expression = first.formulas[0][0];
        return { value: first.text[0][0], formula: typeof expression === 'string' && expression.startsWith('=') ? expression : '' };
    });
}
