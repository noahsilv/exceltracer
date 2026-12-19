export const palette = {
    across: ['Copied across', '#B7CDE7'], down: ['Copied down', '#D9E5B3'],
    both: ['Copied across and down', '#CDC5AA'], unique: ['Unique formula', '#FFC75C'],
    sheet: ['Other worksheet', '#FFAB70'], external: ['Other workbook', '#F09BB1'],
    constant: ['Formula with only constants', '#E3CAF4'], number: ['Number or logical value', '#FFF98A'],
    validation: ['Validated input', '#A7E8DA'], text: ['Text label', '#E3EFF2'],
    empty: ['Empty cell', '#E8EDF2']
};
export function readColors() {
    try {
        const stored = JSON.parse(localStorage.getItem('formulaTrace.mapColors') || '{}');
        return Object.fromEntries(Object.entries(stored).filter(([k, v]) => Object.prototype.hasOwnProperty.call(palette, k) &&
            (v === '' || (typeof v === 'string' && /^#[0-9a-f]{6}$/i.test(v)))));
    }
    catch {
        return {};
    }
}
// A constant, identifiable rule survives save/reopen without changing base fills.
const marker = '="FormulaTrace.Map.030c881e"="FormulaTrace.Map.030c881e"';
export function mapKind(formula, left, above, valueType, analyze = true) {
    if (!formula) {
        if (valueType === 'Empty')
            return;
        return valueType === 'String' ? 'text' : 'number';
    }
    if (formula === left)
        return formula === above ? 'both' : 'across';
    if (formula === above)
        return 'down';
    if (!analyze)
        return 'unique';
    const syntax = formula.replace(/"(?:[^"]|"")*"/g, '""');
    // Brackets also occur in relative R1C1 references and table columns. A workbook
    // token belongs to the sheet qualifier immediately preceding an exclamation mark.
    const qualifiers = syntax.matchAll(/(?:^|[=+*/^&,:;<>(%\s-])('(?:[^']|'')*'|\[[^\]]+\][\p{L}\p{N}_.]+)!/gu);
    for (const [, qualifier] of qualifiers) {
        if (/\[[^\]]+\]/.test(qualifier))
            return 'external';
    }
    if (syntax.includes('!')) {
        // Error tokens and structured column names can contain literal bangs.
        // Workbook qualifiers were handled above, before skipping brackets.
        const source = syntax.replace(/#(?:REF|DIV\/0|VALUE|NUM|NULL|SPILL|CALC|FIELD|BLOCKED|UNKNOWN|CONNECT|BUSY|PYTHON|GETTING_DATA)!/gi, '');
        let depth = 0;
        for (let i = 0; i < source.length; i++) {
            if (depth && source[i] === "'" && /[\[\]'#@]/.test(source[i + 1])) {
                i++;
                continue;
            }
            if (source[i] === '[')
                depth++;
            else if (source[i] === ']' && depth)
                depth--;
            else if (!depth && source[i] === '!')
                return 'sheet';
        }
    }
    // Recognize literal-only arguments of known functions. Names, user-defined
    // functions and INDIRECT can carry links even when no cell token is visible.
    const literals = syntax.replace(/\b(?:SUM|PRODUCT|AVERAGE|MIN|MAX|ABS|ROUND|ROUNDUP|ROUNDDOWN|IF|AND|OR|NOT|PI|DATE|TIME|INT|MOD|POWER|SQRT)\s*\(/gi, '(');
    if (/^(?:[=+\-*/^%&<>().,\s\d]|""|TRUE\b|FALSE\b|\dE[+-]?\d)+$/i.test(literals))
        return 'constant';
    return 'unique';
}
function column(index) {
    let name = '';
    for (let n = index + 1; n; n = Math.floor((n - 1) / 26))
        name = String.fromCharCode(65 + (n - 1) % 26) + name;
    return name;
}
async function removeMap(sheet, ctx) {
    const formats = sheet.getRange().conditionalFormats;
    formats.load('items/type,items/priority');
    await ctx.sync();
    const custom = formats.items.filter(item => item.type === 'Custom');
    for (const format of custom)
        format.custom.rule.load('formula');
    await ctx.sync();
    const ours = custom.filter(format => format.custom.rule.formula.replace(/^=?/, '=') === marker);
    // On Excel for Mac a conditional format handle can refer to its
    // priority. Removing priority 1 first can shift another rule into
    // priority 2. Removing from the bottom leaves all lower IDs intact.
    ours.sort((a, b) => b.priority - a.priority);
    for (const format of ours)
        format.delete();
    if (ours.length)
        await ctx.sync();
    return ours.length;
}
const maxMapCells = 2000000, maxMapAreas = 512, maxTile = 12000;
const areaProperties = 'items/rowIndex,items/columnIndex,items/rowCount,items/columnCount';
// Excel can report the entire 17-billion-cell sheet as "used" for two
// distant values. Fetch counts first and only load occupied rectangles.
// RangeAreas.cellCount is -1 on overflow. Never treat that as an empty sheet.
async function mapBlocks(used, sync) {
    if (used.rowCount * used.columnCount <= maxMapCells)
        return [used];
    const cells = [used.getSpecialCellsOrNullObject('Constants'), used.getSpecialCellsOrNullObject('Formulas')];
    for (const parts of cells)
        parts.load('areaCount,cellCount');
    await sync();
    const present = cells.filter(parts => !parts.isNullObject);
    let total = 0, areas = 0;
    for (const parts of present) {
        total += parts.cellCount;
        areas += parts.areaCount;
        if (!Number.isSafeInteger(total) || !Number.isSafeInteger(areas) || parts.cellCount < 0 ||
            total > maxMapCells || areas > maxMapAreas)
            throw Error('This sheet is too large or fragmented to map safely. Try a smaller sheet.');
    }
    for (const parts of present)
        parts.areas.load(areaProperties);
    if (present.length)
        await sync();
    return present.flatMap(parts => parts.areas.items);
}
// Read one extra row and column at tile boundaries so relative formulas
// compare with the true neighbors. Never apply a rule to that overlap.
function* tiles(block) {
    const width = Math.min(block.columnCount, maxTile / 2 - 1);
    const height = Math.floor(maxTile / (width + 1)) - 1;
    for (let y = 0; y < block.rowCount; y += height) {
        for (let x = 0; x < block.columnCount; x += width) {
            yield { top: block.rowIndex + y, left: block.columnIndex + x,
                rows: Math.min(height, block.rowCount - y), cols: Math.min(width, block.columnCount - x) };
        }
    }
}
export const included = (kind, colors) => colors[kind] !== '' &&
    (kind !== 'empty' || !!colors.empty);
const uniqueCategories = new Set(['unique', 'sheet', 'external', 'constant']);
// Never call a spill result a hardcoded input. Ask Excel which cells really
// contain constants, formulas and validation instead of guessing from text.
const formulaBit = 1, constantBit = 2, validationBit = 4;
async function cellMask(tile, block, sync, uniqueOnly) {
    const groups = [[tile.getSpecialCellsOrNullObject('Formulas'), formulaBit]];
    if (!uniqueOnly)
        groups.push([tile.getSpecialCellsOrNullObject('Constants'), constantBit], [tile.getSpecialCellsOrNullObject('DataValidations'), validationBit]);
    await sync();
    const present = groups.filter(([areas]) => !areas.isNullObject);
    for (const [areas] of present)
        areas.areas.load(areaProperties);
    if (present.length)
        await sync();
    const { rowIndex: start, columnIndex: origin, rowCount: height, columnCount: width } = block;
    const mask = Array.from({ length: height }, () => new Uint8Array(width));
    for (const [areas, flag] of present)
        for (const area of areas.areas.items) {
            const first = Math.max(0, area.columnIndex - origin);
            const end = Math.min(width, area.columnIndex + area.columnCount - origin);
            const lastRow = Math.min(height, area.rowIndex + area.rowCount - start);
            for (let r = Math.max(0, area.rowIndex - start); r < lastRow; r++)
                for (let c = first; c < end; c++)
                    mask[r][c] |= flag;
        }
    return mask;
}
function runAddress(run) {
    const first = column(run.left) + run.top;
    return run.left === run.right && run.top === run.bottom ? first :
        first + ':' + column(run.right) + run.bottom;
}
function ink(fill) {
    const [r, g, b] = [1, 3, 5].map(i => {
        const v = parseInt(fill.slice(i, i + 2), 16) / 255;
        return v <= .04045 ? v / 12.92 : ((v + .055) / 1.055) ** 2.4;
    });
    return .2126 * r + .7152 * g + .0722 * b > .179 ? '#000000' : '#FFFFFF';
}
export async function toggleMap(colors = {}, options = {}) {
    const { cancelled = () => false, analyze = true, uniqueOnly = false } = options;
    return Excel.run(async (ctx) => {
        const check = () => { if (cancelled())
            throw Error('Formula Map cancelled.'); };
        const sync = async () => { await ctx.sync(); check(); };
        check();
        const sheet = ctx.workbook.worksheets.getActiveWorksheet();
        sheet.load('name');
        if (await removeMap(sheet, ctx))
            return 'Map removed from ' + sheet.name + '.';
        check();
        const used = sheet.getUsedRangeOrNullObject(true);
        used.load('rowIndex,columnIndex,rowCount,columnCount');
        await sync();
        if (used.isNullObject)
            return sheet.name + ' is empty.';
        if (!uniqueOnly && included('empty', colors) && used.rowCount * used.columnCount > maxMapCells)
            throw Error('This sheet is too large to map empty cells. Turn off Empty cell and try again.');
        const blocks = await mapBlocks(used, sync);
        let colored = 0, started = false;
        try {
            for (const block of blocks)
                for (const { top, left, rows, cols } of tiles(block)) {
                    const y = Number(top > used.rowIndex), x = Number(left > used.columnIndex);
                    const start = top - y, origin = left - x, height = rows + y, width = cols + x;
                    const tile = sheet.getRangeByIndexes(start, origin, height, width);
                    tile.load('formulasR1C1,valueTypes');
                    const mask = await cellMask(tile, { rowIndex: start, columnIndex: origin, rowCount: height, columnCount: width }, sync, uniqueOnly);
                    const groups = new Map();
                    const values = tile.formulasR1C1, types = tile.valueTypes;
                    let above = [], prior = new Map();
                    for (let r = 0; r < height; r++) {
                        const row = values[r].map((v, c) => mask[r][c] & formulaBit ? String(v) : '');
                        if (r < y) {
                            above = row;
                            continue;
                        }
                        const kinds = row.map((v, c) => {
                            if (v)
                                return mapKind(v, row[c - 1], above[c], types[r][c], analyze);
                            if (uniqueOnly)
                                return;
                            if (mask[r][c] & validationBit)
                                return 'validation';
                            if (mask[r][c] & constantBit)
                                return mapKind('', '', '', types[r][c]);
                            return types[r][c] === 'Empty' ? 'empty' : undefined;
                        });
                        const current = new Map();
                        for (let c = x; c < width;) {
                            const kind = kinds[c];
                            const begin = c++;
                            while (c < width && kinds[c] === kind)
                                c++;
                            if (!kind || !included(kind, colors) || (uniqueOnly && !uniqueCategories.has(kind)))
                                continue;
                            const key = kind + ':' + begin + ':' + c;
                            const num = start + r + 1;
                            let run = prior.get(key);
                            if (run)
                                run.bottom = num;
                            else {
                                run = { left: origin + begin, right: origin + c - 1, top: num, bottom: num };
                                if (!groups.has(kind))
                                    groups.set(kind, []);
                                groups.get(kind).push(run);
                            }
                            current.set(key, run);
                            colored += c - begin;
                        }
                        above = row;
                        prior = current;
                    }
                    for (const [kind, runs] of groups) {
                        const fill = colors[kind] || palette[kind][1];
                        for (let i = 0; i < runs.length; i += 128) {
                            started = true;
                            const rule = sheet.getRanges(runs.slice(i, i + 128).map(runAddress).join(',')).conditionalFormats.add('Custom');
                            rule.custom.rule.formula = marker;
                            rule.stopIfTrue = false;
                            rule.custom.format.fill.color = fill;
                            rule.custom.format.font.color = ink(fill);
                            rule.priority = 0;
                        }
                    }
                    if (groups.size)
                        await sync();
                }
        }
        catch (error) {
            if (started)
                await removeMap(sheet, ctx);
            throw error;
        }
        if (!colored)
            return 'No cells match the enabled map colors.';
        return 'Mapped ' + colored.toLocaleString() + ' cells on ' + sheet.name + '.';
    });
}
