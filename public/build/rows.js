import { expression } from './expression.js';
// A short list is faster to scan as-is. Keep whole columns and very large
// rectangles navigable without materializing millions of Excel cells.
const groupAfter = 10;
const cellsPerBlock = 1000;
const bulkLimit = 5000;
const plain = (s) => s.replace(/\$/g, '').toUpperCase();
function coords(a) {
    const m = /^([A-Z]+)(\d+)$/.exec(plain(a));
    if (!m)
        return;
    return [Array.from(m[1]).reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0), Number(m[2])];
}
function cellName(col, row) {
    let letters = '';
    while (col > 0) {
        col--;
        letters = String.fromCharCode(65 + col % 26) + letters;
        col = Math.floor(col / 26);
    }
    return letters + row;
}
function bounds(address) {
    // Validate the original punctuation before removing absolute markers.
    if (!/^(?:\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6})$/i.test(address))
        return;
    const [a, b = a] = plain(address).split(':');
    const columns = /^[A-Z]+$/.test(a) && /^[A-Z]+$/.test(b);
    const rows = /^\d+$/.test(a) && /^\d+$/.test(b);
    const start = coords(columns ? a + '1' : rows ? 'A' + a : a);
    const end = coords(columns ? b + '1048576' : rows ? 'XFD' + b : b);
    if (!start || !end)
        return;
    const box = { left: Math.min(start[0], end[0]), top: Math.min(start[1], end[1]),
        right: Math.max(start[0], end[0]), bottom: Math.max(start[1], end[1]) };
    return box.right <= 16384 && box.bottom <= 1048576 ? box : undefined;
}
const size = (box) => (box.right - box.left + 1) * (box.bottom - box.top + 1);
const encloses = (outer, inner) => outer.left <= inner.left && outer.top <= inner.top &&
    outer.right >= inner.right && outer.bottom >= inner.bottom;
// Excel can merge adjacent references. Check the union of the parsed pieces
// at row boundaries, without enumerating cells or counting overlaps twice.
function covers(area, parts) {
    if (parts.reduce((n, part) => n + size(part), 0) < size(area))
        return false;
    const ordered = parts.slice().sort((a, b) => a.left - b.left);
    const cuts = new Set([area.top, ...parts.flatMap(p => [p.top, p.bottom + 1])]);
    for (const y of cuts) {
        if (y < area.top || y > area.bottom)
            continue;
        let next = area.left;
        for (const part of ordered) {
            if (y < part.top || y > part.bottom)
                continue;
            if (part.left > next)
                return false;
            next = Math.max(next, part.right + 1);
            if (next > area.right)
                break;
        }
        if (next <= area.right)
            return false;
    }
    return true;
}
// Excel may merge adjacent cells, split a multi-range selection or
// spell A:A as A1:A1048576. Compare the two canonical decompositions
// so a missing interior cell can never be mistaken for the same target.
export function sameAreas(left, right) {
    const a = plain(left).split(',').sort(), b = plain(right).split(',').sort();
    if (a.join(',') === b.join(','))
        return true;
    const one = disjointBlocks(a), two = disjointBlocks(b);
    return !!one && !!two && one.length === two.length &&
        one.every((box, i) => box.left === two[i].left && box.top === two[i].top &&
            box.right === two[i].right && box.bottom === two[i].bottom);
}
export const validArea = (address) => !!bounds(address);
const referenceWord = (text) => text.replace(/^@\s*/, '').replace(/#?%+$/, '').replace(/#$/, '').trimEnd();
// Look up only tokens that can be defined names. Never enumerate a user's
// names or interpret quoted strings, table headers or external workbook paths.
export function nameUses(formula) {
    const names = new Map();
    const visit = (part) => {
        if (part.kind) {
            // A local binding can shadow a workbook name anywhere in this call.
            if (part.kind === 'call' && /^(?:_xlfn\.)?(?:LET|LAMBDA)$/i.test(part.text))
                return;
            part.children?.forEach(visit);
            return;
        }
        const word = referenceWord(part.text);
        const bang = word.lastIndexOf('!'), name = word.slice(bang + 1);
        if (!/^[\p{L}_\\][\p{L}\p{M}\p{N}._\\]{0,254}$/u.test(name) ||
            /^(?:TRUE|FALSE|R|C)$/i.test(name) || validArea(name))
            return;
        const prefix = word.slice(0, bang);
        if (bang >= 0 && (!/^(?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)$/u.test(prefix) || /[\[\]]/.test(prefix)))
            return;
        const sheet = bang < 0 ? undefined : prefix.replace(/^'|'$/g, '').replace(/''/g, "'");
        names.set(word.toUpperCase(), { name, sheet });
    };
    if (formula)
        visit(expression(formula));
    return names;
}
const label = (box) => cellName(box.left, box.top) + ':' + cellName(box.right, box.bottom);
const sheetOf = (row) => row.location.slice(0, row.location.lastIndexOf('!'));
// Excel can return the same cell in overlapping blocks, especially when
// selected areas were inspected separately. Work on row boundaries, never
// on all the cells in a column. Extend only identical adjacent spans so
// non-rectangular selections never pick up holes.
function disjointBlocks(addresses) {
    const events = new Map();
    for (const address of addresses) {
        const box = bounds(address);
        if (!box)
            return;
        for (const y of [box.top, box.bottom + 1]) {
            const at = events.get(y);
            if (at)
                at.push(box);
            else
                events.set(y, [box]);
        }
    }
    const rows = [...events.keys()].sort((a, b) => a - b);
    const active = new Set(), result = [];
    let previous = new Map();
    // A striped cross-product can be much larger than Excel's answer. On
    // such inputs keep Excel's areas intact and omit the distinct count.
    let budget = 500000 + 16 * addresses.length;
    for (let i = 0; i < rows.length - 1; i++) {
        const top = rows[i], bottom = rows[i + 1] - 1;
        for (const box of events.get(top)) {
            if (box.top === top)
                active.add(box);
            else
                active.delete(box);
        }
        budget -= active.size;
        if (budget < 0)
            return;
        const spans = [...active].sort((a, b) => a.left - b.left);
        const current = new Map();
        for (let j = 0; j < spans.length;) {
            const left = spans[j].left;
            let right = spans[j++].right;
            while (j < spans.length && spans[j].left <= right + 1)
                right = Math.max(right, spans[j++].right);
            const prior = previous.get(left);
            if (prior && prior.right === right) {
                prior.bottom = bottom;
                current.set(left, prior);
            }
            else {
                if (result.length >= Math.max(10000, 4 * addresses.length))
                    return;
                const block = { left, right, top, bottom };
                result.push(block);
                current.set(left, block);
            }
        }
        previous = current;
    }
    return result;
}
const cellsLabel = (count) => count.toLocaleString('en-US') + (count === 1 ? ' cell' : ' cells');
// Keep the opening address unchanged for Back and Escape. Aggregate only
// a multi-cell source. A single formula keeps its exact tokens and order.
export function combineSelection(trace) {
    if (trace.formula)
        return;
    const sources = disjointBlocks(trace.address.split(','));
    if (!sources || (sources.length === 1 && size(sources[0]) === 1))
        return;
    const sheets = new Map();
    for (const item of trace.related) {
        const sheet = sheets.get(item.sheetId);
        if (sheet)
            sheet.push(item);
        else
            sheets.set(item.sheetId, [item]);
    }
    const related = [];
    let cells = 0;
    for (const [sheetId, items] of sheets) {
        const blocks = disjointBlocks(items.map(item => item.label));
        if (!blocks)
            return;
        const originals = new Map(items.map(item => [plain(item.label), item]));
        for (const box of blocks) {
            const count = size(box);
            cells += count;
            const address = cellName(box.left, box.top);
            const full = count === 1 ? address : label(box);
            // A newly split cell gets its own value lazily from the pane. Never
            // assign it another cell's display text or the top-left block value.
            related.push(originals.get(full) || { sheetId, sheet: items[0].sheet,
                address, label: full, value: '' });
        }
    }
    trace.value = cellsLabel(sources.reduce((n, box) => n + size(box), 0));
    trace.related = related;
    trace.total = related.length;
    trace.selection = { links: cells, sheets: sheets.size };
}
export function selectionSummary(trace, mode) {
    if (!trace.selection)
        return '';
    const { links, sheets } = trace.selection;
    const kind = mode === 'inputs' ? 'precedent' : 'dependent';
    return (links ? links.toLocaleString('en-US') : 'No') + ' direct ' + kind + (links === 1 ? '' : 's') +
        (sheets > 1 ? ' · ' + sheets + ' sheets' : '');
}
function groupRange(row, box) {
    row.group = { kind: 'range', sheet: sheetOf(row), box };
    row.value = size(box).toLocaleString('en-US') + ' cells';
}
// Short ranges expand into individual cells in row-major order. Subdivide
// bigger ones into at most 100 exact subranges per step. No worksheet reads.
function splitRange(row, group) {
    const { box, sheet } = group;
    const rows = [];
    function add(address, part) {
        const child = { title: address, location: sheet + '!' + address,
            ref: { sheetId: row.ref.sheetId, address }, part: row.part };
        if (part && size(part) > 1)
            groupRange(child, part);
        rows.push(child);
    }
    if (size(box) <= cellsPerBlock) {
        for (let r = box.top; r <= box.bottom; r++) {
            for (let c = box.left; c <= box.right; c++)
                add(cellName(c, r));
        }
    }
    else {
        const vertical = box.bottom - box.top >= box.right - box.left;
        const [start, end] = vertical ? [box.top, box.bottom] : [box.left, box.right];
        const step = Math.ceil((end - start + 1) / 100);
        for (let i = start; i <= end; i += step) {
            const last = Math.min(end, i + step - 1);
            const part = vertical ? { ...box, top: i, bottom: last } : { ...box, left: i, right: last };
            add(size(part) === 1 ? cellName(part.left, part.top) : label(part), part);
        }
    }
    return rows;
}
// referenceRows has already de-duplicated the coordinates. Only use a
// rectangular label when the bounding box contains exactly those cells.
function sheetHeading(members, distinct) {
    const sheet = sheetOf(members[0]);
    const box = { left: Infinity, top: Infinity, right: 0, bottom: 0 };
    let contiguous = true;
    for (const row of members) {
        const point = coords(row.ref.address);
        if (!point) {
            contiguous = false;
            break;
        }
        box.left = Math.min(box.left, point[0]);
        box.right = Math.max(box.right, point[0]);
        box.top = Math.min(box.top, point[1]);
        box.bottom = Math.max(box.bottom, point[1]);
    }
    const exact = contiguous && size(box) === members.length;
    return { title: exact ? label(box) : 'Links', location: sheet,
        value: distinct ? cellsLabel(members.reduce((n, m) => n + size(bounds(m.ref.address)), 0)) :
            members.length + (exact ? ' cells' : ' refs'), group: { kind: 'sheet', sheet, members } };
}
function byWorksheet(rows, distinct) {
    if (rows.length <= groupAfter)
        return rows;
    const sheets = new Map();
    for (const row of rows) {
        const id = row.ref.sheetId;
        if (!sheets.has(id))
            sheets.set(id, []);
        sheets.get(id).push(row);
    }
    return [...sheets.values()].map(members => members.length === 1 ? members[0] : sheetHeading(members, distinct));
}
export function traceTree(trace, mode) {
    const used = new Set();
    const named = new Map(trace.names?.map(item => [item.key, item]));
    const areas = trace.related.map(r => bounds(r.label));
    const coverage = new Map();
    // Index individual cells once. Looking through every Excel link for
    // every formula term becomes quadratic on long, sparse calculations.
    // Only multi-cell ranges need a containment test. Preserve Excel's first
    // match if an overlapping range appears before an individual cell.
    const sheets = new Map();
    const cellKey = (address, box) => box && size(box) === 1 ? cellName(box.left, box.top) : plain(address);
    if (mode === 'inputs' && trace.formula)
        trace.related.forEach((link, index) => {
            const name = link.sheet.toUpperCase(), box = areas[index];
            let table = sheets.get(name);
            if (!table)
                sheets.set(name, table = { cells: new Map(), blocks: [] });
            if (box && size(box) > 1)
                table.blocks.push({ index, box });
            else {
                const key = cellKey(link.label, box);
                if (!table.cells.has(key))
                    table.cells.set(key, index);
            }
        });
    function match(sheet, address, box) {
        const table = sheets.get(sheet.toUpperCase());
        if (!table)
            return -1;
        const index = table.cells.get(cellKey(address, box)) ?? -1;
        if (box)
            for (const block of table.blocks) {
                if (index >= 0 && block.index >= index)
                    break;
                if (encloses(block.box, box))
                    return block.index;
            }
        return index;
    }
    function related(i) {
        const r = trace.related[i];
        return { title: r.label, location: r.sheet + '!' + r.label, value: r.value || undefined,
            ref: { sheetId: r.sheetId, address: r.label } };
    }
    function describe(part, allowNames = true) {
        const row = { title: part.text, info: part.role, part };
        if (part.children) {
            const scoped = part.kind === 'call' && /^(?:_xlfn\.)?(?:LET|LAMBDA)$/i.test(part.text);
            row.children = part.children.map(child => describe(child, allowNames && !scoped));
            return row;
        }
        // Prefix @, spill # and postfix % describe how Excel uses a reference.
        // Keep the original span, but match the underlying address only when
        // Excel itself reported the dependency. Never infer a link from text.
        const word = referenceWord(part.text);
        const bang = word.lastIndexOf('!');
        const name = allowNames ? named.get(word.toUpperCase()) : undefined;
        const sheet = name?.sheet ?? (bang < 0 ? trace.sheet : word.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'"));
        const source = name?.address ?? word.slice(bang + 1).split(':').map(piece => piece.trim()).join(':');
        const addr = plain(source);
        const box = bounds(source);
        const i = box ? match(sheet, addr, box) : -1;
        if (i >= 0 && (!name || trace.related[i].sheetId === name.sheetId)) {
            const r = trace.related[i];
            if (name)
                row.alias = word.slice(bang + 1);
            if (plain(r.label) === addr)
                used.add(i);
            else if (box) {
                const parts = coverage.get(i) || [];
                parts.push(box);
                coverage.set(i, parts);
            }
            row.location = r.sheet + '!' + addr;
            row.ref = { sheetId: r.sheetId, address: addr };
            if (plain(r.label) === addr) {
                row.value = r.value || undefined;
                if (r.numeric !== undefined)
                    row.numeric = r.numeric;
            }
        }
        else if (/^(?:\d+(?:\.\d*)?(?:E[+-]?\d+)?|TRUE|FALSE|"(?:[^"]|"")*")$/i.test(part.text))
            row.value = part.text;
        return row;
    }
    const root = { title: trace.address, location: trace.sheet + '!' + trace.address, value: trace.value,
        ref: { sheetId: trace.sheetId, address: trace.address }, children: [] };
    if (trace.selection)
        root.info = 'Source';
    if (mode === 'inputs' && trace.formula)
        root.children.push(describe(expression(trace.formula)));
    areas.forEach((area, i) => {
        if (used.has(i))
            return;
        // If a name or a structured reference accounts for the rest of a merged area,
        // retain Excel's full block as a navigable result.
        if (!area || !covers(area, coverage.get(i) || []))
            root.children.push(related(i));
    });
    return root;
}
export function referenceRows(tree) {
    const rows = [];
    const first = new Map();
    function visit(row) {
        if (row.ref) {
            const key = JSON.stringify([row.ref.sheetId, plain(row.ref.address)]);
            const prior = first.get(key);
            if (!prior) {
                first.set(key, row);
                row.occurrences = undefined;
                rows.push(row);
            }
            else if (prior.part && row.part) {
                // The list has one row per link, while the formula can repeat it.
                (prior.occurrences ?? (prior.occurrences = [prior.part])).push(row.part);
            }
        }
        row.children?.forEach(visit);
    }
    tree.children?.forEach(visit);
    return rows;
}
// Make the source cell the outer expression. The parser's slash nodes
// and a pair of parentheses around a sum aren't extra steps to navigate.
// Keep the original nodes for every real operand so drill, Back, highlights
// and repeated occurrences continue to refer to the same Excel objects.
function outlineElements(formula, rows) {
    const top = rows[0];
    if (!top?.part)
        return rows;
    function visit(row) {
        const part = row.part;
        if (!row.children?.length) {
            if (row.ref)
                return row.alias || part.text.slice(part.text.lastIndexOf('!') + 1);
            return part.text;
        }
        let node = row;
        if (part.kind === 'group') {
            // One disclosure for the expression in parentheses, even if the
            // user typed redundant pairs. Its mark includes the parentheses.
            while (node.part?.kind === 'group' && node.children?.[0].children?.length)
                node = node.children[0];
        }
        const children = row.children = node.children;
        const kind = node.part.kind;
        const labels = children.map((child, i) => {
            const label = visit(child);
            if (!i || kind !== 'binary')
                return label;
            const operator = formula.slice(children[i - 1].part.end, child.part.start).trim();
            child.operator = operator;
            if (child.info === operator)
                child.info = undefined;
            return operator + ' ' + label;
        });
        row.summary = true;
        const symbol = node.part.text;
        const names = { '+': 'Sum', '-': 'Difference', '*': 'Product', '/': 'Division', '^': 'Power', '&': 'Join' };
        const role = kind === 'call' ? 'Function' : kind === 'unary' ? 'Sign' : names[symbol] || 'Group';
        row.info || (row.info = role);
        const body = kind === 'call' ? symbol + '(' + labels.join(', ') + ')' :
            kind === 'unary' ? symbol + labels[0] : labels.join(' ');
        row.title = part.kind === 'group' ? '(' + body + ')' : body;
        return row.title.length > 56 ? (kind === 'call' ? symbol + '(…)' : '(…)') : row.title;
    }
    visit(top);
    return top.part.kind === 'binary' && top.children?.length ? [...top.children, ...rows.slice(1)] : rows;
}
// Display only unambiguous integer arithmetic on numeric cells and literals. Never
// parse localized display strings or execute arbitrary formulas. An unknown
// input, range, transform or function leaves the intermediate value blank.
export function subtotal(row) {
    if (!row.summary) {
        // Read literal digits only from the formula, never from the formatted
        // display value. Excel retains up to 15 significant decimal digits.
        if (!row.ref && /^\d{1,15}$/.test(row.part?.text || ''))
            return Number(row.part.text);
        if (row.group || !row.ref || /[%#]$/.test(row.part?.text || '') || !Number.isSafeInteger(row.numeric))
            return;
        return row.numeric;
    }
    if (!row.children || row.children.length < 2 || row.part?.kind === 'call')
        return;
    let value = subtotal(row.children[0]);
    if (value === undefined)
        return;
    for (const child of row.children.slice(1)) {
        const v = subtotal(child);
        if (v === undefined)
            return;
        switch (child.operator) {
            case '+':
                value += v;
                break;
            case '-':
                value -= v;
                break;
            case '*':
                value *= v;
                break;
            case '/':
                if (!v)
                    return;
                value /= v;
                break;
            default: return;
        }
        if (!Number.isSafeInteger(value))
            return;
    }
    return value;
}
// Keep Excel's direct links separate from the parser's expression children.
// A shared input may occur in several branches, each expanded independently.
// Only ancestors of the current path count as cycles.
export class TraceOutline {
    get historySize() { return this.loadedRows; }
    // Returning always re-reads the root. Only reuse an expanded branch
    // when the source, its value and its direct relationships still agree.
    matches(current) {
        const prev = this.loaded(this.root).trace;
        return prev.sheetId === current.sheetId && prev.sheet === current.sheet && prev.address === current.address &&
            prev.spill === current.spill && prev.formula === current.formula && prev.value === current.value &&
            JSON.stringify(prev.names) === JSON.stringify(current.names) &&
            prev.related.length === current.related.length && prev.related.every((item, i) => {
            const now = current.related[i];
            return item.sheetId === now.sheetId && item.sheet === now.sheet && item.label === now.label &&
                item.address === now.address && item.value === now.value && item.numeric === now.numeric;
        });
    }
    constructor(trace, mode) {
        this.mode = mode;
        this.branches = new WeakMap();
        this.collapsed = new WeakSet();
        // Keep hints in this trace only. A cell can have no direct references
        // and still have real children in the formula tree (e.g. =2+3).
        this.hints = new Map();
        this.loadedRows = 0;
        this.root = this.attach(trace).root;
    }
    attach(trace, row) {
        const parsed = traceTree(trace, this.mode);
        const root = row || parsed;
        const references = referenceRows(parsed);
        const items = byWorksheet(references, !!trace.selection);
        const components = outlineElements(trace.formula, parsed.children || []);
        // A direct list is already an outline for simple formulas. Keep large
        // sheet groups compact unless the user explicitly requests every term.
        const structured = references.length <= groupAfter && (components.some(row => row.part?.kind === 'group' || (row.summary && (components.length > 1 || row.children?.some(child => child.summary)))) ||
            references.some(row => row.alias));
        const branch = { root, trace, references, items, components, structured };
        // The formula view retains every occurrence of a repeated range.
        this.loadedRows++;
        const prepare = (member) => {
            this.loadedRows++;
            const box = member.ref && bounds(member.ref.address);
            if (box && size(box) > 1) {
                groupRange(member, box);
                this.collapse(member);
            }
            member.children?.forEach(prepare);
        };
        branch.components.forEach(prepare);
        for (const item of items)
            if (item.group?.kind === 'sheet') {
                this.loadedRows++;
                this.collapse(item);
            }
        this.branches.set(root, branch);
        this.remember(root, false, items.length > 0);
        this.remember(root, true, branch.components.length > 0);
        this.collapsed.delete(root);
        return branch;
    }
    loaded(row) { return this.branches.get(row); }
    collapse(row) { this.collapsed.add(row); }
    expand(row) {
        const group = row.group;
        if (group?.kind === 'range' && !group.members) {
            group.members = splitRange(row, group);
            this.loadedRows += group.members.length;
            for (const child of group.members)
                if (child.group)
                    this.collapse(child);
        }
        this.collapsed.delete(row);
    }
    children(row, components) {
        const loaded = this.loaded(row);
        return loaded ? (components ? loaded.components : loaded.items) : row.group?.members || row.children;
    }
    hintKey(ref, components) {
        return JSON.stringify([ref.sheetId, plain(ref.address), components]);
    }
    remember(row, components, present) {
        if (row.ref)
            this.hints.set(this.hintKey(row.ref, components), present);
    }
    // Undefined means Excel has not confirmed any children. Never advertise
    // a disclosure control for an unverified link or a known terminal node.
    disclosure(row, components) {
        const children = this.children(row, components);
        if (this.loaded(row) || children?.length)
            return !!children?.length;
        if (row.group)
            return row.group.kind === 'range' && !row.group.members && size(row.group.box) > 1;
        if (!row.ref)
            return false;
        return this.hints.get(this.hintKey(row.ref, components));
    }
    // Switching between expression parts and links can introduce a folded
    // parent. Reopen only the path to the current row, without loading anything.
    reveal(target, components) {
        const path = [];
        for (const { row, depth } of this.walk(components)) {
            path.length = depth;
            if (row === target) {
                for (const ancestor of path)
                    this.collapsed.delete(ancestor);
                return true;
            }
            path.push(row);
        }
        return false;
    }
    // Formula nesting is finite, but users can load cell-to-cell chains of
    // arbitrary depth. Walk one child at a time, without recursive JS calls.
    *walk(components, enter) {
        const stack = [{ rows: [this.root], index: 0 }];
        while (stack.length) {
            const frame = stack[stack.length - 1];
            if (frame.index === frame.rows.length) {
                stack.pop();
                continue;
            }
            const row = frame.rows[frame.index++];
            yield { row, depth: stack.length - 1 };
            if (enter && !enter(row))
                continue;
            const children = this.children(row, components);
            if (children?.length)
                stack.push({ rows: children, index: 0 });
        }
    }
    // Toggle the current list, including loaded branches and formula parts.
    // Never query new links recursively. Leave subdivisions of large ranges
    // folded until the user explicitly asks to see that particular block.
    toggles(components) {
        const branches = [];
        let remaining = bulkLimit;
        const stack = [this.root];
        while (stack.length) {
            const row = stack.pop();
            const children = this.children(row, components);
            if (!row.group && !children?.length)
                continue;
            if (row.group?.kind === 'range') {
                const count = size(row.group.box);
                const cost = count <= cellsPerBlock ? count : 100;
                if (cost > remaining)
                    continue;
                remaining -= cost;
            }
            branches.push(row);
            if (children)
                for (let i = children.length - 1; i >= 0; i--) {
                    if (row.group?.kind !== 'range' || this.loaded(children[i]))
                        stack.push(children[i]);
                }
        }
        return branches;
    }
    listAction(components) {
        const rows = this.toggles(components);
        if (!rows.length)
            return;
        return rows.some(row => this.collapsed.has(row)) ? 'Expand all' : 'Collapse all';
    }
    toggleAll(components) {
        const branches = this.toggles(components);
        if (!branches.length)
            return;
        if (branches.every(row => !this.collapsed.has(row))) {
            for (const { row } of this.walk(components)) {
                if (!this.children(row, components)?.length)
                    continue;
                if (row !== this.root || branches.length === 1)
                    this.collapse(row);
            }
        }
        else {
            for (const row of branches)
                this.expand(row);
        }
    }
    visible(components) {
        const entries = [];
        const path = new Set();
        const ancestors = [];
        for (const { row, depth } of this.walk(components, () => entries[entries.length - 1].expanded)) {
            while (ancestors.length > depth) {
                const previous = ancestors.pop();
                if (previous.key)
                    path.delete(previous.key);
            }
            const parentEntry = ancestors[depth - 1]?.entry;
            const owner = parentEntry?.branch ?? this.loaded(this.root);
            const parent = parentEntry?.row;
            const key = !row.group && row.ref ? JSON.stringify([row.ref.sheetId, plain(row.ref.address)]) : undefined;
            // A group is a container. Only a repeated individual cell closes a cycle.
            const circular = !!key && path.has(key);
            const loaded = this.loaded(row);
            const children = this.children(row, components);
            const expandable = !circular && this.disclosure(row, components) === true;
            const expanded = expandable && !!children?.length && !this.collapsed.has(row);
            const branch = expanded && loaded ? loaded : owner;
            const entry = { row, depth, parent, owner, branch, expanded, expandable, circular };
            entries.push(entry);
            if (expanded) {
                if (key)
                    path.add(key);
                ancestors.push({ entry, key });
            }
        }
        return entries;
    }
}
