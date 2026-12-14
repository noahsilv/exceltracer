import { canSelectAreas, inspect, selectReference, sheetHighlight, stillSelected } from './excel.js';
import { Navigator } from './navigation.js';
import { CellTint } from './tint.js';
import { toggleMap, palette, readColors } from './map.js';
import { traceTree, referenceRows } from './rows.js';
const nav = new Navigator(inspect);
const byId = (id) => document.getElementById(id);
const button = (id) => byId(id);
let tree;
let selected;
let collapsed = new Set();
let flat = [];
let closedRoot;
let openedAt;
let previewed;
let highlighted;
let closing = false;
let tint;
const colors = readColors();
let pending = Promise.resolve();
let waiting = 0;
const pageSize = 100;
let pageStart = 0;
const treeSwitch = () => byId('expression-view');
const inTree = () => nav.mode === 'inputs' && treeSwitch().checked;
function focusRow(row) {
    if (!document.hasFocus())
        window.focus();
    row.focus({ preventScroll: true });
    // Keep the formula visible on short panes. Scroll only the results table.
    const scroll = byId('scroll');
    const bounds = scroll.getBoundingClientRect();
    const top = bounds.top + (scroll.querySelector('thead')?.getBoundingClientRect().height || 0);
    const rect = row.getBoundingClientRect();
    if (rect.top < top)
        scroll.scrollTop -= top - rect.top;
    else if (rect.bottom > bounds.bottom)
        scroll.scrollTop += rect.bottom - bounds.bottom;
}
function queue(task) {
    waiting++;
    pending = pending.then(task).catch(error => {
        byId('status').textContent = error instanceof Error ? error.message : String(error);
    }).finally(() => { waiting--; });
    return pending;
}
function drawFormula() {
    const formula = nav.current?.formula || '';
    const node = byId('formula');
    node.replaceChildren();
    const parts = [];
    if (tree && highlighted) {
        for (const row of referenceRows(tree))
            if (row.part && isHighlighted(row))
                parts.push(row.part);
        parts.sort((a, b) => a.start - b.start);
    }
    else if (selected?.part)
        parts.push(selected.part);
    let from = 0;
    for (const part of parts) {
        const mark = document.createElement('mark');
        mark.textContent = formula.slice(part.start, part.end);
        node.append(formula.slice(from, part.start), mark);
        from = part.end;
    }
    node.append(formula ? formula.slice(from) : nav.current?.value || '');
    const mark = node.querySelector('mark');
    if (mark)
        node.scrollTop = mark.getBoundingClientRect().top - node.getBoundingClientRect().top + node.scrollTop - 4;
    else
        node.scrollTop = 0;
}
function tintSelection() {
    if (openedAt && previewed && !closing)
        tint?.show(previewed, tree?.ref);
    else
        tint?.clear();
}
function render(focus) {
    if (!tree)
        return;
    flat = [];
    function visit(row, depth, parent) {
        flat.push({ row, depth, parent });
        if (!collapsed.has(row))
            row.children?.forEach(child => visit(child, depth + 1, row));
    }
    if (inTree())
        visit(tree, 0);
    else
        flat = [{ row: tree, depth: 0 }, ...referenceRows(tree).map(row => ({ row, depth: 1, parent: tree }))];
    treeSwitch().disabled = nav.mode !== 'inputs';
    byId('scroll').dataset.direction = nav.mode;
    byId('scroll').dataset.tree = String(inTree());
    const body = byId('rows');
    body.replaceChildren();
    let target;
    const index = Math.max(0, flat.findIndex(entry => entry.row === selected));
    pageStart = Math.floor(index / pageSize) * pageSize;
    byId('pages').hidden = flat.length <= pageSize;
    button('prev-page').disabled = pageStart === 0;
    button('next-page').disabled = pageStart + pageSize >= flat.length;
    for (const { row, depth } of flat.slice(pageStart, pageStart + pageSize)) {
        const tr = document.createElement('tr');
        tr.tabIndex = row === selected ? 0 : -1;
        tr.setAttribute('aria-current', String(row === selected));
        if (row === tree)
            tr.classList.add('source');
        if (row === selected)
            target = tr;
        const cell = tr.insertCell();
        cell.style.paddingLeft = (4 + depth * 12) + 'px';
        const twist = document.createElement('span');
        twist.className = 'twisty';
        if (inTree() && row.children?.length) {
            twist.textContent = collapsed.has(row) ? '▸' : '▾';
            twist.onclick = e => { e.stopPropagation(); void queue(async () => { await preview(row); toggle(row); }); };
        }
        cell.append(twist, !inTree() && row.ref ? row.ref.address : row.title);
        for (const field of [row.info, row.value, row.location])
            tr.insertCell().textContent = field || '';
        tr.onclick = () => void queue(() => preview(row));
        tr.ondblclick = () => void queue(() => drill(row, nav.mode));
        body.append(tr);
    }
    if (focus && target)
        focusRow(target);
    button('back').disabled = !nav.canGoBack;
    button('inputs').setAttribute('aria-pressed', String(nav.mode === 'inputs'));
    button('dependents').setAttribute('aria-pressed', String(nav.mode === 'dependents'));
    button('highlight').disabled = !nav.current?.related.length;
    describeStep();
    drawFormula();
    tintSelection();
}
function setTrace(focus = true) {
    if (!nav.current)
        return;
    highlighted = undefined;
    tree = traceTree(nav.current, nav.mode);
    previewed = tree.ref;
    selected = tree;
    collapsed = new Set();
    showTraceCount();
    render(focus);
}
function showTraceCount() {
    const count = nav.current?.total || 0;
    byId('status').textContent = count ? count + ' direct reference ' + (count === 1 ? 'area.' : 'areas.')
        : 'Excel found no direct ' + nav.mode + ' in this workbook.';
}
function isHighlighted(row) {
    return !!highlighted && row !== tree && row?.ref?.sheetId === highlighted.sheetId &&
        (!highlighted.firstOnly || row.ref.address === highlighted.address);
}
function describeStep() {
    const control = button('highlight');
    control.setAttribute('aria-pressed', String(!!highlighted));
    control.textContent = highlighted ? 'Clear highlight' : 'Highlight refs';
    control.title = highlighted ? 'Return to the current row (H)' : 'Select direct references on one worksheet (H)';
    byId('rows').querySelectorAll('tr').forEach((tr, i) => {
        const item = flat[pageStart + i]?.row;
        tr.classList.toggle('highlighted', isHighlighted(item));
    });
    if (highlighted) {
        const { count, sheet, firstOnly } = highlighted;
        byId('step').textContent = firstOnly ? 'First area only · ' + sheet + '!' + highlighted.address :
            (count === 1 ? sheet + '!' + highlighted.address : count + ' areas on ' + sheet) + ' highlighted';
        byId('target-formula').textContent = '';
        return;
    }
    const i = flat.findIndex(item => item.row === selected);
    const label = nav.mode === 'inputs' ? 'Precedent' : 'Dependent';
    byId('step').textContent = selected === tree
        ? 'Exploring ' + (tree?.location || '')
        : (inTree() ? 'Component' : label + ' ' + i + ' of ' + (flat.length - 1)) +
            ' · ' + (selected?.location || selected?.title || '');
    if (selected === tree || !selected?.ref)
        byId('target-formula').textContent = '';
}
// Excel remembers each sheet's last selection. Before we leave a preview sheet
// with a group selected, collapse that group so a later edit affects one cell.
async function leaveGroup(next) {
    const group = highlighted;
    highlighted = undefined;
    if (group && group.sheetId !== next?.sheetId && /[:,]/.test(group.address) && await stillSelected(group)) {
        const first = nav.current?.related.find(area => area.sheetId === group.sheetId);
        if (first)
            await selectReference(first);
    }
}
// Moving with the mouse or changing sheets should never drag the user back.
async function selectionChanged() {
    const group = highlighted;
    if (!group || closing)
        return;
    void queue(async () => {
        if (group !== highlighted || await stillSelected(group))
            return;
        highlighted = undefined;
        previewed = undefined;
        showTraceCount();
        describeStep();
        drawFormula();
    });
}
async function toggleHighlight() {
    if (!tree || !nav.current || !selected)
        return;
    if (highlighted) {
        await preview(selected);
        return;
    }
    const group = sheetHighlight(nav.current, selected.ref || tree.ref, canSelectAreas());
    if (!group)
        return;
    await selectReference(group);
    highlighted = group;
    previewed = group;
    byId('status').textContent = 'H clears the highlight. Esc returns to the source and closes.';
    render(true);
}
async function preview(row) {
    tint?.clear();
    byId('target-formula').textContent = '';
    showTraceCount();
    const target = row.ref || tree?.ref;
    if (target) {
        try {
            await leaveGroup(target);
            const result = await selectReference(target);
            previewed = target;
            if (row.ref && (row !== tree || !/[,:]/.test(target.address)))
                row.value = result.value;
            if (row.ref && row !== tree && result.formula) {
                byId('target-formula').textContent = (target.address.includes(':') ? 'First cell: ' : '') + result.formula;
            }
        }
        catch (error) {
            // Keep the list navigable when Excel cannot select a hidden or protected reference.
            previewed = undefined;
            const detail = error instanceof Error ? error.message : String(error);
            byId('status').textContent = 'Excel could not select ' + (row.location || tree?.location) + '. ' + detail;
        }
    }
    selected = row;
    const index = flat.findIndex(item => item.row === row);
    if (index < pageStart || index >= pageStart + pageSize) {
        render(true);
        return;
    }
    const elements = byId('rows').querySelectorAll('tr');
    flat.slice(pageStart, pageStart + pageSize).forEach(({ row: item }, i) => {
        elements[i].tabIndex = item === row ? 0 : -1;
        elements[i].setAttribute('aria-current', String(item === row));
        if (item === row) {
            elements[i].cells[2].textContent = row.value || '';
            focusRow(elements[i]);
        }
    });
    describeStep();
    drawFormula();
    tintSelection();
}
function toggle(row) {
    if (collapsed.has(row))
        collapsed.delete(row);
    else
        collapsed.add(row);
    render(true);
}
async function drill(row, mode) {
    if (!row?.ref) {
        if (row?.children?.length)
            toggle(row);
        return;
    }
    const ref = { sheetId: row.ref.sheetId, address: row.ref.address };
    await leaveGroup(ref);
    await nav.jump(ref, mode);
    setTrace();
}
async function fromSheet(mode) {
    if (highlighted && selected && await stillSelected(highlighted))
        await preview(selected);
    await nav.refresh(mode);
    openedAt = nav.current && { sheetId: nav.current.sheetId, address: nav.current.address };
    await Office.addin.showAsTaskpane();
    closedRoot = undefined;
    setTrace();
}
async function back(resumeStep = false) {
    if (closedRoot) {
        await selectReference(closedRoot);
        closedRoot = undefined;
        return;
    }
    if (nav.canGoBack) {
        await leaveGroup();
        const via = await nav.back(!resumeStep);
        setTrace(!resumeStep);
        if (resumeStep && tree) {
            const prior = flat.find(({ row }) => row !== tree && row.ref?.sheetId === via?.sheetId &&
                row.ref?.address === via?.address);
            await preview(prior?.row || tree);
        }
    }
    else if (tree)
        await preview(tree);
}
async function close(restore, hostClosed = false) {
    tint?.clear();
    const source = openedAt;
    const previous = previewed;
    const group = highlighted;
    openedAt = undefined;
    previewed = undefined;
    closedRoot = source;
    try {
        // Esc returns all the way to the opening cell, even after drilling down.
        // For the host X, respect any selection the user made outside the pane.
        if (restore && source && (!hostClosed || (previous && await stillSelected(previous)))) {
            try {
                await leaveGroup(source);
            }
            finally {
                await selectReference(source);
            }
        }
        else if (!restore && group) {
            // Enter should never strand the user with an accidental multi-selection.
            const target = selected !== tree && selected?.ref?.sheetId === group.sheetId ? selected.ref :
                { sheetId: group.sheetId, address: group.address.split(',')[0] };
            await selectReference(target);
        }
    }
    finally {
        highlighted = undefined;
        describeStep();
        drawFormula();
        // Excel may refuse to return to a deleted, hidden or protected source.
        if (!hostClosed)
            await Office.addin.hide();
    }
}
function dismiss(restore) {
    if (closing)
        return;
    closing = true;
    tint?.clear();
    void queue(() => close(restore)).finally(() => { closing = false; });
}
async function mapSheet() {
    byId('status').textContent = 'Checking formula map…';
    try {
        byId('status').textContent = await toggleMap(colors);
    }
    catch (error) {
        await Office.addin.showAsTaskpane();
        throw error;
    }
}
function move(key) {
    const i = flat.findIndex(x => x.row === selected);
    if (i < 0)
        return;
    const { row, parent } = flat[i];
    if (!inTree()) {
        if (key === 'ArrowLeft')
            return nav.canGoBack ? back(true) : tree && preview(tree);
        if (key === 'ArrowRight') {
            if (row === tree)
                return flat[1] && preview(flat[1].row);
            return drill(row, nav.mode);
        }
    }
    if (key === 'ArrowLeft' && row.children?.length && !collapsed.has(row)) {
        toggle(row);
        return;
    }
    if (key === 'ArrowRight' && row.children?.length && collapsed.has(row)) {
        toggle(row);
        return;
    }
    const next = key === 'Home' ? tree : key === 'ArrowUp' ? flat[i - 1]?.row :
        key === 'ArrowDown' ? flat[i + 1]?.row : key === 'ArrowLeft' ? parent : row.children?.[0];
    if (next)
        return preview(next);
}
document.addEventListener('keydown', e => {
    if (e.isComposing || e.metaKey || e.altKey)
        return;
    // Handle Escape before excluding form controls, including the shortcut editor.
    if (!e.ctrlKey && e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        dismiss(true);
        return;
    }
    if (closing || (e.target instanceof Element && e.target.closest('input,textarea,select')))
        return;
    const ctrl = e.ctrlKey;
    const key = e.key.toLowerCase();
    let action;
    if (ctrl && key === 'q')
        action = () => drill(selected, e.shiftKey ? 'dependents' : 'inputs');
    else if (ctrl && e.shiftKey && key === 'm')
        action = mapSheet;
    else if (ctrl && key === 'backspace')
        action = back;
    else if (!ctrl && !e.shiftKey && key === 'h' && !e.repeat)
        action = toggleHighlight;
    else if (!ctrl && e.target instanceof Element && (e.target.closest('#rows') || e.target === document.body)) {
        if (key === 'enter') {
            e.preventDefault();
            e.stopPropagation();
            dismiss(false);
            return;
        }
        else if (key === 'home' || e.key.startsWith('Arrow'))
            action = () => move(e.key);
    }
    if (action) {
        e.preventDefault();
        e.stopPropagation();
        if (e.repeat && waiting && e.key.startsWith('Arrow'))
            return;
        void queue(async () => { await action(); });
    }
}, true);
Office.onReady(async (info) => {
    if (info.host !== Office.HostType.Excel) {
        byId('status').textContent = 'Open Formula Trace in Excel.';
        return;
    }
    tint = new CellTint(mode => {
        const indicator = byId('tint');
        if (indicator.dataset.mode === mode)
            return;
        indicator.dataset.mode = mode;
        indicator.title = mode === 'paused' ? 'Bring Excel to the front and focus the explorer to see cell colors.' : '';
        indicator.textContent = mode === 'colored' ? 'Cell color on' : mode === 'starting' ? 'Starting cell color…' :
            mode === 'paused' ? 'Color paused' : mode === 'selection' ? 'Excel selection only' : '';
    });
    window.addEventListener('focus', () => {
        if (openedAt && !closing && document.activeElement?.closest('#rows'))
            tintSelection();
    });
    const commands = {
        TraceInputs: () => fromSheet('inputs'), TraceUsers: () => fromSheet('dependents'),
        ToggleMap: mapSheet, ReturnCell: back
    };
    for (const [name, action] of Object.entries(commands))
        Office.actions.associate(name, () => queue(action));
    Office.actions.associate('MapFromRibbon', (event) => {
        void queue(mapSheet).finally(() => event.completed());
    });
    for (const mode of ['inputs', 'dependents'])
        button(mode).onclick = () => void queue(() => fromSheet(mode));
    button('highlight').onclick = () => void queue(toggleHighlight);
    button('back').onclick = () => void queue(back);
    button('close').onclick = () => dismiss(true);
    button('prev-page').onclick = () => void queue(() => preview(flat[Math.max(0, pageStart - pageSize)].row));
    button('next-page').onclick = () => void queue(() => preview(flat[Math.min(flat.length - 1, pageStart + pageSize)].row));
    treeSwitch().onchange = () => void queue(async () => {
        if (!tree)
            return;
        const keep = selected?.ref;
        selected = tree;
        render(false);
        const match = keep && flat.find(({ row }) => row.ref?.sheetId === keep.sheetId && row.ref?.address === keep.address);
        await preview(match?.row || tree);
    });
    button('map').onclick = () => void queue(mapSheet);
    for (const kind of Object.keys(palette)) {
        const [label, defaultColor] = palette[kind];
        const enabled = document.createElement('input');
        enabled.type = 'checkbox';
        enabled.checked = colors[kind] !== '';
        enabled.setAttribute('aria-label', 'Map ' + label);
        const color = document.createElement('input');
        color.type = 'color';
        color.value = colors[kind] || defaultColor;
        color.setAttribute('aria-label', label + ' color');
        const save = () => {
            colors[kind] = enabled.checked ? color.value : '';
            try {
                localStorage.setItem('formulaTrace.mapColors', JSON.stringify(colors));
            }
            catch {
                byId('status').textContent = 'Colors will be used for this session.';
            }
        };
        color.onchange = save;
        enabled.onchange = save;
        const entry = document.createElement('label');
        entry.append(enabled, color, label);
        byId('colors').append(entry);
    }
    if (Office.context.requirements.isSetSupported('KeyboardShortcuts', '1.1')) {
        const form = byId('bindings');
        const details = byId('keys');
        details.ontoggle = () => {
            if (!details.open || !form.hidden)
                return;
            void queue(async () => {
                const hotkeys = await Office.actions.getShortcuts();
                const labels = { TraceInputs: 'Precedents', TraceUsers: 'Dependents', ToggleMap: 'Formula map', ReturnCell: 'Return' };
                form.replaceChildren();
                for (const [id, label] of Object.entries(labels)) {
                    const field = document.createElement('input');
                    field.name = id;
                    field.value = hotkeys[id] || '';
                    field.placeholder = 'Unassigned';
                    const item = document.createElement('label');
                    item.append(label, field);
                    form.append(item);
                }
                const save = document.createElement('button');
                save.type = 'submit';
                save.textContent = 'Save worksheet shortcuts';
                form.append(save);
                form.hidden = false;
            });
        };
        form.onsubmit = event => {
            event.preventDefault();
            void queue(async () => {
                const keys = {};
                form.querySelectorAll('input').forEach(input => { if (input.value.trim())
                    keys[input.name] = input.value.trim(); });
                await Office.actions.replaceShortcuts(keys);
                byId('status').textContent = 'Worksheet shortcuts saved in Excel.';
            });
        };
    }
    async function openFromRibbon() {
        await nav.refresh('inputs');
        closedRoot = undefined;
        openedAt = nav.current && { sheetId: nav.current.sheetId, address: nav.current.address };
        setTrace();
    }
    if (Office.addin.onVisibilityModeChanged) {
        // The shared runtime stays alive after the native pane or floating window closes.
        void Office.addin.onVisibilityModeChanged(({ visibilityMode }) => {
            if (visibilityMode === Office.VisibilityMode.hidden) {
                if (openedAt && !closing)
                    void queue(() => close(true, true));
            }
            else if (!openedAt && !closing)
                void queue(openFromRibbon);
        }).catch(() => { });
    }
    await queue(openFromRibbon);
    // The shared runtime registers once for this workbook. These events do no
    // work unless a group is being previewed and never write to a worksheet.
    void Excel.run(async (ctx) => {
        ctx.workbook.onSelectionChanged.add(selectionChanged);
        ctx.workbook.worksheets.onActivated.add(selectionChanged);
        ctx.workbook.onActivated.add(selectionChanged);
        await ctx.sync();
    }).catch(() => { });
});
