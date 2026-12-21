import { TraceWindow } from './floating.js';
import { canSelectAreas, hasTraceChildren, inspect, loadReferenceValues, revealOpening, selectReference, sheetHighlight, stillSelected } from './excel.js';
import { Navigator } from './navigation.js';
import { ExcelColors, localMac } from './tint.js';
import { checkGrid } from './grid-check.js';
import { TraceVisibility } from './preview.js';
import { toggleMap, palette, included, readColors } from './map.js';
import { TraceOutline, selectionSummary, subtotal } from './rows.js';
let workbookEdit = 0, outlineEdit = 0;
const cancelled = () => closing;
const nav = new Navigator((mode, ref, select) => inspect(mode, ref, select, cancelled), view => view.outline.historySize);
const visibility = new TraceVisibility();
const byId = (id) => document.getElementById(id);
const button = (id) => byId(id);
let tree;
let outline;
let selected;
let flat = [];
let closedRoot;
let openedAt;
let previewed;
let manualGridSelection = false;
let highlighted;
let closing = false;
// Office can start the shared runtime in the background before showing a pane.
let paneShown = false;
let focusTicket = 0;
let returnShortcut = 'Ctrl+Alt+B';
let lastKey;
let colorNote = '';
const autoColorKey = 'formulaTrace.autoColors';
const localColorKey = 'formulaTrace.preferLocalColors';
const autoColor = () => byId('auto-color');
const localColor = () => byId('local-color');
function colorPreference() {
    try {
        return localStorage.getItem(autoColorKey) !== 'off';
    }
    catch {
        return autoColor().checked;
    }
}
function readLocalPreference() {
    const box = localColor();
    try {
        box.checked = localStorage.getItem(localColorKey) === 'on';
    }
    catch { /* Use this window's value if storage is unavailable. */ }
    tint.localOnly = localMac() && box.checked;
}
// A real trace request may come from a hidden Office runtime. Loading the
// runtime itself, or restoring the grid after Escape, must never add a rule.
function beginTraceColors(requested) {
    autoColor().checked = colorPreference();
    readLocalPreference();
    tint.enabled = requested && autoColor().checked;
}
const tint = new ExcelColors(clear => void queue(async () => {
    await clear();
    tintSelection();
    showTraceCount();
}), () => resumePaneColors());
const colors = readColors();
let pending = Promise.resolve();
let waiting = 0;
let redrawPending = false;
const pageSize = 100;
let pageStart = 0;
const treeSwitch = () => byId('expression-view');
const inTree = () => nav.mode === 'inputs' && treeSwitch().checked;
const selectedEntry = () => flat.find(item => item.row === selected);
const currentBranch = () => selectedEntry()?.branch;
let revision = 0;
let movingView = false;
let sidebarHidden = false;
const traceWindow = new TraceWindow(windowCommand, () => {
    if (movingView || closing || !openedAt)
        return;
    closing = true;
    tintSelection();
    void queue(() => close(true, true)).finally(() => { closing = false; });
});
function floating() { return movingView || traceWindow.active; }
// On Mac the ribbon can bring back the same task pane while Office still
// reports it as hidden. A real interaction inside this pane proves where
// the user is working. Retire the old window without reopening the pane or
// calling focus(), either of which can swallow the user's first click.
function useVisiblePane(event) {
    if (!event.isTrusted || closing || movingView || !(event.target instanceof Element) ||
        !event.target.closest('#trace-pane'))
        return;
    if (event instanceof KeyboardEvent && (event.ctrlKey || event.altKey || event.metaKey))
        return;
    if (!traceWindow.active && !sidebarHidden && paneShown)
        return;
    if (traceWindow.active) {
        resetDisclosures();
        traceWindow.close();
        traceWindow.remember(false);
        focusTicket++;
    }
    sidebarHidden = false;
    paneShown = true;
    if (!openedAt)
        return;
    fitRows(byId('scroll'));
    paneDisclosures();
    tintSelection();
}
let explicitTree = false;
function preferOutline() {
    if (explicitTree || !traceWindow.native || !tree || !outline || nav.mode !== 'inputs' ||
        nav.canGoBack || selected !== tree)
        return false;
    const value = !!outline.loaded(tree)?.structured;
    if (treeSwitch().checked === value)
        return false;
    treeSwitch().checked = value;
    return true;
}
// Use the same row objects as the pane. Only the presentation changes.
// The cell address stays in Location when Element is a defined name.
const compactRole = {
    'Condition': 'Test', 'When true': 'If true', 'When false': 'If false', 'Reference': 'Ref',
    'Sum range': 'Sum area', 'Lookup value': 'Lookup', 'Lookup array': 'Search in',
    'Return array': 'Return', 'If missing': 'Missing', 'Match mode': 'Match', 'Search mode': 'Search'
};
function nativeFields(entry) {
    const { row, parent } = entry;
    const label = row.alias || (row.ref && row.title === row.part?.text ?
        row.title.slice(row.title.lastIndexOf('!') + 1) : row.title);
    const info = !parent ? (row.info || (nav.mode === 'inputs' ? 'Result' : 'Source')) :
        (row.info && (compactRole[row.info] || row.info.replace(/^Argument (\d+)$/, row.alias ? 'Name' : 'Arg $1'))) ||
            (row.alias ? 'Name' : row.group?.kind === 'sheet' ? 'Sheet' : row.group ? 'Range' : row.ref ? 'Cell' : row.value ? 'Literal' : '');
    const number = row.summary ? subtotal(row) : undefined;
    const value = number === undefined ? (row.value || '').trim() : number.toLocaleString();
    const location = row.group?.kind === 'sheet' && row.title !== 'Links' ? row.group.sheet + '!' + row.title : row.location || '';
    return [label, info, value, location].map(field => field.slice(0, 1024));
}
function syncWindow() {
    if (!traceWindow.ready || closing || !openedAt || movingView)
        return;
    const text = (id) => byId(id).textContent || '';
    const rows = Array.from(byId('rows').querySelectorAll('tr'), (tr, i) => {
        const entry = flat[pageStart + i];
        return {
            operator: traceWindow.native && inTree() ? entry?.row.operator : undefined,
            cells: traceWindow.native && entry ? nativeFields(entry) : Array.from(tr.cells, (cell, i) => (i === 0 ? cell.lastChild?.textContent : cell.textContent)?.slice(0, 1024) || ''),
            arrow: tr.querySelector('.twisty')?.textContent || '',
            level: Math.min(4095, Number(tr.getAttribute('aria-level'))),
            expanded: tr.getAttribute('aria-expanded'),
            active: tr.getAttribute('aria-current') === 'true',
            source: tr.classList.contains('source'),
            group: tr.classList.contains('group'),
            marked: tr.classList.contains('highlighted')
        };
    });
    const sent = traceWindow.send({
        source: currentBranch()?.root.location?.slice(0, 1024),
        step: text('step'), target: text('target-formula'), status: text('status'), tint: text('tint'),
        formula: Array.from(byId('formula').childNodes, node => [node.textContent || '', node.nodeName === 'MARK']),
        rows, mode: nav.mode, tree: inTree(), list: button('list').hidden ? '' : text('list'),
        highlight: !!highlighted, backDisabled: button('back').disabled, highlightDisabled: button('highlight').disabled,
        page: pageStart, previous: pageStart > 0, next: pageStart + pageSize < flat.length, revision
    });
    if (!sent)
        void queue(() => showSidebar(true));
}
// Switching views resizes the worksheet. AppKit also clears the old tint
// when the floating window closes. Discard the old coordinates first and
// recheck the selection in the new view. Leave Excel's own rules alone.
async function resumeViewColors() {
    if (closing || panelHidden || !previewed || !tint.enabled || tint.active || !localMac())
        return;
    await markCells();
    showTraceCount();
}
function resumePaneColors() {
    const ref = previewed;
    // The desktop panel runs from a deliberately hidden task pane. A late
    // Excel grid may arrive after the last focus event, in either view.
    const visible = () => !movingView && !panelHidden && (traceWindow.active ?
        traceWindow.native && traceWindow.ready : paneShown && !sidebarHidden && !document.hidden);
    if (!ref || !openedAt || closing || !visible() ||
        !(tint.onMac || tint.pendingMac || tint.pausedMac))
        return;
    // Queue behind any preceding hide event. ExcelColors only resumes the
    // exact local frame with an unchanged worksheet and range.
    void queue(async () => {
        if (ref !== previewed || !openedAt || closing || !visible() ||
            !tint.pausedMac || manualGridSelection)
            return;
        const note = await tint.resume(ref, currentBranch()?.root.ref, nav.mode);
        if (note === undefined)
            return;
        colorNote = note;
        tintSelection();
        showTraceCount();
    }, traceWindow.native);
}
async function showSidebar(failed = false) {
    resetDisclosures();
    movingView = true;
    focusTicket++;
    try {
        if (tint.onMac)
            await tint.clear();
        traceWindow.close();
        traceWindow.remember(false);
        await Office.addin.showAsTaskpane();
        sidebarHidden = false;
        paneShown = true;
        // Docking removes part of Excel's grid. Scroll only the same selected
        // range into the smaller view, before requesting new overlay geometry.
        if (previewed && !manualGridSelection && !closing)
            await revealOpening(previewed);
        await resumeViewColors();
        if (failed)
            byId('status').textContent = 'Excel couldn’t open a floating window. You can keep tracing in the right pane.';
    }
    finally {
        movingView = false;
    }
    const active = byId('rows').querySelector('tr[aria-current=true]');
    if (active)
        focusRow(active);
    paneDisclosures();
    tintSelection();
}
async function showWindow() {
    if (closing || !openedAt || traceWindow.active)
        return;
    resetDisclosures();
    movingView = true;
    focusTicket++;
    let ok = false;
    try {
        // Opening directly from the grid keeps the same viewport.
        if (tint.onMac && paneShown && !sidebarHidden)
            await tint.clear();
        // Hiding a task pane after displayDialogAsync hands keyboard focus back
        // to the grid on Mac. Hide first, then let Excel activate the new window.
        if (!sidebarHidden) {
            try {
                await Office.addin.hide();
                sidebarHidden = true;
            }
            catch { /* A shared runtime may already have a hidden task pane. */ }
        }
        if (!closing)
            ok = await traceWindow.open();
        if (ok && traceWindow.ready && !closing) {
            paneShown = true;
            traceWindow.remember(true);
            if (preferOutline())
                await render(false);
            await resumeViewColors();
            tintSelection();
        }
        else
            ok = false;
    }
    finally {
        movingView = false;
    }
    if (!ok && !closing)
        await showSidebar(true);
}
function windowCommand(item) {
    if (closing || !openedAt || !traceWindow.ready)
        return;
    const { action, index } = item;
    if (action === 'viewport') {
        const { last } = item;
        if (index !== undefined && last !== undefined && Number.isInteger(index) && Number.isInteger(last) &&
            index >= 0 && last >= index && last < pageSize && item.revision === revision) {
            panelRows = { first: index, last, revision };
            discover(index, last);
        }
        return;
    }
    if (action === 'check-selection' && traceWindow.native) {
        checkFloatingSelection(item.probe);
        return;
    }
    if (action === 'shortcut-unavailable' && traceWindow.native) {
        byId('status').textContent = 'Escape shortcut unavailable. In the worksheet, press Control+Option+B to return.';
        syncWindow();
        return;
    }
    if (action === 'pause-tint' && traceWindow.native) {
        panelHidden = true;
        stopDisclosures();
        tintSelection();
        void queue(async () => {
            if (closing || !openedAt || !traceWindow.native)
                return;
            pausedPanel ?? (pausedPanel = { ref: previewed, local: tint.onMac || tint.pendingMac || tint.pausedMac, revealed: visibility.active });
            await pausePreview(previewed);
        });
        return;
    }
    if (action === 'resume-tint' && traceWindow.native) {
        panelHidden = false;
        resumeDisclosures();
        tintSelection();
        void queue(async () => {
            const saved = pausedPanel;
            pausedPanel = undefined;
            const ref = previewed;
            if (!ref || !saved || ref !== saved.ref || closing || panelHidden || !traceWindow.native)
                return;
            if (!await stillSelected(ref)) {
                await manualSelection();
                return;
            }
            if (saved.revealed)
                colorNote = 'Hidden cells restored · Move to preview again';
            else if (tint.enabled && saved.local) {
                colorNote = await tint.resume(ref, currentBranch()?.root.ref, nav.mode) ?? '';
            }
            else if (tint.enabled)
                await markCells();
            tintSelection();
            showTraceCount();
        });
        return;
    }
    if (action === 'inactive' && traceWindow.native) {
        // The active Excel window changed. Never reactivate the old workbook.
        closing = true;
        tintSelection();
        traceWindow.close();
        void queue(async () => { highlighted = undefined; await close(false, true); }).finally(() => { closing = false; });
        return;
    }
    if (action === 'escape' || action === 'enter') {
        void dismiss(action === 'escape');
        return;
    }
    if (action === 'sidebar') {
        void queue(() => showSidebar());
        return;
    }
    if (action === 'trace-inputs' || action === 'trace-users' || action === 'map') {
        void shortcutKey(action === 'map' ? 'map' : action === 'trace-users' ? 'dependents' : 'inputs', 'pane');
        return;
    }
    lastKey = undefined;
    if (['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Home'].includes(action)) {
        if (!item.repeat || !waiting)
            void queue(async () => { if (!closing)
                await move(action); });
        return;
    }
    if (action === 'tree') {
        if (!treeSwitch().disabled)
            treeSwitch().click();
        return;
    }
    if (['inputs', 'dependents', 'back', 'list', 'highlight', 'tint', 'prev-page', 'next-page'].includes(action)) {
        const control = button(action);
        if (!control.disabled && !control.hidden)
            control.click();
        return;
    }
    if (index === undefined || !Number.isInteger(index) || index < 0 || index >= pageSize || item.revision !== revision)
        return;
    const row = flat[pageStart + index]?.row;
    if (!row)
        return;
    void queue(async () => {
        if (closing || !traceWindow.active || item.revision !== revision)
            return;
        if (action === 'toggle') {
            if (!flat[pageStart + index]?.expandable)
                return;
            if (row !== selected || highlighted)
                await preview(row);
            await toggle(row);
        }
        else if (action === 'drill') {
            if (row.group)
                await toggle(row);
            else
                await drill(row, nav.mode);
        }
        else if (action === 'preview')
            await preview(row);
    });
}
function focusRow(row, revealChildren = false) {
    if (closing || floating() || (document.hidden && !paneShown))
        return;
    if (!document.hasFocus()) {
        if (document.activeElement === row)
            row.blur();
        window.focus();
    }
    row.focus({ preventScroll: true });
    revealRow(row, revealChildren);
}
// Reserve a whole number of rows between the sticky header and the footer.
// Preserve the first row when wrapping a formula changes the space available.
function fitRows(scroll) {
    const preferred = parseFloat(getComputedStyle(scroll).getPropertyValue('--row-height'));
    const row = scroll.querySelector('tbody tr');
    if (!preferred || !row)
        return;
    const heightAvailable = Math.min(scroll.clientHeight, scroll.getBoundingClientRect().height - 2 * scroll.clientTop);
    const room = heightAvailable - scroll.querySelector('thead').getBoundingClientRect().height;
    if (room < 19)
        return;
    const old = row.getBoundingClientRect().height;
    const count = Math.max(1, Math.min(Math.floor(room / 19), Math.round(room / preferred)));
    const height = Math.floor(room * 64 / count) / 64;
    if (Math.abs(height - old) < .02)
        return;
    const top = old ? Math.round(scroll.scrollTop / old) : 0;
    scroll.style.setProperty('--fit-row', height + 'px');
    scroll.scrollTop = top * height;
}
function revealRow(row, revealChildren = false) {
    // Keep the formula visible on short panes. Scroll only the results table.
    const scroll = byId('scroll');
    const bounds = scroll.getBoundingClientRect();
    const top = bounds.top + scroll.clientTop + (scroll.querySelector('thead')?.getBoundingClientRect().height || 0);
    const bottom = bounds.top + scroll.clientTop + scroll.clientHeight;
    const rect = row.getBoundingClientRect();
    let end = rect.bottom;
    // On a short pane the expanded items can all be below the fold. Show
    // as many as fit without scrolling their selected parent out of sight.
    if (revealChildren) {
        const depth = Number(row.getAttribute('aria-level'));
        let child = row.nextElementSibling;
        while (child && Number(child.getAttribute('aria-level')) > depth) {
            const childEnd = child.getBoundingClientRect().bottom;
            if (childEnd - rect.top > bottom - top)
                break;
            end = childEnd;
            child = child.nextElementSibling;
        }
    }
    if (rect.top < top)
        scroll.scrollTop -= Math.ceil(top - rect.top);
    else if (end > bottom)
        scroll.scrollTop += Math.ceil(end - bottom);
}
function queue(task, redraw = true) {
    redrawPending || (redrawPending = redraw);
    waiting++;
    pending = pending.then(task).catch(error => {
        byId('status').textContent = error instanceof Error ? error.message : String(error);
    }).finally(() => {
        waiting--;
        if (!waiting && redrawPending) {
            redrawPending = false;
            syncWindow();
        }
    });
    return pending;
}
function drawFormula() {
    const branch = currentBranch();
    const formula = branch?.trace.formula || '';
    const node = byId('formula');
    node.replaceChildren();
    const parts = [];
    if (branch && highlighted) {
        for (const row of branch.references)
            if (row.part && isHighlighted(row, branch))
                parts.push(...(row.occurrences || [row.part]));
        parts.sort((a, b) => a.start - b.start);
    }
    else if (selected?.part && selected !== branch?.root) {
        if (!inTree() && selected.occurrences)
            parts.push(...selected.occurrences);
        else
            parts.push(selected.part);
    }
    let from = 0;
    for (const part of parts) {
        const mark = document.createElement('mark');
        mark.textContent = formula.slice(part.start, part.end);
        node.append(formula.slice(from, part.start), mark);
        from = part.end;
    }
    const summary = branch && selectionSummary(branch.trace, nav.mode);
    node.append(formula ? formula.slice(from) : summary || branch?.trace.value || '');
    revealFormula(node);
}
function revealFormula(node) {
    // A marked argument may itself run over several lines. Bring the
    // beginning into view without scrolling Excel's pane or the links table.
    const start = node.querySelector('mark')?.getClientRects()[0];
    if (!start) {
        node.scrollTop = 0;
        return;
    }
    const style = getComputedStyle(node), line = parseFloat(style.lineHeight) || 1;
    const offset = start.top - node.getBoundingClientRect().top + node.scrollTop - node.clientTop - parseFloat(style.paddingTop);
    node.scrollTop = Math.round(offset / line) * line;
}
function tintSelection() {
    const control = button('tint');
    const shown = openedAt && !closing && !panelHidden && !!previewed;
    const colored = shown && tint.active;
    control.disabled = !shown;
    control.dataset.mode = !shown ? 'off' : colored ? 'colored' : 'selection';
    control.textContent = !shown ? '' : colored ? 'Clear colors' : 'Color cells';
    control.setAttribute('aria-pressed', String(!!colored));
    control.title = colored ? (tint.onMac ? 'Remove the highlight on this Mac' : 'Remove this trace’s temporary Excel rules before saving') :
        'Show the current trace in color. AutoSave uses local colors only.';
}
async function markCells() {
    colorNote = '';
    if (!closing && !panelHidden && openedAt && previewed && tint.enabled) {
        colorNote = await tint.show(previewed, currentBranch()?.root.ref, nav.mode);
    }
    tintSelection();
}
// App changes release all temporary workbook changes. A local overlay
// can only resume on the original selection before its lease expires.
async function pausePreview(ref) {
    if (ref && (tint.onMac || tint.pendingMac)) {
        try {
            await tint.suspend(ref);
        }
        finally {
            await visibility.restore();
        }
        tintSelection();
    }
    else if (visibility.active || tint.active)
        await clearPreview();
    showTraceCount();
}
async function clearPreview() {
    colorNote = '';
    try {
        await tint.clear();
    }
    finally {
        await visibility.restore();
    }
    tintSelection();
}
async function toggleColors() {
    if (tint.active) {
        await tint.clear();
        tint.enabled = false;
        colorNote = '';
    }
    else if (previewed && await stillSelected(previewed)) {
        tint.enabled = true;
        await markCells();
    }
    tintSelection();
    showTraceCount();
    const current = byId('rows').querySelector('tr[aria-current=true]');
    if (current && !floating())
        focusRow(current);
}
function paintDisclosure(tr, entry) {
    const twist = tr.querySelector('.twisty');
    if (entry.expandable) {
        tr.setAttribute('aria-expanded', String(entry.expanded));
        twist.textContent = entry.expanded ? '▾' : '▸';
        twist.title = entry.expanded ? 'Collapse (Left)' : 'Expand (Right)';
    }
    else {
        tr.removeAttribute('aria-expanded');
        twist.textContent = entry.circular ? '↩' : '';
        twist.title = entry.circular ? 'Already on this path' : '';
    }
}
let disclosureTicket = 0, disclosureTimer = 0;
let panelRows;
let panelHidden = false, checking = false;
let pausedPanel;
let nextCheck;
let renderedRevision = -1;
function stopDisclosures() {
    disclosureTicket++;
    window.clearTimeout(disclosureTimer);
    nextCheck = undefined;
}
function resetDisclosures() {
    stopDisclosures();
    panelRows = undefined;
    panelHidden = false;
    pausedPanel = undefined;
}
function resumeDisclosures() {
    if (!floating())
        paneDisclosures();
    else if (panelRows?.revision === revision)
        discover(panelRows.first, panelRows.last);
}
// An Excel count can be slow. Allow at most one in flight and retain only
// the newest viewport. Never put a background read ahead of keys or Escape
// in the navigation queue.
async function checkVisible() {
    if (checking)
        return;
    checking = true;
    try {
        while (nextCheck) {
            const run = nextCheck;
            nextCheck = undefined;
            await run();
        }
    }
    finally {
        checking = false;
    }
}
function paneDisclosures() {
    if (floating() || closing || !openedAt || sidebarHidden || (document.hidden && !paneShown))
        return;
    const scroller = byId('scroll');
    const top = scroller.getBoundingClientRect().top + scroller.clientTop;
    const head = scroller.querySelector('thead').getBoundingClientRect().height;
    const rows = byId('rows').querySelectorAll('tr');
    let first = -1, last = -1;
    for (let i = 0; i < rows.length; i++) {
        const rect = rows[i].getBoundingClientRect();
        if (rect.top >= top + scroller.clientHeight)
            break;
        if (rect.bottom <= top + head)
            continue;
        if (first < 0)
            first = i;
        last = i;
    }
    if (first >= 0)
        discover(first, last);
}
// Only check cells currently on screen. Yield to navigation between Excel
// requests, drop stale results on a view change and never move the selection
// or re-focus a row just to add an arrow.
function discover(first, last) {
    stopDisclosures();
    const ticket = disclosureTicket, view = outline, components = inTree(), source = openedAt;
    if (!view || !source || closing || manualGridSelection || panelHidden || renderedRevision !== revision)
        return;
    const current = () => ticket === disclosureTicket && view === outline && source === openedAt &&
        components === inTree() && !manualGridSelection && !closing && !movingView && !panelHidden;
    const page = flat.slice(pageStart, pageStart + pageSize);
    const candidates = page.slice(first, last + 1).filter(e => e.row.ref && !e.circular &&
        view.disclosure(e.row, components) === undefined);
    if (!candidates.length)
        return;
    const rows = byId('rows').querySelectorAll('tr');
    const run = async () => {
        for (const { row } of candidates) {
            if (waiting && current())
                await pending;
            if (!current())
                break;
            if (view.disclosure(row, components) !== undefined)
                continue;
            const result = await hasTraceChildren(view.mode, row.ref, components);
            if (!current())
                break;
            if (result === undefined)
                continue;
            view.remember(row, components, result);
            if (!result)
                continue;
            // Repeated occurrences of one address share a check. A cyclic
            // appearance must remain terminal even when its sibling can open.
            page.forEach((entry, i) => {
                if (entry.circular || entry.expandable || view.disclosure(entry.row, components) !== true)
                    return;
                entry.expandable = true;
                paintDisclosure(rows[i], entry);
            });
            if (traceWindow.ready) {
                if (waiting)
                    redrawPending = true;
                else
                    syncWindow();
            }
        }
    };
    // A frame of debounce prevents a fast scroll from querying passing rows.
    disclosureTimer = window.setTimeout(() => {
        nextCheck = run;
        void checkVisible();
    }, 16);
}
byId('scroll').addEventListener('scroll', paneDisclosures, { passive: true });
// Truncate the sheet name first so the actual cell survives in narrow views.
function locationLabel(text) {
    const split = text.lastIndexOf('!');
    if (split < 1 || !document.documentElement.classList.contains('mac-pane'))
        return text;
    const label = document.createElement('span');
    const sheet = document.createElement('span');
    label.className = 'location';
    sheet.textContent = text.slice(0, split);
    label.append(sheet, text.slice(split));
    return label;
}
async function render(focus, revealChildren = false) {
    if (!outline || !tree)
        return;
    stopDisclosures();
    revision++;
    flat = outline.visible(inTree());
    if (!selectedEntry())
        selected = tree;
    const index = flat.findIndex(entry => entry.row === selected);
    pageStart = Math.floor(index / pageSize) * pageSize;
    const page = flat.slice(pageStart, pageStart + pageSize);
    await loadReferenceValues(page.map(entry => entry.row));
    const action = outline.listAction(inTree());
    button('list').hidden = !action;
    button('list').textContent = action || '';
    treeSwitch().disabled = nav.mode !== 'inputs';
    byId('scroll').dataset.direction = nav.mode;
    byId('scroll').dataset.tree = String(inTree());
    const body = byId('rows');
    body.replaceChildren();
    let target;
    byId('pages').hidden = flat.length <= pageSize;
    button('prev-page').disabled = pageStart === 0;
    button('next-page').disabled = pageStart + pageSize >= flat.length;
    for (const entry of page) {
        const { row, depth, expanded } = entry;
        const tr = document.createElement('tr');
        tr.tabIndex = row === selected ? 0 : -1;
        tr.setAttribute('aria-current', String(row === selected));
        tr.setAttribute('aria-level', String(depth + 1));
        tr.setAttribute('aria-selected', String(row === selected));
        if (row === tree)
            tr.classList.add('source');
        if (row.group || row.summary)
            tr.classList.add('group');
        if (row === tree && action)
            tr.title = 'Double-click to ' + action.toLowerCase();
        if (row.group)
            tr.title = 'Double-click to ' + (expanded ? 'collapse' : 'expand') + ' this group';
        if (row === selected)
            target = tr;
        const cell = tr.insertCell();
        cell.style.setProperty('--indent', 'min(' + (3 + Math.min(depth, 10) * 11) + 'px, 11vw)');
        const twist = document.createElement('span');
        twist.className = 'twisty';
        twist.setAttribute('aria-hidden', 'true');
        twist.onclick = e => {
            if (!entry.expandable)
                return;
            e.stopPropagation();
            if (e.detail < 2)
                void queue(async () => {
                    if (row !== selected || highlighted)
                        await preview(row);
                    await toggle(row);
                });
        };
        twist.ondblclick = e => { if (entry.expandable)
            e.stopPropagation(); };
        const compact = row.ref && row.title.includes('!') && row.title.length > 12;
        cell.title = row.alias || (!inTree() && row.ref ? row.ref.address : row.title);
        const prefix = inTree() && row.operator ? row.operator + ' ' : '';
        cell.append(twist, prefix + (compact && !row.alias ? row.ref.address : cell.title));
        paintDisclosure(tr, entry);
        for (const field of [row.info, row.value, row.location]) {
            const detail = tr.insertCell();
            detail.title = field || '';
            if (detail.cellIndex === 3)
                detail.append(locationLabel(detail.title));
            else
                detail.textContent = detail.cellIndex === 2 ? detail.title.trim() : detail.title;
        }
        // Selecting the worksheet on the first click can blur WebKit between
        // clicks. It still delivers the second pointer release, but may drop
        // click and dblclick. Handle that release once, with a dblclick fallback.
        const open = () => void queue(() => row.group ? toggle(row) : drill(row, nav.mode));
        let handled = false;
        tr.onpointerdown = () => { handled = false; };
        tr.onpointerup = e => {
            if (e.button !== 0 || e.detail !== 2 || (e.target instanceof Element && e.target.closest('.twisty')))
                return;
            handled = true;
            open();
        };
        tr.onclick = e => { if (e.detail !== 2)
            void queue(() => preview(row)); };
        tr.ondblclick = () => { if (!handled)
            open(); handled = false; };
        body.append(tr);
    }
    renderedRevision = revision;
    button('inputs').setAttribute('aria-pressed', String(nav.mode === 'inputs'));
    button('dependents').setAttribute('aria-pressed', String(nav.mode === 'dependents'));
    describeStep();
    drawFormula();
    if (!floating())
        fitRows(byId('scroll'));
    if (focus && target)
        focusRow(target, revealChildren);
    paneDisclosures();
    tintSelection();
}
async function setTrace(focus = true, prior) {
    if (!nav.current)
        return;
    manualGridSelection = false;
    highlighted = undefined;
    outline = prior?.outline || new TraceOutline(nav.current, nav.mode);
    outlineEdit = prior?.edit ?? workbookEdit;
    tree = outline.root;
    previewed = tree.ref;
    selected = prior?.selected || tree;
    if (!prior)
        preferOutline();
    if (!prior && tree.ref) {
        if (nav.current.spill) {
            await visit(tree.ref, async (ref) => {
                if (ref.previewAddress)
                    await selectReference(ref);
                previewed = ref;
            });
        }
        else if (!nav.canGoBack)
            await revealOpening(tree.ref);
    }
    await render(focus);
    if (!prior && tint.enabled)
        await markCells();
    showTraceCount();
    if (focus && paneShown && !document.hasFocus())
        lostFocus();
}
function showTraceCount() {
    const branch = currentBranch();
    const refs = branch?.references || [];
    const count = refs.length;
    const empty = nav.mode === 'inputs' ? 'No direct precedents' : 'No direct dependents';
    const notice = visibility.active ? visibility.notice : colorNote || visibility.notice ||
        (tint.onMac ? (count ? 'Local colors · Only on this Mac' : empty + ' · Local colors') : '') ||
        (tint.active ? (count ? 'Temporary colors' : empty) + ' · Close before saving' : '');
    if (notice) {
        byId('status').textContent = notice;
        return;
    }
    const unit = (nav.mode === 'inputs' ? 'precedent' : 'dependent') + (refs.some(row => row.group) ? ' area' : '');
    const shortcut = nav.mode === 'inputs' ? 'Ctrl+Q' : 'Ctrl+Shift+Q';
    const hint = selected === tree && !button('list').hidden ?
        shortcut + ' to ' + button('list').textContent?.toLowerCase() :
        selectedEntry()?.expandable ? '→ expand · ← collapse' : '↑ ↓ preview · Esc return';
    // The selection summary stays visible above any temporary color notice.
    if (branch?.trace.selection && count) {
        byId('status').textContent = hint;
        return;
    }
    byId('status').textContent = count ? count + ' direct ' + unit + (count === 1 ? '' : 's') + ' · ' + hint
        : 'Excel found no direct ' + (nav.mode === 'inputs' ? 'precedents' : 'dependents') + ' for this selection.';
}
function rowTarget(row) {
    return row.group?.kind === 'sheet' ? row.group.members[0].ref : row.ref;
}
function isHighlighted(row, owner) {
    const ref = rowTarget(row);
    return !!highlighted && owner === highlighted.branch && row !== owner.root && ref?.sheetId === highlighted.sheetId &&
        (!highlighted.firstOnly || ref.address === highlighted.address);
}
function describeStep() {
    const step = byId('step');
    step.removeAttribute('title');
    const entry = selectedEntry();
    const branch = entry?.branch;
    button('back').disabled = !nav.canGoBack && !entry?.parent;
    button('highlight').disabled = !branch?.trace.related.length;
    const control = button('highlight');
    control.setAttribute('aria-pressed', String(!!highlighted));
    control.textContent = highlighted ? 'Clear highlight' : 'Highlight refs';
    control.title = highlighted ? 'Return to the current row (H)' : 'Select direct references on one worksheet (H)';
    byId('rows').querySelectorAll('tr').forEach((tr, i) => {
        const item = flat[pageStart + i];
        tr.classList.toggle('highlighted', !!item && isHighlighted(item.row, item.owner));
    });
    if (highlighted) {
        const { sheet, firstOnly } = highlighted;
        // Two links into one spill select a single rectangle in Excel.
        const area = highlighted.previewAddress || highlighted.address;
        const count = area.split(',').length;
        step.textContent = firstOnly ? 'First area only · ' + sheet + '!' + area :
            (count === 1 ? sheet + '!' + area : count + ' areas on ' + sheet) + ' highlighted';
        byId('target-formula').textContent = '';
        return;
    }
    const i = selected && branch ? branch.references.indexOf(selected) + 1 : 0;
    const label = nav.mode === 'inputs' ? 'Precedent' : 'Dependent';
    const parent = entry?.parent?.group;
    if (selected === branch?.root)
        step.textContent = 'Exploring ' + (selected?.location || '');
    else if (selected?.group?.kind === 'sheet') {
        step.textContent = selected.value + ' · ' + selected.location + ' · First ' + rowTarget(selected)?.address;
    }
    else if (selected?.group)
        step.textContent = selected.value + ' · ' + selected.location;
    else if (selected && parent?.kind === 'range' && parent.members) {
        step.textContent = 'Cell ' + (parent.members.indexOf(selected) + 1) + ' of ' + parent.members.length + ' · ' + selected.location;
    }
    else
        step.textContent = (inTree() ? 'Component' : label + ' ' + i + ' of ' + branch?.references.length) +
            ' · ' + (selected?.location || selected?.title || '');
    const text = step.textContent;
    if (selected?.location && text.endsWith(selected.location)) {
        step.title = text;
        step.replaceChildren(text.slice(0, -selected.location.length), locationLabel(selected.location));
    }
    if (selected === branch?.root || !selected?.ref || selected.group)
        byId('target-formula').textContent = '';
}
// Excel remembers each sheet's last selection. Before we leave a preview sheet
// with a group selected, collapse that group so a later edit affects one cell.
async function leaveGroup(next, previous = previewed) {
    const group = highlighted || ((selected?.group || previous?.previewAddress) && previous);
    highlighted = undefined;
    if (group && group.sheetId !== next?.sheetId && /[:,]/.test(group.previewAddress || group.address) && await stillSelected(group)) {
        await selectReference(group, true);
    }
}
async function manualSelection() {
    stopDisclosures();
    redrawPending = true;
    manualGridSelection = true;
    highlighted = undefined;
    previewed = undefined;
    await clearPreview();
    // A later arrow can resume colors. Keep an explicit Clear colors off.
    tintSelection();
    showTraceCount();
    describeStep();
    drawFormula();
    byId('target-formula').textContent = '';
    byId('step').removeAttribute('title');
    byId('step').textContent = traceWindow.native
        ? 'Grid selection · Esc returns'
        : 'Grid selection · Esc returns · Enter keeps';
}
// A worksheet click belongs to Excel. Validate the selection without moving
// it or making the Mac panel key. The native shortcut has a short lease and
// only accepts a reply for its own latest check in this window session.
let selectionCheck;
function checkFloatingSelection(probe) {
    if (!traceWindow.ready || movingView || closing || !openedAt)
        return;
    const source = openedAt;
    if (selectionCheck?.source === source) {
        if (probe !== undefined)
            selectionCheck.probe = probe;
        return;
    }
    const request = selectionCheck = { probe, source };
    void queue(async () => {
        if (selectionCheck !== request)
            return;
        selectionCheck = undefined;
        const current = () => traceWindow.ready && !closing && !movingView && openedAt === source;
        const expected = previewed;
        if (!current())
            return;
        let same;
        try {
            same = await stillSelected(expected || source);
        }
        catch {
            if (current() && request.probe !== undefined)
                traceWindow.gridReply(request.probe, false);
            return;
        }
        if (!current() || previewed !== expected)
            return;
        if (request.probe !== undefined)
            traceWindow.gridReply(request.probe, true);
        if (expected && !same)
            await manualSelection();
        if (!traceWindow.native && manualGridSelection)
            traceWindow.focusDialog();
    }, false);
}
// Keep a deliberate mouse selection in place until Esc or another command.
async function selectionChanged() {
    if (traceWindow.ready) {
        checkFloatingSelection();
        return;
    }
    const expected = highlighted || ((visibility.active || tint.active || tint.pendingMac || tint.pausedMac || previewed?.previewAddress) && previewed);
    if (!expected || closing)
        return;
    void queue(async () => {
        if (closing || (expected !== highlighted && expected !== previewed) || await stillSelected(expected))
            return;
        await manualSelection();
    });
}
async function visit(target, action) {
    await tint.clear();
    colorNote = '';
    await visibility.prepare(target);
    try {
        return await action(visibility.selection(target));
    }
    catch (error) {
        await clearPreview();
        throw error;
    }
}
async function toggleHighlight() {
    const branch = currentBranch();
    if (!branch || !selected)
        return;
    if (highlighted) {
        await preview(selected);
        return;
    }
    const group = sheetHighlight(branch.trace, rowTarget(selected) || branch.root.ref, canSelectAreas());
    if (!group)
        return;
    await visit(group, async (grid) => {
        await selectReference(grid);
        manualGridSelection = false;
        highlighted = { ...group, ...grid, branch };
        previewed = grid;
    });
    await markCells();
    byId('status').textContent = colorNote || visibility.notice ||
        (tint.onMac ? 'Local colors · Only on this Mac' : '') ||
        (tint.active ? 'Temporary colors · Close before saving' : 'H clears the highlight. Esc returns to the source and closes.');
    await render(true);
}
async function preview(row) {
    const index = flat.findIndex(item => item.row === row);
    if (index < 0)
        return;
    const returning = manualGridSelection;
    manualGridSelection = false;
    const { branch } = flat[index];
    byId('target-formula').scrollTop = 0;
    byId('target-formula').textContent = '';
    const target = rowTarget(row) || branch.root.ref;
    if (target) {
        try {
            await leaveGroup(target);
            const result = await visit(target, async (grid) => {
                const data = await selectReference(grid);
                previewed = grid;
                return data;
            });
            if (row.ref && !row.group && (row !== branch.root || !/[,:]/.test(target.address))) {
                if (row.value !== result.value)
                    delete row.numeric;
                row.value = result.value;
            }
            if (row.ref && !row.group && row !== branch.root && result.formula) {
                byId('target-formula').textContent = (target.address.includes(':') ? 'First cell: ' : '') + result.formula;
            }
        }
        catch (error) {
            // Keep the list navigable when Excel cannot select a hidden or protected reference.
            previewed = undefined;
            const detail = error instanceof Error ? error.message : String(error);
            byId('status').textContent = 'Excel could not select ' + (row.location || branch.root.location) + '. ' + detail;
        }
    }
    selected = row;
    if (previewed) {
        await markCells();
        showTraceCount();
    }
    if (index < pageStart || index >= pageStart + pageSize) {
        await render(true);
        return;
    }
    const elements = byId('rows').querySelectorAll('tr');
    flat.slice(pageStart, pageStart + pageSize).forEach(({ row: item }, i) => {
        elements[i].tabIndex = item === row ? 0 : -1;
        elements[i].setAttribute('aria-current', String(item === row));
        elements[i].setAttribute('aria-selected', String(item === row));
        if (item === row) {
            const value = elements[i].cells[2];
            value.title = row.value || '';
            value.textContent = value.title.trim();
        }
    });
    describeStep();
    drawFormula();
    // The selected formula can change the available list height.
    focusRow(elements[index - pageStart]);
    if (returning)
        resumeDisclosures();
    tintSelection();
}
async function toggle(row) {
    if (!outline || row !== selected)
        return;
    if (highlighted)
        await preview(row);
    const entry = selectedEntry();
    if (!entry)
        return;
    if (entry.circular) {
        byId('status').textContent = 'This reference is already on the current path.';
        return;
    }
    if (!entry.expandable && outline.disclosure(row, inTree()) === false) {
        if (row.ref)
            byId('status').textContent = 'No direct ' + (nav.mode === 'inputs' ? 'precedents' : 'dependents') + ' for ' + row.location + '.';
        return;
    }
    if (entry.expanded) {
        outline.collapse(row);
        const formula = outline.loaded(row)?.trace.formula;
        if (formula && row !== tree)
            byId('target-formula').textContent = formula;
    }
    else if (row.ref && !row.group && !outline.loaded(row)) {
        // Inspect only this branch. Selecting another cell here would steal
        // focus from the row and make Up skip the branch we have just opened.
        byId('status').textContent = 'Loading ' + (nav.mode === 'inputs' ? 'precedents' : 'dependents') + '…';
        const trace = await inspect(nav.mode, row.ref, false, cancelled);
        outline.attach(trace, row);
    }
    else
        outline.expand(row);
    await render(true, !entry.expanded);
    if (!selectedEntry()?.expandable && row.ref) {
        byId('status').textContent = 'No direct ' + (nav.mode === 'inputs' ? 'precedents' : 'dependents') + ' for ' + row.location + '.';
    }
    else
        showTraceCount();
}
async function toggleList() {
    if (!outline || !tree)
        return;
    const folding = inTree() && !highlighted && outline.listAction(true) === 'Collapse all';
    if (!folding && (highlighted || selected !== tree))
        await preview(tree);
    outline.toggleAll(inTree());
    if (folding && selected) {
        // Keep focus on the closest surviving ancestor, including when the
        // selected operand and its collapsed group are on different pages.
        const remaining = new Set(outline.visible(true).map(entry => entry.row));
        const parents = new Map(flat.map(entry => [entry.row, entry.parent]));
        let target = selected;
        while (!remaining.has(target) && target !== tree)
            target = parents.get(target) || tree;
        if (target !== selected)
            await preview(target);
    }
    await render(true, true);
    showTraceCount();
}
async function drill(row, mode) {
    if (row === tree && mode === nav.mode)
        return toggleList();
    if (!row)
        return;
    const target = row.group?.kind === 'sheet' && mode !== nav.mode ? rowTarget(row) : row.ref;
    if (!target) {
        if (row.group || row.children?.length)
            await toggle(row);
        return;
    }
    await leaveGroup(target);
    await visit(target, () => nav.jump(target, mode, outline && { outline, selected: row, edit: outlineEdit }));
    await setTrace();
}
async function shortcut(mode) {
    // Mac Excel can route the key to Office.actions even when a row has focus.
    // A manual move in the grid always starts a new trace at the new selection.
    if (paneShown && openedAt && selected && previewed && !closing && await stillSelected(previewed)) {
        return drill(selected, mode);
    }
    await fromSheet(mode);
}
function shortcutKey(mode, route) {
    // A single physical keypress can reach both Excel's Office action and the
    // WebView. Pair opposite routes on arrival, before asynchronous Excel work.
    // Consecutive presses from the same route always count separately.
    const at = performance.now();
    if (lastKey && lastKey.mode === mode && lastKey.route !== route && at - lastKey.at < 300) {
        lastKey = undefined;
        return pending;
    }
    lastKey = paneShown || mode === 'map' ? { mode, route, at } : undefined;
    if (mode === 'map')
        return queue(mapSheet);
    return queue(() => route === 'office' || manualGridSelection ? shortcut(mode) : drill(selected, mode));
}
async function fromSheet(mode) {
    if (highlighted && selected && await stillSelected(highlighted))
        await preview(selected);
    await clearPreview();
    tint.enabled = false;
    await nav.refresh(mode, true);
    openedAt = nav.current && { sheetId: nav.current.sheetId, address: nav.current.address };
    beginTraceColors(true);
    closedRoot = undefined;
    if (traceWindow.active || (traceWindow.preferred && traceWindow.available)) {
        await setTrace(false);
        if (!traceWindow.active)
            await showWindow();
        return;
    }
    await Office.addin.showAsTaskpane();
    paneShown = true;
    sidebarHidden = false;
    await setTrace();
}
async function back() {
    if (closedRoot) {
        await selectReference(closedRoot);
        closedRoot = undefined;
        return;
    }
    const parent = selectedEntry()?.parent;
    if (parent) {
        await preview(parent);
    }
    else if (nav.canGoBack) {
        await leaveGroup();
        let priorView = nav.previousView;
        const via = await nav.back(false);
        if (nav.current && via && (!priorView || priorView.edit !== workbookEdit || !priorView.outline.matches(nav.current))) {
            // An edit can also invalidate a nested link without changing the
            // root formula. Reopen the prior direct row only if it still exists.
            const fresh = new TraceOutline(nav.current, nav.mode);
            const link = fresh.loaded(fresh.root).references.find(row => row.ref?.sheetId === via.sheetId && row.ref.address === via.address);
            const restored = link && fresh.reveal(link, inTree()) ? link : fresh.root;
            priorView = { outline: fresh, selected: restored, edit: workbookEdit };
        }
        await setTrace(false, priorView);
        if (tree) {
            const prior = flat.find(({ row }) => row === priorView?.selected) ||
                flat.find(({ row }) => row !== tree && row.ref?.sheetId === via?.sheetId &&
                    row.ref?.address === via?.address);
            await preview(prior?.row || tree);
        }
    }
    else if (tree)
        await preview(tree);
}
function releaseTrace() {
    // Shared runtimes keep the pane alive after it disappears. A closed tree
    // can hold many expanded groups and its old rows still have event handlers.
    stopDisclosures();
    nav.reset();
    tree = outline = selected = undefined;
    flat = [];
    pageStart = 0;
    renderedRevision = -1;
    byId('rows').replaceChildren();
    for (const id of ['formula', 'step', 'target-formula']) {
        byId(id).replaceChildren();
        byId(id).removeAttribute('title');
    }
    byId('pages').hidden = true;
    button('list').hidden = true;
    button('back').disabled = button('highlight').disabled = true;
    button('highlight').setAttribute('aria-pressed', 'false');
    byId('status').textContent = 'Select a cell and choose Precedents or Dependents.';
}
async function close(restore, hostClosed = false) {
    resetDisclosures();
    focusTicket++;
    manualGridSelection = false;
    selectionCheck = undefined;
    tintSelection();
    // Enter cannot keep an invisible destination. Check the host's selection
    // before hiding it, since restoring a sheet can itself move the selection.
    const temporary = visibility.active;
    const keepOpening = temporary && !!previewed && (!hostClosed || restore) && await stillSelected(previewed).catch(() => false);
    if (keepOpening)
        restore = true;
    try {
        await clearPreview();
    }
    catch (error) {
        // Escape has already hidden the native panel or disabled the dialog.
        // Expose the pending cleanup in the pane, without changing the saved
        // view. Never raise an old workbook on a host-initiated dismissal.
        if (!hostClosed && traceWindow.active) {
            traceWindow.close();
            movingView = true;
            try {
                await Office.addin.showAsTaskpane();
                sidebarHidden = false;
                paneShown = true;
            }
            catch { /* The registered Return shortcut can still retry. */ }
            finally {
                movingView = false;
            }
        }
        throw error;
    }
    tint.enabled = false;
    paneShown = false;
    lastKey = undefined;
    // Only the floating path deliberately hid a pane. Always ask Excel to
    // hide a docked view, even if its last visibility notification is stale.
    const alreadyHidden = sidebarHidden && traceWindow.active;
    traceWindow.close();
    const source = openedAt;
    const previous = previewed;
    const group = highlighted;
    openedAt = undefined;
    previewed = undefined;
    closedRoot = source;
    tintSelection();
    try {
        // Esc returns all the way to the opening cell, even after drilling down.
        // For the host X, respect any selection the user made outside the pane.
        if (restore && source && (!hostClosed || keepOpening || (previous && await stillSelected(previous)))) {
            try {
                await leaveGroup(source, previous);
            }
            finally {
                await selectReference(source);
            }
        }
        else if (!restore && !hostClosed && group && !temporary && await stillSelected(group)) {
            // Enter should never strand the user with an accidental multi-selection.
            const target = selected !== group.branch.root && selected?.ref?.sheetId === group.sheetId ? selected.ref :
                { sheetId: group.sheetId, address: group.address.split(',')[0] };
            await selectReference(target, true);
        }
        else if (!restore && !hostClosed && previous?.previewAddress && await stillSelected(previous)) {
            await selectReference(previous, true);
        }
    }
    finally {
        highlighted = undefined;
        // Excel may refuse to return to a deleted, hidden or protected source.
        if (!hostClosed && !alreadyHidden) {
            try {
                await Office.addin.hide();
                sidebarHidden = true;
            }
            catch {
                // Keep Close and Escape usable if Excel temporarily rejects hide.
                // A failed close must not restore the tint or strand a hidden pane.
                paneShown = true;
                openedAt = source;
                closedRoot = undefined;
                describeStep();
                drawFormula();
                throw Error('Excel could not close the explorer. Press Esc again or use the pane’s ×.');
            }
        }
        releaseTrace();
    }
}
function dismiss(restore) {
    if (closing || (!openedAt && !paneShown))
        return pending;
    closing = true;
    tintSelection();
    return queue(() => close(restore)).finally(() => {
        closing = false;
        // If Excel refused cleanup, let the user retry with either Clear colors
        // or Escape. A successful close has already discarded the trace.
        if (openedAt && (tint.active || visibility.active)) {
            tintSelection();
            syncWindow();
        }
    });
}
// Excel can take native keyboard focus when selecting a worksheet cell.
// Recover explorer focus once, without writing or reselecting a grid cell.
// Enter keeps a manual selection. Escape returns to the opening selection.
function lostFocus() {
    const ticket = ++focusTicket;
    const source = openedAt, target = previewed;
    if (floating() || !source || !paneShown || closing || document.hidden ||
        document.activeElement?.closest('input,textarea,select'))
        return;
    const active = () => !floating() && ticket === focusTicket && paneShown && !closing && openedAt === source &&
        !document.hidden && !document.hasFocus();
    window.setTimeout(async () => {
        if (!active())
            return;
        let same;
        try {
            same = await stillSelected(target || source);
        }
        catch { /* Busy or in edit mode. */ }
        if (!active())
            return;
        const row = byId('rows').querySelector('tr[aria-current=true]');
        if (row && same !== undefined && (previewed === target || manualGridSelection) && !waiting) {
            if (!same || !target || manualGridSelection)
                await queue(manualSelection);
            focusRow(row);
            if (!active())
                return;
            if (Office.context.platform === Office.PlatformType.Mac) {
                try {
                    await Office.addin.showAsTaskpane();
                }
                catch { /* Already visible. */ }
                if (!active())
                    return;
                focusRow(row);
                if (!active())
                    return;
            }
        }
        button('tint').dataset.mode = 'grid';
        const key = Office.context.platform === Office.PlatformType.Mac ? returnShortcut?.replace(/Alt/i, '⌥') : returnShortcut;
        if (!tint.active && !visibility.active && !colorNote && !visibility.notice)
            byId('status').textContent = key ? key + ' closes' : 'Grid active';
    }, 65);
}
const analyze = () => byId('map-analyze');
const uniqueOnly = () => byId('map-unique');
function setupMap() {
    const preferences = 'formulaTrace.mapOptions';
    try {
        const options = JSON.parse(localStorage.getItem(preferences) || '{}');
        analyze().checked = options?.analyze !== false;
        uniqueOnly().checked = options?.uniqueOnly === true;
    }
    catch { /* Keep the defaults. */ }
    const controls = new Map();
    const refresh = () => {
        for (const [kind, { enabled, color, entry }] of controls) {
            const detail = kind === 'sheet' || kind === 'external' || kind === 'constant';
            entry.hidden = (detail && !analyze().checked) || (uniqueOnly().checked && !detail && kind !== 'unique');
            color.disabled = !enabled.checked;
        }
    };
    const save = () => {
        refresh();
        try {
            localStorage.setItem('formulaTrace.mapColors', JSON.stringify(colors));
            localStorage.setItem(preferences, JSON.stringify({ analyze: analyze().checked, uniqueOnly: uniqueOnly().checked }));
        }
        catch {
            byId('status').textContent = 'Map settings will be used for this session.';
        }
    };
    for (const kind of Object.keys(palette)) {
        const [label, defaultColor] = palette[kind];
        const enabled = document.createElement('input');
        enabled.type = 'checkbox';
        enabled.checked = included(kind, colors);
        enabled.id = 'map-' + kind + '-on';
        const name = document.createElement('label');
        name.htmlFor = enabled.id;
        name.textContent = label;
        const color = document.createElement('input');
        color.type = 'color';
        color.value = colors[kind] || defaultColor;
        color.setAttribute('aria-label', label + ' color');
        color.onchange = enabled.onchange = () => {
            colors[kind] = enabled.checked ? color.value : '';
            save();
        };
        const entry = document.createElement('div');
        entry.append(enabled, color, name);
        byId('colors').append(entry);
        controls.set(kind, { enabled, color, entry });
    }
    analyze().onchange = uniqueOnly().onchange = save;
    button('reset-map').onclick = () => {
        analyze().checked = true;
        uniqueOnly().checked = false;
        for (const [kind, { enabled, color }] of controls) {
            delete colors[kind];
            color.value = palette[kind][1];
            enabled.checked = included(kind, colors);
        }
        save();
    };
    refresh();
}
async function mapSheet() {
    await tint.clear();
    tint.enabled = false;
    tintSelection();
    byId('status').textContent = 'Checking formula map…';
    try {
        byId('status').textContent = await toggleMap(colors, { cancelled, analyze: analyze().checked, uniqueOnly: uniqueOnly().checked });
    }
    catch (error) {
        if (!closing && !floating())
            await Office.addin.showAsTaskpane();
        throw error;
    }
}
function move(key) {
    const i = flat.findIndex(x => x.row === selected);
    if (i < 0)
        return;
    const { row, parent, expanded } = flat[i];
    if ((key === 'ArrowLeft' || key === 'ArrowUp') && !parent && nav.canGoBack)
        return back();
    if (key === 'ArrowLeft') {
        if (expanded)
            return toggle(row);
        if (parent)
            return preview(parent);
        return;
    }
    if (key === 'ArrowRight' && !expanded)
        return toggle(row);
    const next = key === 'Home' ? tree : key === 'ArrowUp' ? flat[i - 1]?.row : flat[i + 1]?.row;
    return next ? preview(next) : undefined;
}
document.addEventListener('pointerdown', event => { lastKey = undefined; focusTicket++; useVisiblePane(event); }, true);
// VoiceOver can send a click with no preceding pointer event.
document.addEventListener('click', useVisiblePane, true);
window.addEventListener('keydown', useVisiblePane, true);
function escapeKey(e) {
    if (e.isComposing || e.metaKey || e.altKey || e.ctrlKey || (!openedAt && !paneShown))
        return;
    if (e.key !== 'Escape' && e.key !== 'Esc' && e.code !== 'Escape' && e.keyCode !== 27)
        return;
    if (e.type === 'keyup' && traceWindow.active)
        useVisiblePane(e);
    e.preventDefault();
    e.stopImmediatePropagation();
    void dismiss(true);
}
// Handle Escape before Office or an input field can stop propagation. On a
// focus transition the WebView can receive just the release, not the press.
window.addEventListener('keydown', escapeKey, true);
window.addEventListener('keyup', escapeKey, true);
document.addEventListener('keydown', e => {
    if (e.isComposing || e.metaKey || e.altKey)
        return;
    if (closing || (e.target instanceof Element && e.target.closest('input,textarea,select')))
        return;
    const ctrl = e.ctrlKey;
    const key = e.key.toLowerCase();
    if (ctrl && (key === 'q' || (e.shiftKey && key === 'm'))) {
        e.preventDefault();
        e.stopPropagation();
        const mode = key === 'm' ? 'map' : e.shiftKey ? 'dependents' : 'inputs';
        if (!e.repeat)
            void shortcutKey(mode, 'pane');
        return;
    }
    if (!['control', 'shift'].includes(key))
        lastKey = undefined;
    let action;
    if (ctrl && key === 'backspace' && !e.repeat)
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
        else if (key === ' ' && !e.repeat && selectedEntry()?.expandable)
            action = () => toggle(selected);
        else if (key === 'home' || e.key.startsWith('Arrow'))
            action = () => move(e.key);
    }
    if (action) {
        e.preventDefault();
        e.stopPropagation();
        if (e.repeat && waiting && e.key.startsWith('Arrow'))
            return;
        void queue(async () => { if (!closing)
            await action(); });
    }
}, true);
Office.onReady(async (info) => {
    if (info.host !== Office.HostType.Excel) {
        byId('status').textContent = 'Open Formula Trace in Excel.';
        return;
    }
    if (Office.PlatformType && Office.context.platform === Office.PlatformType.Mac) {
        document.documentElement.classList.add('mac-pane');
        const header = byId('scroll').querySelector('th');
        if (header)
            header.textContent = 'Reference';
        byId('step').after(byId('formula'), byId('options'));
        // Compact panes may scroll the entire webview to reach a settings
        // disclosure. Bring its controls back when both drawers are closed.
        document.querySelectorAll('details').forEach(details => {
            details.addEventListener('toggle', () => {
                if (!details.open && !document.querySelector('details[open]'))
                    window.scrollTo(0, 0);
            });
        });
    }
    button('tint').onclick = () => void queue(toggleColors);
    byId('local-color-option').hidden = !localMac();
    button('check-grid').onclick = () => void queue(async () => {
        byId('grid-detail').textContent = await checkGrid();
        if (tint.pausedMac)
            resumePaneColors();
    }, false);
    byId('trace-colors').addEventListener('toggle', () => {
        if (!byId('trace-colors').open)
            byId('grid-detail').textContent = '';
    });
    readLocalPreference();
    localColor().onchange = () => {
        const local = localColor().checked;
        try {
            localStorage.setItem(localColorKey, local ? 'on' : 'off');
        }
        catch { /* The setting is still in effect for this workbook. */ }
        void queue(async () => {
            tint.localOnly = local;
            if (!openedAt || closing || !tint.enabled || !previewed)
                return;
            await markCells();
            showTraceCount();
        });
    };
    autoColor().checked = colorPreference();
    autoColor().onchange = () => {
        const enabled = autoColor().checked;
        try {
            localStorage.setItem(autoColorKey, enabled ? 'on' : 'off');
        }
        catch { /* The checkbox still applies in this workbook's runtime. */ }
        void queue(async () => {
            if (!openedAt || closing)
                return;
            tint.enabled = enabled;
            if (!enabled) {
                await tint.clear();
                colorNote = '';
            }
            else if (previewed)
                await markCells();
            tintSelection();
            showTraceCount();
        });
    };
    tintSelection();
    const popOut = button('pop-out');
    popOut.disabled = !traceWindow.available;
    if (popOut.disabled)
        popOut.title = 'This Excel version does not support two-way Office dialogs.';
    popOut.onclick = () => void queue(showWindow);
    button('sidebar').onclick = () => {
        if (traceWindow.active) {
            void queue(() => showSidebar());
            return;
        }
        traceWindow.remember(false);
        const row = byId('rows').querySelector('tr[aria-current=true]');
        if (row)
            focusRow(row);
    };
    if (typeof ResizeObserver !== 'undefined') {
        // Rewrap around the selected term and reveal the active link. A
        // resize must never call focus(), select a cell or start a new trace.
        const sizing = new ResizeObserver(changes => {
            if (floating() || closing || !openedAt)
                return;
            for (const { target } of changes) {
                if (target.id === 'formula')
                    revealFormula(byId('formula'));
                else {
                    fitRows(byId('scroll'));
                    const row = byId('rows').querySelector('tr[aria-current=true]');
                    if (row)
                        revealRow(row);
                    paneDisclosures();
                }
            }
        });
        sizing.observe(byId('formula'));
        sizing.observe(byId('scroll'));
    }
    window.addEventListener('blur', lostFocus);
    window.addEventListener('focus', () => {
        if (floating())
            return;
        focusTicket++;
        if (openedAt && !closing)
            paneShown = true;
        paneDisclosures();
        resumePaneColors();
        if (openedAt && !closing && document.activeElement?.closest('#rows'))
            tintSelection();
    });
    document.addEventListener('visibilitychange', () => {
        if (floating())
            return;
        if (document.hidden) {
            stopDisclosures();
            const ref = previewed;
            if (ref && !closing)
                void queue(async () => {
                    if (closing || floating() || ref !== previewed)
                        return;
                    await pausePreview(ref);
                });
        }
        else {
            paneDisclosures();
            resumePaneColors();
        }
    });
    const host = window;
    let receivedTraceCommand = false;
    const runTrace = (mode) => {
        receivedTraceCommand = true;
        return shortcutKey(mode, 'office');
    };
    if (host.connectTrace)
        host.connectTrace(runTrace);
    else {
        Office.actions.associate('TraceInputs', () => runTrace('inputs'));
        Office.actions.associate('TraceUsers', () => runTrace('dependents'));
    }
    Office.actions.associate('ToggleMap', () => shortcutKey('map', 'office'));
    Office.actions.associate('ReturnCell', () => openedAt ? dismiss(true) : queue(back));
    Office.actions.associate('MapFromRibbon', (event) => {
        void queue(mapSheet).finally(() => event.completed());
    });
    for (const mode of ['inputs', 'dependents'])
        button(mode).onclick = () => void queue(() => fromSheet(mode));
    button('highlight').onclick = () => void queue(toggleHighlight);
    button('list').onclick = () => void queue(toggleList);
    button('back').onclick = () => void queue(back);
    button('close').onclick = () => dismiss(true);
    button('prev-page').onclick = () => void queue(() => preview(flat[Math.max(0, pageStart - pageSize)].row));
    button('next-page').onclick = () => void queue(() => preview(flat[Math.min(flat.length - 1, pageStart + pageSize)].row));
    treeSwitch().onchange = () => void queue(async () => {
        explicitTree = true;
        if (!tree || !outline)
            return;
        const keep = selected;
        const parent = currentBranch()?.root;
        if (keep && !outline.reveal(keep, inTree()) && parent)
            outline.reveal(parent, inTree());
        await render(false);
        const match = flat.find(({ row }) => row === keep) || flat.find(({ row }) => row === parent);
        await preview(match?.row || tree);
    });
    button('map').onclick = () => void queue(mapSheet);
    setupMap();
    if (Office.context.requirements.isSetSupported('KeyboardShortcuts', '1.1')) {
        const form = byId('bindings');
        const details = byId('keys');
        const readBindings = async () => {
            const keys = await Office.actions.getShortcuts();
            if ('ReturnCell' in keys)
                returnShortcut = keys.ReturnCell;
            return keys;
        };
        void readBindings().catch(() => { });
        details.ontoggle = () => {
            if (!details.open || !form.hidden)
                return;
            void queue(async () => {
                const hotkeys = await readBindings();
                const labels = { TraceInputs: 'Precedents', TraceUsers: 'Dependents', ToggleMap: 'Formula map', ReturnCell: 'Return' };
                form.replaceChildren();
                for (const [id, label] of Object.entries(labels)) {
                    const field = document.createElement('input');
                    field.name = id;
                    field.defaultValue = hotkeys[id] || '';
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
                const fields = form.querySelectorAll('input');
                fields.forEach(input => {
                    const value = input.value.trim();
                    if (value !== input.defaultValue)
                        keys[input.name] = value || null;
                });
                // Microsoft's documented null restores the default. @types/office-js
                // still narrows the value to string. Leave untouched conflicts alone.
                if (Object.keys(keys).length)
                    await Office.actions.replaceShortcuts(keys);
                const current = await readBindings();
                fields.forEach(input => { input.defaultValue = input.value = current[input.name] || ''; });
                byId('status').textContent = 'Worksheet shortcuts saved in Excel.';
            });
        };
    }
    async function openFromRibbon(initial = false) {
        // Excel can start the shared runtime hidden, or queue a shortcut in
        // index.html before the module loads. Only the command owns that open.
        const skip = () => initial && (receivedTraceCommand || (!paneShown && document.hidden));
        if (skip())
            return;
        await clearPreview();
        await nav.refresh('inputs', true);
        if (skip())
            return;
        closedRoot = undefined;
        openedAt = nav.current && { sheetId: nav.current.sheetId, address: nav.current.address };
        const visible = () => paneShown || (!document.hidden && document.hasFocus());
        const preferWindow = traceWindow.preferred && traceWindow.available;
        beginTraceColors(visible());
        await setTrace(visible() && !preferWindow);
        if (!skip() && visible() && waiting === 1 && preferWindow)
            await showWindow();
    }
    if (Office.addin.onVisibilityModeChanged) {
        // The shared runtime stays alive after the native pane or floating window closes.
        void Office.addin.onVisibilityModeChanged(({ visibilityMode }) => {
            sidebarHidden = visibilityMode === Office.VisibilityMode.hidden;
            if (movingView)
                return;
            if (traceWindow.active) {
                // A manual request to reopen the pane must not leave two explorers.
                if (!sidebarHidden && !closing)
                    void queue(() => showSidebar());
                return;
            }
            paneShown = !sidebarHidden;
            if (visibilityMode === Office.VisibilityMode.hidden) {
                if (openedAt && !closing)
                    void queue(() => close(true, true));
            }
            else if (!openedAt || closing) {
                // Native close can arrive just before the last Excel sync. Reopening
                // from the ribbon in that interval must wait for cleanup, not vanish.
                void queue(async () => {
                    if (!openedAt && !sidebarHidden && !closing)
                        await openFromRibbon();
                });
            }
        }).catch(() => { });
    }
    window.addEventListener('pagehide', () => {
        stopDisclosures();
        traceWindow.close();
        if (visibility.active || tint.active || tint.pendingMac || tint.pausedMac)
            void queue(clearPreview);
    });
    await queue(() => openFromRibbon(true));
    // Register once per workbook. Only an active reveal owns visibility changes.
    void Excel.run(async (ctx) => {
        ctx.workbook.onSelectionChanged.add(selectionChanged);
        ctx.workbook.worksheets.onActivated.add(selectionChanged);
        ctx.workbook.worksheets.onChanged?.add(async () => { workbookEdit++; });
        ctx.workbook.onActivated.add(async () => { await selectionChanged(); resumePaneColors(); });
        ctx.workbook.onAutoSaveSettingChanged?.add(async () => {
            if (openedAt && !closing)
                void queue(async () => {
                    await clearPreview();
                    if (tint.enabled && previewed && !closing)
                        await markCells();
                    tintSelection();
                    showTraceCount();
                });
        });
        await ctx.sync();
    }).catch(() => { });
});
