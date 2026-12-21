// Dialog pages cannot use Excel.run. All commands go back to this workbook's
// own shared runtime. Formula text is rendered as text, never as HTML.
const element = (id) => document.getElementById(id);
const button = (id) => element(id);
const tree = element('expression-view');
const body = element('rows');
const panelHost = window;
const native = location.protocol === 'about:' ? panelHost.webkit?.messageHandlers?.formulaTracePanel : undefined;
// A packaged Mac panel supplies its own AppKit toolbar. Keep the portable
// Office dialog and older native clients usable with the ordinary controls.
const macToolbar = !!native && document.body.hasAttribute('data-mac-toolbar');
let latest;
let ready = false, closing = false, previousActive = -1;
function send(action, index, repeat = false, last) {
    if (!ready || closing)
        return;
    const item = { action, index, repeat, last };
    if (index !== undefined)
        item.revision = latest?.revision;
    try {
        if (native)
            native.postMessage(JSON.stringify(item));
        else
            Office.context.ui.messageParent(JSON.stringify(item));
        if (action === 'escape' || action === 'enter')
            closing = true;
    }
    catch {
        element('status').textContent = 'Excel lost the connection. Close this window and try again.';
    }
}
function rowAt(index) {
    if (body.rows[index])
        return body.rows[index];
    const tr = body.insertRow();
    const first = tr.insertCell();
    const twist = document.createElement('span');
    twist.className = 'twisty';
    twist.setAttribute('aria-hidden', 'true');
    if (macToolbar) {
        const label = document.createElement('span');
        label.className = 'reference';
        const operator = document.createElement('span');
        operator.className = 'operator';
        label.append(twist, operator, document.createElement('span'));
        first.append(label);
    }
    else
        first.append(twist, document.createTextNode(''));
    for (let i = 0; i < 3; i++)
        tr.insertCell();
    twist.onclick = e => {
        if (!tr.hasAttribute('aria-expanded'))
            return;
        e.stopPropagation();
        if (e.detail < 2)
            send('toggle', index);
    };
    twist.ondblclick = e => e.stopPropagation();
    tr.onclick = e => { if (e.detail < 2)
        send('preview', index); };
    tr.ondblclick = () => send('drill', index);
    return tr;
}
// Report only row numbers. The hidden Office pane cannot measure the
// floating window. Ignore intermediate scroll positions and stale pages.
let visibleRequest = 0, reported = '';
function reportVisible() {
    if (visibleRequest || closing || !latest)
        return;
    visibleRequest = requestAnimationFrame(() => {
        visibleRequest = 0;
        if (!latest || closing)
            return;
        const scroll = element('scroll');
        const top = scroll.getBoundingClientRect().top + scroll.clientTop;
        const head = scroll.querySelector('thead').getBoundingClientRect().height;
        let first = -1, last = -1;
        for (let i = 0; i < body.rows.length; i++) {
            const r = body.rows[i].getBoundingClientRect();
            if (r.top >= top + scroll.clientHeight)
                break;
            if (r.bottom <= top + head)
                continue;
            if (first < 0)
                first = i;
            last = i;
        }
        const current = latest.revision + ':' + first + ':' + last;
        if (first < 0 || current === reported)
            return;
        reported = current;
        send('viewport', first, false, last);
    });
}
element('scroll').addEventListener('scroll', reportVisible, { passive: true });
function writeLocation(node, text) {
    const split = macToolbar ? text.lastIndexOf('!') : -1;
    if (split < 1) {
        node.textContent = text;
        return;
    }
    const label = document.createElement('span');
    const sheet = document.createElement('span');
    label.className = 'location';
    sheet.textContent = text.slice(0, split);
    label.append(sheet, text.slice(split));
    node.replaceChildren(label);
}
function draw(model) {
    const previous = latest;
    const moved = model.revision !== previous?.revision;
    const formulaChanged = model.source !== previous?.source || model.formula.length !== previous?.formula.length ||
        model.formula.some(([text, marked], i) => text !== previous.formula[i][0] || marked !== previous.formula[i][1]);
    latest = model;
    const rows = model.rows;
    while (body.rows.length > rows.length)
        body.deleteRow(-1);
    let active = -1;
    rows.forEach((row, i) => {
        const tr = rowAt(i);
        tr.classList.toggle('source', !!row.source);
        tr.classList.toggle('group', !!row.group);
        tr.classList.toggle('highlighted', !!row.marked);
        tr.setAttribute('aria-level', String(row.level));
        tr.setAttribute('aria-selected', String(row.active));
        tr.setAttribute('aria-current', String(row.active));
        if (row.expanded !== null) {
            tr.setAttribute('aria-expanded', row.expanded);
            tr.setAttribute('aria-keyshortcuts', 'ArrowLeft ArrowRight Space');
        }
        else {
            tr.removeAttribute('aria-expanded');
            tr.removeAttribute('aria-keyshortcuts');
        }
        tr.tabIndex = row.active ? 0 : -1;
        if (row.active)
            active = i;
        const first = tr.cells[0];
        if (macToolbar)
            first.style.setProperty('--depth', String(Math.min(10, row.level - 1)));
        else
            first.style.setProperty('--indent', (6 + Math.min(10, row.level - 1) * 13) + 'px');
        const label = macToolbar ? first.firstElementChild : first;
        label.firstChild.textContent = row.arrow;
        if (macToolbar) {
            label.children[1].textContent = row.operator || '';
            label.firstChild.title = row.expanded === null ? '' : row.expanded === 'true' ? 'Collapse (Left)' : 'Expand (Right)';
        }
        label.lastChild.textContent = row.cells[0];
        for (let j = 0; j < 4; j++) {
            const field = row.cells[j];
            const cell = tr.cells[j];
            if (j > 0 && cell.textContent !== field) {
                if (macToolbar && j === 3)
                    writeLocation(cell, field);
                else
                    cell.textContent = field;
            }
            cell.title = field;
        }
    });
    if (macToolbar) {
        const table = body.closest('table');
        // All peers share the same indentation, even when one label is long.
        table.style.setProperty('--levels', String(Math.min(10, Math.max(1, ...rows.map(row => row.level - 1)))));
        table.classList.toggle('operators', rows.some(row => !!row.operator));
        table.classList.toggle('wide-address', rows.some(row => /^\$?[A-Z]{1,3}\$?\d{4,7}$/i.test(row.cells[0])));
        if (!previous)
            restoreWidths?.(model.widths);
    }
    element('scroll').dataset.direction = model.mode;
    element('scroll').dataset.tree = String(model.tree);
    const step = element('step');
    if (macToolbar && !model.highlight && !model.step.startsWith('Grid selection')) {
        writeLocation(step, model.source || model.step.replace(/^Exploring /, ''));
    }
    else
        step.textContent = model.step;
    step.title = model.step;
    const target = element('target-formula');
    if (model.target !== previous?.target || previousActive !== active) {
        target.textContent = model.target;
        target.scrollTop = 0;
    }
    const status = element('status');
    status.textContent = model.status;
    if (macToolbar) {
        // Keep a short reference inline. Give longer ones their own full
        // width line instead of competing with the footer for horizontal space.
        const inlineLimit = model.previous || model.next ? 8 : 12;
        target.classList.toggle('long', model.target.length > inlineLimit || model.target.includes('\n'));
        status.title = model.status;
        status.setAttribute('aria-label', model.status);
        // A page of expanded ranges adds two controls. Never put the
        // instruction to close before saving behind an ellipsis or a tooltip.
        const warning = model.status.match(/^(.* · )Close (?:trace )?before saving$/);
        if (warning) {
            const context = document.createElement('span');
            context.textContent = warning[1];
            status.replaceChildren(context, 'Close before saving');
        }
        else if (model.status === 'Local colors · Only on this Mac') {
            const context = document.createElement('span');
            context.textContent = ' · Only on this Mac';
            status.replaceChildren('Local colors', context);
        }
        else if (model.target || innerWidth < 540) {
            const count = model.status.match(/^\d+ direct (?:precedent|dependent)(?: area)?s?(?= · )/);
            if (count)
                status.textContent = count[0];
        }
    }
    element('tint').textContent = model.tint;
    const colored = model.tint === 'Clear colors';
    button('tint').dataset.mode = colored ? 'colored' : model.tint ? 'selection' : 'off';
    button('tint').setAttribute('aria-pressed', String(colored));
    button('tint').disabled = !model.tint || (!colored && model.step.startsWith('Grid selection'));
    button('tint').title = colored ? 'Remove the current trace colors' :
        'Show the current trace in color. AutoSave uses local colors only.';
    // A tint/status notification can arrive while someone is reading a
    // long formula. Replacing the text then would discard their scroll offset.
    const formula = element('formula');
    if (formulaChanged) {
        formula.replaceChildren(...model.formula.map(([text, marked]) => {
            if (!marked)
                return document.createTextNode(text);
            const mark = document.createElement('mark');
            mark.textContent = text;
            return mark;
        }));
    }
    tree.checked = model.tree;
    tree.disabled = model.mode !== 'inputs';
    for (const id of ['inputs', 'dependents'])
        button(id).setAttribute('aria-pressed', String(id === model.mode));
    button('list').hidden = !model.list;
    button('list').textContent = model.list;
    button('highlight').setAttribute('aria-pressed', String(model.highlight));
    button('highlight').textContent = model.highlight ? 'Clear highlight' : 'Highlight refs';
    button('highlight').disabled = model.highlightDisabled;
    button('back').disabled = model.backDisabled;
    button('prev-page').hidden = button('next-page').hidden = !model.previous && !model.next;
    button('prev-page').disabled = !model.previous;
    button('next-page').disabled = !model.next;
    if (macToolbar && moved)
        fitRows(element('scroll'));
    if (formulaChanged || previousActive !== active)
        revealFormula();
    if (active >= 0 && (moved || previousActive !== active || !previous)) {
        if (!native || document.hasFocus())
            body.rows[active].focus({ preventScroll: true });
        revealActive(active);
    }
    previousActive = active;
    if (moved)
        reportVisible();
}
function revealFormula() {
    const formula = element('formula');
    const start = formula.querySelector('mark')?.getClientRects()[0];
    if (!start) {
        formula.scrollTop = 0;
        return;
    }
    const style = getComputedStyle(formula), line = parseFloat(style.lineHeight) || 1;
    const offset = start.top - formula.getBoundingClientRect().top + formula.scrollTop - formula.clientTop - parseFloat(style.paddingTop);
    formula.scrollTop = Math.round(offset / line) * line;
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
    // Keep the 20px disclosure target entirely within its own row.
    if (room < 20)
        return;
    const old = row.getBoundingClientRect().height;
    const count = Math.max(1, Math.min(Math.floor(room / 20), Math.round(room / preferred)));
    const height = Math.floor(room * 64 / count) / 64;
    if (Math.abs(height - old) < .02)
        return;
    const top = old ? Math.round(scroll.scrollTop / old) : 0;
    scroll.style.setProperty('--fit-row', height + 'px');
    scroll.scrollTop = top * height;
}
function revealActive(index) {
    const selected = body.rows[index];
    if (!selected)
        return;
    const scroller = element('scroll');
    const top = scroller.getBoundingClientRect().top + scroller.clientTop;
    const head = scroller.querySelector('thead').getBoundingClientRect().height;
    const rect = selected.getBoundingClientRect();
    const bottom = top + scroller.clientHeight - (macToolbar ? 0 : 1);
    const nextEnd = body.rows[index + 1]?.getBoundingClientRect().bottom;
    const end = nextEnd && latest?.rows[index]?.expanded === 'true' && nextEnd - rect.top <= bottom - top - head
        ? nextEnd : rect.bottom;
    // The Mac table fits a whole number of rows. Round the absolute scroll
    // position once so fractional row heights never clip the opposite edge.
    if (macToolbar) {
        const delta = rect.top < top + head ? rect.top - top - head : Math.max(0, end - bottom);
        if (Math.abs(delta) > .5)
            scroller.scrollTop = Math.round(scroller.scrollTop + delta);
    }
    else if (rect.top < top + head)
        scroller.scrollTop -= Math.ceil(top + head - rect.top);
    else if (end > bottom)
        scroller.scrollTop += Math.ceil(end - bottom);
}
if (typeof ResizeObserver !== 'undefined') {
    const sizing = new ResizeObserver(changes => {
        if (!latest || closing)
            return;
        for (const { target } of changes) {
            if (target.id === 'formula')
                revealFormula();
            else {
                if (macToolbar)
                    fitRows(element('scroll'));
                revealActive(previousActive);
                reportVisible();
            }
        }
    });
    sizing.observe(element('formula'));
    sizing.observe(element('scroll'));
}
// The Mac WebView is ephemeral. Keep widths relative to the available table
// width and send only four integers to the workbook runtime on completion.
let restoreWidths;
function installColumnDividers() {
    const headers = Array.from(document.querySelectorAll('thead th'));
    const min = [78, 56, 60, 86];
    const table = body.closest('table');
    // AppKit focuses the first tab stop as soon as the WebView becomes
    // key, sometimes before the initial Excel model arrives. Give that
    // focus to the grid, then hand it to the active row exactly once.
    // Later focus changes (including a click in Excel) are left alone.
    table.tabIndex = 0;
    table.addEventListener('focus', () => {
        body.querySelector('tr[aria-current=true]')?.focus({ preventScroll: true });
    }, { once: true });
    body.addEventListener('focusin', () => table.removeAttribute('tabindex'), { once: true });
    const grips = [];
    const measure = () => headers.map(cell => cell.getBoundingClientRect().width);
    let saved;
    let dragging = false;
    function paint(widths) {
        const total = widths.reduce((a, b) => a + b, 0);
        if (!total)
            return;
        headers.forEach((header, i) => {
            header.style.width = 100 * widths[i] / total + '%';
            const grip = grips[i];
            if (!grip)
                return;
            grip.setAttribute('aria-valuenow', String(Math.round(widths[i])));
            grip.setAttribute('aria-valuemax', String(Math.floor(total - min.reduce((a, b) => a + b) + min[i])));
            grip.setAttribute('aria-valuetext', Math.round(widths[i]) + ' points');
        });
    }
    // Borrow spare width from the nearest column first. Even an oversized
    // name or an aggressive drag cannot push a neighbor off the panel.
    function widen(widths, column, amount, neighbors) {
        for (const index of neighbors) {
            const give = Math.min(amount, Math.max(0, widths[index] - min[index]));
            widths[index] -= give;
            widths[column] += give;
            amount -= give;
            if (amount <= 0)
                break;
        }
        paint(widths);
    }
    const adjust = (i, by) => {
        const widths = measure();
        const neighbors = [0, 1, 2, 3].filter(j => j !== i).sort((a, b) => Math.abs(a - i) - Math.abs(b - i) || b - a);
        if (by >= 0)
            widen(widths, i, by, neighbors);
        else
            widen(widths, neighbors[0], -by, [i]);
    };
    function layout() {
        if (dragging)
            return;
        const width = table.getBoundingClientRect().width;
        if (!width)
            return;
        if (!saved) {
            headers.forEach(header => header.style.removeProperty('width'));
            paint(measure());
            return;
        }
        const total = saved.reduce((a, b) => a + b, 0);
        const sizes = saved.map(w => width * w / total);
        // A saved layout can outlive a wider window.
        for (let i = 0; i < 4; i++)
            if (sizes[i] < min[i]) {
                const deficit = min[i] - sizes[i];
                const room = sizes.reduce((n, s, j) => n + Math.max(0, s - min[j]), 0);
                if (room < deficit)
                    return;
                sizes.forEach((s, j) => { sizes[j] -= Math.max(0, s - min[j]) * deficit / room; });
                sizes[i] = min[i];
            }
        paint(sizes);
    }
    function save(reset = false) {
        const width = table.getBoundingClientRect().width;
        saved = reset ? undefined : measure().map(w => Math.max(1, Math.round(10000 * w / width)));
        if (reset)
            layout();
        if (ready && !closing)
            native?.postMessage(JSON.stringify({ action: 'columns', widths: saved || [] }));
    }
    const canvas = document.createElement('canvas').getContext('2d');
    function fit(i) {
        if (!canvas)
            return;
        let desired = min[i];
        for (const row of Array.from(table.rows)) {
            const cell = row.cells[i];
            const text = cell.querySelector('.reference > :last-child') || cell;
            const style = getComputedStyle(text);
            canvas.font = style.fontWeight + ' ' + style.fontSize + ' ' + style.fontFamily;
            const left = text === cell ? parseFloat(getComputedStyle(cell).paddingLeft) :
                text.getBoundingClientRect().left - cell.getBoundingClientRect().left;
            const size = canvas.measureText(text.textContent || '').width;
            desired = Math.max(desired, size + left + parseFloat(getComputedStyle(cell).paddingRight) + 4);
        }
        adjust(i, Math.ceil(desired) - measure()[i]);
        save();
    }
    headers.forEach((header, i) => {
        const name = header.textContent;
        const tip = 'Drag a divider to resize. Double-click to fit ' + name + '. Option-double-click to reset all widths.';
        header.title = tip;
        header.ondblclick = e => { e.preventDefault(); if (e.altKey)
            save(true);
        else
            fit(i); };
        const grip = document.createElement('span');
        grips.push(grip);
        grip.className = 'divider';
        grip.tabIndex = 0;
        grip.setAttribute('role', 'separator');
        grip.setAttribute('aria-orientation', 'vertical');
        grip.setAttribute('aria-label', 'Resize ' + name);
        grip.setAttribute('aria-valuemin', String(min[i]));
        grip.setAttribute('aria-keyshortcuts', 'ArrowLeft ArrowRight Enter Home');
        grip.title = tip + ' Arrow keys resize, Return fits, Home resets.';
        header.append(grip);
        grip.onkeydown = e => {
            if (e.altKey || e.metaKey || e.ctrlKey)
                return;
            if (e.key === 'Enter')
                fit(i);
            else if (e.key === 'Home')
                save(true);
            else if (e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
                adjust(i, (e.key === 'ArrowLeft' ? -1 : 1) * (e.shiftKey ? 20 : 6));
                save();
            }
            else
                return;
            e.stopPropagation();
            e.preventDefault();
        };
        grip.onpointerdown = e => {
            if (e.button !== 0 || !e.isPrimary || dragging)
                return;
            e.preventDefault();
            grip.setPointerCapture(e.pointerId);
            const start = measure();
            const x = e.clientX;
            dragging = true;
            grip.classList.add('dragging');
            let changed = false;
            grip.onpointermove = move => {
                const delta = move.clientX - x;
                if (!changed && Math.abs(delta) < 2)
                    return;
                changed = true;
                if (i === 3) {
                    // The outer handle changes Location at the expense of Value.
                    if (delta > 0)
                        widen(start.slice(), 3, delta, [2, 1, 0]);
                    else
                        widen(start.slice(), 2, -delta, [3]);
                }
                else if (delta >= 0)
                    widen(start.slice(), i, delta, [1, 2, 3].filter(j => j > i));
                else
                    widen(start.slice(), i + 1, -delta, [2, 1, 0].filter(j => j <= i));
            };
            const end = (commit) => {
                grip.onpointermove = grip.onpointerup = grip.onpointercancel = grip.onlostpointercapture = null;
                grip.classList.remove('dragging');
                dragging = false;
                if (!commit)
                    paint(start);
                else if (changed)
                    save();
            };
            grip.onpointerup = () => end(true);
            grip.onpointercancel = grip.onlostpointercapture = () => end(false);
        };
    });
    restoreWidths = widths => { saved = widths; layout(); };
    if (typeof ResizeObserver !== 'undefined')
        new ResizeObserver(layout).observe(element('scroll'));
}
const more = button('more');
const tools = (open) => more.setAttribute('aria-expanded', String(open));
more.onclick = () => tools(more.getAttribute('aria-expanded') !== 'true');
document.addEventListener('pointerdown', e => {
    if (!(e.target instanceof Element && e.target.closest('.tools')))
        tools(false);
});
element('tools').addEventListener('click', () => tools(false));
for (const id of ['inputs', 'dependents', 'back', 'list', 'highlight', 'tint', 'sidebar', 'prev-page', 'next-page']) {
    button(id).onclick = () => {
        send(id);
        // Some web views leave the toggle focused after a click. Return and
        // the arrows should continue from the highlighted reference.
        if (id === 'tint')
            body.querySelector('tr[aria-current=true]')?.focus({ preventScroll: true });
    };
}
button('pop-out').onclick = () => body.querySelector('tr[aria-current=true]')?.focus({ preventScroll: true });
button('close').onclick = () => send('escape');
if (macToolbar) {
    installColumnDividers();
    const summary = document.querySelector('.summary');
    summary.append(button('list'));
    element('scroll').after(summary);
    const footer = document.querySelector('footer');
    footer.prepend(element('target-formula'));
    button('prev-page').title = 'Previous page';
    button('next-page').title = 'Next page';
    const keep = document.createElement('button');
    keep.id = 'keep';
    keep.onclick = () => send('enter');
    function shortcut(b, key, name, title) {
        const cap = document.createElement('kbd');
        cap.textContent = key;
        b.replaceChildren(cap, ' ' + name);
        b.title = title;
        b.setAttribute('aria-label', title);
    }
    shortcut(keep, '↵', 'Keep', 'Keep the selected cell and close (Return)');
    shortcut(button('close'), 'Esc', 'Return', 'Return to the opening selection and close (Escape)');
    footer.append(keep, button('close'));
}
tree.onchange = () => send('tree');
function key(e) {
    if (e.metaKey || e.altKey || e.isComposing)
        return;
    const name = e.key.toLowerCase();
    if (e.target instanceof Element && e.target.closest('.divider') &&
        ['arrowright', 'arrowleft', 'home', 'enter'].includes(name))
        return;
    if (name === ' ' && e.type === 'keydown' && !e.ctrlKey && !e.shiftKey) {
        const row = e.target instanceof Element && e.target.closest('tr[aria-current=true][aria-expanded]');
        if (row instanceof HTMLTableRowElement) {
            e.preventDefault();
            if (!e.repeat)
                send('toggle', row.sectionRowIndex);
        }
        return;
    }
    let action = '';
    if (name === 'escape' || e.code === 'Escape' || e.keyCode === 27)
        action = 'escape';
    else if (e.type !== 'keydown')
        return;
    else if (e.ctrlKey && name === 'q')
        action = e.shiftKey ? 'trace-users' : 'trace-inputs';
    else if (e.ctrlKey && name === 'backspace')
        action = 'back';
    else if (e.ctrlKey && e.shiftKey && name === 'm')
        action = 'map';
    else if (e.ctrlKey || e.shiftKey)
        return;
    else if (name === 'h')
        action = 'highlight';
    else if (e.key.startsWith('Arrow') || e.key === 'Home')
        action = e.key;
    else if (name === 'enter' && !(e.target instanceof Element && e.target.closest('button,input')))
        action = 'enter';
    if (!action)
        return;
    e.preventDefault();
    e.stopImmediatePropagation();
    if (!e.repeat || action.startsWith('Arrow'))
        send(action, undefined, e.repeat);
}
window.addEventListener('keydown', key, true);
window.addEventListener('keyup', key, true);
function receive(serialized) {
    try {
        const model = JSON.parse(serialized);
        if (model?.kind === 'focus' && !native) {
            window.focus();
            body.querySelector('tr[aria-current=true]')?.focus({ preventScroll: true });
        }
        else if (Array.isArray(model?.rows) && model.rows.length <= 100 && Array.isArray(model.formula)) {
            draw(model);
            if (macToolbar)
                return {
                    dependents: model.mode === 'dependents', tree: !!model.tree, highlight: !!model.highlight,
                    canHighlight: !model.highlightDisabled, back: !model.backDisabled
                };
        }
    }
    catch {
        element('status').textContent = 'Could not display this trace. Switch to Right pane.';
    }
    return undefined;
}
if (native) {
    panelHost.traceReceive = receive;
    ready = true;
    send('ready');
}
else
    Office.onReady(() => {
        Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, event => {
            if (!event.origin || event.origin === location.origin)
                receive(event.message);
        }, result => {
            ready = true;
            if (result.status !== Office.AsyncResultStatus.Succeeded)
                return send('unavailable');
            send('ready');
            for (const delay of [300, 1200, 3500])
                window.setTimeout(() => { if (!latest)
                    send('ready'); }, delay);
        });
    });
export {};
