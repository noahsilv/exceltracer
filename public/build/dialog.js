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
const cellOrder = macToolbar ? [0, 1, 3, 2] : [0, 1, 2, 3];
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
        label.append(twist, document.createElement('span'));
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
        if (row.expanded !== null)
            tr.setAttribute('aria-expanded', row.expanded);
        else
            tr.removeAttribute('aria-expanded');
        tr.tabIndex = row.active ? 0 : -1;
        if (row.active)
            active = i;
        const first = tr.cells[0];
        first.style.setProperty('--indent', (6 + Math.min(10, row.level - 1) * 13) + 'px');
        const label = macToolbar ? first.firstElementChild : first;
        label.firstChild.textContent = row.arrow;
        label.lastChild.textContent = row.cells[0];
        for (let j = 0; j < 4; j++) {
            const field = row.cells[cellOrder[j]];
            const cell = tr.cells[j];
            if (j > 0 && cell.textContent !== field) {
                if (macToolbar && j === 2)
                    writeLocation(cell, field);
                else
                    cell.textContent = field;
            }
            cell.title = field;
        }
    });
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
    const headers = document.querySelector('thead tr');
    headers.cells[0].textContent = 'Reference';
    headers.append(headers.cells[2]);
    document.querySelector('.summary').append(button('list'));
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
