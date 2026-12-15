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
function send(action, index, repeat = false) {
    if (!ready || closing)
        return;
    const item = { action, index, repeat };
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
function draw(model) {
    const moved = model.revision !== latest?.revision;
    latest = model;
    const rows = model.rows;
    while (body.rows.length > rows.length)
        body.deleteRow(-1);
    let active = -1;
    rows.forEach((row, i) => {
        const tr = rowAt(i);
        tr.classList.toggle('source', row.source);
        tr.classList.toggle('group', row.group);
        tr.classList.toggle('highlighted', row.marked);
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
        first.style.paddingLeft = (6 + Math.min(10, row.level - 1) * 13) + 'px';
        first.firstChild.textContent = row.arrow;
        first.lastChild.textContent = row.cells[0];
        for (let j = 0; j < 4; j++) {
            const field = row.cells[cellOrder[j]];
            if (j > 0)
                tr.cells[j].textContent = field;
            tr.cells[j].title = field;
        }
    });
    element('scroll').dataset.direction = model.mode;
    element('scroll').dataset.tree = String(model.tree);
    const step = element('step');
    step.textContent = macToolbar && !model.highlight && !model.step.startsWith('Grid selection')
        ? model.source || model.step.replace(/^Exploring /, '') : model.step;
    step.title = model.step;
    element('target-formula').textContent = model.target;
    element('status').textContent = model.status;
    if (macToolbar) {
        element('target-formula').title = model.target;
        element('status').title = model.status;
        if (model.target || innerWidth < 540) {
            const count = model.status.match(/^\d+ direct (?:precedent|dependent)(?: area)?s?(?= · )/);
            if (count)
                element('status').textContent = count[0];
        }
    }
    element('tint').textContent = model.tint;
    element('tint').dataset.mode = model.tint === 'Cell color on' ? 'colored' : '';
    const formula = element('formula');
    formula.replaceChildren(...model.formula.map(([text, marked]) => {
        if (!marked)
            return document.createTextNode(text);
        const mark = document.createElement('mark');
        mark.textContent = text;
        return mark;
    }));
    formula.querySelector('mark')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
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
    if (active >= 0 && (moved || previousActive !== active || document.activeElement === document.body)) {
        const selected = body.rows[active];
        if (!native || document.hasFocus())
            selected.focus({ preventScroll: true });
        const scroller = element('scroll');
        const bar = scroller.querySelector('thead').getBoundingClientRect();
        const rect = selected.getBoundingClientRect();
        const bottom = scroller.getBoundingClientRect().bottom - 2;
        const next = body.rows[active + 1];
        const end = next && rows[active].expanded === 'true' ?
            Math.min(next.getBoundingClientRect().bottom, rect.bottom + rect.height) : rect.bottom;
        if (rect.top < bar.bottom)
            scroller.scrollTop -= Math.ceil(bar.bottom - rect.top);
        else if (end > bottom)
            scroller.scrollTop += Math.ceil(end - bottom);
    }
    previousActive = active;
}
const more = button('more');
const tools = (open) => more.setAttribute('aria-expanded', String(open));
more.onclick = () => tools(more.getAttribute('aria-expanded') !== 'true');
document.addEventListener('pointerdown', e => {
    if (!(e.target instanceof Element && e.target.closest('.tools')))
        tools(false);
});
element('tools').addEventListener('click', () => tools(false));
for (const id of ['inputs', 'dependents', 'back', 'list', 'highlight', 'sidebar', 'prev-page', 'next-page']) {
    button(id).onclick = () => send(id);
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
