// The packaged panel accepts a bounded view of the trace and returns keyboard
// and row actions. It never receives a workbook handle, address bar or cookies.
const columnKey = 'formulaTrace.columnWidths';
function validWidths(values) {
    return Array.isArray(values) && values.length === 4 &&
        values.every(value => Number.isInteger(value) && value >= 1 && value <= 10000);
}
function readWidths() {
    try {
        const values = JSON.parse(localStorage.getItem(columnKey) || 'null');
        if (validWidths(values))
            return values;
    }
    catch { /* The defaults also work without storage. */ }
    return undefined;
}
export class MacPanel {
    static get supported() {
        return location.protocol === 'https:' && location.hostname === 'localhost' &&
            !!Office.PlatformType && Office.context.platform === Office.PlatformType.Mac;
    }
    constructor(action, lost) {
        this.action = action;
        this.lost = lost;
        this.widths = readWidths();
        this.token = Array.from(crypto.getRandomValues(new Uint8Array(16)), x => x.toString(16).padStart(2, '0')).join('');
        this.alive = true;
        this.sending = false;
        this.pending = new Set();
    }
    async request(op, model, probe) {
        const controller = new AbortController();
        const closing = op === 'close';
        if (!closing)
            this.pending.add(controller);
        const timer = window.setTimeout(() => controller.abort(), op === 'events' ? 8500 : 6500);
        try {
            const response = await fetch('/panel', {
                method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Formula-Trace': 'panel-1' },
                credentials: 'omit', redirect: 'error', cache: 'no-store', keepalive: closing,
                body: JSON.stringify({ token: this.token, op, model, probe }), signal: controller.signal
            });
            if (!response.ok)
                throw Error('Local window unavailable');
            return response.status === 204 ? [] : await response.json();
        }
        finally {
            window.clearTimeout(timer);
            this.pending.delete(controller);
        }
    }
    async open() {
        try {
            await this.request('open');
        }
        catch {
            this.close();
            return false;
        }
        if (!this.alive)
            return false;
        void this.listen();
        return true;
    }
    fail() {
        if (this.alive) {
            this.close();
            this.lost();
        }
    }
    async listen() {
        try {
            while (this.alive) {
                const actions = await this.request('events');
                if (!Array.isArray(actions) || actions.length > 16)
                    throw Error('Invalid response');
                for (const item of actions) {
                    if (!this.alive)
                        return;
                    if (item?.action === 'columns') {
                        // These are relative widths only. The WebView and the host do
                        // not persist any cell, address or formula to remember layout.
                        if (!Array.isArray(item.widths) || (item.widths.length && !validWidths(item.widths)))
                            continue;
                        this.widths = item.widths.length ? item.widths : undefined;
                        try {
                            if (this.widths)
                                localStorage.setItem(columnKey, JSON.stringify(this.widths));
                            else
                                localStorage.removeItem(columnKey);
                        }
                        catch { /* Keep the widths in the current window. */ }
                    }
                    else if (item && typeof item.action === 'string')
                        this.action(item);
                }
            }
        }
        catch {
            this.fail();
        }
    }
    gridReply(probe, ready) {
        if (!this.alive)
            return;
        // A missed response must expire the temporary shortcut. No refocus and
        // no fallback navigation if the user is switching workbooks or editing.
        void this.request(ready ? 'grid-ready' : 'grid-busy', undefined, probe).catch(() => { });
    }
    send(model) {
        if (!this.alive)
            return false;
        this.next = { ...model, widths: this.widths };
        if (!this.sending)
            void this.drain();
        return true;
    }
    async drain() {
        this.sending = true;
        try {
            // A burst of keys can replace an unsent snapshot. Never accumulate a
            // backlog of old cells while a slow local WebView is loading.
            while (this.alive && this.next) {
                const current = this.next;
                this.next = undefined;
                await this.request('state', current);
            }
        }
        catch {
            this.fail();
        }
        finally {
            this.sending = false;
        }
    }
    close() {
        if (!this.alive)
            return;
        this.alive = false;
        this.next = undefined;
        for (const controller of this.pending)
            controller.abort();
        void this.request('close').catch(() => { });
    }
}
