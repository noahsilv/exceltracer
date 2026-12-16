import { sameSelection } from './excel.js';
export function intersect(view, cell) {
    const left = Math.max(view.left, cell.left);
    const top = Math.max(view.top, cell.top);
    const right = Math.min(view.left + view.width, cell.left + cell.width);
    const bottom = Math.min(view.top + view.height, cell.top + cell.height);
    if (left < right && top < bottom)
        return { left, top, right, bottom };
}
export async function screenAreas(target) {
    return Excel.run(async (ctx) => {
        const win = ctx.workbook.application.activeWindow;
        const view = win.visibleRange;
        const selection = ctx.workbook.getSelectedRanges();
        const { ref, source, atSource } = target;
        const includeSource = !atSource && source && source.sheetId === ref.sheetId && !source.address.includes(',');
        const root = includeSource ? selection.worksheet.getRange(source.address) : undefined;
        selection.worksheet.load('id');
        selection.areas.load('items/address,items/left,items/top,items/width,items/height');
        root?.load('left,top,width,height');
        win.load('split,showRightToLeft');
        view.load('left,top,width,height');
        await ctx.sync();
        if (win.split || win.showRightToLeft || !sameSelection(selection, ref))
            return [];
        const areas = selection.areas.items.slice(0, 24).map(cell => ({ cell, source: atSource }));
        if (root && areas.length < 24)
            areas.unshift({ cell: root, source: true });
        const points = areas.flatMap(({ cell, source }) => {
            const rect = intersect(view, cell);
            if (!rect)
                return [];
            return [{ x: win.pointsToScreenPixelsX(rect.left), y: win.pointsToScreenPixelsY(rect.top),
                    right: win.pointsToScreenPixelsX(rect.right), bottom: win.pointsToScreenPixelsY(rect.bottom), source }];
        });
        if (points.length)
            await ctx.sync();
        const result = [];
        for (const { x, y, right, bottom, source } of points) {
            const width = Math.round(right.value - x.value), height = Math.round(bottom.value - y.value);
            if (width > 0 && height > 0 && width <= 8192 && height <= 8192) {
                result.push([Math.round(x.value), Math.round(y.value), width, height, source ? 1 : 0]);
            }
        }
        return result;
    });
}
export class CellTint {
    constructor(status, floating = () => false) {
        this.status = status;
        this.floating = floating;
        this.claimed = false;
        this.waitingSince = 0;
        this.pending = Promise.resolve();
        this.enabled = !!Office.PlatformType && Office.context.platform === Office.PlatformType.Mac &&
            Office.context.requirements.isSetSupported('ExcelApiDesktop', '1.1');
        this.token = Array.from(crypto.getRandomValues(new Uint8Array(16)), v => v.toString(16).padStart(2, '0')).join('');
        window.addEventListener('blur', () => { if (!this.floating())
            this.clear(); });
        window.addEventListener('pagehide', () => this.clear());
        document.addEventListener('visibilitychange', () => { if (document.hidden && !this.floating())
            this.clear(); });
    }
    show(ref, source) {
        if (!this.enabled) {
            this.status('selection');
            return;
        }
        window.clearTimeout(this.timer);
        const atSource = ref.sheetId === source?.sheetId && ref.address === source.address;
        if (this.target?.ref !== ref || this.target.source !== source) {
            this.waitingSince = 0;
            this.status('starting');
        }
        this.target = { ref, source, atSource };
        this.refresh(this.target, true);
    }
    clear() {
        window.clearTimeout(this.timer);
        this.waitingSince = 0;
        this.target = undefined;
        this.status('off');
        if (this.claimed)
            this.enqueue(async () => { await this.send([], false); });
    }
    enqueue(fn) {
        this.pending = this.pending.then(fn).catch(() => { if (this.target)
            this.status('selection'); });
    }
    async send(areas, claim) {
        this.claimed = !!areas.length;
        const controller = new AbortController();
        const timer = window.setTimeout(() => controller.abort(), 900);
        try {
            const response = await fetch('/highlight', { method: 'POST', credentials: 'omit', redirect: 'error',
                headers: { 'Content-Type': 'application/json' }, signal: controller.signal, keepalive: true,
                body: JSON.stringify({ token: this.token, claim, areas }) });
            if ([404, 501].includes(response.status))
                this.enabled = false;
            if (!response.ok)
                this.claimed = false;
            return response.status;
        }
        finally {
            window.clearTimeout(timer);
        }
    }
    refresh(target, claim) {
        this.enqueue(async () => {
            if (this.target !== target || (document.hidden && !this.floating()))
                return;
            const areas = await screenAreas(target);
            if (this.target !== target)
                return;
            if (!areas.length) {
                this.clear();
                this.status('selection');
                return;
            }
            const response = await this.send(areas, claim);
            if (this.target !== target)
                return;
            // The native helper deliberately hides when another app is in front.
            if (response === 202) {
                if (!this.waitingSince)
                    this.waitingSince = Date.now();
                this.status(Date.now() - this.waitingSince < 1800 ? 'starting' : 'paused');
            }
            else {
                this.waitingSince = 0;
                this.status(response === 200 ? 'colored' : 'selection');
            }
            // Keep coordinates current through scroll, zoom and resize. If the
            // task pane dies, the helper expires the last frame on its own.
            if (this.claimed) {
                const paused = response === 202 && Date.now() - this.waitingSince >= 1800;
                this.timer = window.setTimeout(() => this.refresh(target, false), paused ? 750 : 300);
            }
        });
    }
}
