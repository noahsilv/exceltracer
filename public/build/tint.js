import { sameSelection, stillSelected } from './excel.js';
import { validArea } from './rows.js';
import { checkGrid, measureGrid } from './grid-check.js';
// AutoSave never gets a formatting rule. On Mac, send only the row and
// column bounds of the current selection to the local, read-only renderer.
export const previewColors = { source: '#F9BED2', inputs: '#ACD9FF', dependents: '#AEECC4' };
// White text from a dark cell can disappear under a light preview, especially
// with the selection shade. The ink belongs to the same temporary rule.
export const previewInk = '#102033';
export const lifetime = 90000;
export const localMac = () => typeof Office !== 'undefined' && !!Office.PlatformType &&
    Office.context.platform === Office.PlatformType.Mac && typeof location !== 'undefined' &&
    location.protocol === 'https:' && location.hostname === 'localhost';
async function localRequest(frame, claim, release = false) {
    const abort = new AbortController();
    const timer = setTimeout(() => abort.abort(), 1300);
    try {
        const reply = await fetch('/cell-preview', { method: 'POST', credentials: 'omit', redirect: 'error',
            signal: abort.signal, keepalive: release, headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ grid: true, token: frame.token, claim, areas: release ? [] : frame.areas,
                layout: release || claim ? undefined : frame.layout }) });
        if (reply.status === 201)
            return 200; // Refresh the measured layout before the next draw.
        frame.scope = undefined;
        frame.layout = undefined;
        if (!release && reply.status === 425) {
            const header = reply.headers?.get('X-Trace-Viewport');
            if (header && /^-?\d{1,6},-?\d{1,6},\d{2,5},\d{2,5}$/.test(header))
                frame.scope = header.split(',').map(Number);
        }
        return reply.status;
    }
    catch {
        return 0;
    }
    finally {
        clearTimeout(timer);
    }
}
function ruleFormula(marker, until) {
    // A saved rule must stop coloring after the lease on the next evaluation,
    // even when the task pane was killed. A normal close deletes the rule.
    const date = [until.getFullYear(), until.getMonth() + 1, until.getDate()].join(',');
    const time = [until.getHours(), until.getMinutes(), until.getSeconds()].join(',');
    return '=AND(N("' + marker + '")=0,NOW()<DATE(' + date + ')+TIME(' + time + '))';
}
// Excel defines ConditionalFormat.id as a collection priority. It can be
// reused, and deleting a rule can renumber the rest. Only the unique marker
// identifies a preview. Never delete two cached objects across a renumber.
async function readPreview(ctx, sheet, batch, wholeSheet = false) {
    const addresses = new Set(wholeSheet ? [undefined] : batch.rules.flatMap(item => item.address.split(',')));
    const collections = [...addresses].map(address => {
        const formats = (address === undefined ? sheet.getRange() : sheet.getRange(address)).conditionalFormats;
        formats.load('items/type');
        return formats;
    });
    await ctx.sync();
    const candidates = collections.flatMap(formats => formats.items.filter(rule => rule.type === 'Custom'));
    for (const rule of candidates)
        rule.custom.rule.load('formula');
    if (candidates.length)
        await ctx.sync();
    return candidates.filter(rule => batch.rules.some(item => rule.custom.rule.formula.includes('"' + item.marker + '"')));
}
export class ExcelColors {
    get active() { return !!this.batch || !!this.local; }
    get onMac() { return !!this.local; }
    get pendingMac() { return !!this.claiming; }
    get pausedMac() { return !!this.interrupted && this.interrupted.until > Date.now(); }
    constructor(expire, retry) {
        this.expire = expire;
        this.retry = retry;
        this.enabled = false;
        this.localOnly = false;
        this.localUntil = 0;
    }
    // Retry only for the same owner and selection. The helper checks
    // the same Excel window and viewport again immediately before drawing.
    async measure(frame, ref) {
        const scope = frame.scope;
        frame.layout = undefined;
        if (!scope)
            return false;
        const current = () => this.enabled && (this.claiming === frame || this.local === frame);
        try {
            frame.layout = await Excel.run(async (ctx) => {
                const selected = ctx.workbook.getSelectedRanges();
                selected.worksheet.load('id');
                selected.areas.load('items/address');
                const layout = await measureGrid(ctx, scope, () => current() && sameSelection(selected, ref));
                if (!layout || !current())
                    return;
                const after = ctx.workbook.getSelectedRanges();
                after.worksheet.load('id');
                after.areas.load('items/address');
                await ctx.sync();
                return current() && sameSelection(after, ref) ? layout : undefined;
            });
            return current() && !!frame.layout;
        }
        catch {
            return false;
        }
    }
    async recoverGrid(frame, ref) {
        const current = () => this.enabled && (this.claiming === frame || this.local === frame);
        if (!current() || !Office.context.requirements?.isSetSupported('ExcelApiDesktop', '1.1'))
            return 425;
        if (frame.scope) {
            if (await this.measure(frame, ref) && current())
                return localRequest(frame, false);
            // A newly opened frozen sheet can report its viewport with no
            // headers. Request a single layout pass, keeping the same selection.
            // Never try to place a rectangle by estimating the frozen offsets.
            if (frame.checked || !current())
                return 425;
            frame.checked = true;
            if (!await stillSelected(ref).catch(() => false) || !current())
                return 425;
            // The same read as Check grid can make Excel publish the headers
            // of a frozen pane. Discard its diagnostic text. Only the Mac
            // helper can confirm the headers and authorize drawing here.
            await checkGrid();
            if (!current())
                return 425;
        }
        try {
            const ready = await Excel.run(async (ctx) => {
                const selected = ctx.workbook.getSelectedRanges();
                selected.worksheet.load('id');
                selected.areas.load('items/address');
                const win = ctx.workbook.application.activeWindow;
                win.load('showHeadings');
                await ctx.sync();
                if (!current() || !sameSelection(selected, ref) || win.showHeadings !== true)
                    return false;
                win.smallScroll(0, 0, 0, 0);
                const after = ctx.workbook.getSelectedRanges();
                after.areas.load('items/address');
                after.worksheet.load('id');
                await ctx.sync();
                return sameSelection(after, ref);
            });
            if (ready && current())
                return localRequest(frame, false);
        }
        catch { /* Busy, switched or unsupported viewport. Keep the native selection. */ }
        return 425;
    }
    // Excel sometimes restores the document without sending a focus event
    // to the pane. Keep the same native window and token. A newer trace in
    // any workbook supersedes that token and must always win.
    pauseLocal(frame, ref) {
        this.local = undefined;
        clearTimeout(frame.renew);
        clearTimeout(this.timer);
        const until = this.localUntil;
        const paused = this.interrupted = { ref, until, frame };
        const attempt = frame.attempt ?? 0;
        const delay = [550, 1500, 4000, 9000, 16000, 24000, 28000][attempt];
        frame.attempt = attempt + 1;
        if (this.retry && delay && Date.now() + delay < until)
            frame.renew = setTimeout(() => {
                if (paused === this.interrupted && this.enabled && this.pausedMac)
                    this.retry?.();
            }, delay);
        this.timer = setTimeout(() => {
            if (paused === this.interrupted)
                void this.clear();
        }, Math.max(0, until - Date.now()));
    }
    // The normal heartbeat uses the helper only. A missing grid permits
    // a verified layout request. Renewals never claim a different window.
    async drawLocal(frame, ref, deadline, claim = true) {
        this.claiming = frame;
        this.localUntil = deadline ?? Date.now() + lifetime;
        let status = await localRequest(frame, claim);
        if (status === 425)
            status = await this.recoverGrid(frame, ref);
        if (this.claiming !== frame)
            return '';
        this.claiming = undefined;
        const until = this.localUntil;
        if (Date.now() >= until) {
            await localRequest(frame, false, true);
            return '';
        }
        if (status !== 200) {
            if (status === 203 || (status === 425 && frame.scope))
                this.pauseLocal(frame, ref);
            else {
                if (status === 202 || status === 425)
                    this.interrupted = { ref, until };
                if (status === 202 || status === 0 || status === 425 || status === 422)
                    void localRequest(frame, false, true);
            }
            if (status === 203)
                return 'Return to Excel for local colors · Using Excel selection';
            if (status === 428)
                return 'Enable local colors in Formula Trace settings · Using Excel selection';
            if (status === 425)
                return frame.scope ? 'Grid unavailable · Try Trace colors → Check grid in the right pane' :
                    'Excel grid unavailable · Using Excel selection';
            if (status === 422)
                return 'Headers unavailable · Using Excel selection';
            return 'Local colors unavailable · Using Excel selection';
        }
        frame.attempt = 0;
        this.local = frame;
        const renew = async () => {
            if (this.local !== frame)
                return;
            // The task pane can resize or the user can move Excel to another
            // screen. Ask for a new viewport if the previous one no longer fits.
            // Never use its old dimensions after an unsuccessful measurement.
            let measured = !frame.scope || await this.measure(frame, ref);
            if (!measured && this.local === frame)
                measured = await stillSelected(ref).catch(() => false);
            if (this.local !== frame)
                return;
            let status = measured ? await localRequest(frame, false) : 409;
            if (this.local === frame && status === 425)
                status = await this.recoverGrid(frame, ref);
            if (this.local !== frame)
                return;
            if (status === 200)
                frame.renew = setTimeout(renew, frame.scope ? 650 : 900);
            else
                this.expire(async () => {
                    if (this.local !== frame)
                        return;
                    if (status === 203 || (status === 425 && frame.scope))
                        this.pauseLocal(frame, ref);
                    else if (status === 202)
                        await this.suspend(ref);
                    else
                        await this.clear();
                });
        };
        frame.renew = setTimeout(renew, 900);
        this.timer = setTimeout(() => this.expire(async () => {
            if (this.local !== frame)
                return;
            await this.clear();
        }), Math.max(0, until - Date.now()));
        return '';
    }
    // Preserve only the interrupted Mac overlay. Returning to Excel must
    // never start a new 90 s lease or add rules in the background.
    async suspend(ref) {
        const until = this.localUntil;
        if (!this.onMac && !this.pendingMac)
            return;
        const stop = this.clear();
        if (this.enabled && until > Date.now())
            this.interrupted = { ref, until };
        await stop;
    }
    async resume(ref, source, mode) {
        const saved = this.interrupted;
        if (!saved || saved.ref !== ref || this.active || this.pendingMac || !this.enabled ||
            saved.until <= Date.now())
            return;
        if (!saved.frame)
            return this.show(ref, source, mode, saved.until);
        clearTimeout(saved.frame.renew);
        const same = await stillSelected(ref).catch(() => false);
        if (this.interrupted !== saved)
            return;
        if (!same || !this.enabled || Date.now() >= saved.until) {
            await this.clear();
            return same ? '' : 'Selection changed · Colors paused';
        }
        clearTimeout(this.timer);
        this.interrupted = undefined;
        saved.frame.layout = undefined;
        return this.drawLocal(saved.frame, ref, saved.until, false);
    }
    async clear() {
        const frame = this.local || this.claiming || this.interrupted?.frame;
        this.interrupted = undefined;
        clearTimeout(this.timer);
        if (frame) {
            this.local = undefined;
            this.claiming = undefined;
            clearTimeout(frame.renew);
            await localRequest(frame, false, true);
        }
        const batch = this.batch;
        if (!batch)
            return;
        try {
            await Excel.run(async (ctx) => {
                const sheet = ctx.workbook.worksheets.getItemOrNullObject(batch.sheetId);
                await ctx.sync();
                if (sheet.isNullObject)
                    return;
                // Rescan after each deletion, including the last. A failed or
                // partial delete must remain retryable, never look like success.
                const limit = batch.rules.reduce((n, r) => n + r.address.split(',').length, 0) + 2;
                const missing = new Set(batch.rules.map(item => item.marker));
                let wholeSheet = false;
                for (let attempt = 0; attempt <= limit; attempt++) {
                    const [owned] = await readPreview(ctx, sheet, batch, wholeSheet);
                    if (!owned) {
                        // Inserting a row can move a rule outside its original address.
                        // Only request the sheet's conditional-format collection if a
                        // marker was missing. Never load cell values on this path.
                        if (!wholeSheet && missing.size) {
                            wholeSheet = true;
                            continue;
                        }
                        return;
                    }
                    for (const marker of missing) {
                        if (owned.custom.rule.formula.includes('"' + marker + '"'))
                            missing.delete(marker);
                    }
                    if (attempt === limit)
                        throw Error('Excel did not remove a preview rule');
                    owned.delete();
                    await ctx.sync();
                }
            });
            if (this.batch === batch)
                this.batch = undefined;
        }
        catch {
            throw Error('Finish editing and press Esc again to remove the preview colors before saving.');
        }
    }
    async show(ref, source, mode, localUntil) {
        await this.clear();
        if (!this.enabled)
            return '';
        const grid = ref.previewAddress || ref.address;
        const same = source?.sheetId === ref.sheetId;
        const root = same && ref.address === source.address;
        const targets = [{ address: grid, color: root ? previewColors.source : previewColors[mode] }];
        if (same && !root)
            targets.unshift({ address: source.address, color: previewColors.source });
        const areas = targets.flatMap(t => t.address.split(','));
        if (areas.length > 24 || !areas.every(validArea))
            return 'Large selection · Using Excel selection';
        const token = Array.from(crypto.getRandomValues(new Uint8Array(16)), n => n.toString(16).padStart(2, '0')).join('');
        const batch = { sheetId: ref.sheetId, rules: [] };
        let local;
        try {
            const notice = await Excel.run(async (ctx) => {
                const book = ctx.workbook;
                const sheet = book.worksheets.getItem(ref.sheetId);
                const selected = book.getSelectedRanges();
                selected.worksheet.load('id');
                selected.areas.load('items/address');
                book.load('autoSave,readOnly');
                book.protection.load('protected');
                sheet.protection.load('protected');
                const cells = areas.map(address => sheet.getRange(address));
                cells.forEach(cell => cell.load('rowIndex,columnIndex,rowCount,columnCount'));
                await ctx.sync();
                if (!sameSelection(selected, ref))
                    return 'Selection changed · Colors paused';
                if (book.autoSave === true || this.localOnly || localUntil !== undefined) {
                    if (!localMac())
                        return 'AutoSave or local colors · Using Excel selection';
                    const kinds = targets.flatMap(t => t.address.split(',').map(() => t.color === previewColors.source ? 1 :
                        mode === 'dependents' ? 2 : 0));
                    local = { token, areas: cells.map((cell, i) => [cell.rowIndex + 1, cell.columnIndex + 1,
                            cell.rowIndex + cell.rowCount, cell.columnIndex + cell.columnCount, kinds[i]]) };
                    return '';
                }
                if (book.autoSave !== false || book.readOnly !== false || book.protection.protected !== false ||
                    sheet.protection.protected !== false)
                    return 'AutoSave or protection · Using Excel selection';
                // Excel or the multi-selection union can spell 6:6 as A6:XFD6.
                // A whole row fits below the cell budget but must stay local.
                if (areas.some(a => /^\$?(?:[A-Z]+|\d+):/i.test(a)) ||
                    cells.some(r => r.columnCount === 16384 || r.rowCount === 1048576) ||
                    cells.reduce((n, r) => n + r.rowCount * r.columnCount, 0) > 50000)
                    return 'Large block · Using Excel selection';
                this.batch = batch;
                const until = new Date(Date.now() + lifetime);
                targets.forEach(({ address, color }, index) => {
                    const marker = 'FormulaTracePreview_' + token + '_' + index;
                    batch.rules.push({ address, marker });
                    const range = address.includes(',') ? sheet.getRanges(address) : sheet.getRange(address);
                    const rule = range.conditionalFormats.add('Custom');
                    rule.custom.rule.formula = ruleFormula(marker, until);
                    rule.stopIfTrue = false;
                    rule.custom.format.fill.color = color;
                    rule.custom.format.font.color = previewInk;
                    // Excel for Mac can append even when add() requests top priority.
                    // Change the new rule last and discard its now-stale object.
                    rule.priority = 0;
                });
                await ctx.sync();
                const applied = await readPreview(ctx, sheet, batch);
                if (!batch.rules.every(item => applied.some(rule => rule.custom.rule.formula.includes('"' + item.marker + '"'))))
                    throw Error('Could not verify the temporary colors');
                return '';
            });
            if (local)
                return await this.drawLocal(local, ref, localUntil);
            if (this.batch === batch) {
                this.timer = setTimeout(() => this.expire(async () => {
                    if (this.batch !== batch)
                        return;
                    await this.clear();
                }), lifetime);
            }
            return notice;
        }
        catch {
            await this.clear();
            return 'Excel could not add colors · Using Excel selection';
        }
    }
}
