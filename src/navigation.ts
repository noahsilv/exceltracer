import type { CellRef, Mode, Trace } from './excel.js';

export class Navigator<View=undefined> {
  current?: Trace;
  mode: Mode = 'inputs';
  private trail: Array<{ cell: CellRef; mode: Mode; via: CellRef; view?: View }> = [];
  constructor(
    private inspect: (mode: Mode, target?: CellRef, selectTarget?: boolean) => Promise<Trace>,
    private viewSize: (view: View) => number = () => 1
  ) {}
  get canGoBack() { return this.trail.length > 0; }
  get previousView() { return this.trail[this.trail.length-1]?.view; }

  // Excel's shared runtime outlives its task pane. Keep only the explicit
  // Return shortcut address in the pane after close, never the old trees.
  reset() {
    this.trail=[];
    this.current=undefined;
  }

  async refresh(mode: Mode, startNew=false) {
    const next = await this.inspect(mode);
    if (startNew || this.current?.sheetId !== next.sheetId || this.current?.address !== next.address) this.trail = [];
    this.current = next;
    this.mode = mode;
  }

  async jump(target: CellRef, mode: Mode = this.mode, view?:View) {
    const next = await this.inspect(mode, target);
    if (this.current) {
      const { sheetId, address } = this.current;
      this.trail.push({ cell: { sheetId, address }, mode: this.mode, via: {sheetId:target.sheetId, address:target.address}, view });
      if (this.trail.length > 100) this.trail.shift();
      // Keep 100 cheap addresses. Older or particularly large outlines
      // can be rebuilt from a fresh inspection when the user goes Back.
      let remaining=12_000;
      for (let i=this.trail.length-1;i>=0;i--) {
        const entry=this.trail[i];
        if (entry.view===undefined) continue;
        const size=this.viewSize(entry.view);
        if (size>remaining) entry.view=undefined;
        else remaining-=size;
      }
    }
    this.current = next;
    this.mode = mode;
  }

  async back(selectRoot = true) {
    const prior = this.trail[this.trail.length - 1];
    if (!prior) return;
    const next = await this.inspect(prior.mode, prior.cell, selectRoot);
    this.trail.pop();
    this.current = next;
    this.mode = prior.mode;
    return prior.via;
  }
}
