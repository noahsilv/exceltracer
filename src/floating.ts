import { MacPanel } from './mac-panel.js';
// Excel's shared runtime keeps the trace and all workbook access. The second
// webview receives a bounded, text-only snapshot over a local Mac pipe or the Office dialog API.
export interface WindowRow {
  cells:string[]; level:number; expanded:string|null; active:boolean;
  source:boolean; group:boolean; marked:boolean; arrow:string; operator?:string;
}
export interface WindowModel {
  step:string; source?:string; formula:[string,boolean][]; target:string; status:string; tint:string;
  rows:WindowRow[]; mode:string; tree:boolean; list:string; highlight:boolean; widths?:number[];
  backDisabled:boolean; highlightDisabled:boolean; page:number; previous:boolean; next:boolean;
  revision:number;
}
export interface WindowAction {action:string; widths?:number[]; probe?:number; index?:number; last?:number; revision?:number; repeat?:boolean}
const savedKey='formulaTrace.explorerView';
const origin=location.origin;
export function windowSize(width:number,height:number) {
  return {
    width:Math.min(92,Math.max(1,Math.round(100*580/(width || 1440)))),
    height:Math.min(70,Math.max(1,Math.round(100*195/(height || 900)))),
    displayInIframe:false
  };
}
export class TraceWindow {
  private dialog?:Office.Dialog;
  private panel?:MacPanel;
  private attempt=0;
  private started=false;
  private connected=false;
  private cancel?:()=>void;
  private preference?:boolean;
  constructor(private action:(item:WindowAction)=>void, private closed:()=>void) {}

  get active() { return this.started; }
  get ready() { return this.connected; }
  get native() { return !!this.panel; }
  gridReply(probe:number,ready:boolean) { this.panel?.gridReply(probe,ready); }
  focusDialog() {
    if (this.panel) return;
    try { this.dialog?.messageChild('{"kind":"focus"}'); } catch { /* Window closed. */ }
  }
  get available() { return MacPanel.supported || this.canDialog; }
  private get canDialog() {
    return typeof Office.context.ui?.displayDialogAsync === 'function' &&
      Office.context.requirements.isSetSupported('DialogApi','1.2');
  }
  get preferred() {
    if (this.preference!==undefined) return this.preference;
    // The desktop Mac helper provides a native window. Keep a deliberate
    // Right pane choice, and don't pop up a browser dialog on other hosts.
    try {
      const saved=localStorage.getItem(savedKey);
      if (saved==='window' || saved==='sidebar') return saved==='window';
    } catch { /* A private WebView may deny storage. */ }
    return MacPanel.supported;
  }
  remember(value:boolean) {
    // Other open workbooks can change the preference. Read it afresh on
    // each new trace and fall back to this runtime when storage is blocked.
    try {
      localStorage.setItem(savedKey,value?'window':'sidebar');
      this.preference=undefined;
    } catch { this.preference=value; }
  }

  async open():Promise<boolean> {
    if (this.started) return this.connected;
    if (!this.available) return false;
    this.started=true;
    const id=++this.attempt;
    if (MacPanel.supported) {
      const panel=this.panel=new MacPanel(item=>{
        if (id===this.attempt && this.connected) this.action(item);
      },()=>{
        if (id!==this.attempt) return;
        if (this.connected) this.action({action:'sidebar'});
      });
      const opened=await panel.open();
      if (id!==this.attempt) return false;
      if (opened) { this.connected=true;return true; }
      this.panel=undefined;
    }
    if (!this.canDialog) { this.close();return false; }
    return new Promise(resolve=>{
      let settled=false;
      const finish=(success:boolean)=>{
        if (settled) return;
        settled=true;
        clearTimeout(timer);
        this.cancel=undefined;
        if (!success) this.close();
        else this.connected=true;
        resolve(success);
      };
      const timer=window.setTimeout(()=>finish(false),12000);
      this.cancel=()=>finish(false);
      try {
        Office.context.ui.displayDialogAsync(new URL('window.html',location.href).href,
          windowSize(screen.availWidth,screen.availHeight),result=>{
            if (id!==this.attempt) { try { result.value?.close(); } catch {} return; }
            if (result.status!==Office.AsyncResultStatus.Succeeded || !result.value) return finish(false);
            const dialog=this.dialog=result.value;
            try {
              dialog.addEventHandler(Office.EventType.DialogEventReceived,()=>{
                if (id!==this.attempt) return;
                this.dialog=undefined;
                if (!this.connected) return finish(false);
                this.close();
                this.closed();
              });
              dialog.addEventHandler(Office.EventType.DialogMessageReceived,event=>{
                if (id!==this.attempt || !('message' in event) ||
                    (event.origin && event.origin!==origin) || event.message.length>300) return;
                let parsed:WindowAction;
                try { parsed=JSON.parse(event.message); } catch { return; }
                if (!parsed || typeof parsed.action!=='string') return;
                if (parsed.action==='ready') return finish(true);
                if (parsed.action==='unavailable') return finish(false);
                if (this.connected) this.action(parsed);
              });
            } catch { finish(false); }
          });
      } catch { finish(false); }
    });
  }

  send(model:WindowModel) {
    if (!this.connected) return false;
    if (this.panel) return this.panel.send(model);
    if (!this.dialog) return false;
    const payload=JSON.stringify(model);
    try {
      if (Office.context.requirements.isSetSupported('DialogOrigin','1.1')) {
        this.dialog.messageChild(payload,{targetOrigin:origin});
      } else this.dialog.messageChild(payload);
      return true;
    } catch { return false; }
  }
  close() {
    this.attempt++;
    this.started=false;
    this.connected=false;
    this.panel?.close();
    this.panel=undefined;
    const dialog=this.dialog;
    this.dialog=undefined;
    this.cancel?.();
    try { dialog?.close(); } catch { /* Already closed by Excel. */ }
  }
}
