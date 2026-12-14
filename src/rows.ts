import { expression, type Part } from './expression.js';
import type { Trace, CellRef, Mode } from './excel.js';

export interface TreeRow {
  title:string; info?:string; value?:string; ref?:CellRef; location?:string;
  children?:TreeRow[]; part?:Part; group?:ReferenceGroup;
}
interface Box {left:number;top:number;right:number;bottom:number}
type ReferenceGroup =
  | {kind:'sheet';sheet:string;members:TreeRow[]}
  | {kind:'range';sheet:string;box:Box;members?:TreeRow[]};

// A short list is faster to scan as-is. Keep whole columns and very large
// rectangles navigable without materializing millions of Excel cells.
const groupAfter=10;
const cellsPerBlock=1000;
const bulkLimit=5000;
const plain = (s: string) => s.replace(/\$/g,'').toUpperCase();
function coords(a: string) {
  const m = /^([A-Z]+)(\d+)$/.exec(plain(a));
  if (!m) return;
  return [Array.from(m[1]).reduce((n,c)=>n*26+c.charCodeAt(0)-64,0), Number(m[2])];
}
function contains(rect: string, cell: string) {
  const [a,b=a] = rect.split(':');
  const p=coords(a), q=coords(b), t=coords(cell);
  return !!(p && q && t && p.every((v,i)=>t[i]>=v && t[i]<=q[i]));
}

function cellName(col:number,row:number) {
  let letters='';
  while (col>0) {
    col--;
    letters=String.fromCharCode(65+col%26)+letters;
    col=Math.floor(col/26);
  }
  return letters+row;
}
function bounds(address:string):Box|undefined {
  const [a,b]=plain(address).split(':');
  if (!a || !b) return;
  const columns=/^[A-Z]+$/.test(a) && /^[A-Z]+$/.test(b);
  const rows=/^\d+$/.test(a) && /^\d+$/.test(b);
  const start=coords(columns?a+'1':rows?'A'+a:a);
  const end=coords(columns?b+'1048576':rows?'XFD'+b:b);
  if (!start || !end) return;
  const box={left:Math.min(start[0],end[0]),top:Math.min(start[1],end[1]),
    right:Math.max(start[0],end[0]),bottom:Math.max(start[1],end[1])};
  if (box.left>=1 && box.top>=1 && box.right<=16384 && box.bottom<=1048576) return box;
}
const size=(box:Box)=>(box.right-box.left+1)*(box.bottom-box.top+1);
const label=(box:Box)=>cellName(box.left,box.top)+':'+cellName(box.right,box.bottom);
const sheetOf=(row:TreeRow)=>row.location!.slice(0,row.location!.lastIndexOf('!'));

function groupRange(row:TreeRow,box:Box) {
  row.group={kind:'range',sheet:sheetOf(row),box};
  row.value=size(box).toLocaleString('en-US')+' cells';
}

// Short ranges expand into individual cells in row-major order. Subdivide
// bigger ones into at most 100 exact subranges per step. No worksheet reads.
function splitRange(row:TreeRow,group:Extract<ReferenceGroup,{kind:'range'}>) {
  const {box,sheet}=group;
  const rows:TreeRow[]=[];
  function add(address:string,part?:Box) {
    const child:TreeRow={title:address,location:sheet+'!'+address,
      ref:{sheetId:row.ref!.sheetId,address},part:row.part};
    if (part && size(part)>1) groupRange(child,part);
    rows.push(child);
  }
  if (size(box)<=cellsPerBlock) {
    for (let r=box.top;r<=box.bottom;r++) {
      for (let c=box.left;c<=box.right;c++) add(cellName(c,r));
    }
  } else {
    const vertical=box.bottom-box.top>=box.right-box.left;
    const [start,end]=vertical?[box.top,box.bottom]:[box.left,box.right];
    const step=Math.ceil((end-start+1)/100);
    for (let i=start;i<=end;i+=step) {
      const last=Math.min(end,i+step-1);
      const part=vertical?{...box,top:i,bottom:last}:{...box,left:i,right:last};
      add(size(part)===1?cellName(part.left,part.top):label(part),part);
    }
  }
  return rows;
}

// referenceRows has already de-duplicated the coordinates. Only use a
// rectangular label when the bounding box contains exactly those cells.
function sheetHeading(members:TreeRow[]):TreeRow {
  const sheet=sheetOf(members[0]);
  const box={left:Infinity,top:Infinity,right:0,bottom:0};
  let contiguous=true;
  for (const row of members) {
    const point=coords(row.ref!.address);
    if (!point) {contiguous=false;break;}
    box.left=Math.min(box.left,point[0]);
    box.right=Math.max(box.right,point[0]);
    box.top=Math.min(box.top,point[1]);
    box.bottom=Math.max(box.bottom,point[1]);
  }
  const exact=contiguous && size(box)===members.length;
  return {title:exact?label(box):'Links',location:sheet,
    value:members.length+(exact?' cells':' refs'),group:{kind:'sheet',sheet,members}};
}

function byWorksheet(rows:TreeRow[]) {
  if (rows.length<=groupAfter) return rows;
  const sheets=new Map<string,TreeRow[]>();
  for (const row of rows) {
    const id=row.ref!.sheetId;
    if (!sheets.has(id)) sheets.set(id,[]);
    sheets.get(id)!.push(row);
  }
  return [...sheets.values()].map(members=>members.length===1?members[0]:sheetHeading(members));
}
export function traceTree(trace: Trace, mode: Mode): TreeRow {
  const used = new Set<number>();
  const individual = new Map<number,Set<string>>();
  function related(i:number):TreeRow {
    const r = trace.related[i];
    return {title:r.label, location:r.sheet+'!'+r.label, value:r.value || undefined,
      ref:{sheetId:r.sheetId,address:r.label}};
  }
  function describe(part:Part):TreeRow {
    const row:TreeRow = {title:part.text, info:part.role, part};
    if (part.children) { row.children=part.children.map(describe); return row; }
    const word=part.text;
    const bang=word.lastIndexOf('!');
    const sheet=bang < 0 ? trace.sheet : word.slice(0,bang).replace(/^'|'$/g,'').replace(/''/g,"'");
    const addr=plain(word.slice(bang+1));
    const [start,end=start]=addr.split(':');
    const i=trace.related.findIndex(r=>r.sheet.toUpperCase()===sheet.toUpperCase() &&
      (plain(r.label)===addr || (contains(r.label,start) && contains(r.label,end))));
    if (i>=0) {
      const r=trace.related[i];
      if (plain(r.label)===addr) used.add(i);
      else if (start===end) {
        const members=individual.get(i) || new Set<string>();
        members.add(addr);
        individual.set(i,members);
      }
      row.location=r.sheet+'!'+addr; row.ref={sheetId:r.sheetId,address:addr};
      if (plain(r.label)===addr || (start===end && plain(r.address)===addr && !r.label.includes(':'))) row.value=r.value || undefined;
    } else if (/^(?:\d+(?:\.\d*)?(?:E[+-]?\d+)?|TRUE|FALSE|"(?:[^"]|"")*")$/i.test(word)) row.value=word;
    return row;
  }
  const root:TreeRow={title:trace.address, location:trace.sheet+'!'+trace.address, value:trace.value,
    ref:{sheetId:trace.sheetId,address:trace.address},children:[]};
  if (mode==='inputs' && trace.formula) root.children!.push(describe(expression(trace.formula)));
  trace.related.forEach((area,i)=>{
    if (used.has(i)) return;
    // If a name or a structured reference accounts for the rest of a merged area,
    // retain Excel's full block as a navigable result.
    const [a,b=a]=plain(area.label).split(':');
    const p=coords(a), q=coords(b);
    const size=p && q ? (q[0]-p[0]+1)*(q[1]-p[1]+1) : undefined;
    if (!individual.has(i) || individual.get(i)!.size!==size) root.children!.push(related(i));
  });
  return root;
}

export function referenceRows(tree: TreeRow): TreeRow[] {
  const rows: TreeRow[] = [];
  const seen = new Set<string>();
  function visit(row: TreeRow) {
    if (row.ref) {
      const key = JSON.stringify([row.ref.sheetId, plain(row.ref.address)]);
      if (!seen.has(key)) {
        seen.add(key);
        rows.push(row);
      }
    }
    row.children?.forEach(visit);
  }
  tree.children?.forEach(visit);
  return rows;
}

export interface Branch {
  root:TreeRow;
  trace:Trace;
  references:TreeRow[];
  items:TreeRow[];
  components:TreeRow[];
}

export interface VisibleRow {
  row:TreeRow;
  depth:number;
  parent?:TreeRow;
  // An expanded cell remains a link in its parent's list for H highlighting.
  owner:Branch;
  // The branch whose formula is displayed for this row. Expansion changes
  // the formula context without losing the row's position among its siblings.
  branch:Branch;
  expanded:boolean;
  expandable:boolean;
  circular:boolean;
}

// Keep Excel's direct links separate from the parser's expression children.
// A shared input may occur in several branches, each expanded independently.
// Only ancestors of the current path count as cycles.
export class TraceOutline {
  readonly root:TreeRow;
  private branches=new WeakMap<TreeRow,Branch>();
  private collapsed=new Set<TreeRow>();

  constructor(trace:Trace,readonly mode:Mode) {
    this.root=this.attach(trace).root;
  }

  attach(trace:Trace,row?:TreeRow):Branch {
    const parsed=traceTree(trace,this.mode);
    const root=row || parsed;
    const references=referenceRows(parsed);
    const items=byWorksheet(references);
    const branch={root,trace,references,items,components:parsed.children || []};
    for (const member of references) {
      const box=bounds(member.ref!.address);
      if (box && size(box)>1) {
        groupRange(member,box);
        this.collapse(member);
      }
    }
    for (const item of items) if (item.group) this.collapse(item);
    this.branches.set(root,branch);
    this.collapsed.delete(root);
    return branch;
  }

  loaded(row:TreeRow) { return this.branches.get(row); }
  collapse(row:TreeRow) { this.collapsed.add(row); }
  expand(row:TreeRow) {
    const group=row.group;
    if (group?.kind==='range' && !group.members) {
      group.members=splitRange(row,group);
      for (const child of group.members) if (child.group) this.collapse(child);
    }
    this.collapsed.delete(row);
  }

  private children(row:TreeRow,components:boolean) {
    const loaded=this.loaded(row);
    return loaded ? (components ? loaded.components : loaded.items) : row.group?.members || row.children;
  }

  // Switching between expression parts and links can introduce a folded
  // parent. Reopen only the path to the current row, without loading anything.
  reveal(target:TreeRow,components:boolean) {
    const find=(row:TreeRow):boolean=>{
      if (row===target) return true;
      if (!this.children(row,components)?.some(find)) return false;
      this.collapsed.delete(row);
      return true;
    };
    return find(this.root);
  }

  // Toggle the current list, including loaded branches and formula parts.
  // Never query new links recursively. Leave subdivisions of large ranges
  // folded until the user explicitly asks to see that particular block.
  private toggles(components:boolean) {
    const branches:TreeRow[]=[];
    let remaining=bulkLimit;
    const visit=(row:TreeRow)=>{
      const children=this.children(row,components);
      if (!row.group && !children?.length) return;
      if (row.group?.kind==='range') {
        const count=size(row.group.box);
        const cost=count<=cellsPerBlock ? count : 100;
        if (cost>remaining) return;
        remaining-=cost;
      }
      branches.push(row);
      if (row.group?.kind!=='range') children?.forEach(visit);
    };
    visit(this.root);
    return branches;
  }

  listAction(components:boolean) {
    const rows=this.toggles(components);
    if (rows.length) return rows.some(row=>this.collapsed.has(row)) ? 'Expand all' : 'Collapse all';
  }

  toggleAll(components:boolean) {
    const branches=this.toggles(components);
    if (!branches.length) return;
    if (branches.every(row=>!this.collapsed.has(row))) {
      const fold=(row:TreeRow)=>{
        const children=this.children(row,components);
        if (!children?.length) return;
        if (row!==this.root || branches.length===1) this.collapse(row);
        children.forEach(fold);
      };
      fold(this.root);
    } else {
      for (const row of branches) this.expand(row);
    }
  }

  visible(components:boolean):VisibleRow[] {
    const entries:VisibleRow[]=[];
    const path=new Set<string>();
    const visit=(row:TreeRow,owner:Branch,depth:number,parent?:TreeRow)=>{
      const key=row.ref && JSON.stringify([row.ref.sheetId,plain(row.ref.address)]);
      const circular=!!key && path.has(key);
      const loaded=this.loaded(row);
      const children=this.children(row,components);
      const expandable=!circular && (!!row.group || !!children?.length || (!!row.ref && !loaded));
      const expanded=expandable && !!children?.length && !this.collapsed.has(row);
      const branch=expanded && loaded ? loaded : owner;
      entries.push({row,depth,parent,owner,branch,expanded,expandable,circular});
      if (!expanded) return;
      if (key) path.add(key);
      children!.forEach(child=>visit(child,branch,depth+1,row));
      if (key) path.delete(key);
    };
    visit(this.root,this.loaded(this.root)!,0);
    return entries;
  }
}
