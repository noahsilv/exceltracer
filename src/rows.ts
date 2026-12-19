import { expression, type Part } from './expression.js';
import type { Trace, CellRef, Mode } from './excel.js';

export interface TreeRow {
  title:string; info?:string; value?:string; ref?:CellRef; location?:string;
  children?:TreeRow[]; part?:Part; occurrences?:Part[]; group?:ReferenceGroup;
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
  // Validate the original punctuation before removing absolute markers.
  if (!/^(?:\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6})$/i.test(address)) return;
  const [a,b=a]=plain(address).split(':');
  const columns=/^[A-Z]+$/.test(a) && /^[A-Z]+$/.test(b);
  const rows=/^\d+$/.test(a) && /^\d+$/.test(b);
  const start=coords(columns?a+'1':rows?'A'+a:a);
  const end=coords(columns?b+'1048576':rows?'XFD'+b:b);
  if (!start || !end) return;
  const box={left:Math.min(start[0],end[0]),top:Math.min(start[1],end[1]),
    right:Math.max(start[0],end[0]),bottom:Math.max(start[1],end[1])};
  return box.right<=16384 && box.bottom<=1048576 ? box : undefined;
}
const size=(box:Box)=>(box.right-box.left+1)*(box.bottom-box.top+1);
const encloses=(outer:Box,inner:Box)=>outer.left<=inner.left && outer.top<=inner.top &&
  outer.right>=inner.right && outer.bottom>=inner.bottom;

// Excel can merge adjacent references. Check the union of the parsed pieces
// at row boundaries, without enumerating cells or counting overlaps twice.
function covers(area:Box,parts:Box[]) {
  if (parts.reduce((n,part)=>n+size(part),0)<size(area)) return false;
  const ordered=parts.slice().sort((a,b)=>a.left-b.left);
  const cuts=new Set([area.top,...parts.flatMap(p=>[p.top,p.bottom+1])]);
  for (const y of cuts) {
    if (y<area.top || y>area.bottom) continue;
    let next=area.left;
    for (const part of ordered) {
      if (y<part.top || y>part.bottom) continue;
      if (part.left>next) return false;
      next=Math.max(next,part.right+1);
      if (next>area.right) break;
    }
    if (next<=area.right) return false;
  }
  return true;
}
// Excel may merge adjacent cells, split a multi-range selection or
// spell A:A as A1:A1048576. Compare the actual union in both directions
// so a missing interior cell can never be mistaken for the same target.
export function sameAreas(left:string,right:string) {
  const a=plain(left).split(',').sort(),b=plain(right).split(',').sort();
  if (a.join(',')===b.join(',')) return true;
  if (a.length>24 || b.length>24) return false;
  const rectangles=(list:string[])=>list.map(bounds).filter((box):box is Box=>!!box);
  const one=rectangles(a),two=rectangles(b);
  return one.length===a.length && two.length===b.length &&
    one.every(part=>covers(part,two)) && two.every(part=>covers(part,one));
}
export const validArea=(address:string)=>!!bounds(address);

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
  const areas = trace.related.map(r=>bounds(r.label));
  const coverage = new Map<number,Box[]>();
  // Index individual cells once. Looking through every Excel link for
  // every formula term becomes quadratic on long, sparse calculations.
  // Only multi-cell ranges need a containment test. Preserve Excel's first
  // match if an overlapping range appears before an individual cell.
  const sheets=new Map<string,{cells:Map<string,number>;blocks:{index:number;box:Box}[]}>();
  const cellKey=(address:string,box?:Box)=>box && size(box)===1 ? cellName(box.left,box.top) : plain(address);
  if (mode==='inputs' && trace.formula) trace.related.forEach((link,index)=>{
    const name=link.sheet.toUpperCase(), box=areas[index];
    let table=sheets.get(name);
    if (!table) sheets.set(name,table={cells:new Map(),blocks:[]});
    if (box && size(box)>1) table.blocks.push({index,box});
    else {
      const key=cellKey(link.label,box);
      if (!table.cells.has(key)) table.cells.set(key,index);
    }
  });
  function match(sheet:string,address:string,box?:Box) {
    const table=sheets.get(sheet.toUpperCase());
    if (!table) return -1;
    const index=table.cells.get(cellKey(address,box)) ?? -1;
    if (box) for (const block of table.blocks) {
      if (index>=0 && block.index>=index) break;
      if (encloses(block.box,box)) return block.index;
    }
    return index;
  }
  function related(i:number):TreeRow {
    const r = trace.related[i];
    return {title:r.label, location:r.sheet+'!'+r.label, value:r.value || undefined,
      ref:{sheetId:r.sheetId,address:r.label}};
  }
  function describe(part:Part):TreeRow {
    const row:TreeRow = {title:part.text, info:part.role, part};
    if (part.children) { row.children=part.children.map(describe); return row; }
    // Prefix @, spill # and postfix % describe how Excel uses a reference.
    // Keep the original span, but match the underlying address only when
    // Excel itself reported the dependency. Never infer a link from text.
    const word=part.text.replace(/^@\s*/,'').replace(/#?%+$/, '').replace(/#$/, '').trimEnd();
    const bang=word.lastIndexOf('!');
    const sheet=bang < 0 ? trace.sheet : word.slice(0,bang).replace(/^'|'$/g,'').replace(/''/g,"'");
    const source=word.slice(bang+1).split(':').map(piece=>piece.trim()).join(':');
    const addr=plain(source);
    const box=bounds(source);
    const i=box ? match(sheet,addr,box) : -1;
    if (i>=0) {
      const r=trace.related[i];
      if (plain(r.label)===addr) used.add(i);
      else if (box) {
        const parts=coverage.get(i) || [];
        parts.push(box);
        coverage.set(i,parts);
      }
      row.location=r.sheet+'!'+addr; row.ref={sheetId:r.sheetId,address:addr};
      if (plain(r.label)===addr) row.value=r.value || undefined;
    } else if (/^(?:\d+(?:\.\d*)?(?:E[+-]?\d+)?|TRUE|FALSE|"(?:[^"]|"")*")$/i.test(part.text)) row.value=part.text;
    return row;
  }
  const root:TreeRow={title:trace.address, location:trace.sheet+'!'+trace.address, value:trace.value,
    ref:{sheetId:trace.sheetId,address:trace.address},children:[]};
  if (mode==='inputs' && trace.formula) root.children!.push(describe(expression(trace.formula)));
  areas.forEach((area,i)=>{
    if (used.has(i)) return;
    // If a name or a structured reference accounts for the rest of a merged area,
    // retain Excel's full block as a navigable result.
    if (!area || !covers(area,coverage.get(i) || [])) root.children!.push(related(i));
  });
  return root;
}

export function referenceRows(tree: TreeRow): TreeRow[] {
  const rows: TreeRow[] = [];
  const first = new Map<string,TreeRow>();
  function visit(row: TreeRow) {
    if (row.ref) {
      const key = JSON.stringify([row.ref.sheetId, plain(row.ref.address)]);
      const prior=first.get(key);
      if (!prior) {
        first.set(key,row);
        row.occurrences=undefined;
        rows.push(row);
      } else if (prior.part && row.part) {
        // The list has one row per link, while the formula can repeat it.
        (prior.occurrences ??= [prior.part]).push(row.part);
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
  private collapsed=new WeakSet<TreeRow>();
  // Keep hints in this trace only. A cell can have no direct references
  // and still have real children in the formula tree (e.g. =2+3).
  private hints=new Map<string,boolean>();
  private loadedRows=0;
  get historySize() { return this.loadedRows; }

  // Returning always re-reads the root. Only reuse an expanded branch
  // when the source, its value and its direct relationships still agree.
  matches(current:Trace) {
    const prev=this.loaded(this.root)!.trace;
    return prev.sheetId===current.sheetId && prev.sheet===current.sheet && prev.address===current.address &&
      prev.spill===current.spill && prev.formula===current.formula && prev.value===current.value &&
      prev.related.length===current.related.length && prev.related.every((item,i)=>{
        const now=current.related[i];
        return item.sheetId===now.sheetId && item.sheet===now.sheet && item.label===now.label &&
          item.address===now.address && item.value===now.value;
      });
  }

  constructor(trace:Trace,readonly mode:Mode) {
    this.root=this.attach(trace).root;
  }

  attach(trace:Trace,row?:TreeRow):Branch {
    const parsed=traceTree(trace,this.mode);
    const root=row || parsed;
    const references=referenceRows(parsed);
    const items=byWorksheet(references);
    const branch={root,trace,references,items,components:parsed.children || []};
    // The formula view retains every occurrence of a repeated range.
    this.loadedRows++;
    const prepare=(member:TreeRow)=>{
      this.loadedRows++;
      const box=member.ref && bounds(member.ref.address);
      if (box && size(box)>1) {
        groupRange(member,box);
        this.collapse(member);
      }
      member.children?.forEach(prepare);
    };
    branch.components.forEach(prepare);
    for (const item of items) if (item.group?.kind==='sheet') {
      this.loadedRows++;
      this.collapse(item);
    }
    this.branches.set(root,branch);
    this.remember(root,false,items.length>0);
    this.remember(root,true,branch.components.length>0);
    this.collapsed.delete(root);
    return branch;
  }

  loaded(row:TreeRow) { return this.branches.get(row); }
  collapse(row:TreeRow) { this.collapsed.add(row); }
  expand(row:TreeRow) {
    const group=row.group;
    if (group?.kind==='range' && !group.members) {
      group.members=splitRange(row,group);
      this.loadedRows+=group.members.length;
      for (const child of group.members) if (child.group) this.collapse(child);
    }
    this.collapsed.delete(row);
  }

  private children(row:TreeRow,components:boolean) {
    const loaded=this.loaded(row);
    return loaded ? (components ? loaded.components : loaded.items) : row.group?.members || row.children;
  }

  private hintKey(ref:CellRef,components:boolean) {
    return JSON.stringify([ref.sheetId,plain(ref.address),components]);
  }
  remember(row:TreeRow,components:boolean,present:boolean) {
    if (row.ref) this.hints.set(this.hintKey(row.ref,components),present);
  }
  // Undefined means Excel has not confirmed any children. Never advertise
  // a disclosure control for an unverified link or a known terminal node.
  disclosure(row:TreeRow,components:boolean):boolean|undefined {
    const children=this.children(row,components);
    if (this.loaded(row) || children?.length) return !!children?.length;
    if (row.group) return row.group.kind==='range' && !row.group.members && size(row.group.box)>1;
    if (!row.ref) return false;
    return this.hints.get(this.hintKey(row.ref,components));
  }

  // Switching between expression parts and links can introduce a folded
  // parent. Reopen only the path to the current row, without loading anything.
  reveal(target:TreeRow,components:boolean) {
    const path:TreeRow[]=[];
    for (const {row,depth} of this.walk(components)) {
      path.length=depth;
      if (row===target) {
        for (const ancestor of path) this.collapsed.delete(ancestor);
        return true;
      }
      path.push(row);
    }
    return false;
  }

  // Formula nesting is finite, but users can load cell-to-cell chains of
  // arbitrary depth. Walk one child at a time, without recursive JS calls.
  private *walk(components:boolean,enter?:(row:TreeRow)=>boolean) {
    const stack=[{rows:[this.root],index:0}];
    while (stack.length) {
      const frame=stack[stack.length-1];
      if (frame.index===frame.rows.length) {stack.pop();continue;}
      const row=frame.rows[frame.index++];
      yield {row,depth:stack.length-1};
      if (enter && !enter(row)) continue;
      const children=this.children(row,components);
      if (children?.length) stack.push({rows:children,index:0});
    }
  }

  // Toggle the current list, including loaded branches and formula parts.
  // Never query new links recursively. Leave subdivisions of large ranges
  // folded until the user explicitly asks to see that particular block.
  private toggles(components:boolean) {
    const branches:TreeRow[]=[];
    let remaining=bulkLimit;
    const stack=[this.root];
    while (stack.length) {
      const row=stack.pop()!;
      const children=this.children(row,components);
      if (!row.group && !children?.length) continue;
      if (row.group?.kind==='range') {
        const count=size(row.group.box);
        const cost=count<=cellsPerBlock ? count : 100;
        if (cost>remaining) continue;
        remaining-=cost;
      }
      branches.push(row);
      if (children) for (let i=children.length-1;i>=0;i--) {
        if (row.group?.kind!=='range' || this.loaded(children[i])) stack.push(children[i]);
      }
    }
    return branches;
  }

  listAction(components:boolean) {
    const rows=this.toggles(components);
    if (!rows.length) return;
    return rows.some(row=>this.collapsed.has(row)) ? 'Expand all' : 'Collapse all';
  }

  toggleAll(components:boolean) {
    const branches=this.toggles(components);
    if (!branches.length) return;
    if (branches.every(row=>!this.collapsed.has(row))) {
      for (const {row} of this.walk(components)) {
        if (!this.children(row,components)?.length) continue;
        if (row!==this.root || branches.length===1) this.collapse(row);
      }
    } else {
      for (const row of branches) this.expand(row);
    }
  }

  visible(components:boolean):VisibleRow[] {
    const entries:VisibleRow[]=[];
    const path=new Set<string>();
    const ancestors:{entry:VisibleRow;key?:string}[]=[];
    for (const {row,depth} of this.walk(components,()=>entries[entries.length-1].expanded)) {
      while (ancestors.length>depth) {
        const previous=ancestors.pop()!;
        if (previous.key) path.delete(previous.key);
      }
      const parentEntry=ancestors[depth-1]?.entry;
      const owner=parentEntry?.branch ?? this.loaded(this.root)!;
      const parent=parentEntry?.row;
      const key=row.ref && JSON.stringify([row.ref.sheetId,plain(row.ref.address)]);
      const circular=!!key && path.has(key);
      const loaded=this.loaded(row);
      const children=this.children(row,components);
      const expandable=!circular && this.disclosure(row,components)===true;
      const expanded=expandable && !!children?.length && !this.collapsed.has(row);
      const branch=expanded && loaded ? loaded : owner;
      const entry:VisibleRow={row,depth,parent,owner,branch,expanded,expandable,circular};
      entries.push(entry);
      if (expanded) {
        if (key) path.add(key);
        ancestors.push({entry,key});
      }
    }
    return entries;
  }
}
