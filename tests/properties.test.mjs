// Deterministic generators. Raise FT_PROPERTY_RUNS for longer local runs.
import test from 'node:test';
import assert from 'node:assert/strict';
import * as fc from 'fast-check';
import { TraceOutline, combineSelection, sameAreas, validArea } from '../public/build/rows.js';
import { expression } from '../public/build/expression.js';
import { mapKind } from '../public/build/map.js';
import { Navigator } from '../public/build/navigation.js';
import { scaleStripe, matchesStripe } from '../public/build/grid-check.js';

const runs=Number(process.env.FT_PROPERTY_RUNS || 400);
assert.ok(Number.isSafeInteger(runs) && runs>0 && runs<=100000);
const check=property=>fc.assert(property,{seed:314159,numRuns:runs});
const letter=n=>String.fromCharCode(65+n);
const cell=(col,row)=>letter(col)+(row+1);
const index=fc.integer({min:0,max:5});
const named=fc.tuple(index,index).map(([i,j])=>cell(i,j));
const box=fc.tuple(index,index,index,index).map(([a,b,c,d])=>({
  left:Math.min(a,c),top:Math.min(b,d),right:Math.max(a,c),bottom:Math.max(b,d)
}));
const area=b=>cell(b.left,b.top)+':'+cell(b.right,b.bottom);
function squares(rects) {
  const set=new Set();
  for (const b of rects) for (let r=b.top;r<=b.bottom;r++)
    for (let c=b.left;c<=b.right;c++) set.add(cell(c,r));
  return [...set].sort();
}
function trace(formula,labels,source='Z99',sheet='Home') {
  return {sheetId:'a',sheet,address:source,formula,value:'1',total:labels.length,
    related:labels.map(label=>({sheetId:'a',sheet,address:label.split(':')[0],label,value:'1'}))};
}

test('Excel area equality follows the union, irrespective of overlaps, ordering or holes',()=>{
  const areas=fc.array(box,{minLength:1,maxLength:7});
  check(fc.property(areas,areas,(a,b)=>{
    const left=a.map(area).join(','),right=b.map(area).join(',');
    const set=squares(a);
    assert.equal(sameAreas(left,right),set.join()===squares(b).join());
    assert.ok(sameAreas(left,a.slice().reverse().map(area).join(',')));
    assert.ok(sameAreas(left,set.join(',')));
    if(set.length>1) {
      set.splice(Math.floor(set.length/2),1);
      assert.equal(sameAreas(left,set.join(',')),false);
    }
  }));
});

test('multi-cell results contain each linked cell exactly once in both directions',()=>{
  const rects=fc.array(box,{minLength:1,maxLength:20});
  check(fc.property(rects,fc.boolean(),(parts,precedents)=>{
    const input=trace('',parts.map(area),'V1:W1');
    const expected=squares(parts);
    combineSelection(input);
    assert.equal(input.selection.links,expected.length);
    assert.equal(input.value,'2 cells');
    const outline=new TraceOutline(input,precedents?'inputs':'dependents');
    if (outline.listAction(false)==='Expand all') outline.toggleAll(false);
    const actual=outline.visible(false).slice(1).filter(e=>!e.row.group).map(e=>e.row.ref.address);
    assert.deepEqual(actual.sort(),expected);
    const reversed=trace('',parts.map(area).reverse(),'V1:W1');
    combineSelection(reversed);
    assert.deepEqual(reversed.related.map(r=>r.label),input.related.map(r=>r.label));
  }));
});

test('full-column overlaps and sparse blocks stay compact, and headings count cells',()=>{
  const full=trace('',['A:A','B:B','A1:B2'],'XFD1:XFD2');
  combineSelection(full);
  assert.deepEqual(full.selection,{links:2_097_152,sheets:1});
  assert.equal(full.related.length,1);
  assert.equal(full.related[0].label,'A1:B1048576');
  const outline=new TraceOutline(full,'inputs');
  const [,group]=outline.visible(false);
  outline.expand(group.row);
  assert.ok(outline.visible(false).length<=102);
  const scattered=trace('',Array.from({length:12},(_,i)=>'B'+(3*i+1)+':B'+(3*i+2)),'A1:A4,A2:A5');
  combineSelection(scattered);
  assert.equal(scattered.value,'5 cells');
  const tree=new TraceOutline(scattered,'dependents');
  const [,sheet]=tree.visible(false);
  assert.equal(sheet.row.value,'24 cells');
  assert.equal(sheet.row.title,'Links');
  tree.expand(sheet.row);
  assert.equal(tree.visible(false).length,14);
});

test('unrecognized links or extreme fragmentation preserve the original Excel ranges',()=>{
  const unknown=trace('',['A1:B2','Table1[Total]'],'V1:W1');
  const stripes=Array.from({length:120},(_,i)=>'A'+(2*i+1)+':XFD'+(2*i+1));
  for (let a=0;a<10;a++) for(let b=0;b<26;b+=2) {
    const column=letter(a)+letter(b);
    stripes.push(column+':'+column);
  }
  for (const data of [unknown,trace('',stripes,'V1:W1'),trace('=A1+A1',['A1'])]) {
    const prior=structuredClone(data);
    combineSelection(data);
    assert.deepEqual(data,prior);
  }
});

test('expanding any small rectangle visits all and only the real cells exactly once',()=>{
  check(fc.property(box,b=>{
    const outline=new TraceOutline(trace('',[area(b)]),'dependents');
    const [,group]=outline.visible(false);
    const expected=squares([b]);
    if (expected.length===1) return assert.equal(group.expandable,false);
    assert.ok(group.expandable);
    outline.expand(group.row);
    const refs=outline.visible(false).slice(2);
    assert.deepEqual(refs.map(e=>e.row.ref.address).sort(),expected);
    assert.ok(refs.every(e=>e.depth===2 && e.parent===group.row));
    outline.collapse(group.row);
    assert.equal(outline.visible(false).length,2);
  }));
});

test('worksheet quoting and absolute references keep original spans and exact Excel links',()=>{
  const sheet=fc.array(fc.constantFrom('A','b',' ','!','+',"'",',','债','é','🧾'),{maxLength:10})
    .map(chars=>'Q'+chars.join('')+'x');
  check(fc.property(sheet,fc.array(named,{minLength:1,maxLength:18}),(name,labels)=>{
    const quoted="'"+name.replaceAll("'","''")+"'!";
    const formula='=SUM('+labels.map(l=>quoted+'$'+l[0]+'$'+l.slice(1)).join(',')+')';
    const outline=new TraceOutline(trace(formula,[...new Set(labels)],'Z99',name),'inputs');
    const refs=outline.loaded(outline.root).references;
    assert.deepEqual(refs.map(r=>r.ref.address),[...new Set(labels)]);
    for (const {part,ref} of refs) assert.equal(formula.slice(part.start,part.end),quoted+'$'+ref.address[0]+'$'+ref.address.slice(1));
  }));
});

test('strings, tables and arrays with delimiters cannot swallow neighboring references',()=>{
  const text=fc.array(fc.constantFrom('"',"'",'!','+','0','-','(','{','}',']','[',')',',','/','表','🌐','\n'),{maxLength:60});
  check(fc.property(text,named,(chars,addr)=>{
    const literal='"'+chars.join('').replaceAll('"','""')+'"';
    const formula='=IF(TRUE,'+literal+',SUM({1,2;3,4},Table1[Foo,Bar],'+addr+'))';
    const root=expression(formula);
    assert.equal(root.children[1].text,literal);
    assert.deepEqual(root.children[2].children.map(p=>formula.slice(p.start,p.end)),['{1,2;3,4}','Table1[Foo,Bar]',addr]);
  }));
});

test('preview geometry respects each row, hidden bands and the partial trailing cell',()=>{
  check(fc.property(fc.array(fc.integer({min:0,max:500}),{maxLength:40}),fc.integer({min:10,max:400}),(sizes,zoom)=>{
    const points=scaleStripe([...sizes,100],zoom);
    const end=points.reduce((n,x)=>n+x,33);
    assert.ok(matchesStripe(end,33,points));
    assert.equal(matchesStripe(end+3,33,points),false);
    assert.deepEqual(points.slice(0,-1).map(x=>x===0),sizes.map(x=>x===0));
  }));
});

test('R1C1 map recognizes Excel error literals without inventing another sheet',()=>{
  for(const token of ['#REF!','#DIV/0!','#VALUE!','#NUM!','#NULL!','#SPILL!','#CALC!','#NAME?']) {
    assert.equal(mapKind('=IFERROR('+token+',R1C1)','','','Double'),'unique',token);
    assert.equal(mapKind('=IFERROR('+token+',Debt!R1C1)','','','Double'),'sheet');
  }
  assert.equal(mapKind('=SUM(Sales[Net!])','','','Double'),'unique');
  assert.equal(mapKind('=SUM(Sales[Net!],Debt!R1C1)','','','Double'),'sheet');
  assert.equal(mapKind('=SUM(Sales[Net!],[Budget.xlsx]Debt!R1C1)','','','Double'),'external');
});

test('address validation rejects malformed and non-Excel ranges before a preview',()=>{
  for(const address of ['A$1$','A$$1','$$A1','A0','A1:','XFE1','XFD1048577','1:A','A1,,B2','B$:$C$','AA00','A$A1'])
    assert.equal(validArea(address),false,address);
  for(const address of ['A1','$XFD$1048576','A1:$B$44','$A:$XFD','$1:$1048576','AA1:Z2'])
    assert.equal(validArea(address),true,address);
});

test('percent, implicit intersection and spill operands retain their authoritative links',()=>{
  for (const [formula,address] of [['=A1%','A1'],['=@A1','A1'],['=SUM(A1#)','A1'],['=SUM(A1 : B2)','A1:B2']]) {
    const outline=new TraceOutline(trace(formula,[address]),'inputs');
    const refs=outline.loaded(outline.root).references;
    assert.equal(refs.length,1);
    assert.equal(refs[0].ref.address,address);
    assert.ok(refs[0].part,formula);
    assert.match(formula.slice(refs[0].part.start,refs[0].part.end),/A1/);
  }
  const missing=new TraceOutline(trace('=A1%+SUM(B2#)',[]),'inputs');
  assert.deepEqual(missing.loaded(missing.root).references,[]);
});

test('long loaded dependency chains can render, fold, reveal and switch modes without a stack overflow',()=>{
  const at=n=>trace('',['A'+(n+1)],'A'+n);
  const outline=new TraceOutline(at(1),'dependents');
  let last=outline.loaded(outline.root).references[0];
  for(let i=2;i<6000;i++) last=outline.attach(at(i),last).references[0];
  assert.equal(outline.visible(false).length,6000);
  outline.toggleAll(false);
  assert.equal(outline.visible(false).length,2);
  assert.ok(outline.reveal(last,true));
  assert.equal(outline.visible(true).length,6000);
  assert.equal(outline.listAction(true),'Collapse all');
});

test('finished navigation releases retained views and the previous trace',async()=>{
  const nav=new Navigator(async(_,ref)=>trace('',['A2'],ref?.address));
  await nav.refresh('inputs');
  for(let i=0;i<140;i++) await nav.jump({address:'A'+i,sheetId:'a'},'dependents',{big:new Array(400)});
  nav.reset();
  assert.equal(nav.current,undefined);
  assert.equal(nav.canGoBack,false);
  assert.equal(nav.previousView,undefined);
  assert.equal(await nav.back(),undefined);
});

test('collapsed subdivisions still count toward the live navigation cache limit',()=>{
  const outline=new TraceOutline(trace('', ['A1:A1000']),'dependents');
  const row=outline.loaded(outline.root).references[0];
  const start=outline.historySize;
  outline.expand(row);
  assert.equal(outline.historySize,start+1000);
  outline.collapse(row);
  outline.expand(row);
  assert.equal(outline.historySize,start+1000,'reopening a loaded group counted it twice');
  outline.attach(trace('', ['C2','D2'],'A1'),row.group.members[0]);
  assert.ok(outline.historySize>=start+1003);
});

test('Back detects changes even if the source still has the same displayed result',()=>{
  const before=trace('=A1+B1',['A1','B1']);
  const outline=new TraceOutline(before,'inputs');
  assert.equal(outline.matches(structuredClone(before)),true);
  for (const change of [
    {sheet:'Renamed'}, {sheetId:'b'}, {address:'C1'}, {value:'2'}, {spill:true},
    {formula:'=A1-B1'}, {related:before.related.slice(0,1)},
    {related:[...before.related].reverse()},
    {related:before.related.map(item=>({...item,value:'7'}))}
  ]) assert.equal(outline.matches({...before,...change}),false);
});

test('a large uncached view keeps its address and cannot displace other small snapshots',async()=>{
  const nav=new Navigator(async(_,ref)=>trace('',['A2'],ref?.address),view=>view.size);
  await nav.refresh('inputs');
  const a={size:2},b={size:12001},c={size:5};
  const ref=address=>({address,sheetId:'a'});
  await nav.jump(ref('A3'),'inputs',a);
  await nav.jump(ref('A4'),'inputs',b);
  await nav.jump(ref('A5'),'dependents',c);
  assert.equal(nav.previousView,c);
  assert.deepEqual(await nav.back(false),ref('A5'));
  assert.equal(nav.previousView,undefined);
  assert.deepEqual(await nav.back(false),ref('A4'));
  assert.equal(nav.previousView,a);
  assert.deepEqual(await nav.back(false),ref('A3'));
  assert.equal(nav.canGoBack,false);
});
