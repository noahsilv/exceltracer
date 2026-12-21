import test from 'node:test';
import assert from 'node:assert/strict';
import {inspect} from '../public/build/excel.js';
import {TraceOutline,nameUses,subtotal} from '../public/build/rows.js';

const input=(sheet,label,numeric)=>({sheet,sheetId:'id:'+sheet,label,
  address:label.split(':')[0],numeric,value:String(numeric)});
const b=input('Inputs','B5',1280), c=input('Ops','C9',320), fx=input('Inputs','F4',2), scale=input('Ops','D5',10);
const source={sheet:'Summary',sheetId:'id:Summary',address:'B2',formula:'=(Inputs!B5+Ops!C9)/FX/Scale',
  related:[scale,b,fx,c],value:'80',total:4,names:[{...fx,key:'FX'},{...scale,key:'SCALE'}]};

test('one summary for the grouped sum, with its operands in order and both divisors at the outer level',()=>{
  const view=new TraceOutline(source,'inputs');
  const list=()=>view.visible(true);
  const labels=()=>list().map(({row,depth})=>[depth,row.alias || row.ref?.address || row.title]);
  const full=[[0,'B2'],[1,'(B5 + C9)'],[2,'B5'],[2,'C9'],[1,'FX'],[1,'Scale']];
  assert.deepEqual(labels(),full);
  assert.deepEqual(list().map(({row})=>row.operator),[undefined,undefined,undefined,'+','/','/']);
  assert.deepEqual(list().slice(4).map(({row})=>row.location),['Inputs!F4','Ops!D5']);
  assert.deepEqual(list().map(item=>item.expandable),[true,true,false,false,false,false]);
  const parent=list()[1].row, leaf=list()[3].row;
  assert.equal(subtotal(parent),1600);
  assert.equal(source.formula.slice(parent.part.start,parent.part.end),'(Inputs!B5+Ops!C9)');
  assert.equal(list()[3].parent,parent);
  assert.equal(view.loaded(view.root).structured,true);
  view.collapse(parent);
  assert.deepEqual(labels(),[full[0],full[1],full[4],full[5]]);
  assert.equal(list()[1].expanded,false);
  assert.equal(view.visible(false).length,5);
  assert.equal(view.reveal(leaf,true),true);
  assert.deepEqual(labels(),full);
  assert.equal(list()[3].row,leaf);
  view.toggleAll(true);
  assert.deepEqual(labels(),[full[0],full[1],full[4],full[5]]);
  view.toggleAll(true);
  assert.deepEqual(labels(),full);
});

test('sheet and workbook FX names resolve repeated operands separately, with exact contributions',()=>{
  for (const [sheet,target,answer] of [['Summary',fx,6],['Debt Model',input('Debt Model','F4',5),12]]) {
    const formula='=IF(TRUE,FX+FX+2,0)';
    const model={...source,formula,sheet,sheetId:'id:'+sheet,address:'B8',value:String(answer),
      total:1,related:[target],names:[{...target,key:'FX'}]};
    const outline=new TraceOutline(model,'inputs');
    const terms=outline.visible(true).map(item=>item.row);
    assert.equal(subtotal(terms[3]),answer);
    assert.deepEqual(terms.slice(4,6).map(row=>[row.alias,row.location,row.value,row.part.start]),
      [['FX',target.sheet+'!F4',target.value,9],['FX',target.sheet+'!F4',target.value,12]]);
    assert.deepEqual(terms.slice(4,7).map(row=>row.operator),[undefined,'+','+']);
    assert.equal(outline.loaded(outline.root).references[0].occurrences.length,2);
    assert.equal(subtotal({...terms[6],part:{...terms[6].part,text:'"2"'}}),undefined);
    assert.equal(subtotal({...terms[6],part:{...terms[6].part,text:'1234567890123456'}}),undefined);
  }
});

test('short mixed chains preserve signs and precedence, including parentheses on the right',()=>{
  const trace={...source,formula:'=Inputs!B5-Ops!C9*FX+Scale/(FX+Ops!C9)'};
  const view=new TraceOutline(trace,'inputs');
  const list=view.visible(true);
  assert.deepEqual(list.slice(1).map(({row,depth})=>[depth,trace.formula.slice(row.part.start,row.part.end),row.operator]),[
    [1,'Inputs!B5',undefined],[1,'Ops!C9*FX','-'],[2,'Ops!C9',undefined],[2,'FX','*'],
    [1,'Scale/(FX+Ops!C9)','+'],[2,'Scale',undefined],[2,'(FX+Ops!C9)','/'],[3,'FX',undefined],[3,'Ops!C9','+']]);
  assert.equal(subtotal(list[2].row),640);
  assert.equal(subtotal(list[5].row),undefined,'do not present an inexact intermediate result');
  assert.equal(view.loaded(view.root).references.length,4);
  const input=list[1].row;
  assert.equal(input.location,'Inputs!B5');
  const named=list[4].row;
  named.numeric=undefined;
  assert.equal(subtotal(list[2].row),undefined,'never parse display strings as Excel numbers');
  const ref=view.loaded(view.root).references.find(r=>r.alias==='FX');
  assert.deepEqual(ref.occurrences.map(p=>trace.formula.slice(p.start,p.end)),['FX','FX']);
});

test('names inside locally scoped bindings, strings, table fields and external paths are not guessed',()=>{
  const names=nameUses(`=IF(TRUE,"FX",Scale)+SUM(Table1[FX],A1,LocalRate,'Q1 Ops'!Spot)+LET(FX,0,FX)+LAMBDA(x,x)+'[other.xlsx]Data'!FX`);
  assert.deepEqual([...names.keys()],['SCALE','LOCALRATE',"'Q1 OPS'!SPOT"]);
  assert.equal(names.get("'Q1 OPS'!SPOT").sheet,'Q1 Ops');
  const view=new TraceOutline({...source,formula:'=FX+LET(FX,1,FX)+Scale'},'inputs');
  assert.equal(view.visible(true).filter(e=>e.row.alias==='FX').length,1);
  const stale=new TraceOutline({...source,names:[{...fx,key:'FX',sheetId:'invalid'}]},'inputs');
  assert.equal(stale.visible(true).some(e=>e.row.alias==='FX'),false);
  assert.equal(stale.loaded(stale.root).references.length,4);
});

test('Excel lookup respects local name scope and verifies the range against direct relationships',async t=>{
  const previous=globalThis.Excel;
  t.after(()=>{globalThis.Excel=previous;});
  const lookups=[];
  let failed=false, syncs=0;
  const names=(scope,items)=>({getItemOrNullObject(name) {
    lookups.push([scope,name]);
    const area=items[name];
    return {load(){},isNullObject:!area,type:typeof area==='string'?'String':'Range',
      getRangeOrNullObject(){if(failed)throw Error('optional lookup failed');return area;}};
  }});
  const area=ref=>({
    worksheet:{name:ref.sheet,id:ref.sheetId},address:ref.sheet+'!'+ref.label,rowCount:1,columnCount:1,
    values:[[ref.numeric]],text:[[ref.value]],getCell(){return this;},load(){}
  });
  const inputs=source.related.map(area);
  const main={...area({...source,label:source.address}),formulas:[[source.formula]],
    getDirectPrecedents(){return {ranges:{items:inputs,load(){}}};}};
  main.worksheet.names=names('Summary',{FX:area(fx)});
  main.worksheet.load=()=>{};
  const work={getSelectedRanges:()=>({worksheet:main.worksheet,areas:{load(){},items:[main]}}),
    names:names('workbook',{FX:area(scale),Scale:area(scale)})};
  globalThis.Excel={run:fn=>fn({workbook:work,async sync(){syncs++;}})};
  let trace=await inspect('inputs');
  assert.equal(syncs,6,'two batched syncs across all referenced names');
  assert.deepEqual(lookups.map(item=>item[1]),['FX','FX','Scale','Scale']);
  assert.deepEqual(trace.names.map(t=>[t.key,t.sheet,t.address]),[['FX','Inputs','F4'],['SCALE','Ops','D5']]);
  assert.deepEqual(new TraceOutline(trace,'inputs').visible(true).slice(-2).map(e=>e.row.value),['2','10']);
  main.worksheet.names=names('Summary',{FX:'literal'});
  trace=await inspect('inputs');
  assert.deepEqual(trace.names.map(i=>i.key),['SCALE'],'a constant masks the global range');
  failed=true;
  trace=await inspect('inputs');
  assert.equal(trace.names,undefined);
  assert.equal(trace.related.length,4);
  failed=false;
  syncs=0;
  await assert.rejects(inspect('inputs',undefined,true,()=>syncs===5),/cancelled/i);
});

test('a named multi-cell area remains a single jump target with expandable children',()=>{
  const volume=input('Inputs','D5:D7',10);
  const view=new TraceOutline({...source,formula:'=SUM(Volumes)/Scale',related:[volume,scale],
    names:[{...volume,key:'VOLUMES',address:'$D$5:$D$7'},{...scale,key:'SCALE'}]},'inputs');
  const range=view.visible(true).find(item=>item.row.alias==='Volumes');
  assert.ok(range.expandable && !range.expanded);
  assert.equal(range.row.location,'Inputs!D5:D7');
  assert.equal(range.row.value,'3 cells');
  view.expand(range.row);
  assert.deepEqual(view.visible(true).filter(e=>e.parent===range.row).map(e=>e.row.ref.address),['D5','D6','D7']);
  assert.equal(view.loaded(view.root).references.length,2);
});
