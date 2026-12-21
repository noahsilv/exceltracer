import assert from 'node:assert/strict';
import test from 'node:test';
import { inspect, loadReferenceValues, selectReference, sheetHighlight, stillSelected, hasTraceChildren } from '../public/build/excel.js';
import { Navigator } from '../public/build/navigation.js';
import { TraceOutline, selectionSummary } from '../public/build/rows.js';

function mockExcel() {
  globalThis.Office = {context:{requirements:{isSetSupported:(name,version) =>
    name === 'ExcelApi' && version === '1.18'}}};
  let active;
  let selection;
  let nextError;
  const inputs = new Map(), dependents = new Map(), sheets = new Map(), cells = new Map();
  function cell(sheetId, address, value, formula = '', rows = 1, columns = 1) {
    if (!sheets.has(sheetId)) sheets.set(sheetId, {
      id: sheetId, name: sheetId, load() {}, activate() {},
      getRanges(a) {return selectionOf(a.split(',').map(v=>this.getRange(v)));},
      getRange(a) { const r = cells.get(sheetId + '!' + a); if (!r) throw Error('Missing cell'); return r; }
    });
    const key = sheetId + '!' + address;
    const result = {
      address: "'" + sheetId.replaceAll("'", "''") + "'!" + address,
      worksheet: sheets.get(sheetId), rowCount: rows, columnCount: columns,
      text: [[String(value)]], formulas: [[formula || value]], load() {},
      select() { active = this; selection = undefined; }, getCell() { return cells.get(sheetId + '!' + address.split(':')[0]); },
      getDirectPrecedents() { return related(inputs.get(key)); },
      getDirectDependents() { return related(dependents.get(key)); }
    };
    cells.set(key, result);
    return result;
  }
  function selectionOf(items) {
    return {worksheet:items[0].worksheet, areas:{items,load(){}}, select(){active=items[0];selection=items;}};
  }
  function related(items) {
    if (!items) nextError = Object.assign(Error('No links'), {code:'ItemNotFound'});
    return {ranges:{items:items || [], load() {}, getCount:()=>({value:items?.length || 0})}};
  }
  active = cell('Summary', 'B2', '1.50x', "='Cash Flow'!B4/Debt!B4");
  const cash = cell('Cash Flow','B4',150,'=B2-B3');
  const debt = cell('Debt','B4',100,'=B2+B3');
  const interest = cell('Debt','B2',25);
  const principal = cell('Debt','B3',75);
  inputs.set('Summary!B2',[cash,debt]);
  inputs.set('Debt!B4',[interest,principal]);
  dependents.set('Debt!B2',[debt]);
  globalThis.Excel = {run: fn => fn({
    workbook:{getSelectedRanges:() => selectionOf(selection || [active]), worksheets:{getItem:id => sheets.get(id)}},
    sync:async () => { if (nextError) { const error = nextError; nextError = undefined; throw error; } }
  })};
  return {cell, inputs, dependents, sheets, active:() => active, selected:()=>selection};
}

test('closing mid-inspection stops disjoint probes and never moves the grid to a stale target',async()=>{
  const mock=mockExcel();
  let requests=0;
  const addresses=Array.from({length:120},(_,i)=>'C'+(i+1));
  for (const address of addresses) {
    const cell=mock.cell('Summary',address,10);
    const get=cell.getDirectPrecedents;
    cell.getDirectPrecedents=()=>{requests++;return get();};
  }
  await assert.rejects(inspect('inputs',{sheetId:'Summary',address:addresses.join(',')},true,()=>requests>=3),/cancel/i);
  assert.equal(requests,3);
  assert.equal(mock.active().address,"'Summary'!B2");
});

test('disclosure checks count actual links without selecting cells or fetching their descendants',async()=>{
  const mock=mockExcel();
  const active=mock.active();
  mock.cell('Debt','Z1',5,'=2+3');
  const ref=address=>({sheetId:'Debt',address});
  assert.equal(await hasTraceChildren('inputs',ref('B2'),false),false);
  assert.equal(await hasTraceChildren('dependents',ref('B2'),false),true);
  assert.equal(await hasTraceChildren('inputs',ref('B4'),false),true);
  assert.equal(await hasTraceChildren('dependents',ref('B4'),false),false);
  assert.equal(await hasTraceChildren('inputs',ref('Z1'),false),false);
  assert.equal(await hasTraceChildren('inputs',ref('Z1'),true),true);
  assert.equal(await hasTraceChildren('inputs',ref('B3'),true),false);
  assert.equal(await hasTraceChildren('inputs',ref('Z2'),true),undefined);
  mock.dependents.set('Debt!B4',[]);
  assert.equal(await hasTraceChildren('dependents',ref('B4'),false),false);
  assert.equal(mock.active(),active);
});

test('walk Summary → Debt → interest, then restore both cells and the original mode',async () => {
  const mock = mockExcel();
  const nav = new Navigator(inspect);
  await nav.refresh('inputs');
  assert.equal(nav.current.value,'1.50x');
  assert.deepEqual(nav.current.related.map(row => [row.sheet,row.label,row.value]),[
    ['Cash Flow','B4','150'],['Debt','B4','100']
  ]);
  await nav.jump(nav.current.related[1]);
  await nav.jump(nav.current.related[0]);
  assert.equal(mock.active().address,"'Debt'!B2");
  assert.equal(nav.current.total,0);
  await nav.refresh('dependents');
  assert.equal(nav.current.related[0].label,'B4');
  await nav.back();
  assert.equal(nav.mode,'inputs');
  assert.equal(nav.current.value,'100');
  await nav.back();
  assert.equal(mock.active().address,"'Summary'!B2");
  assert.equal(nav.canGoBack,false);
});

test('groups a large range and opens only its first cell on a sheet with punctuation',async () => {
  const mock = mockExcel();
  const name = "Bank's! Inputs";
  mock.cell(name,'A1',987);
  mock.inputs.set('Summary!B2',[mock.cell(name,'A1:A50000',987,'',50000)]);
  const trace = await inspect('inputs');
  assert.deepEqual(trace.related[0],{
    sheetId:name,sheet:name,address:'A1',label:'A1:A50000',value:'First cell A1 · 987'
  });
  assert.equal((await inspect('inputs',trace.related[0])).value,'987');
});

test('manual selection starts a fresh trail; failed navigation preserves history',async () => {
  const mock = mockExcel();
  const nav = new Navigator(inspect);
  await nav.refresh('inputs');
  await nav.jump(nav.current.related[1]);
  await assert.rejects(nav.jump({sheetId:'Debt',address:'Z99'}), /Missing cell/);
  assert.equal(nav.canGoBack,true);
  assert.equal(nav.current.value,'100');
  mock.sheets.get('Cash Flow').getRange('B4').select();
  await nav.refresh('inputs');
  assert.equal(nav.canGoBack,false);
});

test('limits previews and propagates permission errors instead of reporting zero links',async () => {
  const mock = mockExcel();
  mock.inputs.set('Summary!B2',Array.from({length:101}, (_,i)=> mock.cell('Inputs','A'+(i+1),i)));
  const result = await inspect('inputs');
  assert.equal(result.related.length,101);
  assert.deepEqual(result.related[100],{sheetId:'Inputs',sheet:'Inputs',address:'A101',label:'A101',value:''});
  assert.equal(result.total,101);
  mock.active().getDirectPrecedents = () => {throw Object.assign(Error('Access denied'),{code:'AccessDenied'});};
  await assert.rejects(inspect('inputs'), /Access denied/);
});

test('preview activates the reference sheet, selects the whole range and scrolls to its first cell',async()=>{
  const calls=[];
  const first={load(){},text:[['25']],formulas:[['=A1+1']],left:340,top:710,width:60,height:16};
  const sheet={activate(){calls.push('activate');},getRange(address){
    assert.equal(address,'H40:H80');
    return {getCell(r,c){assert.deepEqual([r,c],[0,0]);return first;},select(){calls.push('select');}};
  }};
  globalThis.Office={context:{requirements:{isSetSupported:()=>true}}};
  globalThis.Excel={run:fn=>fn({workbook:{
    worksheets:{getItem(id){assert.equal(id,'debt-id');return sheet;}},
    application:{activeWindow:{scrollIntoView(...args){calls.push(args);}}}
  },sync:async()=>{calls.push('sync');}})};
  assert.deepEqual(await selectReference({sheetId:'debt-id',address:'H40:H80'}),{value:'25',formula:'=A1+1'});
  assert.deepEqual(calls,['activate','select','sync',[340,710,60,16],'sync']);
});

test('returning a level remembers which cross-sheet sibling was followed',async()=>{
  const mock=mockExcel();
  const nav=new Navigator(inspect);
  await nav.refresh('inputs');
  await nav.jump(nav.current.related[1]);
  const via=await nav.back(false);
  assert.deepEqual(via,{sheetId:'Debt',address:'B4'});
  assert.equal(nav.current.sheet,'Summary');
  // The pane resumes its preview on Debt without briefly selecting Summary.
  assert.equal(mock.active().worksheet.id,'Debt');
});

test('prefetch missing single cells in one batch without reading blocks, stale sheets or later pages',async()=>{
  const mock=mockExcel();
  const ref=address=>({sheetId:'Debt',address});
  const list=[{ref:ref('B2')},{ref:ref('B3')},{ref:ref('A1:A100000')},{ref:ref('Z1'),value:'already read'}];
  while(list.length<100) list.push({});
  list.push({ref:ref('B4')});
  const active=mock.active();
  let batches=0;
  const run=globalThis.Excel.run;
  globalThis.Excel.run=fn=>run(ctx=>fn({...ctx,async sync(){batches++;await ctx.sync();}}));
  await loadReferenceValues(list);
  assert.deepEqual(list.slice(0,4).map(row=>row.value),['25','75',undefined,'already read']);
  assert.equal(list[100].value,undefined);
  assert.equal(batches,1);
  assert.equal(mock.active(),active);
  await loadReferenceValues([{ref:{sheetId:'deleted',address:'A1'}}]);
  assert.equal(mock.active(),active);
});

test('disjoint trace keeps every source, ignores empty branches and restores the original selection', async () => {
  const mock = mockExcel();
  const debt = mock.sheets.get('Debt'), summary = mock.sheets.get('Summary').getRange('B2');
  mock.cell('Debt','C8',7);
  mock.dependents.set('Debt!B3',[debt.getRange('B4'),summary]);
  debt.getRanges('B2,C8,B3').select();
  const nav = new Navigator(inspect);
  await nav.refresh('dependents');
  assert.equal(nav.current.address,'B2,C8,B3');
  assert.deepEqual(nav.current.related.map(r=>[r.sheet,r.label]),[['Debt','B4'],['Summary','B2']]);
  await nav.jump(nav.current.related[1]);
  await nav.back();
  assert.deepEqual(mock.selected().map(r=>r.address),["'Debt'!B2","'Debt'!C8","'Debt'!B3"]);
});

test('highlight keeps whole areas on one sheet, never overwrites formats, and detects manual moves',async()=>{
  const mock=mockExcel();
  const debt=mock.sheets.get('Debt');
  const cell=debt.getRange('B2');
  const style={fill:'pink',bold:true,border:'blue',rules:['B2>0']};
  Object.defineProperty(cell,'format',{get(){throw Error('format access');}});
  Object.defineProperty(cell,'conditionalFormats',{get(){throw Error('rule access');}});
  cell.style=structuredClone(style);
  mock.cell('Debt','D8',8);
  mock.inputs.set('Summary!B2',[cell,mock.cell('Debt','D8:D20',8,'',13),mock.sheets.get('Cash Flow').getRange('B4')]);
  const trace=await inspect('inputs');
  const highlight=sheetHighlight(trace,trace,true);
  assert.deepEqual(highlight,{sheetId:'Debt',sheet:'Debt',address:'B2,D8:D20',count:2,firstOnly:false});
  assert.equal(sheetHighlight(trace,trace.related[2],true).address,'B4');
  assert.equal(sheetHighlight({...trace,related:[]},trace,true),undefined);
  await selectReference(highlight);
  assert.equal(await stillSelected({...highlight,address:'$D$8:$D$20,$B$2'}),true);
  await selectReference(trace);
  assert.equal(await stillSelected(highlight),false);
  assert.deepEqual(cell.style,style);
});

test('ExcelApi 1.13–1.17 can inspect disjoint inputs but only select the first area',async()=>{
  const mock=mockExcel();
  globalThis.Office.context.requirements.isSetSupported=(name,version)=>{
    if(name==='ExcelApi') assert.equal(version,'1.18');
    return false;
  };
  const ref={sheetId:'Debt',address:'B2,B3'};
  const trace=await inspect('dependents',ref);
  assert.equal(trace.address,ref.address);
  assert.equal(mock.selected(),undefined);
  assert.equal(mock.active().address,"'Debt'!B2");
  await selectReference({...ref,address:'B3,B2'});
  assert.equal(mock.selected(),undefined);
  assert.equal(mock.active().address,"'Debt'!B3");
  const group=sheetHighlight(await inspect('inputs',{...ref,address:'B4'}),ref,false);
  assert.deepEqual(group,{sheetId:'Debt',sheet:'Debt',address:'B2',count:1,firstOnly:true});
});

for (const mode of ['inputs','dependents']) test('overlapping '+mode+' from separate cells share a result and restore the opening selection',async()=>{
  const mock=mockExcel();
  const source=mock.sheets.get('Debt');
  mock.cell('Debt','C8',7);
  for (let i=2;i<=7;i++) mock.cell('Report','B'+i,10*i);
  const shared=mock.cell('Other','B2',450);
  const low=mock.cell('Report','B2:B5',20,'',4);
  const high=mock.cell('Report','B4:B7',40,'',4);
  const merged=mock.cell('Report','B2:B7',20,'',6);
  mock[mode].set('Debt!B2',[low,shared]);
  mock[mode].set('Debt!B3',[high,shared]);
  source.getRanges('B2,C8,B3').select();
  const nav=new Navigator(inspect);
  await nav.refresh(mode);
  const trace=nav.current;
  assert.equal(trace.address,'B2,C8,B3');
  assert.equal(trace.value,'3 cells');
  assert.equal(trace.total,2);
  assert.deepEqual(trace.selection,{links:7,sheets:2});
  assert.equal(selectionSummary(trace,mode),'7 direct '+(mode==='inputs'?'precedents':'dependents')+' · 2 sheets');
  assert.deepEqual(trace.related.map(r=>[r.sheet,r.label]),[['Report','B2:B7'],['Other','B2']]);
  assert.equal(trace.related[1].value,'450');
  const tree=new TraceOutline(trace,mode);
  const [root,group]=tree.visible(false);
  assert.equal(root.row.info,'Source');
  assert.equal(group.row.value,'6 cells');
  assert.ok(group.expandable);
  const highlight=sheetHighlight(trace,group.row.ref,true);
  assert.equal(highlight.address,'B2:B7');
  await selectReference(highlight);
  assert.equal(mock.active(),merged);
  assert.ok(await stillSelected({sheetId:'Report',address:'B4:B7,B2:B5'}));
  tree.expand(group.row);
  const leaves=tree.visible(false).slice(2,8).map(entry=>entry.row);
  await loadReferenceValues(leaves);
  assert.deepEqual(leaves.map(r=>r.value),['20','30','40','50','60','70']);
  await nav.jump(leaves[3].ref);
  assert.equal(mock.active().address,"'Report'!B5");
  await nav.back();
  assert.deepEqual(mock.selected().map(r=>r.address),["'Debt'!B2","'Debt'!C8","'Debt'!B3"]);
  assert.equal(nav.current.selection.links,7);
});

test('a block source handles zero, one and overlapping rectangular links without filling gaps',async()=>{
  const mock=mockExcel();
  const source=mock.cell('Summary','A1:B2',1,'',2,2);
  source.select();
  const empty=await inspect('inputs');
  assert.equal(empty.value,'4 cells');
  assert.equal(selectionSummary(empty,'inputs'),'No direct precedents');
  const first=mock.cell('Data','C2',23);
  mock.inputs.set('Summary!A1:B2',[first]);
  assert.equal(selectionSummary(await inspect('inputs'),'inputs'),'1 direct precedent');
  mock.cell('Data','D3',41);
  mock.inputs.set('Summary!A1:B2',[
    mock.cell('Data','C2:E4',23,'',3,3), mock.cell('Data','D3:F5',41,'',3,3)
  ]);
  const trace=await inspect('inputs');
  assert.equal(trace.selection.links,14);
  assert.equal(sheetHighlight(trace,trace,true).address,'C2:E2,C3:F4,D5:F5');
  assert.equal(sheetHighlight(trace,trace,false).address,'C2:E2');
  const outline=new TraceOutline(trace,'inputs');
  outline.toggleAll(false);
  const leaves=outline.visible(false).filter(e=>e.depth===2).map(e=>e.row.ref.address);
  assert.equal(leaves.length,14);
  assert.equal(new Set(leaves).size,14);
  assert.ok(!leaves.includes('C5') && !leaves.includes('F2'));
  assert.equal(mock.active(),source);
});

test('newly split singleton rows read their own values, including a value below the original first cell',async()=>{
  const mock=mockExcel();
  mock.cell('Summary','B2:C2',1,'',1,2).select();
  for (let r=1;r<=3;r++) mock.cell('Report','A'+r,100*r);
  mock.dependents.set('Summary!B2:C2',[mock.cell('Report','A1:A3',100,'',3),mock.cell('Report','B2',9)]);
  const trace=await inspect('dependents');
  assert.deepEqual(trace.related.map(r=>r.label),['A1','A2:B2','A3']);
  const outline=new TraceOutline(trace,'dependents');
  const rows=outline.visible(false).slice(1).map(e=>e.row);
  await loadReferenceValues(rows);
  assert.deepEqual(rows.map(r=>r.value),['100','2 cells','300']);
});

test('a result range equal to the source still expands. Repeated single cells remain circular',async()=>{
  const mock=mockExcel();
  const source=mock.cell('Debt','B2:B3',25,'',2);
  source.select();
  const debt=mock.sheets.get('Debt');
  mock.dependents.set('Debt!B2:B3',[debt.getRange('B2'),debt.getRange('B3')]);
  const tree=new TraceOutline(await inspect('dependents'),'dependents');
  const group=tree.visible(false)[1];
  assert.ok(group.expandable && !group.circular);
  tree.expand(group.row);
  const child=tree.visible(false)[2].row;
  assert.equal(child.ref.address,'B2');
  mock.dependents.set('Debt!B2',[debt.getRange('B2')]);
  tree.attach(await inspect('dependents',child.ref,false),child);
  const repeated=tree.visible(false)[3];
  assert.ok(repeated.circular && !repeated.expandable);
});
