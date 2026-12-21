import assert from 'node:assert/strict';
import test from 'node:test';
import {mapKind, palette, toggleMap} from '../public/build/map.js';
import {expression} from '../public/build/expression.js';
import {TraceOutline, traceTree} from '../public/build/rows.js';

test('map classifications use relative formula patterns and quoted strings',()=>{
  const f='=RC[-1]*R2C';
  assert.equal(mapKind(f,f,'','Double'),'across');
  assert.equal(mapKind(f,'',f,'Double'),'down');
  assert.equal(mapKind(f,f,f,'Double'),'both');
  assert.equal(mapKind(f,'','','Double'),'unique');
  assert.equal(mapKind("='[Prior.xlsx]Budget'!RC",'','','Double'),'external');
  assert.equal(mapKind("='Debt'!RC",'','','Double'),'sheet');
  assert.equal(mapKind("=R[-1]C-'Debt'!RC",'','','Double'),'sheet');
  assert.equal(mapKind("=Table1[Sales]-Debt!RC",'','','Double'),'sheet');
  assert.equal(mapKind("=RC-[Prior.xlsx]Debt!RC",'','','Double'),'external');
  assert.equal(mapKind('="Book!X"','','','String'),'constant');
  assert.equal(mapKind('','','','Empty'),undefined);
});

test('tree retains formula spans, nested IF argument roles and quoted punctuation',()=>{
  const formula='=IF(B5>0,SUM(\'O\'\'Brien, Inc.\'!$B$2,C3)/B5,"a,b")';
  const part=expression(formula);
  assert.equal(part.text,'IF');
  assert.equal(part.children[1].role,'When true');
  assert.equal(part.children[1].text,'/');
  const ref=part.children[1].children[0].children[0];
  assert.equal(formula.slice(ref.start,ref.end),"'O''Brien, Inc.'!$B$2");
  assert.equal(part.children[2].text,'"a,b"');
  assert.equal(expression('=IF(B2,,3)').children[1].text,'(omitted)');
});

test('table header escapes retain following arguments and original spans',()=>{
  for (const field of ["Cost '#","Cost ']", "Owner''s Name","Owner's Name","A'[@B", "C{D", 'A, "quoted"']) {
    const table="Table1["+field+"]", formula='=SUM('+table+',B1)+B2';
    const root=expression(formula);
    assert.equal(root.text,'+',formula);
    assert.equal(root.children[1].text,'B2');
    const sum=root.children[0];
    assert.deepEqual(sum.children.map(arg=>arg.text),[table,'B1']);
    for (const arg of sum.children) assert.equal(formula.slice(arg.start,arg.end),arg.text);
  }
  assert.equal(expression('=SUM(T[bad,B1)+B2').children,undefined);
});

test('Excel error literals and decimal exponents stay whole without swallowing real operators',()=>{
  for (const atom of ['#N/A','#DIV/0!','.2E-5','.2e+7']) {
    const formula='=IFERROR('+atom+',A1)/B2';
    const root=expression(formula);
    assert.equal(root.text,'/');
    const first=root.children[0].children[0];
    assert.equal(first.text,atom);
    assert.equal(formula.slice(first.start,first.end),atom);
    assert.equal(first.children,undefined);
  }
  assert.equal(expression('=A1#/B1').text,'/');
  assert.equal(expression('=NameE-2').text,'-');
});

test('a long formula keeps every original reference span and no duplicate fallback rows',()=>{
  const names=Array.from({length:1200},(_,i)=>'A'+(i+1));
  const formula='='+names.join('+');
  const trace={sheetId:'s',sheet:'Debt',address:'D2',value:'0',formula,total:1,
    related:[{sheet:'Debt',sheetId:'s',address:'A1',label:'A1:A1200',value:'block'}]};
  const list=new TraceOutline(trace,'inputs');
  const refs=list.loaded(list.root).references;
  assert.equal(refs.length,names.length);
  assert.deepEqual(refs.map(({part})=>formula.slice(part.start,part.end)),names);
  assert.equal(list.visible(true).length,names.length+1);
  assert.deepEqual(list.visible(true).slice(1).map(e=>e.row.ref.address),names);
  assert.ok(list.visible(true).slice(2).every(e=>e.depth===1 && e.row.operator==='+'));
  const cells=names.map(label=>({sheet:'Debt',sheetId:'s',address:label,label,value:label})).reverse();
  const individual=new TraceOutline({...trace,related:cells,total:cells.length},'inputs');
  assert.deepEqual(individual.loaded(individual.root).references.map(ref=>ref.value),names);
});

test('a reference inside 64 nested Excel functions retains its span',()=>{
  const formula='='+'ABS('.repeat(64)+"'Cash Flow'!B4"+')'.repeat(64);
  let part=expression(formula);
  for (let depth=0;depth<64;depth++) part=part.children[0];
  assert.equal(formula.slice(part.start,part.end),"'Cash Flow'!B4");
});

test('a long mixed expression preserves signs, quoted operators, exponents and precedence',()=>{
  const formula=`=A1-B2+C3*D4-SUM(E5,F6)+1E-5-(-G7)+'North+South'!H8-I9+J10/-2`;
  const chain=expression(formula);
  assert.equal(chain.text,'Expression');
  assert.deepEqual(chain.children.map(item=>item.role),[undefined,'-','+','-','+','-','+','-','+']);
  assert.deepEqual(chain.children.map(item=>formula.slice(item.start,item.end)),
    ['A1','B2','C3*D4','SUM(E5,F6)','1E-5','(-G7)',"'North+South'!H8",'I9','J10/-2']);
  assert.equal(chain.children[2].text,'*');
  assert.equal(chain.children.at(-1).text,'/');
  assert.deepEqual(expression('=1.0E+15 + -2').children.map(item=>item.text),['1.0E+15','-']);
});

test('references inside a merged dependency area point to each actual cell',()=>{
  const t={sheetId:'s',sheet:'Debt',address:'D2',value:'100',formula:'=B2+B3',total:1,
    related:[{sheet:'Debt',sheetId:'s',address:'B2',label:'B2:B3',value:'block'}]};
  const root=traceTree(t,'inputs');
  assert.equal(root.children.length,1);
  assert.deepEqual(root.children[0].children.map(r=>r.ref.address),['B2','B3']);
});

test('disclosures are specific to the current trace, real children and formula tree mode',()=>{
  const items=['B1','C1'];
  const make=(address,formula)=>({address,sheet:'Home',sheetId:'s',formula,value:'5',
    related:address==='A1'?items.map(label=>({label,address:label,sheet:'Home',sheetId:'s',value:'5'})):[]});
  const trace=make('A1','=B1+C1');
  const outline=new TraceOutline(trace,'inputs');
  const [,b,c]=outline.visible(false).map(entry=>entry.row);
  const flags=view=>view.visible(false).map(entry=>entry.expandable);
  assert.deepEqual(flags(outline),[true,false,false]);
  assert.equal(outline.disclosure(b,false),undefined);
  outline.remember(b,false,false);
  outline.remember(c,false,true);
  assert.deepEqual(flags(outline),[true,false,true]);
  assert.equal(outline.disclosure(b,true),undefined);
  outline.attach(make('B1','=2+3'),b);
  assert.equal(outline.disclosure(b,true),true);
  assert.equal(outline.disclosure(b,false),false);
  outline.attach(make('C1',''),c);
  assert.deepEqual(flags(outline),[true,false,false]);
  assert.deepEqual(flags(new TraceOutline(trace,'inputs')),[true,false,false]);
  assert.deepEqual(flags(new TraceOutline(make('B1',''),'dependents')),[false]);
});

test('inline expansion keeps shared references independent and stops only circular paths',()=>{
  function make(address,...links) {
    return {sheet:'Sheet',sheetId:'s',address,formula:'',value:'1',total:links.length,
      related:links.map(label=>({sheet:'Sheet',sheetId:'s',address:label,label,value:'1'}))};
  }
  const outline=new TraceOutline(make('A1','B1','C1'),'dependents');
  const [,b,c]=outline.visible(false).map(e=>e.row);
  const dViaB=outline.attach(make('B1','D1'),b).references[0];
  const dViaC=outline.attach(make('C1','D1'),c).references[0];
  outline.attach(make('D1','$A$1'),dViaB);
  const all=outline.visible(false);
  assert.deepEqual(all.map(e=>e.row.ref.address),['A1','B1','D1','$A$1','C1','D1']);
  assert.equal(all[3].circular,true);
  assert.equal(all[3].expandable,false);
  assert.equal(all[5].circular,false);
  assert.equal(all[5].expandable,true);
  assert.equal(all[5].row,dViaC);
  assert.equal(all[3].branch.root,dViaB);
  outline.collapse(b);
  assert.deepEqual(outline.visible(false).map(e=>e.row.ref.address),['A1','B1','C1','D1']);
  outline.expand(b);
  assert.equal(outline.visible(false)[2].row,dViaB);
});

test('expression components and direct references keep their own formulas and parent rows',()=>{
  const ref=label=>({sheet:'Debt',sheetId:'s',address:label,label,value:'1'});
  const outline=new TraceOutline({sheetId:'s',sheet:'Debt',address:'E1',formula:'=B1+C1',
    related:[ref('B1'),ref('C1')],total:2,value:'2'},'inputs');
  const b=outline.visible(false)[1].row;
  const branch=outline.attach({sheetId:'s',sheet:'Debt',address:'B1',formula:'=D1*2',
    related:[ref('D1')],total:1,value:'1'},b);
  assert.deepEqual(outline.visible(false).map(e=>e.row.title),['E1','B1','D1','C1']);
  const expression=outline.visible(true);
  assert.deepEqual(expression.map(e=>e.row.title),['E1','B1','D1','2','C1']);
  assert.equal(expression[2].parent,b);
  assert.equal(expression[2].branch,branch);
  assert.equal(expression[3].parent,b);
  assert.equal(expression[3].row.operator,'*');
  assert.equal(expression[4].row.operator,'+');
  outline.collapse(b);
  assert.deepEqual(outline.visible(true).map(e=>e.row.title),['E1','B1','C1']);
  outline.expand(b);
  assert.deepEqual(outline.visible(false).map(e=>e.row.title),['E1','B1','D1','C1']);
});

function traceOf(sheet,labels,formula='') {
  return {sheetId:'summary',sheet:'Summary',address:'D2',value:'10',formula,total:labels.length,
    related:labels.map(label=>({sheetId:sheet,sheet,address:label.split(':')[0],label,value:'1'}))};
}

test('lists stay flat through ten links and consolidate without inventing a rectangle',()=>{
  const labels=Array.from({length:10},(_,i)=>'A'+(i+1));
  const trace=traceOf('Debt',labels);
  const short=new TraceOutline(trace,'dependents');
  assert.deepEqual(short.visible(false).slice(1).map(e=>e.row.ref.address),labels);
  trace.related.push(...traceOf("Team's! costs",['B8','B10']).related,...traceOf('Other',['D4']).related);
  trace.total=trace.related.length;
  const large=new TraceOutline(trace,'dependents');
  const [,debt,costs,other]=large.visible(false);
  assert.equal(debt.row.title,'A1:A10');
  assert.equal(debt.row.value,'10 cells');
  assert.equal(costs.row.title,'Links');
  assert.equal(costs.row.value,'2 refs');
  assert.equal(costs.row.location,"Team's! costs");
  assert.equal(costs.row.ref,undefined);
  assert.equal(other.row.ref.address,'D4');
  assert.equal(large.listAction(false),'Expand all');
  large.expand(costs.row);
  assert.deepEqual(large.visible(false).slice(3,5).map(e=>e.row.ref.address),['B8','B10']);
  assert.equal(large.visible(false)[3].parent,costs.row);
  large.toggleAll(false);
  assert.equal(large.visible(false).length,16);
  assert.equal(large.listAction(false),'Collapse all');
  large.toggleAll(false);
  assert.deepEqual(large.visible(false).map(e=>e.row),[large.root,debt.row,costs.row,other.row]);
});

test('the formula view retains direct references, distinct counts and parsed order',()=>{
  const labels=Array.from({length:12},(_,i)=>'C'+(i+1));
  const formula='=SUM('+labels.concat('$C$1').join(',')+')';
  const trace=traceOf('Summary',['C1:C12'],formula);
  const outline=new TraceOutline(trace,'inputs');
  const header=outline.visible(false)[1].row;
  assert.equal(header.title,'C1:C12');
  assert.equal(header.value,'12 cells');
  assert.equal(outline.visible(true).length,15);
  outline.toggleAll(false);
  assert.deepEqual(outline.visible(false).slice(2).map(e=>e.row.ref.address),labels);
  assert.equal(outline.visible(false)[2].row,outline.visible(true)[2].row);
  outline.toggleAll(true);
  assert.equal(outline.visible(true).length,2);
  assert.equal(outline.visible(false).length,14);
  outline.toggleAll(true);
  assert.equal(outline.visible(true).length,15);
});

test('range expansion is lazy, exact across Z and AA, and individual cells can be traced',()=>{
  const outline=new TraceOutline(traceOf("O'Brien",['$Z$8:$AA$9']),'inputs');
  const range=outline.visible(false)[1];
  assert.equal(range.row.group.members,undefined);
  assert.equal(range.row.value,'4 cells');
  outline.expand(range.row);
  const members=outline.visible(false).slice(2);
  assert.deepEqual(members.map(e=>e.row.ref.address),['Z8','AA8','Z9','AA9']);
  assert.ok(members.every(e=>e.parent===range.row && e.branch.root===outline.root));
  const child=members[0].row;
  assert.equal(child.location,"O'Brien!Z8");
  outline.attach({...traceOf('Inputs',['D1']),sheet:"O'Brien",sheetId:"O'Brien",address:'Z8'},child);
  assert.equal(outline.visible(false)[3].row.location,'Inputs!D1');
  outline.collapse(range.row);
  assert.equal(outline.visible(false).length,2);
  outline.expand(range.row);
  assert.equal(outline.visible(false)[3].branch.root,child);
});

test('a grouped branch keeps its siblings, reference order and parent highlight scope',()=>{
  const outline=new TraceOutline(traceOf('Inputs',['A1','B1']),'inputs');
  const [,first,last]=outline.visible(false);
  const cells=Array.from({length:103},(_,i)=>'C'+(i+1));
  const nested=traceOf('Inputs',cells,'=SUM('+cells.join(',')+')');
  nested.related[102].value='';
  const branch=outline.attach({...nested,sheet:'Inputs',sheetId:'Inputs',address:'A1'},first.row);
  const compact=outline.visible(false);
  assert.deepEqual(compact.map(e=>e.row.title),['D2','A1','C1:C103','B1']);
  assert.equal(compact[1].owner,first.branch);
  assert.equal(compact[1].branch,branch);
  assert.equal(compact[2].owner,branch);
  outline.expand(compact[2].row);
  const full=outline.visible(false);
  assert.equal(full.at(-1).row,last.row);
  assert.equal(full.at(-2).row.location,'Inputs!C103');
  assert.equal(full.at(-2).row.value,undefined,'Unfetched values must load when their page opens');
  assert.equal(full.at(-2).parent,compact[2].row);
  outline.toggleAll(false);
  assert.deepEqual(outline.visible(false).map(e=>e.row.title),['D2','A1','B1']);
  outline.toggleAll(false);
  assert.deepEqual(outline.visible(false).map(e=>e.row),full.map(e=>e.row));
});

test('whole rows and columns split into exact bounded blocks without allocating the full grid',()=>{
  for (const [label,first,last] of [['$B:$B','B1','B1048576'],['$4:$4','A4','XFD4'],['A1:XFD1048576','A1','XFD1048576']]) {
    const outline=new TraceOutline(traceOf('Inputs',[label]),'dependents');
    const group=outline.visible(false)[1].row.group;
    assert.equal(group.members,undefined);
    outline.toggleAll(false);
    assert.ok(group.members.length<=100);
    assert.equal(group.members[0].ref.address.split(':')[0],first);
    assert.equal(group.members.at(-1).ref.address.split(':').at(-1),last);
    let member=group.members.at(-1);
    for(let level=0;member.group;level++) {
      assert.ok(level<10);
      assert.equal(member.group.members,undefined);
      outline.expand(member);
      assert.ok(member.group.members.length<=1000);
      member=member.group.members.at(-1);
    }
    assert.equal(member.ref.address,last);
    outline.toggleAll(false);
    assert.equal(outline.visible(false).length,2);
  }
});

test('bulk expansion bounds generated cells and leaves further blocks available on demand',()=>{
  const areas=Array.from('ABCDEFGHIJKL',c=>c+'1:'+c+'1000');
  const outline=new TraceOutline(traceOf('Inputs',areas),'inputs');
  outline.toggleAll(false);
  assert.equal(outline.visible(false).length,5014);
  const last=outline.visible(false).at(-1);
  assert.equal(last.row.location,'Inputs!L1:L1000');
  assert.equal(last.expanded,false);
  outline.expand(last.row);
  assert.equal(outline.visible(false).at(-1).row.location,'Inputs!L1000');
  outline.toggleAll(false);
  assert.equal(outline.visible(false).length,2);
  const header=outline.visible(false)[1].row;
  outline.expand(header);
  assert.equal(outline.visible(false).length,14);
  outline.collapse(header);
  const target=last.row.group.members[8];
  assert.ok(outline.reveal(target,false));
  assert.equal(outline.visible(false).find(e=>e.row===target).row.location,'Inputs!L9');
});

test('Excel merged ranges are counted once only when the formula covers the whole area',()=>{
  function links(formula,label) {
    const sheet='Summary';
    const outline=new TraceOutline({...traceOf(sheet,[label],formula),sheetId:sheet,address:'Z2'},'inputs');
    return outline.loaded(outline.root).references.map(r=>r.ref.address);
  }
  assert.deepEqual(links('=SUM(A1:A3,A4:A6)','A1:A6'),['A1:A3','A4:A6']);
  assert.deepEqual(links('=SUM(A1:B2,C1:C2)','A1:C2'),['A1:B2','C1:C2']);
  assert.deepEqual(links('=SUM(A1:B2,B1:C2)','A1:C2'),['A1:B2','B1:C2']);
  assert.deepEqual(links('=SUM(A1:B2,A1:B2,NamedInput)','A1:C2'),['A1:B2','A1:C2']);
  assert.deepEqual(links('=SUM(A:A,B:B)','A:B'),['A:A','B:B']);
  assert.deepEqual(links('=SUM(A1:A2,A4,NamedInput)','A1:A4'),['A1:A2','A4','A1:A4']);
});

test('negative references keep the formula span and repeated ranges each expand in formula view',()=>{
  const formula="=-'Cash Flow'!$B$3";
  const outline=new TraceOutline(traceOf('Cash Flow',['B3'],formula),'inputs');
  const ref=outline.loaded(outline.root).references[0];
  assert.ok(ref.part);
  assert.equal(formula.slice(ref.part.start,ref.part.end),"'Cash Flow'!$B$3");
  const twice=new TraceOutline(traceOf('Summary',['B1:B2'],'=SUM(B1:B2,B1:B2)'),'inputs');
  assert.equal(twice.visible(false).length,2);
  const ranges=twice.visible(true).filter(e=>e.row.group?.kind==='range');
  assert.equal(ranges.length,2);
  twice.expand(ranges[1].row);
  assert.deepEqual(twice.visible(true).slice(-2).map(e=>e.row.ref.address),['B1','B2']);
});

test('bulk toggle reopens a previously traced cell within a range',()=>{
  const outline=new TraceOutline(traceOf('Inputs',['B1:B2']),'inputs');
  const range=outline.visible(false)[1].row;
  outline.expand(range);
  const b=outline.visible(false)[2].row;
  outline.attach({...traceOf('Other',['C7']),sheet:'Inputs',sheetId:'Inputs',address:'B1'},b);
  assert.equal(outline.visible(false).length,5);
  outline.toggleAll(false);
  assert.equal(outline.visible(false).length,2);
  outline.toggleAll(false);
  assert.deepEqual(outline.visible(false).map(e=>e.row.title),['D2','B1:B2','B1','C7','B2']);
});

test('Map clears interleaved rules bottom up when Excel renumbers their priorities', async t=>{
  const old=globalThis.Excel;
  t.after(()=>{globalThis.Excel=old;});
  const marker='="FormulaTrace.Map.030c881e"="FormulaTrace.Map.030c881e"';
  const remaining=['=A1>0',marker,'=A1>3',marker,'=A1>5',marker,'=A1>7'];
  const deleted=[];
  const formats={
    load(properties){assert.match(properties,/priority/);},
    get items(){
      return remaining.map((formula,priority)=>({type:'Custom',priority,
        custom:{rule:{formula,load(){}}},delete(){deleted.push(remaining.splice(priority,1)[0]);}}));
    }
  };
  const sheet={name:'Test',load(){},getRange:()=>({conditionalFormats:formats})};
  globalThis.Excel={run:fn=>fn({workbook:{worksheets:{getActiveWorksheet:()=>sheet}},sync:async()=>{}})};
  assert.match(await toggleMap(),/removed/);
  assert.deepEqual(deleted,[marker,marker,marker]);
  assert.deepEqual(remaining,['=A1>0','=A1>3','=A1>5','=A1>7']);
});

test('two toggles remove only our rules and skip disabled colors', async()=>{
  const prior={type:'Custom',custom:{rule:{formula:'=B2>0',load(){}}},delete(){assert.fail('User rule removed');}};
  const all=[prior], applied=[];
  const mockSheet={
    name:'Map example',load(){},getRange(){return {conditionalFormats:{items:all,load(){}}};},
    getUsedRangeOrNullObject(){return {rowIndex:2,columnIndex:1,rowCount:2,columnCount:4,load(){}};},
    getRangeByIndexes(){return {load(){},formulasR1C1:[['=RC[-1]','=RC[-1]',42,'=RC[-1]'],['=RC[-1]','=RC[-1]','','=RC[-1]']],
      valueTypes:[['Double','Double','Double','Double'],['Double','Double','Empty','Double']],
      getSpecialCellsOrNullObject(){return {areas:{load(){},items:[{rowIndex:2,columnIndex:1,rowCount:2,columnCount:2},{rowIndex:2,columnIndex:4,rowCount:2,columnCount:1}]}};}
    };},
    getRanges(addr){return {conditionalFormats:{add(){const f={type:'Custom',custom:{rule:{load(){}},format:{fill:{},font:{}}},delete(){all.splice(all.indexOf(f),1);}};all.push(f);applied.push([addr,f]);return f;}}};}
  };
  globalThis.Excel={run:fn=>fn({workbook:{worksheets:{getActiveWorksheet:()=>mockSheet}},sync:async()=>{}})};
  assert.match(await toggleMap({number:''}),/Mapped 6 cells/);
  assert.equal(applied.find(([addr])=>addr==='C4')[1].custom.format.fill.color,palette.both[1]);
  assert.match(await toggleMap(),/removed/);
  assert.deepEqual(all,[prior]);
});

test('a partially resolved formula still exposes the entire Excel-reported dependency block',async()=>{
  const {referenceRows}=await import('../public/build/rows.js');
  const root=traceTree({sheetId:'s',sheet:'Debt',address:'D2',value:'100',formula:'=B2+OtherInputs',total:1,
    related:[{sheet:'Debt',sheetId:'s',address:'B2',label:'B2:B7',value:'25'}]},'inputs');
  assert.deepEqual(referenceRows(root).map(row=>row.ref.address),['B2','B2:B7']);
});
