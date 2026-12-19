import assert from 'node:assert/strict';
import test from 'node:test';
import { toggleMap, palette } from '../public/build/map.js';

const rect=(rowIndex,columnIndex,rowCount=1,columnCount=1)=>({rowIndex,columnIndex,rowCount,columnCount});
function fixture(t,{used,number=[],formula=[],oversized=false,stopOnWrite=false}) {
  const old=globalThis.Excel;
  t.after(()=>{globalThis.Excel=old;});
  const retained={type:'Custom',priority:1,custom:{rule:{formula:'=C2>0',load(){}}},delete(){assert.fail('deleted an existing rule');}};
  const rules=[retained], writes=[], reads=[];
  let cancelled=false;
  const special=items=>({load(){},isNullObject:!items.length,areaCount:items.length,
    cellCount:oversized?-1:items.reduce((sum,r)=>sum+r.rowCount*r.columnCount,0),areas:{items,load(){}}});
  const has=(areas,r,c)=>areas.some(a=>r>=a.rowIndex && r<a.rowIndex+a.rowCount && c>=a.columnIndex && c<a.columnIndex+a.columnCount);
  const sheet={
    name:'Sparse',load(){},getRange(){return {conditionalFormats:{items:rules,load(){}}};},
    getUsedRangeOrNullObject:()=>({...used,load(){},getSpecialCellsOrNullObject:type=>special(type==='Formulas'?formula:number)}),
    getRangeByIndexes(r,c,h,w){
      assert.ok(h*w<=12000,'loaded too many cells');
      assert.ok(reads.length<20,'scanned empty space');
      reads.push([r,c,h,w]);
      const grid=f=>Array.from({length:h},(_,y)=>Array.from({length:w},(_,x)=>f(r+y,c+x)));
      return {load(){},formulasR1C1:grid((y,x)=>has(formula,y,x)?'=RC[-1]':has(number,y,x)?3:''),
        valueTypes:grid((y,x)=>has(formula,y,x)||has(number,y,x)?'Double':'Empty'),
        getSpecialCellsOrNullObject:type=>special((type==='Formulas'?formula:type==='Constants'?number:[]).filter(a=>a.rowIndex<r+h && a.rowIndex+a.rowCount>r && a.columnIndex<c+w && a.columnIndex+a.columnCount>c))};
    },
    getRanges(address){return {conditionalFormats:{add(){
      const item={type:'Custom',priority:rules.length+1,custom:{rule:{load(){}},format:{fill:{},font:{}}},
        delete(){rules.splice(rules.indexOf(item),1);}};
      rules.push(item);writes.push([address,item]);
      return item;
    }}};}
  };
  globalThis.Excel={run:fn=>fn({workbook:{worksheets:{getActiveWorksheet:()=>sheet}},
    async sync(){if (stopOnWrite && writes.length) cancelled=true;}})};
  return {reads,writes,rules,retained,stop:()=>cancelled};
}

test('a pair of cells spanning the entire Excel grid maps without scanning the empty rectangle',async t=>{
  const work=fixture(t,{used:rect(0,0,1048576,16384),number:[rect(0,0)],formula:[rect(1048575,16383)]});
  assert.match(await toggleMap(),/Mapped 2 cells/);
  assert.deepEqual(work.writes.map(([address])=>address).sort(),['A1','XFD1048576']);
  assert.ok(work.reads.reduce((sum,[,,h,w])=>sum+h*w,0)<=8);
  assert.match(await toggleMap(),/removed/);
  assert.deepEqual(work.rules,[work.retained]);
});

test('refuse an overflowed host cell count before issuing any map write or full-grid read',async t=>{
  const work=fixture(t,{used:rect(0,0,1048576,16384),number:[rect(0,0,1048576,16384)],oversized:true});
  await assert.rejects(toggleMap(),/large|smaller/i);
  assert.equal(work.reads.length,0);
  assert.equal(work.writes.length,0);
  assert.deepEqual(work.rules,[work.retained]);
});

test('cancelling a map between tiles removes only the partial map',async t=>{
  const work=fixture(t,{used:rect(0,0,24001,1),number:[rect(0,0,24001,1)],stopOnWrite:true});
  await assert.rejects(toggleMap({},{cancelled:work.stop}),/cancel/i);
  assert.equal(work.reads.length,1);
  assert.ok(work.writes.length);
  assert.deepEqual(work.rules,[work.retained]);
});


function fixtureGrid(t) {
  const old=globalThis.Excel;
  t.after(()=>{globalThis.Excel=old;});
  // The middle exception interrupts a two-dimensional run of relative
  // references. To the right it still matches above. Below it still matches left.
  const regular='=RC[-1]*R2C';
  const rows=[
    [regular,regular,regular,regular],
    [regular,'=RC[-1]+R2C',regular,regular],
    [regular,regular,regular,regular],
    ["='[Prior.xlsx]Debt'!RC","='Model'!RC",'=SUM(1,2)',20],
    ['Label',42,'',130]
  ];
  const formulas=[rect(0,0,3,4),rect(3,0,1,3)];
  const numbers=[rect(3,3),rect(4,0,1,2)];
  const validated=[rect(3,3)];
  const observed=[];
  const sheet={name:'Forecast',load(){},getRange:()=>({conditionalFormats:{items:[],load(){}}}),
    getUsedRangeOrNullObject:()=>({...rect(0,0,5,4),load(){}}),
    getRangeByIndexes(){return {load(){},formulasR1C1:rows,
      valueTypes:rows.map(row=>row.map(v=>v===''?'Empty':v==='Label'?'String':'Double')),
      getSpecialCellsOrNullObject(type){
        const items={Formulas:formulas,Constants:numbers,DataValidations:validated}[type] || [];
        return {isNullObject:!items.length,areas:{load(){},items}};
      }};},
    getRanges(address){return {conditionalFormats:{add(){
      const rule={custom:{rule:{},format:{fill:{},font:{}}}};
      observed.push({address,rule});return rule;
    }}};}
  };
  globalThis.Excel={run:fn=>fn({workbook:{worksheets:{getActiveWorksheet:()=>sheet}},async sync(){}})};
  return ()=>{
    const result={};
    for (const {address,rule} of observed) for (const run of address.split(',')) {
      const [from,to=from]=run.split(':');
      for (let y=+from.slice(1);y<=+to.slice(1);y++) for (let x=from.charCodeAt(0);x<=to.charCodeAt(0);x++) {
        const cell=String.fromCharCode(x)+y;
        assert.ok(!(cell in result),'duplicate map write at '+cell);
        result[cell]=Object.keys(palette).find(key=>palette[key][1]===rule.custom.format.fill.color);
      }
    }
    return result;
  };
}

test('a changed formula in a copied grid is unique and the two neighbors preserve their remaining matches',async t=>{
  const read=fixtureGrid(t);
  await toggleMap();
  assert.deepEqual(read(),{
    A1:'unique',B1:'across',C1:'across',D1:'across',
    A2:'down',B2:'unique',C2:'down',D2:'both',
    A3:'down',B3:'across',C3:'both',D3:'both',
    A4:'external',B4:'sheet',C4:'constant',D4:'validation',A5:'text',B5:'number'
  },'empty C5 and calculated spill result D5 must not be marked as hardcodes');
});
test('unique-only maps can combine unique formulas or separate reference types',async t=>{
  const read=fixtureGrid(t);
  await toggleMap({},{uniqueOnly:true,analyze:false});
  assert.deepEqual(read(),{A1:'unique',B2:'unique',A4:'unique',B4:'unique',C4:'unique'});
});
test('blank cells are opt-in and unchecked categories stay uncolored',async t=>{
  const read=fixtureGrid(t);
  await toggleMap({empty:'#E8EDF2',across:'',validation:'',sheet:''});
  assert.equal(read().C5,'empty');
  for (const key of ['B1','B4','D4','D5']) assert.ok(!(key in read()));
});

test('the R1C1 comparison survives a horizontal tile edge with no duplicate writes',async t=>{
  const work=fixture(t,{used:rect(0,0,1,16384),formula:[rect(0,0,1,16384)]});
  assert.match(await toggleMap(),/Mapped 16,?384 cells/);
  assert.equal(work.writes.filter(([,f])=>f.custom.format.fill.color===palette.unique[1]).length,1);
  assert.equal(work.writes.find(([,f])=>f.custom.format.fill.color===palette.unique[1])[0],'A1');
  assert.ok(work.writes.some(([,f])=>f.custom.format.fill.color===palette.across[1]));
});
