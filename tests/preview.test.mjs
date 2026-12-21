import assert from 'node:assert/strict';
import test from 'node:test';
import { TraceVisibility } from '../public/build/preview.js';
import { ExcelColors,lifetime,previewColors,previewInk } from '../public/build/tint.js';
import { selectReference,sameSelection,revealOpening } from '../public/build/excel.js';
import { measureGrid,scaleStripe,matchesStripe } from '../public/build/grid-check.js';

const ref=(address='B2:D4')=>({sheetId:'Details',address});

function host(t) {
  const old=globalThis.Excel;
  t.after(()=>{globalThis.Excel=old;});
  const hiddenRows=new Set([0,1,3,4,6]), hiddenCols=new Set([2,5]),writes=[];
  const protection={load(){},protected:false};
  const home={id:'Summary',load(){},activate(){active=home;}};
  let active=home;
  const sheet={
    id:'Details',load(){},visibility:'Visible',protection,
    autoFilter:{isDataFiltered:false,load(){}},tables:{items:[],load(){}},
    activate(){active=sheet;},
    getRangeByIndexes(row,col,height,width){
      const rows=Array.from({length:height},(_,i)=>row+i);
      const cols=Array.from({length:width},(_,i)=>col+i);
      function hidden(set,keys) {
        const count=keys.filter(v=>set.has(v)).length;
        return count===0?false:count===keys.length?true:null;
      }
      function setHidden(name,set,keys,value){
        writes.push([name,keys,value]);
        for (const v of keys) value?set.add(v):set.delete(v);
      }
      const key=String.fromCharCode(65+col)+(row+1);
      return {rowIndex:row,columnIndex:col,rowCount:height,columnCount:width,
        left:col*40,top:row*16,width:width*40,height:height*16,
        load(){},address:"'Details'!"+key,hasSpill:['B2','C4'].includes(key)&&height===1&&width===1,
        getSpillParentOrNullObject(){return key==='C4'?sheet.getRange('B2'):{isNullObject:true};},
        getSpillingToRangeOrNullObject(){return key==='B2'?sheet.getRange('B2:C4'):{isNullObject:true,load(){}};},
        get rowHidden(){return hidden(hiddenRows,rows);},
        set rowHidden(v){setHidden('rows',hiddenRows,rows,v);},
        get columnHidden(){return hidden(hiddenCols,cols);},
        set columnHidden(v){setHidden('columns',hiddenCols,cols,v);},
        get format(){assert.fail('Formatting touched');},
        get conditionalFormats(){assert.fail('Rules touched');},
        get values(){assert.fail('Values read for shading');}
      };
    },
    getRange(address) {
      const [a,b=a]=address.split(':');
      const row=Number(a.slice(1))-1, col=a.charCodeAt(0)-65;
      const cell=sheet.getRangeByIndexes(row,col,Number(b.slice(1))-row,b.charCodeAt(0)-64-col);
      cell.address="'Details'!"+address;
      return cell;
    }
  };
  const window={load(){},split:true,freezePanes:true,zoom:75,
    visibleRange:{left:0,top:0,width:600,height:390,load(){}},
    pointsToScreenPixelsX:x=>({value:20+x*0.75}),
    pointsToScreenPixelsY:y=>({value:120+y*0.75})};
  const book={
    autoSave:false,readOnly:false,load(){},protection:{...protection},selection:'B2',
    application:{activeWindow:window},
    getSelectedRanges:()=>({worksheet:sheet,areas:{load(){},items:book.selection.split(',').map(a=>sheet.getRange(a))}}),
    worksheets:{getActiveWorksheet:()=>active,getItem:key=>key===home.id?home:sheet,getItemOrNullObject:()=>sheet}
  };
  const ctx={workbook:book,async sync(){}};
  globalThis.Excel={run:fn=>fn(ctx)};
  return {book,sheet,ctx,window,writes,hiddenRows,hiddenCols,active:()=>active.id,
    state:()=>[[...hiddenRows].sort(),[...hiddenCols].sort(),sheet.visibility]};
}

test('tracing tolerates Excel merging adjacent areas but rejects any extra or missing cell',()=>{
  const matches=(actual,expected,sheetId='Details')=>sameSelection({
    worksheet:{id:sheetId},areas:{items:actual.split(',').map(a=>({address:"'Details'!"+a}))}
  },ref(expected));
  for (const [a,b] of [['H4:J5','H4:J4,H5:J5'],['B2:B4','B2:B3,B3:B4'],
    ['D4,F7,H4:J5','F7,H4:H5,I4:J5,D4'],['$C:$C','C1:C1048576'],
    ['4:5','A4:XFD4,A5:XFD5'],['$AD$3:AD3','AD3']]) {
    assert.ok(matches(a,b));
    assert.ok(matches(b,a));
    assert.ok(!matches(a,b,'Other'));
  }
  for (const [a,b] of [['A1:C3','A1:C1,A2,C2,A3:C3'],['A1:B2','A1,B2'],
    ['H4:J5','H4:J5,A1'],['C:C','C1:C1048575'],['A1','A1,B1'],['C3','Unknown']]) {
    assert.ok(!matches(a,b));
    assert.ok(!matches(b,a));
  }
});

test('whole rows and columns use only the visible local grid, never an entire Excel rule',async t=>{
  const {book,sheet,writes}=host(t),sent=[];
  const old={Office:globalThis.Office,location:globalThis.location};
  t.after(()=>Object.assign(globalThis,old));
  globalThis.Office={PlatformType:{Mac:'Mac'},context:{platform:'Mac'}};
  globalThis.location={protocol:'https:',hostname:'localhost'};
  t.mock.method(globalThis,'fetch',async(url,request)=>{
    sent.push(JSON.parse(request.body));
    return {status:200};
  });
  const original=sheet.getRange.bind(sheet);
  sheet.getRange=address=>{
    const whole=address==='D:D'?[0,3,1048576,1]:(address==='6:6' || address==='A6:XFD6')?[5,0,1,16384]:undefined;
    if (!whole) return original(address);
    const [rowIndex,columnIndex,rowCount,columnCount]=whole;
    return {address:"'Details'!"+address,rowIndex,columnIndex,rowCount,columnCount,load(){},
      get conditionalFormats(){assert.fail('whole range rule');}};
  };
  const colors=new ExcelColors(clear=>void clear());
  t.after(()=>colors.clear());
  colors.enabled=true;
  for (const [key,rectangle] of [['D:D',[1,4,1048576,4,0]],['6:6',[6,1,6,16384,0]],['A6:XFD6',[6,1,6,16384,0]]]) {
    book.selection=key;
    book.autoSave=true;
    assert.equal(await colors.show(ref(key),ref('B2'),'inputs'),'');
    assert.deepEqual(sent.at(-1).areas,[[2,2,2,2,1],rectangle]);
    await colors.clear();
    book.autoSave=false;
    assert.match(await colors.show(ref(key),ref('B2'),'inputs'),/Large block/);
    assert.equal(colors.active,false);
  }
  assert.deepEqual(writes,[]);
});

test('an anchor or spill member previews the exact block while retaining the traced address',async t=>{
  const {book}=host(t);
  for (const key of ['B2','C4']) {
    const visibility=new TraceVisibility();
    const target=ref(key);
    await visibility.prepare(target);
    const grid=visibility.selection(target);
    assert.equal(grid.previewAddress,'B2:C4');
    assert.equal(grid.address,key);
    book.selection='B2:C4';
    assert.ok(sameSelection(book.getSelectedRanges(),grid));
    book.selection='C4';
    assert.ok(!sameSelection(book.getSelectedRanges(),grid));
    await visibility.restore();
    assert.equal(visibility.selection(target).previewAddress,undefined);
  }
});

test('an opening cell covered by a docked pane scrolls into view, and a later click stays untouched',async t=>{
  const {sheet,window,book}=host(t),calls=[];
  const old=globalThis.Office;t.after(()=>{globalThis.Office=old;});
  globalThis.Office={context:{requirements:{isSetSupported:()=>true}}};
  const cell=sheet.getRange.bind(sheet);
  sheet.getRange=k=>Object.assign(cell(k),{getCell:()=>cell(k)});
  window.scrollIntoView=(...args)=>calls.push(args);
  book.selection='Q36';
  await revealOpening(ref('Q36'));
  book.selection='B3';
  await revealOpening(ref('Q36'));
  await revealOpening(ref('B3'));
  assert.deepEqual(calls,[[640,560,40,16]]);
});

test('Mac fractional zoom uses row and column indices, leaving visible and frozen axes alone',async t=>{
  const {sheet,window,book}=host(t);
  const old=globalThis.Office;t.after(()=>{globalThis.Office=old;});
  globalThis.Office={PlatformType:{Mac:'Mac'},context:{platform:'Mac',requirements:{isSetSupported:()=>true}}};
  const range=sheet.getRange.bind(sheet);
  sheet.getRange=k=>Object.assign(range(k),{getCell:()=>range(k.split(':')[0]),select(){}});
  const calls=[];
  Object.assign(window,{splitColumn:2,splitRow:3,scrollIntoView:(...args)=>calls.push(args)});
  Object.assign(window.visibleRange,{left:320,top:368,width:320,height:256});
  for (const prop of ['scrollColumn','scrollRow']) {
    Object.defineProperty(window,prop,{set:value=>calls.push([prop,value])});
  }
  for (const address of ['R35','I24','B2','J48','D2']) {
    book.selection=address;
    await revealOpening(ref(address));
  }
  book.selection='A1';
  await revealOpening(ref('R35'));
  assert.deepEqual(calls,[['scrollColumn',18],['scrollRow',48],['scrollColumn',4]]);
  assert.equal(book.selection,'A1');
});

test('docking reveals a spill or a block that fits, without touching a later manual selection',async t=>{
  const {sheet,window,book}=host(t);
  const old=globalThis.Office;
  t.after(()=>{globalThis.Office=old;});
  globalThis.Office={context:{requirements:{isSetSupported:()=>true}}};
  const range=sheet.getRange.bind(sheet);
  const moves=[];
  sheet.getRange=k=>Object.assign(range(k),{getCell:()=>range(k.split(':')[0]),
    select(){moves.push('unexpected reselection');}});
  window.scrollIntoView=(...args)=>moves.push(args);
  Object.assign(window.visibleRange,{left:0,top:0,width:100,height:50});
  const spill={...ref('C4'),previewAddress:'B2:C4'};
  book.selection=spill.previewAddress;
  await revealOpening(spill);
  await revealOpening(ref('B2:C4'));
  // When the entire block cannot fit, use the first selected cell.
  book.selection='F8:J18';
  await revealOpening(ref('F8:J18'));
  book.selection='A1';
  await revealOpening(spill);
  assert.deepEqual(moves,[[40,16,80,48],[40,16,80,48],[200,112,40,16]]);
  assert.equal(book.selection,'A1');
});

const dockProfiles=process.env.FT_STRESS==='1'?8:2;
test(`Mac docking across ${dockProfiles*19*44*4} frozen, clipped and resized grid cases`,async t=>{
  const {sheet,window,book,writes}=host(t);
  const old=globalThis.Office;
  t.after(()=>{globalThis.Office=old;});
  globalThis.Office={PlatformType:{Mac:'Mac'},context:{platform:'Mac',requirements:{isSetSupported:()=>true}}};
  const range=sheet.getRange.bind(sheet);
  sheet.getRange=k=>Object.assign(range(k),{getCell:()=>range(k.split(':')[0])});
  const name=(x,y)=>String.fromCharCode(65+x)+(y+1);
  const moves=[];
  for (const property of ['scrollColumn','scrollRow']) {
    Object.defineProperty(window,property,{set:n=>moves.push([property,n])});
  }
  for (let i=0;i<dockProfiles;i++) {
    const left=i+1,top=i*3,cols=10-i,rows=22-i;
    Object.assign(window,{splitColumn:Math.min(left,i%4),splitRow:Math.min(top,i%5)});
    Object.assign(window.visibleRange,{left:left*40,top:top*16,width:cols*40+11,height:rows*16+6});
    for (let x=0;x<19;x++) for (let y=0;y<44;y++) {
      for (const [w,h] of [[1,1],[2,3],[4,4],[7,26]]) {
        const a=name(x,y),b=name(x+w-1,y+h-1);
        const block=a===b?a:a+':'+b;
        const stale=(x+y+i)%17===0;
        book.selection=stale?'Z99':block;
        moves.length=0;
        await revealOpening({sheetId:'Details',address:b,previewAddress:block});
        const fit=w<=cols && h<=rows;
        const expected=[];
        if (!stale && x>=window.splitColumn && (x<left || x+(fit?w:1)>left+cols))
          expected.push(['scrollColumn',x+1]);
        if (!stale && y>=window.splitRow && (y<top || y+(fit?h:1)>top+rows))
          expected.push(['scrollRow',y+1]);
        assert.deepEqual(moves,expected,'viewport '+i+' '+block);
        assert.equal(book.selection,stale?'Z99':block);
      }
    }
  }
  assert.deepEqual(writes,[]);
});

test('scroll a partly visible spill or block into view without extending the active selection',async t=>{
  const {sheet,window}=host(t);
  const office=globalThis.Office;
  globalThis.Office={context:{requirements:{isSetSupported:()=>true}}};
  t.after(()=>{globalThis.Office=office;});
  const calls=[];
  const range=sheet.getRange.bind(sheet);
  sheet.getRange=key=>{
    const cell=range(key);
    cell.getCell=()=>Object.assign(range(key.split(':')[0]),{text:[['1']],formulas:[['=SEQUENCE(3,2)']]});
    cell.select=()=>calls.push(key);
    return cell;
  };
  window.scrollIntoView=(...args)=>calls.push(args);
  Object.assign(window.visibleRange,{left:0,top:0,width:100,height:50});
  await selectReference(ref('B2'));
  await selectReference(ref('C4'));
  await selectReference(ref('B2:C4'));
  await selectReference(ref('B2:D4'));
  await selectReference(ref('F8:J18'));
  assert.deepEqual(calls,['B2',[40,16,80,48],'C4',[40,16,80,48],
    'B2:C4',[40,16,80,48],'B2:D4','F8:J18',[200,112,40,16]]);
});

test('restore only the initially hidden rows and columns of a mixed block on changing target or closing',async t=>{
  const {state,writes}=host(t),original=state();
  const visibility=new TraceVisibility();
  await visibility.prepare(ref());
  assert.equal(visibility.active,true);
  assert.deepEqual(state(),[[0,4,6],[5],'Visible']);
  assert.deepEqual(writes,[['rows',[1],false],['rows',[3],false],['columns',[2],false]]);
  await visibility.prepare(ref());
  assert.equal(writes.length,3);
  await visibility.prepare(ref('B3'));
  assert.deepEqual(state(),original);
  assert.equal(visibility.active,false);
  await visibility.prepare(ref('B2:C4,C4:D5'));
  assert.deepEqual(state(),[[0,6],[5],'Visible']);
  await visibility.restore();
  await visibility.restore();
  assert.deepEqual(state(),original);
});

test('a spill member reveals its whole spill and a normally hidden sheet returns to the prior visible sheet',async t=>{
  const {sheet,active,state}=host(t);
  sheet.visibility='Hidden';
  const original=state(),visibility=new TraceVisibility();
  await visibility.prepare(ref('C4'));
  assert.deepEqual(state(),[[0,4,6],[5],'Visible']);
  sheet.activate();
  await visibility.restore();
  assert.equal(active(),'Summary');
  assert.deepEqual(state(),original);
});

test('AutoSave, read-only, protection, filtered rows, very hidden sheets and oversize spans fail closed',async t=>{
  const {book,sheet,writes}=host(t);
  const visibility=new TraceVisibility();
  for (const [item,key,value] of [[book,'autoSave',true],[book,'readOnly',true],
      [book.protection,'protected',true],[sheet.protection,'protected',true],
      [sheet.autoFilter,'isDataFiltered',true],[sheet.tables,'items',[{autoFilter:{isDataFiltered:true}}]],
      [sheet,'visibility','VeryHidden']]) {
    const before=item[key];item[key]=value;
    await visibility.prepare(ref());
    assert.equal(visibility.active,false);
    assert.equal(item[key],value);
    assert.match(visibility.notice,/unchanged/);
    item[key]=before;
  }
  await visibility.prepare(ref('A1:F514'));
  assert.equal(visibility.active,false);
  assert.deepEqual(writes,[]);
});

test('a partly failed reveal rolls back and a blocked restore remains retryable',async t=>{
  const {ctx,writes,state}=host(t),original=state();
  const visibility=new TraceVisibility();
  let reject=true;
  ctx.sync=async()=>{if(reject&&writes.length>0){reject=false;throw Error('busy');}};
  await visibility.prepare(ref());
  assert.deepEqual(state(),original);
  assert.equal(visibility.active,false);
  await visibility.prepare(ref());
  reject=true;
  await assert.rejects(()=>visibility.restore(),/restore hidden cells/);
  assert.equal(visibility.active,true);
  await visibility.restore();
  assert.deepEqual(state(),original);
});

function colorHost(t) {
  const {sheet,book,ctx}=host(t);
  let number=0,fail=false;
  const own={id:'existing',type:'Custom',custom:{rule:{formula:'=A1>0',load(){}},format:{fill:{color:'#EEEEEE'}}},
    delete(){assert.fail('Existing rule was deleted');}};
  const rules=[own];
  const get=sheet.getRange.bind(sheet);
  sheet.getRange=address=>{
    const r=get(address || 'B2');
    Object.defineProperty(r,'conditionalFormats',{get(){
      return {items:rules,load(){},add(type){
        const rule={id:'added-'+(++number),address,type,load(){},custom:{rule:{load(){}},format:{fill:{},font:{}}},
          delete(){rules.splice(rules.indexOf(rule),1);}};
        rules.push(rule);return rule;
      }};
    }});
    return r;
  };
  ctx.sync=async()=>{if(fail && rules.length>1){fail=false;throw Error('failed write');}};
  const tint=new ExcelColors(clear=>void clear());
  t.after(()=>tint.clear());
  sheet.getRanges=address=>sheet.getRange(address.split(',')[0]);
  return {rules,own,book,tint,sheet,busy(){fail=true;}};
}

test('AutoSave highlights only numeric cell bounds on this Mac without reading or writing formatting',async t=>{
  const {book,writes,state}=host(t);
  const old={Office:globalThis.Office,location:globalThis.location};
  t.after(()=>Object.assign(globalThis,old));
  globalThis.Office={PlatformType:{Mac:'Mac'},context:{platform:'Mac'}};
  globalThis.location={protocol:'https:',hostname:'localhost'};
  const initial=state(),sent=[];
  let reply=200;
  t.mock.method(globalThis,'fetch',async(url,request)=>{
    assert.equal(url,'/cell-preview');
    assert.equal(request.credentials,'omit');
    assert.equal(request.redirect,'error');
    const body=JSON.parse(request.body);
    assert.deepEqual(Object.keys(body).sort(),['areas','claim','grid','token']);
    assert.match(body.token,/^[a-f0-9]{32}$/);
    assert.equal(body.grid,true);
    sent.push(body);
    return {status:reply};
  });
  const colors=new ExcelColors(clear=>void clear());
  t.after(()=>colors.clear());
  book.autoSave=true;
  colors.enabled=true;
  for(let i=0;i<300;i++) {
    const address=i%2?'B2:C4':'B2:C4,D8:F9';
    book.selection=address;
    assert.equal(await colors.show({...ref('C4'),previewAddress:address},ref('G6'),i%2?'inputs':'dependents'),'');
    const target=i%2?[[2,2,4,3,0]]:[[2,2,4,3,2],[8,4,9,6,2]];
    assert.deepEqual(sent.at(-1).areas,[[6,7,6,7,1],...target]);
    assert.equal(colors.onMac,true);
    if (i) {
      assert.deepEqual(sent.at(-2).areas,[]);
      assert.equal(sent.at(-2).token,sent.at(-3).token);
      assert.notEqual(sent.at(-1).token,sent.at(-2).token);
    }
  }
  await colors.clear();
  assert.equal(sent.at(-1).claim,false);
  assert.deepEqual(sent.at(-1).areas,[]);
  assert.equal(colors.active,false);
  book.selection='D8';
  for (reply of [0,202,403,409,422,428,501]) {
    assert.match(await colors.show(ref('D8'),ref('D8'),'inputs'),/Using Excel selection/);
    assert.equal(colors.active,false);
  }
  reply=200;
  book.autoSave=false;
  colors.localOnly=true;
  assert.equal(await colors.show(ref('D8'),ref('D8'),'inputs'),'');
  assert.deepEqual(sent.at(-1).areas,[[8,4,8,4,1]]);
  await colors.clear();
  const length=sent.length;
  globalThis.location.hostname='other.example';
  await colors.show(ref('D8'),undefined,'dependents');
  assert.equal(sent.length,length);
  assert.equal(colors.active,false);
  assert.deepEqual(writes,[]);
  assert.deepEqual(state(),initial);
});

test('cold Mac dimensions match blank links at 100% and scrolled cells at 90% without screen rectangles',async t=>{
  const {book,sheet,window,ctx,writes}=host(t);
  const old={Office:globalThis.Office,location:globalThis.location};
  t.after(()=>Object.assign(globalThis,old));
  globalThis.Office={PlatformType:{Mac:'Mac'},context:{platform:'Mac',requirements:{isSetSupported:()=>true}}};
  globalThis.location={protocol:'https:',hostname:'localhost'};
  book.autoSave=true;
  sheet.activate();
  const scope=[12,222,500,251];
  Object.assign(window,{split:false,freezePanes:false,showHeadings:true,usableWidth:500,usableHeight:252,
    zoom:100,pointsToScreenPixelsX:x=>({value:35+x}),pointsToScreenPixelsY:y=>({value:244+y})});
  Object.assign(window.visibleRange,{rowIndex:0,columnIndex:0,rowCount:16,columnCount:9,width:477,height:240});
  const original=sheet.getRangeByIndexes.bind(sheet);
  sheet.getRangeByIndexes=(...args)=>Object.assign(original(...args),{width:53,height:15});
  const measured=[[500,251,23,22,1,1,100],Array(9).fill(53),Array(16).fill(15)];
  assert.deepEqual(await measureGrid(ctx,scope,()=>true),measured);
  const posted=[];
  t.mock.method(globalThis,'fetch',async(url,request)=>{
    const body=JSON.parse(request.body);
    posted.push(body);
    if (body.claim) return {status:425,headers:{get:()=>scope.join(',')}};
    return {status:body.areas.length?201:200};
  });
  const colors=new ExcelColors(clear=>void clear());
  t.after(()=>colors.clear());
  colors.enabled=true;
  assert.equal(await colors.show(ref('B2'),ref('B2'),'inputs'),'');
  assert.ok(colors.onMac);
  assert.equal(posted.length,2);
  assert.deepEqual(posted[1],{...posted[0],claim:false,layout:measured});
  await colors.clear();
  assert.deepEqual(posted[2],{...posted[0],claim:false,areas:[]});
  Object.assign(window,{zoom:90,pointsToScreenPixelsX:x=>({value:-16+x}),pointsToScreenPixelsY:y=>({value:242+y})});
  Object.assign(window.visibleRange,{left:53,columnIndex:1,rowCount:17,columnCount:10,width:530,height:255});
  assert.deepEqual(await measureGrid(ctx,scope,()=>true),
    [[500,251,20,20,2,1,90],Array(10).fill(48),Array(17).fill(14)]);
  assert.equal(await measureGrid(ctx,scope,()=>false),undefined);
  assert.equal(await measureGrid(ctx,[12,222,530,251],()=>true),undefined);
  for (const key of ['split','freezePanes','showRightToLeft','showFormulas']) {
    window[key]=true;
    assert.equal(await measureGrid(ctx,scope,()=>true),undefined);
    window[key]=false;
  }
  assert.deepEqual(scaleStripe([53,0,15,66],90),[48,0,14,59]);
  assert.equal(scaleStripe([NaN],90),undefined);
  assert.equal(matchesStripe(500,10,[0,0,0]),false);
  assert.equal(matchesStripe(500,23,[100,200]),false);
  assert.equal(matchesStripe(500,23,[500,50]),false);
  assert.deepEqual(writes,[]);
});

test('a cold Mac grid gets one zero-distance layout request only for the same visible selection',async t=>{
  const {book,window,writes,state}=host(t),sent=[],scrolls=[],initial=state();
  const old={Office:globalThis.Office,location:globalThis.location};
  t.after(()=>Object.assign(globalThis,old));
  let desktop=true,move=false;
  globalThis.Office={PlatformType:{Mac:'Mac'},context:{platform:'Mac',requirements:{
    isSetSupported:(set,version)=>desktop && set==='ExcelApiDesktop' && version==='1.1'}}};
  globalThis.location={protocol:'https:',hostname:'localhost'};
  window.showHeadings=true;
  window.smallScroll=(...delta)=>{scrolls.push(delta);if (move) book.selection='D8';};
  book.autoSave=true;
  let reply=200,onClaim=()=>{};
  t.mock.method(globalThis,'fetch',async(url,request)=>{
    const data=JSON.parse(request.body);
    sent.push(data);
    if (data.claim) {onClaim();return {status:425};}
    return {status:data.areas.length?reply:200};
  });
  const colors=new ExcelColors(clear=>void clear());
  t.after(()=>colors.clear());
  colors.enabled=true;
  const show=()=>colors.show(ref('B2'),ref('B2'),'inputs');
  assert.equal(await show(),'');
  assert.equal(colors.onMac,true);
  assert.deepEqual(scrolls,[[0,0,0,0]]);
  assert.deepEqual(sent[1],{...sent[0],claim:false});
  await colors.clear();
  reply=425;
  assert.match(await show(),/grid unavailable/i);
  assert.equal(colors.active,false);
  assert.equal(sent.length,6);
  assert.equal(scrolls.length,2);
  for (const failure of ['unsupported','hidden','selection before','selection during','host busy']) {
    book.selection='B2';
    desktop=failure!=='unsupported';
    window.showHeadings=failure!=='hidden';
    onClaim=()=>{if(failure==='selection before') book.selection='D8';};
    move=failure==='selection during';
    if (failure==='host busy') window.smallScroll=()=>{throw Error('Busy');};
    const start=sent.length;
    assert.match(await show(),/Using Excel selection/);
    assert.equal(colors.active,false);
    assert.equal(sent.length,start+2,failure);
    assert.deepEqual(sent.at(-1).areas,[]);
  }
  assert.equal(scrolls.length,3);
  assert.deepEqual(writes,[]);
  assert.deepEqual(state(),initial);
});

test('a first frozen viewport can refresh the Excel layout once without estimating any offsets',async t=>{
  const {book,window,sheet,writes}=host(t),sent=[],scrolls=[];
  const old={Office:globalThis.Office,location:globalThis.location};
  t.after(()=>Object.assign(globalThis,old));
  globalThis.Office={PlatformType:{Mac:'Mac'},context:{platform:'Mac',requirements:{isSetSupported:()=>true}}};
  globalThis.location={protocol:'https:',hostname:'localhost'};
  book.autoSave=true;
  Object.assign(window,{showHeadings:true,freezePanes:true,split:true,zoom:75,
    smallScroll:(...d)=>scrolls.push(d)});
  window.visibleRange.getCell=()=>sheet.getRange('A1');
  book.getActiveCell=()=>sheet.getRange('B2');
  let conversions=0;
  const project=window.pointsToScreenPixelsX;
  window.pointsToScreenPixelsX=x=>{conversions++;return project(x);};
  let ready=false;
  t.mock.method(globalThis,'fetch',async(url,request)=>{
    const frame=JSON.parse(request.body);sent.push(frame);
    return {status:ready || !frame.areas.length?200:425,headers:{get:()=>'12,222,500,251'}};
  });
  const colors=new ExcelColors(clear=>void clear());
  t.after(()=>colors.clear());
  colors.enabled=true;
  const source=ref('B2');
  assert.match(await colors.show(source,source,'inputs'),/grid unavailable/i);
  assert.equal(colors.pausedMac,true);
  assert.match(await colors.resume(source,source,'inputs'),/grid unavailable/i);
  ready=true;
  assert.equal(await colors.resume(source,source,'inputs'),'');
  assert.equal(colors.onMac,true);
  assert.deepEqual(scrolls,[[0,0,0,0]]);
  assert.equal(conversions,5,'request the five layout points only once per preview');
  assert.equal(sent.length,4);
  assert.ok(sent.every((frame,i)=>!frame.layout && frame.claim===(i===0) && frame.token===sent[0].token));
  await colors.clear();
  ready=false;
  window.pointsToScreenPixelsX=x=>{book.selection='D8';return project(x);};
  assert.match(await colors.show(source,source,'inputs'),/grid unavailable/i);
  assert.equal(scrolls.length,1,'no layout request after a user moves to another cell');
  assert.equal(colors.onMac,false);
  assert.deepEqual(writes,[]);
});

test('a close during the first Mac preview cancels the lease without retrying an obsolete grid',async t=>{
  const {book,writes}=host(t),sent=[];
  const old={Office:globalThis.Office,location:globalThis.location};
  t.after(()=>Object.assign(globalThis,old));
  globalThis.Office={PlatformType:{Mac:'Mac'},context:{platform:'Mac',requirements:{isSetSupported:()=>true}}};
  globalThis.location={protocol:'https:',hostname:'localhost'};
  book.autoSave=true;
  const colors=new ExcelColors(clear=>void clear());
  colors.enabled=true;
  let respond;
  t.mock.method(globalThis,'fetch',async(url,request)=>{
    const data=JSON.parse(request.body);
    sent.push(data);
    if (!data.claim) return {status:200};
    return new Promise(resolve=>{respond=resolve;});
  });
  for (const status of [425,200,422]) {
    const request=colors.show(ref('B2'),undefined,'inputs');
    await new Promise(resolve=>setImmediate(resolve));
    await colors.clear();
    assert.deepEqual(sent.at(-1).areas,[]);
    assert.equal(sent.at(-1).token,sent.at(-2).token);
    const before=sent.length;
    respond({status});
    await request;
    assert.equal(sent.length,before);
    assert.equal(colors.active,false);
  }
  assert.deepEqual(writes,[]);
});

test('a missed Mac focus notification retries only its original owner, window and selection',async t=>{
  const {book,writes}=host(t),sent=[];
  const old={Office:globalThis.Office,location:globalThis.location};
  t.after(()=>Object.assign(globalThis,old));
  globalThis.Office={PlatformType:{Mac:'Mac'},context:{platform:'Mac'}};
  globalThis.location={protocol:'https:',hostname:'localhost'};
  book.autoSave=true;
  t.mock.timers.enable({apis:['Date','setTimeout'],now:10000});
  const advance=async ms=>{
    t.mock.timers.tick(ms);
    await new Promise(resolve=>setImmediate(resolve));
  };
  let status=203;
  t.mock.method(globalThis,'fetch',async(url,options)=>{
    const body=JSON.parse(options.body);sent.push(body);
    return {status:body.areas.length?status:200,headers:{get:()=>'12,222,500,251'}};
  });
  const original=ref('B2');
  let resumed=0;
  const colors=new ExcelColors(clear=>void clear(),()=>{
    resumed++;
    void colors.resume(original,original,'inputs');
  });
  t.after(()=>colors.clear());
  colors.enabled=true;
  const start=()=>colors.show(original,original,'inputs');
  assert.match(await start(),/Return to Excel/);
  assert.ok(colors.pausedMac && !colors.active);
  const token=sent[0].token;
  await advance(549);
  assert.equal(sent.length,1);
  status=200;
  book.autoSave=false;
  await advance(1);
  assert.ok(colors.onMac);
  assert.equal(resumed,1);
  assert.deepEqual(sent[1],{...sent[0],claim:false});
  status=203;
  await advance(900);
  assert.ok(colors.pausedMac && !colors.active);
  status=409; // A newer workbook won. Never reclaim from the old pane.
  await advance(550);
  const count=sent.length;
  await advance(10000);
  assert.equal(sent.length,count);
  assert.ok(!colors.pausedMac && !colors.active);
  assert.ok(sent.slice(1).every(f=>!f.claim && f.token===token));
  book.autoSave=true;
  status=425;
  assert.match(await start(),/grid unavailable/i);
  assert.ok(colors.pausedMac);
  book.selection='D8';
  await advance(550);
  assert.deepEqual(sent.at(-1).areas,[]);
  assert.ok(!colors.active && !colors.pausedMac);
  book.selection='B2';
  status=203;
  await start();
  await colors.clear();
  const closed=sent.length;
  await advance(lifetime);
  assert.equal(sent.length,closed);
  await start();
  const before=sent.length;
  for (const step of [550,1500,4000,9000,16000,24000,28000,7000]) await advance(step);
  assert.ok(sent.length<=before+8);
  assert.deepEqual(sent.at(-1).areas,[]);
  assert.ok(!colors.active && !colors.pausedMac);
  assert.deepEqual(writes,[]);
});

test('foreground recovery is local-only, selection-bound and cannot extend an idle lease',async t=>{
  const {book,writes}=host(t),sent=[];
  const old={Office:globalThis.Office,location:globalThis.location};
  t.after(()=>Object.assign(globalThis,old));
  globalThis.Office={PlatformType:{Mac:'Mac'},context:{platform:'Mac'}};
  globalThis.location={protocol:'https:',hostname:'localhost'};
  book.autoSave=true;
  let now=10000;
  t.mock.method(Date,'now',()=>now);
  t.mock.method(globalThis,'fetch',async(url,request)=>{
    sent.push(JSON.parse(request.body));
    return {status:200};
  });
  const colors=new ExcelColors(clear=>void clear());
  t.after(()=>colors.clear());
  colors.enabled=true;
  const original=ref('B2');
  await colors.show(original,original,'inputs');
  await colors.suspend(original);
  assert.equal(colors.pausedMac,true);
  assert.equal(colors.active,false);
  assert.deepEqual(sent.at(-1).areas,[]);
  now+=lifetime/2;
  book.autoSave=false;
  await colors.resume(ref('D8'),original,'inputs');
  assert.equal(colors.active,false);
  await colors.resume(original,original,'inputs');
  assert.equal(colors.onMac,true);
  assert.notEqual(sent.at(-1).token,sent[0].token);
  await colors.suspend(original);
  now+=lifetime/2+10;
  await colors.resume(original,original,'inputs');
  assert.equal(colors.active,false);
  assert.equal(sent.length,4);
  book.autoSave=true;
  await colors.show(original,original,'inputs');
  await colors.suspend(original);
  book.selection='D8';
  assert.match(await colors.resume(original,original,'inputs'),/Selection changed/);
  assert.equal(sent.length,6);
  assert.equal(colors.active,false);
  assert.deepEqual(writes,[]);
});

test('a delayed Mac preview reply cannot rearm a closed trace or clear its replacement',async t=>{
  const {book,writes}=host(t);
  const old={Office:globalThis.Office,location:globalThis.location};
  t.after(()=>Object.assign(globalThis,old));
  globalThis.Office={PlatformType:{Mac:'Mac'},context:{platform:'Mac'}};
  globalThis.location={protocol:'https:',hostname:'localhost'};
  book.autoSave=true;
  const pending=new Set(),sent=[],expired=[];
  // Keep the wall clock and the fake timer queue in sync. A real clock
  // can advance between creating the lease and awaiting the claim.
  let now=10000;
  const claimTime=7;
  t.mock.method(Date,'now',()=>now);
  t.mock.method(globalThis,'setTimeout',(fn,ms)=>{
    const timer={fn,ms};pending.add(timer);return timer;
  });
  t.mock.method(globalThis,'clearTimeout',timer=>pending.delete(timer));
  let respond;
  t.mock.method(globalThis,'fetch',async(url,request)=>{
    const data=JSON.parse(request.body);
    sent.push(data);
    if (data.claim) now+=claimTime;
    if (data.claim || !data.areas.length) return {status:200};
    return new Promise(resolve=>{respond=resolve;});
  });
  const colors=new ExcelColors(clear=>expired.push(clear));
  colors.enabled=true;
  const fire=ms=>{
    const matches=[...pending].filter(t=>t.ms===ms);
    assert.equal(matches.length,1);
    pending.delete(matches[0]);
    now+=ms;
    return matches[0].fn();
  };
  book.selection='B2';
  assert.equal(await colors.show(ref('B2'),ref('B2'),'inputs'),'');
  const oldTimer=fire(900);
  const delayed=respond;
  book.selection='D8';
  assert.equal(await colors.show(ref('D8'),ref('B2'),'inputs'),'');
  assert.deepEqual(sent[2].areas,[]);
  assert.equal(sent[2].token,sent[0].token);
  assert.notEqual(sent[3].token,sent[0].token);
  delayed({status:409});
  await oldTimer;
  assert.equal(expired.length,0);
  assert.equal(colors.active,true);
  assert.equal(pending.size,2);
  const outstanding=fire(900);
  await colors.clear();
  respond({status:200});
  await outstanding;
  assert.equal(pending.size,0);
  assert.equal(colors.active,false);
  assert.deepEqual(sent.at(-1).areas,[]);
  assert.equal(sent.at(-1).token,sent[3].token);
  assert.equal(await colors.show(ref('D8'),ref('B2'),'inputs'),'');
  fire(lifetime-claimTime);
  await expired.shift()();
  assert.equal(colors.active,false);
  assert.equal(colors.enabled,true);
  assert.equal(pending.size,0);
  assert.equal(await colors.show(ref('D8'),ref('B2'),'inputs'),'');
  assert.equal(colors.onMac,true);
  await colors.clear();
  assert.equal(pending.size,0);
  assert.deepEqual(writes,[]);
});

const moves=process.env.FT_STRESS==='1'?24000:1200;
test(`${moves.toLocaleString('en-US')} simulated preview transitions keep only the current tags and always restore the original rule`,async t=>{
  const {rules,own,book,tint,busy}=colorHost(t);
  const original=JSON.stringify(own);
  const source=ref('J25');
  const samples=[ref('B2'),{...ref('C4'),previewAddress:'B2:C4'},ref('D8:H11'),
    ref('A1:T2000'),ref('A1:E50,F60:G80,P90'),ref('J25'),ref('A1:Z2000')];
  tint.enabled=true;
  for (let i=0;i<moves;i++) {
    const current=samples[i%samples.length];
    const before=rules.slice(1).map(r=>r.custom.rule.formula);
    const mode=i%2?'inputs':'dependents';
    const oversize=current.address==='A1:Z2000';
    const reject=!oversize && i%43===0;
    book.selection=current.previewAddress || current.address;
    if (reject) {await tint.clear();busy();}
    const msg=await tint.show(current,source,mode);
    if (oversize || reject) {
      assert.match(msg,/Using Excel selection/);
      assert.deepEqual(rules,[own]);
    } else {
      assert.equal(msg,'');
      const same=source.address===current.address;
      assert.equal(rules.length,same?2:3);
      assert.equal(rules.at(-1).custom.format.fill.color,same?previewColors.source:previewColors[mode]);
      for (const item of rules.slice(1)) {
        assert.ok(!before.includes(item.custom.rule.formula));
        assert.equal(item.custom.format.font.color,previewInk);
        item.id='renumbered';
      }
    }
    if (i%13===0) {
      await tint.clear();
      assert.deepEqual(rules,[own]);
    }
  }
  await tint.clear();
  assert.deepEqual(rules,[own]);
  assert.equal(JSON.stringify(own),original);
});

test('the temporary text stays legible on every preview color, including under a selection shade',()=>{
  function luminance(rgb,factor=1) {
    const values=rgb.slice(1).match(/../g).map(c=>parseInt(c,16)*factor/255);
    const [r,g,b]=values.map(v=>v<=0.04045?v/12.92:((v+0.055)/1.055)**2.4);
    return 0.2126*r+0.7152*g+0.0722*b;
  }
  for (const color of Object.values(previewColors)) {
    const ink=luminance(previewInk)+0.05;
    assert.ok((luminance(color)+0.05)/ink>=7,color);
    assert.ok((luminance(color,0.78)+0.05)/ink>=4.5,color);
  }
});

const reveals=process.env.FT_STRESS==='1'?4000:200;
test(`${reveals} repeated spill, mixed visibility and hidden sheet cycles preserve the original outline`,async t=>{
  const {sheet,state}=host(t);
  sheet.visibility='Hidden';
  const original=state(),visibility=new TraceVisibility();
  for (let i=0;i<reveals;i++) {
    await visibility.prepare(ref(i%2?'B2':'C4'));
    assert.equal(sheet.visibility,'Visible');
    await visibility.prepare(ref('B2:D7'));
    await visibility.restore();
    assert.deepEqual(state(),original);
    assert.equal(visibility.active,false);
  }
});

test('temporary rules require an enabled trace, preserve formatting and clear on retarget or close',async t=>{
  const {rules,own,book,tint}=colorHost(t);
  book.selection='B2:C4';
  const active={...ref('C4'),previewAddress:book.selection},source=ref('E7');
  await tint.show(active,source,'inputs');
  assert.deepEqual(rules,[own]);
  tint.enabled=true;
  assert.equal(await tint.show(active,source,'inputs'),'');
  assert.deepEqual(rules.slice(1).map(r=>[r.address,r.custom.format.fill.color]),
    [['E7',previewColors.source],['B2:C4',previewColors.inputs]]);
  assert.equal(rules[1].stopIfTrue,false);
  assert.match(rules[1].custom.rule.formula,/FormulaTracePreview_[a-f0-9]{32}_0.*NOW\(\)/);
  // ConditionalFormat.id can change with priority or repeat across ranges.
  for (const rule of rules.slice(1)) {
    assert.equal(rule.priority,0);
    rule.id='1';
  }
  const first=rules[1],second=rules[2],remove=first.delete;
  first.delete=()=>{remove();second.id='0';};
  book.selection='F8';
  await tint.show(ref('F8'),ref('A1'),'dependents');
  assert.equal(rules.length,3);
  assert.equal(rules[2].custom.format.fill.color,previewColors.dependents);
  await tint.clear();
  assert.deepEqual(rules,[own]);
  assert.equal(own.custom.format.fill.color,'#EEEEEE');
});

test('idle cleanup respects newer selections and the next move starts a fresh preview',async t=>{
  const {rules,own,book}=colorHost(t);
  const expired=[];
  const scheduled=[];
  t.mock.method(globalThis,'setTimeout',(fn,ms)=>{scheduled.push({fn,ms});return undefined;});
  const tint=new ExcelColors(fn=>expired.push(fn));
  tint.enabled=true;
  await tint.show(ref('B2'),undefined,'inputs');
  assert.equal(scheduled[0].ms,lifetime);
  scheduled[0].fn();
  book.selection='D8';
  await tint.show(ref('D8'),undefined,'inputs');
  await expired.shift()();
  assert.equal(rules.length,2);
  assert.equal(tint.enabled,true);
  scheduled.at(-1).fn();
  await expired.shift()();
  assert.deepEqual(rules,[own]);
  assert.equal(tint.enabled,true);
  book.selection='B2';
  await tint.show(ref('B2'),undefined,'inputs');
  assert.equal(rules.length,2);
  await tint.clear();
  assert.deepEqual(rules,[own]);
});

test('inserting a row during a preview cannot strand the shifted formatting rule',async t=>{
  const {rules,own,book,tint,sheet}=colorHost(t);
  const get=sheet.getRange.bind(sheet);
  sheet.getRange=address=>{
    const cell=get(address || 'B2');
    const formats=cell.conditionalFormats;
    return Object.create(cell,{conditionalFormats:{value:{get items(){return rules.filter(r=>!address || r===own || r.address===address);},
      load(){},add:formats.add}}});
  };
  tint.enabled=true;
  book.selection='B2';
  await tint.show(ref('B2'),ref('E7'),'inputs');
  assert.equal(rules.length,3);
  rules[1].address='E8';
  rules[2].address='B3';
  await tint.clear();
  assert.deepEqual(rules,[own]);
});

test('cleanup verifies a disappearing rule and retries a blocked deletion without forgetting ownership',async t=>{
  const {rules,own,tint}=colorHost(t);
  tint.enabled=true;
  await tint.show(ref('B2'),undefined,'inputs');
  const remove=rules[1].delete;
  rules[1].delete=()=>{};
  await assert.rejects(()=>tint.clear(),/press Esc again/);
  assert.equal(tint.active,true);
  assert.equal(rules.length,2);
  rules[1].delete=remove;
  await tint.clear();
  assert.equal(tint.active,false);
  assert.deepEqual(rules,[own]);
});

test('colors skip AutoSave and stale selections, roll back a rejected batch and never clear by ID alone',async t=>{
  const {rules,own,book,tint,busy}=colorHost(t);
  tint.enabled=true;
  book.autoSave=true;
  assert.match(await tint.show(ref('B2'),undefined,'inputs'),/AutoSave/);
  book.autoSave=false;
  assert.match(await tint.show(ref('J5'),undefined,'inputs'),/Selection changed/);
  assert.deepEqual(rules,[own]);
  busy();
  assert.match(await tint.show(ref('B2'),undefined,'inputs'),/could not add/);
  assert.deepEqual(rules,[own]);
  await tint.show(ref('B2'),undefined,'inputs');
  rules[1].custom.rule.formula='=A1=1';
  await tint.clear();
  assert.equal(rules.length,2);
});
