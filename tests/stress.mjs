// Bounded, deterministic work in one process at a time. No real Excel,
// credentials, network services, login items or user profiles are needed.
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { performance } from 'node:perf_hooks';
import { TraceOutline } from '../public/build/rows.js';
import { Navigator } from '../public/build/navigation.js';
import { mapKind } from '../public/build/map.js';

assert.equal(typeof global.gc,'function','Run npm run test:stress');
const start=performance.now();
const child=spawnSync(process.execPath,['--max-old-space-size=192','--test','--test-concurrency=1',
  'tests/properties.test.mjs','tests/preview.test.mjs','tests/mac-panel.test.mjs',
  'tests/map-bounds.test.mjs'],{
  stdio:'inherit',env:{...process.env,FT_STRESS:'1',FT_PROPERTY_RUNS:process.env.FT_PROPERTY_RUNS || '50000'}});
if (child.error) throw child.error;
assert.equal(child.status,0,'A stress case failed in the isolated process.');

function trace(address,labels) {
  return {sheetId:'test',sheet:'Test',address,value:'1',formula:'',total:labels.length,
    related:labels.map(label=>({sheetId:'test',sheet:'Test',address:label.split(':')[0],label,value:'1'}))};
}
function deep(count) {
  const make=n=>trace('A'+n,['A'+(n+1)]);
  const tree=new TraceOutline(make(1),'dependents');
  let leaf=tree.loaded(tree.root).references[0];
  for(let i=2;i<count;i++) leaf=tree.attach(make(i),leaf).references[0];
  assert.equal(tree.visible(false).length,count);
  tree.toggleAll(false);
  assert.equal(tree.visible(false).length,2);
  assert.ok(tree.reveal(leaf,false));
  assert.equal(tree.visible(false).at(-1).depth,count-1);
}
function wide(count) {
  const tree=new TraceOutline(trace('A1',Array.from({length:count},(_,i)=>'B'+(2*i+1))),'dependents');
  assert.equal(tree.visible(false).length,2);
  tree.toggleAll(false);
  const view=tree.visible(false);
  assert.equal(view.length,count+2);
  assert.equal(view.at(-1).row.ref.address,'B'+(2*count-1));
  tree.toggleAll(false);
  assert.equal(tree.visible(false).length,2);
}
function wholeSheet() {
  const tree=new TraceOutline(trace('D1',['A1:XFD1048576']),'inputs');
  let rows=tree.visible(false),count=0;
  while (rows.at(-1).row.group) {
    tree.expand(rows.at(-1).row);
    rows=tree.visible(false);
    assert.ok(rows.length<2500 && ++count<20,'Full grid must stay lazy');
  }
  assert.equal(rows.at(-1).row.ref.address,'XFD1048576');
}
function comparisons() {
  const f='=RC[-1]*R2C';
  let changes=0;
  for (let i=0;i<1000000;i++) {
    const kind=mapKind(i%100===0?'=RC[-1]+R2C':f,f,f,'Double');
    if (kind==='unique') changes++;
    else assert.equal(kind,'both');
  }
  assert.equal(changes,10000);
}
const nav=new Navigator(async(_mode,ref)=>trace(ref?.address || 'A1',['B1']));
async function navigation() {
  for (let j=0;j<10;j++) {
    await nav.refresh('inputs',true);
    for (let i=0;i<200;i++) {
      await nav.jump({address:'B'+(i+1),sheetId:'test'},'dependents',{payload:new Array(256).fill(i)});
    }
    let count=0;
    while (nav.canGoBack) { await nav.back(false);count++; }
    assert.equal(count,100,'retained more than 100 history entries');
    nav.reset();
    assert.equal(nav.previousView,undefined);
  }
}

async function loadedHistory() {
  const labels=Array.from({length:1500},(_,i)=>'B'+(2*i+1));
  const nav=new Navigator(async(_mode,ref)=>trace(ref?.address || 'A1',labels),v=>v.outline.historySize);
  await nav.refresh('dependents',true);
  const base=measure();
  let peak=0;
  for (let i=0;i<100;i++) {
    const outline=new TraceOutline(nav.current,'dependents');
    const selected=outline.loaded(outline.root).references[0];
    await nav.jump({address:'A'+(i+2),sheetId:'test'},'dependents',{outline,selected});
    if (i%10===9) {
      peak=Math.max(peak,measure()-base);
      if (peak>64*1048576) break; // A regression should fail gently, never exhaust the process.
    }
  }
  console.log('Live history retained', (peak/1048576).toFixed(2),'MiB for up to 100 real 1,500-link outlines.');
  assert.ok(peak<24*1048576,'large loaded outlines retained by navigation history');
  let views=0;
  for (let i=100;i>0;i--) {
    if(nav.previousView) views++;
    assert.equal((await nav.back(false))?.address,'A'+(i+1));
    assert.equal(nav.current.address,'A'+i);
  }
  assert.ok(views>0 && views<=8,'unexpected number of large snapshots');
  assert.equal(nav.canGoBack,false);
  nav.reset();
}

function measure() {
  global.gc();
  return process.memoryUsage().heapUsed;
}
await loadedHistory();
deep(20000);
wide(25000);
wholeSheet();
comparisons();
await navigation();
const before=measure(),samples=[];
for (let pass=0;pass<12;pass++) {
  for (let i=0;i<8;i++) {
    wide(5000);
    wholeSheet();
  }
  await navigation();
  await new Promise(resolve=>setImmediate(resolve));
  samples.push(measure());
}
const mb=bytes=>(bytes/1048576).toFixed(2);
const growth=samples.at(-1)-before;
console.log('Depth 20,000, width 25,000, 96 more 5,000-link trees, full-sheet subdivisions, 1,000,000 comparisons and 26,000 jumps passed.');
console.log('Node heap after GC, MiB:',[before,...samples].map(mb).join(', '));
console.log('Heap change',mb(growth),'MiB. Elapsed',((performance.now()-start)/1000).toFixed(2),'seconds.');
// Leave headroom for warmed JIT code and V8's per-version caches. This catches
// retained trees in this Node harness, not a claim about WebKit or Excel RSS.
assert.ok(growth<20*1048576,'more than 20 MiB retained after trace workloads');
