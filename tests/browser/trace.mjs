import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { EventEmitter, once } from 'node:events';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import assert from 'node:assert/strict';
import { testPaneRetention } from './retention.mjs';
import { testMap } from './map.mjs';
import { testLongFormula } from './long-formula.mjs';
import {verifyVisuals,checkDisclosure,checkNumbers,checkPreviewVisuals} from './visuals.mjs';
import {testWindow} from './dialog.mjs';
import {testMacPanel} from './panel.mjs';
import {testOutline} from './outline.mjs';
import { chromium, webkit } from 'playwright';
import issuer from '../../portable/certificate.cjs';
import { createPaneServer } from '../../scripts/pane-server.mjs';

let areas=[];
const events=new EventEmitter();
const overlay={close(){},update(frame){
  areas=frame.areas;
  if (!areas.length) events.emit('tint-cleared');
  return 200;
}};

// With --packaged the test runs inside the extracted app's bundled Node. Start
// once in an empty profile, restart silently, then run the same key sequences
// against the actual loopback helper and the app's own pane assets.
async function startServer() {
  if (process.argv[2] !== '--packaged') {
    const server = createPaneServer(issuer.createIdentity(),overlay);
    server.listen(0,'localhost');
    await once(server,'listening');
    return {port:server.address().port,close:()=>server.close()};
  }
  const {serveDirect} = await import(pathToFileURL(join(process.argv[3],'scripts/mac-direct.mjs')));
  const home=await mkdtemp(join(tmpdir(),'Formula Trace WebKit '));
  const keys=new Map();
  let active,approved=false,enrollments=0;
  const config={port:0,home,overlay,
    vault(op,hash,key){
      if (op==='put') keys.set(hash,key);
      if (op==='get') return keys.get(hash);
      if (op==='drop') keys.delete(hash);
    },
    trust:{
      approve(){approved=true;enrollments++;},
      verify(){return approved;},
      revoke(){approved=false;}
    }
  };
  const close=async()=>{
    try {
      active?.close();
      await serveDirect({...config,operation:'remove'});
      assert.equal(keys.size,0);
    } finally { await rm(home,{force:true,recursive:true}); }
  };
  try {
    active=await serveDirect({...config,operation:'setup'});
    active.close();
    active=await serveDirect({...config,operation:'start'});
    assert.equal(enrollments,1);
    return {port:active.port,close};
  } catch (error) { await close(); throw error; }
}

const server=await startServer();
let browser;
try {
  browser = process.env.CHROMIUM_EXECUTABLE
    ? await chromium.launch({executablePath:process.env.CHROMIUM_EXECUTABLE})
    : await webkit.launch();
  const page = await browser.newPage({ignoreHTTPSErrors:true,viewport:{width:350,height:625}});
  const errors = [];
  page.on('pageerror', e=>errors.push(e.message));
  const rawHost = await readFile(new URL('./office-double.js', import.meta.url),'utf8');
  // Retain the selection-only regression run. A separate clean profile below
  // exercises the default behavior without setting any color preference.
  const host=rawHost+'\nlocalStorage.setItem("formulaTrace.autoColors","off");';
  const startup=await browser.newPage({ignoreHTTPSErrors:true});
  try {
    await startup.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({
      contentType:'text/javascript',body:rawHost+`
        window.allowColors=true;
        window.visible=false;
        window.active='Blank!A1';
        window.activeSheet='Blank';
        Object.defineProperty(document,'hidden',{configurable:true,get:()=>!window.visible});
      `
    }));
    await startup.goto('https://localhost:'+server.port);
    await startup.waitForFunction(()=>!!window.commands.TraceInputs && !!window.commands.ReturnCell);
    assert.equal(await startup.evaluate(()=>colorRules.length),0,'runtime warm-up must not format a workbook');
    const rules=()=>startup.evaluate(()=>colorRules.map(rule=>[rule.key,rule.custom.format.fill.color]));
    const waitIdle=async expected=>{
      const start=performance.now();
      await startup.waitForFunction(()=>!colorRules.length &&
        document.querySelector('#tint').textContent==='Color cells',null,{timeout:120000,polling:200});
      const elapsed=(performance.now()-start)/1000;
      assert.ok(elapsed>=87,'a temporary preview disappeared prematurely');
      assert.equal(await startup.evaluate(()=>window.active),expected);
      assert.equal(await startup.evaluate(()=>window.visible),true);
      return elapsed.toFixed(1);
    };
    for (const [command,direction] of [['TraceInputs','precedents'],['TraceUsers','dependents']]) {
      await startup.evaluate(cmd=>commands[cmd](),command);
      assert.deepEqual(await rules(),[['Blank!A1','#F9BED2']]);
      assert.ok((await startup.locator('#status').textContent()).includes('No direct '+direction));
      assert.equal(await startup.locator('#tint').textContent(),'Clear colors');
      await startup.keyboard.press('Escape');
      await startup.waitForFunction(()=>!window.visible && !colorRules.length && window.active==='Blank!A1');
    }
    await startup.evaluate(()=>{manualSelection('Blank!B2');return commands.TraceInputs();});
    assert.deepEqual(await rules(),[['Blank!B2','#F9BED2']]);
    await startup.keyboard.press('ArrowDown');
    await startup.waitForFunction(()=>window.active==='Blank!D4' && colorRules.length===2);
    assert.deepEqual(await rules(),[['Blank!B2','#F9BED2'],['Blank!D4','#ACD9FF']]);
    if (process.env.FT_IDLE_STRESS==='1') {
      const elapsed=await waitIdle('Blank!D4');
      await startup.keyboard.press('ArrowUp');
      await startup.waitForFunction(()=>window.active==='Blank!B2' && colorRules.length===1);
      await startup.keyboard.press('ArrowDown');
      await startup.waitForFunction(()=>window.active==='Blank!D4' && colorRules.length===2);
      console.log('Excel preview tags cleared after',elapsed,'seconds. Same selection, automatic color resumed.');
    }
    await startup.locator('#tint').click();
    await startup.waitForFunction(()=>!colorRules.length && document.querySelector('#tint').textContent==='Color cells');
    await startup.keyboard.press('ArrowDown');
    await startup.waitForFunction(()=>window.active==='Blank!F7');
    assert.deepEqual(await rules(),[]);
    await startup.keyboard.press('Escape');
    await startup.waitForFunction(()=>!window.visible && window.active==='Blank!B2');
    await startup.evaluate(()=>commands.TraceInputs());
    assert.deepEqual(await rules(),[['Blank!B2','#F9BED2']],'clearing one trace must not disable the next');
    await startup.locator('#trace-colors summary').click();
    await startup.locator('#auto-color').uncheck();
    await startup.waitForFunction(()=>!colorRules.length && localStorage.getItem('formulaTrace.autoColors')==='off');
    await startup.locator('#close').click();
    await startup.waitForFunction(()=>!window.visible);
    await startup.reload();
    await startup.waitForFunction(()=>!!window.commands.TraceUsers && !!window.commands.ReturnCell);
    await startup.evaluate(()=>commands.TraceInputs());
    assert.deepEqual(await rules(),[],'the deliberate opt-out survives a new workbook runtime');
    await startup.locator('#trace-colors summary').click();
    await startup.locator('#auto-color').check();
    await startup.waitForFunction(()=>colorRules.length===1);
    await startup.locator('#close').click();
    await startup.waitForFunction(()=>!window.visible && !colorRules.length);
    const frames=[];
    let localReply=428;
    await startup.route('**/cell-preview',route=>{
      frames.push(route.request().postDataJSON());
      const status=localReply;
      if (status===425) localReply=200;
      return route.fulfill({status,body:''});
    });
    for (const key of ['testAutoSave','testReadOnly']) {
      await startup.evaluate(flag=>{window[flag]=true;return commands.TraceInputs();},key);
      assert.deepEqual(await rules(),[]);
      assert.equal(await startup.locator('#tint').textContent(),'Color cells');
      assert.match(await startup.locator('#status').textContent(),/Using Excel selection/);
      await startup.keyboard.press('Escape');
      await startup.waitForFunction(()=>!window.visible);
      await startup.evaluate(flag=>{window[flag]=false;},key);
    }
    localReply=425;
    const firstLocal=frames.length;
    await startup.evaluate(()=>{
      window.testAutoSave=true; window.allowColors=false; manualSelection('Blank!B2');
      return commands.TraceInputs();
    });
    const hasLocal=async()=>{
      await startup.waitForFunction(()=>document.getElementById('tint').textContent==='Clear colors' &&
        document.getElementById('status').textContent.includes('Local colors'));
      assert.deepEqual(await rules(),[]);
    };
    await hasLocal();
    assert.deepEqual(await startup.evaluate(()=>window.layoutRefreshes),[[0,0,0,0]]);
    assert.deepEqual(frames[firstLocal+1],{...frames[firstLocal],claim:false});
    assert.deepEqual(frames.at(-1).areas,[[2,2,2,2,1]]);
    // No visibility or focus event is sent to this docked WebView.
    const beforePause=frames.at(-1);
    localReply=203;
    await startup.waitForFunction(()=>document.getElementById('tint').textContent==='Color cells');
    localReply=200;
    await hasLocal();
    assert.equal(frames.at(-1).token,beforePause.token);
    assert.equal(frames.at(-1).claim,false);
    console.log('Local color returned after a missed Excel focus notification without taking over another trace.');
    for(const address of ['D4','F7','H4:J5']) {
      await startup.keyboard.press('ArrowDown');
      await startup.waitForFunction(address=>window.active==='Blank!'+address,address);
      await startup.waitForFunction(()=>document.getElementById('tint').textContent==='Clear colors');
      await hasLocal();
    }
    await startup.waitForFunction(()=>document.getElementById('step').textContent.includes('H4:J5'));
    assert.deepEqual(frames.at(-1).areas,[[2,2,2,2,1],[4,8,5,10,0]]);
    if (process.env.FT_IDLE_STRESS==='1') {
      const before=frames.length;
      const elapsed=await waitIdle('Blank!H4:J5');
      const requests=frames.length-before;
      assert.deepEqual(frames.at(-1).areas,[]);
      assert.ok(requests>0 && requests<170,'local preview renewal loop exceeded the expected rate');
      await startup.keyboard.press('ArrowUp');
      await startup.waitForFunction(()=>window.active==='Blank!F7');
      await hasLocal();
      await startup.keyboard.press('ArrowDown');
      await startup.waitForFunction(()=>window.active==='Blank!H4:J5');
      await hasLocal();
      console.log('Local preview cleared after',elapsed,'seconds and',requests,'lease messages. Same selection, no rules, resumed.');
    }
    await startup.evaluate(()=>{window.visible=false;document.dispatchEvent(new Event('visibilitychange'));});
    await startup.waitForFunction(()=>document.getElementById('tint').textContent==='Color cells');
    assert.deepEqual(frames.at(-1).areas,[]);
    await startup.evaluate(()=>{window.visible=true;document.dispatchEvent(new Event('visibilitychange'));});
    await hasLocal();
    assert.deepEqual(frames.at(-1).areas,[[2,2,2,2,1],[4,8,5,10,0]]);
    await startup.keyboard.press('Escape');
    await startup.waitForFunction(()=>!window.visible);
    await startup.evaluate(()=>{manualSelection('Blank!D4');return commands.TraceUsers();});
    await startup.keyboard.press('ArrowDown');
    await startup.waitForFunction(()=>window.active==='Blank!B2' && document.getElementById('step').textContent.includes('Dependent'));
    await hasLocal();
    assert.deepEqual(frames.at(-1).areas,[[4,4,4,4,1],[2,2,2,2,2]]);
    await startup.keyboard.press('Escape');
    await startup.waitForFunction(()=>!window.visible);
    assert.deepEqual(frames.at(-1).areas,[]);
    await startup.evaluate(()=>{window.testAutoSave=false;window.allowColors=true;});
    // Switch modes with a live two-color preview. The same trace has
    // to shed its old rules first, even if permission later disappears.
    await startup.evaluate(()=>{manualSelection('Blank!B2');return commands.TraceInputs();});
    await startup.keyboard.press('ArrowDown');
    await startup.waitForFunction(()=>window.active==='Blank!D4' && colorRules.length===2);
    await startup.evaluate(()=>{window.testAutoSave=true;return changeAutoSave();});
    await hasLocal();
    assert.deepEqual(frames.at(-1).areas,[[2,2,2,2,1],[4,4,4,4,0]]);
    await startup.evaluate(()=>{window.allowColors=false;});
    localReply=422;
    await startup.keyboard.press('ArrowDown');
    await startup.waitForFunction(()=>window.active==='Blank!F7' &&
      document.getElementById('status').textContent.includes('Headers unavailable'));
    assert.deepEqual(await rules(),[]);
    localReply=200;
    await startup.keyboard.press('ArrowDown');
    await startup.waitForFunction(()=>window.active==='Blank!H4:J5');
    await hasLocal();
    assert.deepEqual(frames.at(-1).areas,[[2,2,2,2,1],[4,8,5,10,0]]);
    await startup.evaluate(()=>{window.testAutoSave=false;window.allowColors=true;return changeAutoSave();});
    await startup.waitForFunction(()=>colorRules.length===2);
    assert.deepEqual(frames.at(-1).areas,[]);
    assert.deepEqual(await rules(),[['Blank!B2','#F9BED2'],['Blank!H4:J5','#ACD9FF']]);
    if (!(await startup.locator('#local-color').isVisible())) await startup.locator('#trace-colors summary').click();
    await startup.locator('#local-color').check();
    await hasLocal();
    await startup.locator('#close').click();
    await startup.waitForFunction(()=>!window.visible);
    await startup.reload();
    await startup.waitForFunction(()=>!!window.commands.TraceInputs && !!window.commands.ReturnCell);
    await startup.evaluate(()=>{window.allowColors=false;manualSelection('Blank!B2');return commands.TraceInputs();});
    await hasLocal();
    assert.equal(await startup.locator('#local-color').isChecked(),true);
    if (!(await startup.locator('#local-color').isVisible())) await startup.locator('#trace-colors summary').click();
    await startup.locator('#check-grid').click();
    await startup.waitForFunction(()=>document.getElementById('grid-detail').textContent.includes('Horizontal'));
    assert.doesNotMatch(await startup.locator('#grid-detail').textContent(),/Blank|B2|SUM\(/);
    await startup.evaluate(()=>manualSelection('Blank!D4'));
    await startup.waitForFunction(()=>document.getElementById('step').textContent.includes('Grid selection'));
    assert.deepEqual(frames.at(-1).areas,[]);
    // A simulated worksheet event does not move browser focus. Chromium
    // keeps it on Check grid, where arrows scroll the settings. Explicitly
    // return to the outline before testing the trace's arrow shortcut.
    const previousFocus=await startup.evaluate(()=>document.activeElement?.id || document.activeElement?.tagName);
    await startup.locator('#rows tr[aria-current="true"]').focus();
    await startup.keyboard.press('ArrowDown');
    await startup.waitForFunction(()=>window.active==='Blank!D4' &&
      document.getElementById('step').textContent.includes('Precedent'));
    await hasLocal();
    assert.deepEqual(frames.at(-1).areas,[[2,2,2,2,1],[4,4,4,4,0]]);
    console.log('Grid recovery resumed at D4 after returning from',previousFocus);
    await startup.evaluate(()=>{window.allowColors=true;});
    if (!(await startup.locator('#local-color').isVisible())) await startup.locator('#trace-colors summary').click();
    await startup.locator('#local-color').uncheck();
    await startup.waitForFunction(()=>colorRules.length===2);
    await startup.locator('#close').click();
    await startup.waitForFunction(()=>!window.visible && !colorRules.length);
    assert.equal(await startup.evaluate(()=>window.formatAccesses),0);
    console.log('Live AutoSave changes released the old preview. Unavailable headers added no rules, and local colors recovered on the next reference.');
    console.log('AutoSave local-only preview passed for both directions, six empty cells, deactivation, Escape and no workbook formatting.');
    await startup.evaluate(()=>{manualSelection('Blank!D4');return commands.TraceUsers();});
    await startup.keyboard.press('ArrowDown');
    await startup.waitForFunction(()=>window.active==='Blank!B2' && colorRules.length===2);
    assert.deepEqual(await rules(),[['Blank!D4','#F9BED2'],['Blank!B2','#AEECC4']]);
    await startup.keyboard.press('Escape');
    await startup.waitForFunction(()=>!window.visible && window.active==='Blank!D4' && !colorRules.length);
    assert.equal(await startup.evaluate(()=>window.formatAccesses),0);
    console.log('Automatic color passed on a blank source, empty references, dependents, Escape, opt-out and safe fallbacks.');
  } finally { await startup.close(); }
  // Hold the pane module while the host dispatches the first shortcut. The
  // request must survive startup and open the right list exactly once.
  for (const [id,last] of [['TraceInputs','Debt!B4'],['TraceUsers','Debt!B7']]) {
    const fresh=await browser.newPage({ignoreHTTPSErrors:true});
    const {promise,resolve}=Promise.withResolvers();
    try {
      await fresh.route('https://appsforoffice.microsoft.com/**',route=>route.fulfill({
        contentType:'text/javascript',body:rawHost+'\nwindow.allowColors=true;window.visible=false;window.showCount=0;'+
          'Office.addin.showAsTaskpane=async()=>{window.showCount++;hostVisibility(true);};'
      }));
      await fresh.route('**/build/pane.js',async route=>{await promise;await route.continue();});
      await fresh.goto('https://localhost:'+server.port,{waitUntil:'commit'});
      await fresh.waitForFunction(id=>!!window.commands?.[id],id,{timeout:3500});
      await fresh.evaluate(id=>{window.firstAction=commands[id]();},id);
      resolve();
      await fresh.evaluate(()=>firstAction);
      assert.equal(await fresh.evaluate(()=>window.showCount),1);
      assert.deepEqual(await fresh.evaluate(()=>colorRules.map(r=>r.key)),['Summary!B2']);
      assert.equal(await fresh.locator('#rows tr').last().locator('td').last().textContent(),last);
      await fresh.keyboard.press('Escape');
      await fresh.waitForFunction(()=>!window.visible && window.active==='Summary!B2' && !colorRules.length);
    } finally { resolve();await fresh.close(); }
  }
  await page.route('https://appsforoffice.microsoft.com/**', route=>route.fulfill({contentType:'text/javascript',body:host}));
  await page.goto('https://localhost:'+server.port);
  await page.waitForFunction(()=>window.commands?.TraceInputs && document.querySelectorAll('#rows tr').length===3);
  const appearances=[];
  for (const [width,height,colorScheme] of [[270,500,'dark'],[304,242,'light'],[350,625,'dark'],[350,625,'light']]) {
    await page.setViewportSize({width,height});
    await page.emulateMedia({colorScheme});
    appearances.push(await page.evaluate(()=>{
      const root=document.documentElement;
      const source=document.querySelector('#formula');
      const controls=document.querySelectorAll('nav button,#view-setting button,#options button,footer button');
      if (!root.classList.contains('mac-pane') || root.scrollWidth>innerWidth ||
          [...controls].some(el=>el.scrollWidth>el.clientWidth+1 || el.getBoundingClientRect().right>innerWidth+1) ||
          document.getElementById('close').getBoundingClientRect().bottom>innerHeight+1)
        throw Error('Clipped Mac pane controls at '+innerWidth+' x '+innerHeight);
      return [getComputedStyle(source).backgroundColor,getComputedStyle(source).color];
    }));
  }
  for (const i of [0,1]) assert.notEqual(appearances[2][i],appearances[3][i]);
  async function step(key,address) {
    await page.keyboard.press(key);
    await page.waitForFunction(target=>window.active===target && document.activeElement?.matches('#rows tr[aria-current=true]') &&
      document.querySelector('#step').textContent.includes(target),address);
  }
  await page.evaluate(()=>commands.TraceInputs());
  await page.waitForFunction(()=>document.querySelector('#tint').dataset.mode==='selection');
  assert.deepEqual(areas,[]);
  await step('ArrowDown','Cash Flow!B4');
  await checkDisclosure(page,['true','false','false']);
  await verifyVisuals(page,'pane','selection');
  await checkPreviewVisuals(page,page,'pane');
  assert.equal(await page.locator('#tint').textContent(),'Color cells');
  assert.deepEqual(areas,[]);
  await step('ArrowDown','Debt!B4');
  await step('ArrowUp','Cash Flow!B4');
  const leavesCommandQToHost = await page.evaluate(() =>
    document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {
      key: 'q', metaKey: true, bubbles: true, cancelable: true
    }))
  );
  assert.equal(leavesCommandQToHost, true);
  await page.keyboard.press('ArrowRight');
  await page.waitForFunction(()=>document.querySelector('#formula').textContent==='=B2-B3');
  const locations=()=>page.locator('#rows tr td:last-child').allTextContents();
  assert.deepEqual(await locations(),['Summary!B2','Cash Flow!B4','Cash Flow!B2','Cash Flow!B3','Debt!B4'],
    'Right should expand every direct precedent in place, retaining the source and other branches');
  assert.deepEqual(await page.locator('#rows tr td:nth-child(3)').allTextContents(),['1.50x','150','200','50','100']);
  assert.equal(await page.evaluate(()=>window.active),'Cash Flow!B4');
  await page.keyboard.press('h');
  await page.waitForFunction(()=>window.active==='Cash Flow!B2:B3' && document.querySelectorAll('#rows .highlighted').length===2);
  assert.deepEqual(await page.locator('#formula mark').allTextContents(),['B2','B3']);
  await step('ArrowDown','Cash Flow!B2');
  await checkDisclosure(page,['true','true',null,null,'false']);
  await verifyVisuals(page,'pane','nested');
  assert.deepEqual(await page.locator('#formula mark').allTextContents(),['B2']);
  assert.equal(await page.locator('#rows .highlighted').count(),0);
  await step('ArrowUp','Cash Flow!B4');
  await step('ArrowUp','Summary!B2');
  await page.keyboard.press('h');
  await page.waitForFunction(()=>document.querySelector('#step').textContent==='Cash Flow!B4 highlighted');
  assert.deepEqual(await page.locator('#rows tr.highlighted td:last-child').allTextContents(),['Cash Flow!B4'],
    'An open branch stays highlighted as a direct link without also tinting its children');
  await page.keyboard.press('h');
  await page.waitForFunction(()=>window.active==='Summary!B2' && !document.querySelector('#rows .highlighted'));
  await step('ArrowDown','Cash Flow!B4');
  await step('ArrowRight','Cash Flow!B2');
  await step('ArrowLeft','Cash Flow!B4');
  await page.keyboard.press('ArrowLeft');
  await page.waitForFunction(()=>document.querySelectorAll('#rows tr').length===3);
  // Match Excel's short, docked Mac pane. Expanding near the bottom must
  // bring the new children into view without hiding their parent.
  await page.setViewportSize({width:304,height:242});
  await step('ArrowDown','Debt!B4');
  await page.keyboard.press('ArrowRight');
  await page.waitForFunction(()=>document.querySelector('#formula').textContent==='=B2+B3');
  async function visibleRows() {
    return page.evaluate(()=>{
      const top=document.querySelector('thead th').getBoundingClientRect().bottom;
      const scroll=document.querySelector('#scroll');
      const bottom=scroll.getBoundingClientRect().top+scroll.clientTop+scroll.clientHeight;
      return [...document.querySelectorAll('#rows tr')].filter(row=>{
        const r=row.getBoundingClientRect();
        return r.top>=top-1 && r.bottom<=bottom+1;
      }).map(row=>row.cells[3].textContent);
    });
  }
  assert.deepEqual((await visibleRows()).slice(-3),['Debt!B4','Debt!B2','Debt!B3']);
  await step('ArrowDown','Debt!B2');
  await step('ArrowDown','Debt!B3');
  await step('ArrowUp','Debt!B2');
  await step('ArrowUp','Debt!B4');
  await step('ArrowUp','Cash Flow!B4');
  assert.ok((await visibleRows()).includes('Cash Flow!B4'));
  assert.equal(await page.evaluate(()=>document.querySelector('#close').getBoundingClientRect().bottom<=innerHeight),true);
  // In a short pane the settings sit below the fold. Collapsing them
  // should restore the whole command bar without changing the selection.
  await page.locator('#keys summary').click();
  await page.waitForFunction(()=>document.querySelector('#keys').open && window.scrollY>0);
  await page.locator('#keys summary').click();
  await page.waitForFunction(()=>!document.querySelector('#keys').open && window.scrollY===0,undefined,{timeout:3000});
  assert.equal(await page.evaluate(()=>window.active),'Cash Flow!B4');
  await page.locator('#rows tr[aria-current=true]').focus();
  await page.setViewportSize({width:350,height:625});
  await step('Home','Summary!B2');
  await page.evaluate(()=>commands.TraceUsers());
  await step('ArrowDown','Cash Flow!B7');
  await step('ArrowDown','Debt!B7');
  await checkDisclosure(page,['true',null,null]);
  // The host simulates a successful selection and a subsequent loss of pane focus.
  // Each step above requires the application to regain focus and display the right row.
  assert.equal(await page.locator('#target-formula').textContent(),'=IF(Summary!B2>=1,"Pass","Fail")');
  await page.keyboard.press('Enter');
  await page.waitForFunction(()=>!window.visible && window.active==='Debt!B7');
  await page.evaluate(()=>commands.ReturnCell());
  assert.equal(await page.evaluate(()=>window.active),'Summary!B2');

  async function closedAt(address) {
    // The native X hides the pane before its asynchronous close handler runs.
    // Excel exposes the restored selection before the last sync completes.
    // Wait for the pane's own cleanup signal as well as the host state.
    await page.waitForFunction(target=>!window.visible && window.active===target &&
      document.querySelector('#highlight').getAttribute('aria-pressed')==='false',address);
    assert.equal(await page.locator('#highlight').getAttribute('aria-pressed'),'false');
    assert.equal(await page.locator('#rows .highlighted').count(),0);
    assert.equal(await page.locator('#tint').getAttribute('data-mode'),'off');
    await page.waitForFunction(()=>!document.querySelector('#rows tr') && !document.getElementById('formula').textContent,undefined,{timeout:2500});
    if (areas.length) await once(events,'tint-cleared',{signal:AbortSignal.timeout(2000)});
    assert.deepEqual(areas,[]);
  }
  // Expanding a dependent shows every direct use without discarding the
  // earlier links. Reverse the whole route, including both worksheet changes.
  await page.evaluate(()=>{manualSelection('Cash Flow!B2');return commands.TraceUsers();});
  await step('ArrowDown','Cash Flow!B4');
  await page.keyboard.press('ArrowRight');
  await page.waitForFunction(()=>document.querySelectorAll('#rows tr').length===3);
  await step('ArrowRight','Summary!B2');
  await page.keyboard.press('ArrowRight');
  await page.waitForFunction(()=>document.querySelectorAll('#rows tr').length===5);
  assert.deepEqual(await locations(),['Cash Flow!B2','Cash Flow!B4','Summary!B2','Cash Flow!B7','Debt!B7']);
  await checkDisclosure(page,['true','true','true',null,null]);
  assert.deepEqual(await page.locator('#rows tr').evaluateAll(rows=>rows.map(row=>row.ariaLevel)),['1','2','3','4','4']);
  await step('ArrowDown','Cash Flow!B7');
  await step('ArrowDown','Debt!B7');
  await page.keyboard.press('ArrowRight');
  await page.waitForFunction(()=>document.querySelector('#status').textContent.includes('No direct dependents'));
  assert.equal(await page.locator('#rows tr').count(),5);
  assert.equal(await page.evaluate(()=>window.active),'Debt!B7');
  await step('ArrowUp','Cash Flow!B7');
  await step('ArrowUp','Summary!B2');
  await step('ArrowUp','Cash Flow!B4');
  await step('ArrowUp','Cash Flow!B2');
  await page.keyboard.press('Escape');
  await closedAt('Cash Flow!B2');
  await page.evaluate(()=>manualSelection('Summary!B2'));

  // A direction switch within an open branch is a separate list. Up at
  // its beginning resumes the exact nested row, keeping its siblings.
  await page.evaluate(()=>commands.TraceInputs());
  await step('ArrowDown','Cash Flow!B4');
  await page.keyboard.press('ArrowRight');
  await page.waitForFunction(()=>document.querySelectorAll('#rows tr').length===5);
  await step('ArrowDown','Cash Flow!B2');
  await page.keyboard.press('Control+Shift+q');
  await page.waitForFunction(()=>document.querySelector('#dependents').getAttribute('aria-pressed')==='true');
  await page.keyboard.press('ArrowUp');
  await page.waitForFunction(()=>document.querySelector('#inputs').getAttribute('aria-pressed')==='true' &&
    document.querySelector('#rows tr[aria-current=true] td:last-child').textContent==='Cash Flow!B2' &&
    document.activeElement?.matches('#rows tr[aria-current=true]'));
  assert.deepEqual(await locations(),['Summary!B2','Cash Flow!B4','Cash Flow!B2','Cash Flow!B3','Debt!B4']);
  await step('ArrowUp','Cash Flow!B4');
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');

  // A coauthor can replace the source formula while a separate list is
  // active. Even if the change event is delayed, Back has a fresh inspection.
  await page.evaluate(()=>commands.TraceInputs());
  await step('ArrowDown','Cash Flow!B4');
  await page.keyboard.press('Control+Shift+q');
  await page.waitForFunction(()=>document.querySelector('#dependents').getAttribute('aria-pressed')==='true');
  await page.evaluate(()=>{ window.oldSource=sample['Summary!B2'];sample['Summary!B2']=['=Debt!B4*2','200',['Debt!B4']]; });
  await page.keyboard.press('ArrowUp');
  await page.waitForFunction(()=>document.querySelector('#inputs').getAttribute('aria-pressed')==='true');
  assert.equal(await page.locator('#formula').textContent(),'=Debt!B4*2','Back reused a stale formula');
  assert.deepEqual(await locations(),['Summary!B2','Debt!B4']);
  await page.waitForFunction(()=>window.active==='Summary!B2' && document.activeElement?.matches('#rows tr[aria-current=true]'));
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');
  await page.evaluate(()=>{sample['Summary!B2']=window.oldSource;delete window.oldSource;});

  // The same root value can conceal edits deeper in the old outline.
  await page.evaluate(()=>commands.TraceInputs());
  await step('ArrowDown','Cash Flow!B4');
  await page.keyboard.press('ArrowRight');
  await page.waitForFunction(()=>document.querySelectorAll('#rows tr').length===5);
  await step('ArrowDown','Cash Flow!B2');
  await page.keyboard.press('Control+Shift+q');
  await page.waitForFunction(()=>document.querySelector('#dependents').getAttribute('aria-pressed')==='true');
  await page.evaluate(async()=>{sample['Cash Flow!B4'][0]='=2*(B2-B3)/2';await workbookChanged();});
  await page.keyboard.press('ArrowUp');
  await page.waitForFunction(()=>document.querySelector('#inputs').getAttribute('aria-pressed')==='true' &&
    window.active==='Summary!B2' && document.activeElement?.matches('#rows tr[aria-current=true]'));
  assert.deepEqual(await locations(),['Summary!B2','Cash Flow!B4','Debt!B4']);
  await step('ArrowDown','Cash Flow!B4');
  await page.keyboard.press('ArrowRight');
  await page.waitForFunction(()=>document.querySelector('#formula').textContent==='=2*(B2-B3)/2');
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');
  await page.evaluate(()=>{sample['Cash Flow!B4'][0]='=B2-B3';});
  console.log('Back refreshed an edited root and discarded a stale nested branch after a worksheet change.');

  // Pane-local Ctrl+Shift+Q must use dependents even while browsing a precedent.
  await page.evaluate(()=>commands.TraceInputs());
  await step('ArrowDown','Cash Flow!B4');
  await page.keyboard.press('Control+Shift+q');
  await page.waitForFunction(()=>document.querySelector('#dependents').getAttribute('aria-pressed')==='true');
  await step('ArrowDown','Summary!B2');
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');

  // Escape after a deep drill must close at the initial source, even from a form field.
  await page.evaluate(()=>commands.TraceInputs());
  await step('ArrowDown','Cash Flow!B4');
  await page.keyboard.press('ArrowRight');
  await page.waitForFunction(()=>document.querySelector('#formula').textContent==='=B2-B3');
  await step('ArrowDown','Cash Flow!B2');
  await page.locator('#keys summary').click();
  await page.locator('input[name=TraceUsers]').focus();
  assert.equal(await page.locator('input[name=TraceUsers]').inputValue(),'Ctrl+Shift+Q');
  const binding=page.locator('input[name=TraceUsers]');
  await binding.fill('Ctrl+Shift+P');
  await page.locator('#bindings button').click();
  await page.waitForFunction(()=>window.lastUpdate?.TraceUsers==='Ctrl+Shift+P');
  assert.deepEqual(await page.evaluate(()=>window.lastUpdate),{TraceUsers:'Ctrl+Shift+P'});
  await binding.fill('');
  await page.locator('#bindings button').click();
  await page.waitForFunction(()=>document.querySelector('input[name=TraceUsers]').value==='Ctrl+Shift+Q');
  assert.deepEqual(await page.evaluate(()=>window.lastUpdate),{TraceUsers:null});
  await binding.focus();
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');

  async function highlight(key='h') {
    if (key==='click') await page.locator('#highlight').click();
    else await page.keyboard.press(key);
    await page.waitForFunction(()=>window.active==='Map example!E4,B4' &&
      document.querySelectorAll('#rows .highlighted').length===2);
    assert.deepEqual(await page.locator('#formula mark').allTextContents(),['E4','B4']);
    assert.deepEqual(areas,[],'Excel selects both links without a screen overlay');
  }
  await page.evaluate(()=>{manualSelection('Map example!G6');return commands.TraceInputs();});
  await highlight();
  await page.keyboard.press('h');
  await page.waitForFunction(()=>window.active==='Map example!G6' && !document.querySelector('#rows .highlighted'));
  await highlight('click');
  await step('ArrowDown','Map example!E4');
  assert.equal(await page.locator('#rows .highlighted').count(),0);
  assert.deepEqual(await page.locator('#formula mark').allTextContents(),['E4']);
  await step('ArrowDown','Map example!B4');
  await step('ArrowDown','Debt!B4');
  await page.keyboard.press('h');
  await page.waitForFunction(()=>document.querySelector('#step').textContent==='Debt!B4 highlighted');
  assert.deepEqual(await page.locator('#formula mark').allTextContents(),['Debt!B4']);
  await page.keyboard.press('Escape');
  await closedAt('Map example!G6');

  // The host X still restores a live preview, but respects a later manual selection.
  await page.evaluate(()=>commands.TraceInputs());
  await highlight();
  await page.evaluate(()=>hostVisibility(false));
  await closedAt('Map example!G6');
  await page.evaluate(()=>hostVisibility(true));
  await page.waitForFunction(()=>document.activeElement?.matches('#rows tr.source'));
  await highlight();
  await page.evaluate(()=>manualSelection('Debt!B3'));
  await page.waitForFunction(()=>!document.querySelector('#rows .highlighted'));
  await page.evaluate(()=>hostVisibility(false));
  await closedAt('Debt!B3');
  await page.evaluate(()=>{manualSelection('Map example!G6');return commands.TraceInputs();});
  await highlight();
  await page.keyboard.press('Enter');
  await closedAt('Map example!E4');

  async function rowCount(n) {
    await page.waitForFunction(count=>document.querySelectorAll('#rows tr').length===count &&
      document.activeElement?.matches('#rows tr[aria-current=true]'),n);
  }
  async function groupStep(key,first) {
    await page.keyboard.press(key);
    await page.waitForFunction(address=>window.active===address &&
      document.activeElement?.matches('#rows tr.group[aria-current=true]'),first);
  }
  // A Mac keypress can also arrive through *both* handlers in either order.
  async function pairedCommand(dependents,officeFirst) {
    await page.evaluate(async ({dependents,officeFirst})=>{
      const emit=()=>document.activeElement.dispatchEvent(new KeyboardEvent('keydown',{
        key:dependents?'Q':'q',ctrlKey:true,shiftKey:dependents,bubbles:true,cancelable:true
      }));
      const command=dependents ? commands.TraceUsers : commands.TraceInputs;
      if (!officeFirst) emit();
      const handled=command();
      if (officeFirst) emit();
      await handled;
    },{dependents,officeFirst});
  }
  // Both input groups are sparse. Never label or select the intervening cells.
  await page.evaluate(()=>{manualSelection('Group demo!A1');return commands.TraceInputs();});
  assert.deepEqual(await locations(),['Group demo!A1','North Team','South']);
  assert.deepEqual(await page.locator('#rows .group td:first-child').allTextContents(),['▸Links','▸Links']);
  assert.deepEqual(await page.locator('#rows .group td:nth-child(3)').allTextContents(),['6 refs','6 refs']);
  assert.equal(await page.locator('#list').textContent(),'Expand all');
  // Excel for Mac may intercept Ctrl+Q and issue its Office command instead
  // of dispatching keydown to the focused row. Both must toggle the same list.
  await page.evaluate(()=>commands.TraceInputs());
  await rowCount(15);
  await page.evaluate(()=>commands.TraceInputs());
  await rowCount(3);
  await pairedCommand(false,true);
  await rowCount(15);
  await pairedCommand(false,false);
  await rowCount(3);
  await groupStep('ArrowDown','North Team!A2');
  await groupStep('ArrowDown','South!A2');
  await page.keyboard.press('h');
  await page.waitForFunction(()=>window.active==='South!A2,A4,A6,A8,A10,A12' &&
    document.querySelector('#step').textContent==='6 areas on South highlighted');
  assert.equal(await page.locator('#rows tr.highlighted').count(),1);
  assert.deepEqual(await page.locator('#formula mark').allTextContents(),['South!A2','South!A4','South!A6','South!A8','South!A10','South!A12']);
  await groupStep('ArrowUp','North Team!A2');
  await page.keyboard.press('ArrowRight');
  await rowCount(9);
  assert.equal(await page.locator('#highlight').getAttribute('aria-pressed'),'false');
  await step('ArrowRight','North Team!A2');
  await step('ArrowDown','North Team!A4');
  await step('ArrowUp','North Team!A2');
  await groupStep('ArrowUp','North Team!A2');
  await page.keyboard.press('ArrowLeft');
  await rowCount(3);
  await step('ArrowLeft','Group demo!A1');
  await page.keyboard.press('Control+q');
  await rowCount(15);
  assert.equal(await page.locator('#list').textContent(),'Collapse all');
  await page.locator('#list').click();
  await rowCount(3);
  await page.locator('#rows tr.source').dblclick();
  await rowCount(15);
  // Selection can blur the Mac pane after the first click. WebKit still
  // delivers the second pointer release but can omit the dblclick event.
  await page.locator('#rows tr.source').dispatchEvent('pointerup',{button:0,detail:2});
  await rowCount(3);
  await page.locator('#rows tr.group').first().dblclick();
  await rowCount(9);
  await step('Home','Group demo!A1');
  await page.keyboard.press('Control+q');
  await rowCount(15);
  await page.keyboard.press('Control+q');
  await rowCount(3);
  await groupStep('ArrowDown','North Team!A2');
  await page.evaluate(()=>commands.TraceUsers());
  assert.equal(await page.locator('#dependents').getAttribute('aria-pressed'),'true');
  assert.equal(await page.locator('#step').textContent(),'Exploring North Team!A2');
  await page.keyboard.press('ArrowUp');
  await rowCount(3);
  assert.equal(await page.locator('#step').textContent(),'6 refs · North Team · First A2');
  await page.keyboard.press('Escape');
  await closedAt('Group demo!A1');

  // An Excel area can be explored a cell at a time. Values for individual
  // cells on later pages should appear without first visiting every row.
  await page.evaluate(()=>{manualSelection('Group demo!A2');return commands.TraceInputs();});
  assert.deepEqual(await locations(),['Group demo!A2','North Team!D1:D103']);
  await step('ArrowDown','North Team!D1:D103');
  assert.equal(await page.locator('#rows tr.group td:nth-child(3)').textContent(),'103 cells');
  await page.keyboard.press('ArrowRight');
  await rowCount(100);
  await step('ArrowRight','North Team!D1');
  assert.equal(await page.locator('#step').textContent(),'Cell 1 of 103 · North Team!D1');
  await page.locator('#next-page').click();
  await rowCount(5);
  assert.deepEqual(await page.locator('#rows tr td:nth-child(3)').allTextContents(),['99','100','101','102','103']);
  await step('ArrowUp','North Team!D98');
  await step('ArrowLeft','North Team!D1:D103');
  await page.keyboard.press('ArrowLeft');
  await rowCount(2);
  await page.keyboard.press('Escape');
  await closedAt('Group demo!A2');
  assert.equal(await page.evaluate(()=>window.lastSelection['North Team']),'D1',
    'Leaving a range preview should not leave a large block selected on the other sheet');

  // A large set of direct uses spans multiple pages. Up must page back
  // to the preceding visible row and leave keyboard focus on that row.
  await page.evaluate(()=>{manualSelection('Many links!A1');return commands.TraceUsers();});
  assert.deepEqual(await locations(),['Many links!A1','Many links']);
  assert.equal(await page.locator('#rows .group td:first-child').textContent(),'▸B1:B103');
  assert.equal(await page.locator('#rows .group td:nth-child(3)').textContent(),'103 cells');
  await page.evaluate(()=>{
    // Close the keyboard editor from the preceding shortcut test so more
    // than the source and the group header fit in the pane.
    document.querySelectorAll('details[open]').forEach(item=>item.open=false);
    window.childCounts=[];
  });
  await page.evaluate(()=>commands.TraceUsers());
  await rowCount(100);
  const firstScreen=(await visibleRows()).filter(key=>key.startsWith('Many links!B'));
  assert.ok(firstScreen.length>=2 && firstScreen.length<25,JSON.stringify(await visibleRows()));
  await page.waitForFunction(key=>window.childCounts.some(([address])=>address===key),firstScreen.at(-1),{timeout:4000});
  assert.equal(await page.evaluate(()=>window.childCounts.some(([address])=>/^Many links!B(?:[3-9]\d|10\d)$/.test(address))),false,
    'a grouped branch must not crawl the rest of the sheet');
  await page.evaluate(()=>commands.TraceUsers());
  await rowCount(2);
  await pairedCommand(true,true);
  await rowCount(100);
  await pairedCommand(true,false);
  await rowCount(2);
  await groupStep('ArrowDown','Many links!B1');
  await page.keyboard.press('ArrowRight');
  await rowCount(100);
  await step('ArrowRight','Many links!B1');
  await groupStep('ArrowUp','Many links!B1');
  await page.keyboard.press('ArrowLeft');
  await rowCount(2);
  await step('Home','Many links!A1');
  await page.keyboard.press('Control+Shift+q');
  await rowCount(100);
  await page.locator('#next-page').click();
  await page.waitForFunction(()=>window.active==='Many links!B99' && document.activeElement?.matches('#rows tr'));
  await page.waitForFunction(()=>window.childCounts.some(([key])=>key==='Many links!B99'),undefined,{timeout:4000});
  assert.equal(await page.evaluate(()=>window.childCounts.filter(([key])=>key==='Many links!B1').length),1,
    'returning to an already checked row should reuse the answer for this trace');
  await step('ArrowUp','Many links!B98');
  assert.equal(await page.locator('#rows tr').count(),100);
  assert.ok((await visibleRows()).includes('Many links!B98'));
  await step('ArrowDown','Many links!B99');
  await step('ArrowDown','Many links!B100');
  await step('ArrowDown','Many links!B101');
  await step('ArrowUp','Many links!B100');
  await step('Home','Many links!A1');
  await page.keyboard.press('Control+Shift+q');
  await rowCount(2);
  assert.equal(await page.locator('#pages').isVisible(),false);
  await page.keyboard.press('Escape');
  await closedAt('Many links!A1');

  // The shortcuts combine areas. H stays on one sheet and Escape must
  // restore even the source without links, in its original position.
  for (const users of [false,true]) {
    const source='Start!B2,C8,B3',prefix=users?'Totals!D':'Report!B';
    const range=prefix+'2:'+prefix.at(-1)+'7';
    const single=users?'Cross!D2':'Other!B2';
    await page.evaluate(({users,source})=>{
      manualSelection(source);
      return users ? commands.TraceUsers() : commands.TraceInputs();
    },{users,source});
    assert.deepEqual(await locations(),[source,range,single]);
    assert.equal(await page.locator('#formula').textContent(),'7 direct '+(users?'dependents':'precedents')+' · 2 sheets');
    assert.deepEqual(await page.locator('#rows tr td:nth-child(3)').allTextContents(),
      ['3 cells','6 cells',users?'1260':'450']);
    await step('ArrowDown',range);
    await page.keyboard.press('ArrowRight');
    await rowCount(9);
    assert.deepEqual((await locations()).slice(2,8),Array.from({length:6},(_,i)=>prefix+(i+2)));
    await step('ArrowDown',prefix+'2');
    await step('ArrowDown',prefix+'3');
    await step('ArrowUp',prefix+'2');
    await step('ArrowLeft',range);
    await page.keyboard.press('ArrowLeft');
    await rowCount(3);
    await step('ArrowDown',single);
    await page.keyboard.press('h');
    await page.waitForFunction(()=>document.querySelector('#highlight').getAttribute('aria-pressed')==='true');
    assert.equal(await page.evaluate(()=>window.active),single);
    assert.equal(await page.locator('#rows .highlighted').count(),1);
    await page.keyboard.press('Escape');
    await closedAt(source);
  }

  // A real grid move takes priority over the previous list, even in the same direction.
  await page.evaluate(()=>{manualSelection('Group demo!A1');return commands.TraceInputs();});
  await page.evaluate(()=>{manualSelection('Group demo!A2');return commands.TraceInputs();});
  assert.deepEqual(await locations(),['Group demo!A2','North Team!D1:D103']);
  await page.keyboard.press('Escape');
  await closedAt('Group demo!A2');
  // A single list entry covers all matching source spans. The expression
  // tree still treats each occurrence as its own component.
  await page.evaluate(()=>{manualSelection('Repeat!A1');return commands.TraceInputs();});
  await step('ArrowDown','Repeat!B1');
  assert.deepEqual(await page.locator('#formula mark').allTextContents(),['B1','$B$1','B1%']);
  await page.keyboard.press('h');
  await page.waitForFunction(()=>document.querySelector('#highlight').getAttribute('aria-pressed')==='true');
  assert.equal(await page.locator('#formula').textContent(),'=B1+$B$1+B1%');
  assert.deepEqual(await page.locator('#formula mark').allTextContents(),['B1','$B$1','B1%']);
  await page.keyboard.press('Escape');
  await closedAt('Repeat!A1');
  await page.evaluate(()=>{manualSelection('Group demo!A2');return commands.TraceInputs();});
  await page.keyboard.press('h');
  await page.waitForFunction(()=>window.active==='North Team!D1:D103');
  await page.keyboard.press('Enter');
  await closedAt('North Team!D1');
  // Native spill selection must not change the logical cell used by Enter.
  await page.evaluate(()=>{manualSelection('Spill!F2');return commands.TraceInputs();});
  await page.keyboard.press('ArrowDown');
  await page.waitForFunction(()=>window.active==='Spill!B2:C4' && document.querySelector('#step').textContent.includes('Spill!B2'));
  await page.keyboard.press('ArrowDown');
  await page.waitForFunction(()=>window.active==='Spill!B2:C4' && document.querySelector('#step').textContent.includes('Spill!C4'));
  await page.keyboard.press('Enter');
  await closedAt('Spill!C4');
  await page.evaluate(()=>commands.TraceInputs());
  await page.waitForFunction(()=>window.active==='Spill!B2:C4');
  await page.keyboard.press('Escape');
  await closedAt('Spill!C4');
  await page.evaluate(()=>{
    window.allowColors=true;
    manualSelection('Spill!F2');
    return commands.TraceInputs();
  });
  await page.locator('#tint').click();
  await page.waitForFunction(()=>colorRules.length===1 && document.querySelector('#tint').textContent==='Clear colors');
  await page.keyboard.press('ArrowDown');
  await page.waitForFunction(()=>colorRules.length===2 && window.active==='Spill!B2:C4');
  assert.deepEqual(await page.evaluate(()=>colorRules.map(r=>[r.key,r.custom.format.fill.color])),
    [['Spill!F2','#F9BED2'],['Spill!B2:C4','#ACD9FF']]);
  assert.deepEqual(await page.evaluate(()=>colorRules.map(r=>r.custom.format.font.color)),['#102033','#102033']);
  const normalSize=page.viewportSize();
  await page.setViewportSize({width:304,height:242});
  await page.evaluate(()=>{
    document.querySelector('#formula').textContent='=B2+C4+SUM(P28:Q29)+SUM(T36:U38)+SUM(Summary!B2:B4)';
  });
  await page.evaluate(()=>new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done()))));
  assert.ok(await page.evaluate(()=>window.scrollY===0 &&
    ['tint','close','status'].every(id=>document.getElementById(id).getBoundingClientRect().bottom<=innerHeight+1)),
    'show the color controls and save warning in a short docked pane');
  await page.setViewportSize(normalSize);
  await page.evaluate(()=>colorRules.forEach((rule,i)=>{rule.id='renumbered-'+i;}));
  await page.keyboard.press('ArrowDown');
  await page.waitForFunction(()=>window.active==='Spill!B2:C4' && document.querySelector('#step').textContent.includes('Spill!C4'));
  assert.equal(await page.evaluate(()=>colorRules.length),2,'do not stack rules when stepping inside a spill');
  await page.keyboard.press('h');
  await page.waitForFunction(()=>window.active==='Spill!B2:C4' && colorRules.length===2 &&
    document.querySelector('#step').textContent==='Spill!B2:C4 highlighted');
  await page.keyboard.press('h');
  await page.waitForFunction(()=>colorRules.length===2 && document.querySelector('#step').textContent.includes('Spill!C4'));
  await page.locator('#tint').click();
  await page.waitForFunction(()=>!colorRules.length && document.querySelector('#tint').textContent==='Color cells');
  await page.locator('#tint').click();
  await page.waitForFunction(()=>colorRules.length===2);
  await page.evaluate(()=>manualSelection('Spill!F2'));
  await page.waitForFunction(()=>!colorRules.length && document.querySelector('#step').textContent.includes('Grid selection'));
  assert.equal(await page.locator('#tint').getAttribute('aria-pressed'),'false');
  assert.equal(await page.locator('#tint').textContent(),'');
  await page.keyboard.press('Escape');
  await closedAt('Spill!F2');
  await page.evaluate(()=>commands.TraceInputs());
  assert.equal(await page.locator('#tint').textContent(),'Color cells');
  await page.keyboard.press('ArrowDown');
  await page.waitForFunction(()=>window.active==='Spill!B2:C4');
  await page.locator('#tint').click();
  await page.waitForFunction(()=>colorRules.length===2);
  await page.keyboard.press('Escape');
  await closedAt('Spill!F2');
  assert.equal(await page.evaluate(()=>colorRules.length),0);
  await page.evaluate(()=>{window.allowColors=false;});
  console.log('Excel-native spill preview, original-cell Enter/Escape and scoped color cleanup passed.');

  // Opening a collapsed detail or a normally hidden sheet must be temporary.
  // Cover a navigation change, Esc, a grid click and Excel's own close button.
  await page.evaluate(()=>{
    hiddenSheets.add('Cash Flow');
    hiddenRows.add('Cash Flow!3');
    hiddenColumns.add('Cash Flow!1');
    hiddenRows.add('Cash Flow!7');
    manualSelection('Summary!B2');
    return commands.TraceInputs();
  });
  const restored=()=>page.waitForFunction(()=>hiddenSheets.has('Cash Flow') &&
    hiddenRows.has('Cash Flow!3') && hiddenRows.has('Cash Flow!7') && hiddenColumns.has('Cash Flow!1'));
  const revealed=async()=>{
    await step('ArrowDown','Cash Flow!B4');
    assert.deepEqual(await page.evaluate(()=>[...hiddenRows]),['Cash Flow!7']);
    assert.equal(await page.evaluate(()=>hiddenColumns.size+hiddenSheets.size),0);
    assert.match(await page.locator('#status').textContent(),/before saving/);
  };
  await revealed();
  await step('ArrowDown','Debt!B4');
  await restored();
  await step('ArrowUp','Cash Flow!B4');
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');
  await restored();
  await page.evaluate(()=>commands.TraceInputs());
  await revealed();
  await page.keyboard.press('Enter');
  await closedAt('Summary!B2');
  await restored();
  await page.evaluate(()=>commands.TraceInputs());
  await revealed();
  await page.evaluate(()=>manualSelection('Debt!B2'));
  await restored();
  assert.equal(await page.evaluate(()=>window.active),'Debt!B2');
  await page.evaluate(()=>commands.ReturnCell());
  await closedAt('Summary!B2');
  await page.evaluate(()=>commands.TraceInputs());
  await revealed();
  await page.evaluate(()=>hostVisibility(false));
  await restored();
  await page.evaluate(()=>{hiddenRows.clear();hiddenColumns.clear();hiddenSheets.clear();});
  console.log('Pane restored mixed hidden details and hidden sheet on navigation, grid click, Escape and host close.');

  // Keep the branch open and its source formula correct while toggling
  // the optional expression view. The sibling remains keyboard accessible.
  await page.evaluate(()=>{manualSelection('Summary!B2');return commands.TraceInputs();});
  await checkDisclosure(page,['true','false','false']);
  await page.locator('#rows tr').nth(1).locator('.twisty').click();
  await page.waitForFunction(()=>document.querySelectorAll('#rows tr').length===5 && window.active==='Cash Flow!B4');
  await page.locator('#expression-view').check();
  await page.waitForFunction(()=>document.querySelector('#scroll').dataset.tree==='true' &&
    document.querySelectorAll('#rows tr').length===5 && document.activeElement?.matches('#rows tr'));
  assert.equal(await page.locator('#formula').textContent(),'=B2-B3');
  await step('ArrowRight','Cash Flow!B2');
  assert.equal(await page.locator('#formula mark').textContent(),'B2');
  await page.locator('#expression-view').uncheck();
  await page.waitForFunction(()=>document.querySelectorAll('#rows tr').length===5 && document.activeElement?.matches('#rows tr'));
  await step('ArrowUp','Cash Flow!B4');
  await step('ArrowUp','Summary!B2');
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');
  assert.equal(await page.evaluate(()=>window.formatAccesses),0);
  // Mac Excel sometimes moves first-responder status from the WebView to
  // its own grid after selecting a reference. Exercise both outcomes.
  await page.evaluate(()=>{
    window.focusRequests=0;
    window.gridHasFocus=false;
    document.hasFocus=()=>!window.gridHasFocus;
    window.focus=()=>{
      window.focusRequests++;
      window.gridHasFocus=false;
      window.dispatchEvent(new Event('focus'));
    };
    window.loseFocus=()=>{
      window.gridHasFocus=true;
      window.dispatchEvent(new Event('blur'));
    };
  });
  await page.evaluate(()=>commands.TraceInputs());
  await step('ArrowDown','Cash Flow!B4');
  await page.evaluate(()=>loseFocus());
  await page.waitForFunction(()=>window.focusRequests===1,undefined,{timeout:2500});
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');
  await page.evaluate(()=>commands.TraceUsers());
  await step('ArrowDown','Cash Flow!B7');
  await page.evaluate(()=>{loseFocus();manualSelection('Debt!B3');});
  await page.waitForFunction(()=>document.querySelector('#step').textContent.includes('Grid selection') &&
    document.activeElement?.matches('#rows tr[aria-current=true]'),undefined,{timeout:2500});
  assert.equal(await page.evaluate(()=>window.focusRequests),2);
  assert.equal(await page.evaluate(()=>window.active),'Debt!B3');
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');
  // Clicking again after the original preview has been cleared must not
  // replace the opening cell, even for a constant with no precedents.
  await page.evaluate(()=>{manualSelection('Debt!B2');return commands.TraceInputs();});
  assert.deepEqual(await locations(),['Debt!B2']);
  for (const address of ['Debt!B3','Cash Flow!B2']) {
    const before=await page.evaluate(()=>window.focusRequests);
    await page.evaluate(address=>{loseFocus();manualSelection(address);},address);
    await page.waitForFunction(previous=>window.focusRequests>previous &&
      document.querySelector('#step').textContent.includes('Grid selection'),before,{timeout:2500});
    assert.equal(await page.evaluate(()=>window.active),address);
    assert.equal(await page.locator('#tint').getAttribute('data-mode'),'off');
  }
  await page.keyboard.press('Escape');
  await closedAt('Debt!B2');
  await page.evaluate(()=>manualSelection('Summary!B2'));
  await page.evaluate(()=>commands.TraceInputs());
  await step('ArrowDown','Cash Flow!B4');
  await page.evaluate(()=>{loseFocus();manualSelection('Debt!B2');});
  await page.waitForFunction(()=>document.querySelector('#step').textContent.includes('Grid selection'));
  await page.keyboard.press('Enter');
  await closedAt('Debt!B2');
  await page.evaluate(()=>commands.ReturnCell());
  assert.equal(await page.evaluate(()=>window.active),'Summary!B2');
  // If the host won't give focus back, retain the registered grid command.
  await page.evaluate(()=>commands.TraceUsers());
  await page.evaluate(()=>{
    window.oldFocus=window.focus;window.focus=()=>{};
    loseFocus();manualSelection('Debt!B3');
  });
  await page.waitForFunction(()=>document.querySelector('#tint').dataset.mode==='grid',undefined,{timeout:2500});
  assert.equal(await page.evaluate(()=>window.active),'Debt!B3');
  await page.evaluate(()=>commands.ReturnCell());
  await closedAt('Summary!B2');
  await page.evaluate(()=>{window.focus=window.oldFocus;window.focus();});

  // Mac WebKit can retain activeElement even when focus() on the current
  // element and window cannot make it the native first responder.
  await page.evaluate(()=>commands.TraceUsers());
  await step('ArrowDown','Cash Flow!B7');
  const recovered=await page.evaluate(async()=>{
    const show=Office.addin.showAsTaskpane, focus=window.focus;
    window.focus=()=>{};
    try {
      return await new Promise(resolve=>{
        const timer=setTimeout(()=>resolve(false),2500);
        Office.addin.showAsTaskpane=async()=>{
          await show();
          focus();
          clearTimeout(timer);
          resolve(true);
        };
        loseFocus();
      });
    } finally { window.focus=focus;Office.addin.showAsTaskpane=show; }
  });
  assert.equal(recovered,true);
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');

  // A key release can be the only event the pane sees when switching to
  // a sheet. Older embedded views also emit Esc or identify it by code.
  for (const [type,key,code] of [['keyup','Escape','Escape'],['keydown','Esc',''],['keydown','Unidentified','Escape']]) {
    await page.evaluate(()=>commands.TraceInputs());
    await step('ArrowDown','Cash Flow!B4');
    await page.evaluate(([type,key,code])=>{
      document.activeElement.dispatchEvent(new KeyboardEvent(type,{key,code,bubbles:true,cancelable:true}));
    },[type,key,code]);
    await closedAt('Summary!B2');
  }
  // Escape may follow a queued worksheet change before the next focus call.
  await page.evaluate(()=>commands.TraceInputs());
  await page.evaluate(()=>{
    for (const key of ['ArrowDown','ArrowRight','ArrowDown','Escape','Escape']) {
      document.activeElement.dispatchEvent(new KeyboardEvent('keydown',{key,bubbles:true,cancelable:true}));
    }
  });
  await closedAt('Summary!B2');
  // A rejected hide should clear the tint and leave a working retry.
  await page.evaluate(()=>commands.TraceInputs());
  await step('ArrowDown','Cash Flow!B4');
  await page.evaluate(()=>{
    const hide=Office.addin.hide;
    Office.addin.hide=async()=>{Office.addin.hide=hide;throw Error('Temporary host failure');};
  });
  await page.keyboard.down('Escape');
  await page.waitForFunction(()=>document.querySelector('#status').textContent.includes('could not close'));
  assert.equal(await page.evaluate(()=>window.visible),true);
  assert.equal(await page.locator('#tint').getAttribute('data-mode'),'off');
  await page.keyboard.up('Escape');
  await closedAt('Summary!B2');
  // A genuinely unavailable source must not prevent the pane from hiding.
  await page.evaluate(()=>commands.TraceInputs());
  await step('ArrowDown','Cash Flow!B4');
  await page.evaluate(()=>window.rejectCell='Summary!B2');
  await page.keyboard.press('Escape');
  await closedAt('Cash Flow!B4');
  await page.evaluate(()=>{window.rejectCell='';manualSelection('Summary!B2');});
  // A late blur callback must not reopen a pane after the host X.
  await page.evaluate(()=>commands.TraceInputs());
  await step('ArrowDown','Cash Flow!B4');
  await page.evaluate(()=>{loseFocus();hostVisibility(false);});
  await closedAt('Summary!B2');
  await page.waitForTimeout(200);
  assert.equal(await page.evaluate(()=>window.visible),false);
  await page.evaluate(()=>window.focus());
  await page.locator('#legend summary').click();
  const options=()=>page.locator('#colors>div:visible label').allTextContents();
  assert.equal((await options()).length,11);
  assert.equal(await page.locator('#map-empty-on').isChecked(),false);
  await page.locator('#map-unique').check();
  assert.deepEqual(await options(),['Unique formula','Other worksheet','Other workbook','Formula with only constants']);
  await page.locator('#map-analyze').uncheck();
  assert.deepEqual(await options(),['Unique formula']);
  await page.locator('#map-unique-on').uncheck();
  assert.ok(await page.locator('#colors input[type=color]:visible').isDisabled());
  assert.deepEqual(await page.evaluate(()=>JSON.parse(localStorage.getItem('formulaTrace.mapOptions'))),
    {analyze:false,uniqueOnly:true});
  await page.locator('#reset-map').click();
  assert.equal((await options()).length,11);
  assert.ok(await page.locator('#map-unique-on').isChecked());
  assert.equal(await page.locator('#map-empty-on').isChecked(),false);
  assert.equal(await page.locator('#legend').evaluate(el=>el.scrollWidth>el.clientWidth+1),false);
  await page.locator('#legend summary').click();
  console.log('Map color legend, unique-only mode, analysis options, no-fill and defaults passed.');
  // Map is a workbook edit. A key delivered through both routes must run
  // exactly once, even on the first keypress in a freshly opened pane.
  await page.evaluate(()=>commands.TraceInputs());
  for (const officeFirst of [true,false]) {
    await page.evaluate(async first=>{
      const key=()=>document.activeElement.dispatchEvent(new KeyboardEvent('keydown',{
        key:'M',ctrlKey:true,shiftKey:true,bubbles:true,cancelable:true
      }));
      if (!first) key();
      const done=commands.ToggleMap();
      if (first) key();
      await done;
      // Wait for all work queued by this keypress before checking the count.
      await commands.TraceInputs();
    },officeFirst);
    assert.equal(await page.evaluate(()=>window.mapChecks),officeFirst ? 1 : 2);
  }
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');
  // Simulate an Excel response from a previous selection. A pending
  // discovery must never give a new trace a stale control or change focus.
  await page.evaluate(()=>{
    window.childCounts=[];
    window.originalRun=Excel.run;
    Excel.run=fn=>window.originalRun(ctx=>{
      const sync=ctx.sync;
      ctx.sync=async()=>{
        const count=window.childCounts.length;
        if (count===1 && !window.releaseCount) {
          await new Promise(resolve=>{window.releaseCount=resolve;});
        }
        await sync();
      };
      return fn(ctx);
    });
    manualSelection('Summary!B2');
    return commands.TraceInputs();
  });
  await page.waitForFunction(()=>typeof window.releaseCount==='function');
  assert.equal(await page.locator('#rows tr').nth(1).getAttribute('aria-expanded'),null);
  // A slow background read must not hold the selection or Escape hostage.
  await page.keyboard.press('ArrowDown');
  await page.waitForFunction(()=>window.active==='Cash Flow!B4',undefined,{timeout:2000});
  await page.keyboard.press('Escape');
  await page.waitForFunction(()=>!window.visible && window.active==='Summary!B2',undefined,{timeout:2000});
  await page.evaluate(()=>{
    Excel.run=window.originalRun;
    window.releaseCount();
  });
  await closedAt('Summary!B2');
  await page.evaluate(()=>commands.TraceUsers());
  await page.waitForFunction(()=>window.childCounts.some(([address])=>address==='Debt!B7'));
  await checkDisclosure(page,['true',null,null]);
  assert.equal(await page.evaluate(()=>window.active),'Summary!B2');
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');
  // Constant source with no links has no disclosure and no list toggle.
  await page.evaluate(()=>{manualSelection('Debt!B3');return commands.TraceInputs();});
  await checkDisclosure(page,[null]);
  assert.equal(await page.locator('#list').isVisible(),false);
  await page.keyboard.press('ArrowRight');
  await page.waitForFunction(()=>document.querySelector('#status').textContent.includes('No direct precedents for Debt!B3.'));
  assert.equal(await page.evaluate(()=>window.active),'Debt!B3');
  await page.keyboard.press('Escape');
  await closedAt('Debt!B3');
  if (process.env.FT_BROWSER_STRESS==='1') {
    // Real browser key events over the isolated Office host. Start clean
    // every time and assert no stale tree, rule or reference survives.
    await page.evaluate(()=>{
      window.allowColors=true;
      localStorage.setItem('formulaTrace.autoColors','on');
    });
    for (let i=0;i<100;i++) {
      await page.evaluate(i=>{
        manualSelection('Summary!B2');
        return i%2 ? commands.TraceInputs() : commands.TraceUsers();
      },i);
      await step('ArrowDown',i%2?'Cash Flow!B4':'Cash Flow!B7');
      await step('ArrowUp','Summary!B2');
      if (i%3===0) await page.evaluate(()=>manualSelection('Summary!A5'));
      await page.keyboard.press('Escape');
      await closedAt('Summary!B2');
      assert.deepEqual(await page.evaluate(()=>[colorRules.length,document.querySelectorAll('#rows tr').length,
        document.querySelector('#formula').textContent]),[0,0,'']);
    }
    await page.evaluate(()=>{
      window.allowColors=false;
      localStorage.setItem('formulaTrace.autoColors','off');
    });
    console.log('100 additional keyboard sessions passed. No retained formula, rows or temporary rules after Escape.');
  }
  await checkNumbers(page,async()=>page,'pane');
  await testLongFormula(page,async()=>page,'Right pane');
  assert.deepEqual(errors,[]);
  console.log('Browser trace passed with simulated Office selection and real pane keyboard events.');
  await testMap(browser,'https://localhost:'+server.port,host);
  await testWindow(browser,'https://localhost:'+server.port,host);
  const resources=process.argv[2]==='--packaged'?process.argv[3]:undefined;
  await testMacPanel(browser,host,resources);
  await testOutline(browser,resources);
  if (process.env.FT_BROWSER_MEMORY==='1') {
    await browser.close();
    browser=undefined;
    await testPaneRetention('https://localhost:'+server.port,rawHost);
  }
} finally {
  await browser?.close();
  await server.close();
}
