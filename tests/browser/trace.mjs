import { readFile } from 'node:fs/promises';
import { once } from 'node:events';
import assert from 'node:assert/strict';
import { chromium, webkit } from 'playwright';
import issuer from '../../portable/certificate.cjs';
import { createPaneServer } from '../../scripts/pane-server.mjs';

let areas=[];
const server = createPaneServer(issuer.createIdentity(),{update(frame){
  areas=frame.areas;
  if (!areas.length) server.emit('tint-cleared');
  return 200;
}});
server.listen(0,'localhost');
await once(server,'listening');
let browser;
try {
  browser = process.env.CHROMIUM_EXECUTABLE
    ? await chromium.launch({executablePath:process.env.CHROMIUM_EXECUTABLE})
    : await webkit.launch();
  const page = await browser.newPage({ignoreHTTPSErrors:true,viewport:{width:350,height:625}});
  const errors = [];
  page.on('pageerror', e=>errors.push(e.message));
  const host = await readFile(new URL('./office-double.js', import.meta.url),'utf8');
  await page.route('https://appsforoffice.microsoft.com/**', route=>route.fulfill({contentType:'text/javascript',body:host}));
  await page.goto('https://localhost:'+server.address().port);
  await page.waitForFunction(()=>window.commands?.TraceInputs && document.querySelectorAll('#rows tr').length===3);
  async function step(key,address) {
    await page.keyboard.press(key);
    await page.waitForFunction(target=>window.active===target && document.activeElement?.matches('#rows tr[aria-current=true]') &&
      document.querySelector('#step').textContent.includes(target),address);
  }
  await page.evaluate(()=>commands.TraceInputs());
  await page.waitForFunction(()=>document.querySelector('#tint').dataset.mode==='colored');
  assert.deepEqual(areas,[[85,279,45,18,1]]);
  await step('ArrowDown','Cash Flow!B4');
  await page.waitForFunction(()=>document.querySelector('#tint').dataset.mode==='colored');
  assert.deepEqual(areas,[[85,279,45,18,0]]);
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
  assert.deepEqual(await page.locator('#formula mark').allTextContents(),['B2']);
  assert.equal(await page.locator('#rows .highlighted').count(),0);
  await step('ArrowUp','Cash Flow!B4');
  await step('ArrowUp','Summary!B2');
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
  await page.setViewportSize({width:350,height:625});
  await step('Home','Summary!B2');
  await page.evaluate(()=>commands.TraceUsers());
  await step('ArrowDown','Cash Flow!B7');
  await step('ArrowDown','Debt!B7');
  // The host simulates a successful selection and a subsequent loss of pane focus.
  // Each step above requires the application to regain focus and display the right row.
  assert.equal(await page.locator('#target-formula').textContent(),'=IF(Summary!B2>=1,"Pass","Fail")');
  await page.keyboard.press('Enter');
  await page.waitForFunction(()=>!window.visible && window.active==='Debt!B7');
  await page.evaluate(()=>commands.ReturnCell());
  assert.equal(await page.evaluate(()=>window.active),'Summary!B2');

  async function closedAt(address) {
    await page.waitForFunction(target=>!window.visible && window.active===target,address);
    assert.equal(await page.locator('#highlight').getAttribute('aria-pressed'),'false');
    assert.equal(await page.locator('#rows .highlighted').count(),0);
    assert.equal(await page.locator('#tint').getAttribute('data-mode'),'off');
    if (areas.length) await once(server,'tint-cleared',{signal:AbortSignal.timeout(2000)});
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
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');

  async function highlight(key='h') {
    if (key==='click') await page.locator('#highlight').click();
    else await page.keyboard.press(key);
    await page.waitForFunction(()=>window.active==='Map example!E4,B4' &&
      document.querySelectorAll('#rows .highlighted').length===2);
    assert.deepEqual(await page.locator('#formula mark').allTextContents(),['E4','B4']);
    await page.waitForFunction(()=>document.querySelector('#tint').dataset.mode==='colored');
    assert.deepEqual(areas.map(rect=>rect[4]),[1,0,0]);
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

  // A large set of direct uses spans multiple pages. Up must page back
  // to the preceding visible row and leave keyboard focus on that row.
  await page.evaluate(()=>{manualSelection('Many links!A1');return commands.TraceUsers();});
  await page.locator('#next-page').click();
  await page.waitForFunction(()=>window.active==='Many links!B100' && document.activeElement?.matches('#rows tr'));
  await step('ArrowUp','Many links!B99');
  assert.equal(await page.locator('#rows tr').count(),100);
  assert.ok((await visibleRows()).includes('Many links!B99'));
  await step('ArrowDown','Many links!B100');
  await step('ArrowDown','Many links!B101');
  await step('ArrowUp','Many links!B100');
  await step('Home','Many links!A1');
  await page.keyboard.press('Escape');
  await closedAt('Many links!A1');

  // Keep the branch open and its source formula correct while toggling
  // the optional expression view. The sibling remains keyboard accessible.
  await page.evaluate(()=>{manualSelection('Summary!B2');return commands.TraceInputs();});
  await page.locator('#rows tr').nth(1).locator('.twisty').click();
  await page.waitForFunction(()=>document.querySelectorAll('#rows tr').length===5 && window.active==='Cash Flow!B4');
  await page.locator('#expression-view').check();
  await page.waitForFunction(()=>document.querySelectorAll('#rows tr').length===7 && document.activeElement?.matches('#rows tr'));
  assert.equal(await page.locator('#formula').textContent(),'=B2-B3');
  await page.keyboard.press('ArrowRight');
  await page.waitForFunction(()=>document.querySelector('#step').textContent==='Component · -');
  await step('ArrowDown','Cash Flow!B2');
  await page.locator('#expression-view').uncheck();
  await page.waitForFunction(()=>document.querySelectorAll('#rows tr').length===5 && document.activeElement?.matches('#rows tr'));
  await step('ArrowUp','Cash Flow!B4');
  await step('ArrowUp','Summary!B2');
  await page.keyboard.press('Escape');
  await closedAt('Summary!B2');
  assert.equal(await page.evaluate(()=>window.formatAccesses),0);
  assert.deepEqual(errors,[]);
  console.log('Browser trace passed with simulated Office selection and real pane keyboard events.');
} finally {
  await browser?.close();
  server.close();
}
