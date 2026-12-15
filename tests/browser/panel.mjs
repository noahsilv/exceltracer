import assert from 'node:assert/strict';
import { once,EventEmitter } from 'node:events';
import { readFile } from 'node:fs/promises';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

// Exercise the real loopback route, compiled pane and isolated child renderer.
// The native side is simulated here. AppKit position and the embedded WebView
// are checked separately by the Mac build. All addresses below are synthetic.
export async function testMacPanel(browser,host,resources=resolve('.')) {
  const resource=file=>pathToFileURL(join(resources,file));
  const publicText=file=>readFile(resource('public/'+file),'utf8');
  const {createPanelBridge}=await import(resource('scripts/mac-panel.mjs'));
  const {createPaneServer}=await import(resource('scripts/pane-server.mjs'));
  const {default:issuer}=await import(resource('portable/certificate.cjs'));
  const context=await browser.newContext({ignoreHTTPSErrors:true,viewport:{width:345,height:625}});
  const pane=await context.newPage();
  const errors=[],opens=[],messages=[];
  const notifications=new EventEmitter();
  const countAction=action=>messages.filter(m=>m===action).length;
  const focused=()=>countAction('focus');
  // Keep these predicates in the host. An async function passed to a
  // browser wait can resolve before the observed action actually arrives.
  function observe(predicate,label) {
    if (predicate()) return Promise.resolve();
    return new Promise((resolve,reject)=>{
      const finish=()=>{
        clearTimeout(timer);
        notifications.off('update',check);
      };
      const timer=setTimeout(()=>{
        finish();
        reject(Error('Not observed: '+label+'; recent actions '+messages.slice(-8).join(', ')));
      },4500);
      const check=()=>{if (predicate()) { finish();resolve(); }};
      notifications.on('update',check);
    });
  }
  async function expectFocus(doIt) {
    const count=focused();
    // A WebKit 'focus' over the loopback bridge is separate from a state
    // redraw. Require the actual native focus request for each click.
    await doIt();
    await observe(()=>focused()>count,'native focus '+(count+1));
    await pending;
  }
  const [pageSource,styles,compact,script]=await Promise.all(['window.html','pane.css','window.css','build/dialog.js'].map(publicText));
  const markup='<html><head><meta charset="utf-8"><style>'+styles+compact+'</style></head><body>'+
    pageSource.split('<body>')[1].split('</body>')[0]+'<script type="module">'+script+'</script></body></html>';
  let child,token,pending=Promise.resolve();
  const record=page=>page.on('pageerror',e=>errors.push(e.message));
  record(pane);
  await pane.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({contentType:'text/javascript',body:host}));
  const relay=createPanelBridge(event=>{
    pending=pending.then(async()=>{
      messages.push(event.action);
      notifications.emit('update');
      if (event.action==='open') {
        assert.equal(await pane.evaluate(()=>window.visible),false);
        token=event.token;
        const win=child=await context.newPage();
        opens.push(win);
        record(win);
        await win.setViewportSize({width:580,height:195});
        await win.exposeFunction('toPanel',value=>relay.input({token:event.token,value}));
        await win.evaluate(()=>{
          Object.defineProperty(window,'webkit',{value:{messageHandlers:{formulaTracePanel:{
            postMessage:text=>void window.toPanel(text)
          }}}});
        });
        await win.setContent(markup);
      } else if (event.action==='close') {
        const win=child;
        child=undefined;
        await win?.close();
      } else if (event.action==='state' || event.action==='focus') {
        assert.equal(event.token,token);
        const payload=event.action==='state'?event.value:'{"kind":"focus"}';
        await child.evaluate(text=>window.traceReceive(text),payload);
      }
    }).catch(e=>errors.push(e.message));
  });
  let tinted=0;
  const tintHistory=[];
  const overlay={update:({areas})=>{
    tinted=areas.length;
    tintHistory.push(tinted);
    notifications.emit('update');
    return 200;
  }};
  const server=createPaneServer(issuer.createIdentity(),overlay,{strictLocal:true,panel:relay});
  server.listen(0,'localhost');
  await once(server,'listening');
  async function active(target) {
    await pane.waitForFunction(key=>window.active===key,target,{timeout:5000});
    await child.waitForFunction(key=>document.querySelector('#rows tr[aria-current=true] td:last-child')?.textContent===key,target,{timeout:5000});
  }
  async function opened() {
    await pane.waitForFunction(()=>!window.visible && localStorage.getItem('formulaTrace.explorerView')==='window',undefined,{timeout:6500});
    await pending;
    assert.ok(child,errors.join(' '));
    await active('Summary!B2');
    assert.equal(await child.evaluate(()=>typeof window.Office),'undefined');
  }
  try {
    await pane.goto('https://localhost:'+server.address().port+'/index.html');
    await pane.waitForFunction(()=>window.commands?.TraceInputs && document.querySelectorAll('#rows tr').length===3);
    await pane.evaluate(()=>commands.TraceInputs());
    await pane.locator('#pop-out').click();
    await opened();
    const fit=await child.evaluate(()=>{
      const at=selector=>document.querySelector(selector).getBoundingClientRect();
      return {
        width:innerWidth,height:innerHeight,scrollWidth:document.documentElement.scrollWidth,
        lastRow:at('#rows tr:last-child').bottom,tableBottom:at('#scroll').bottom,
        closeRight:at('#close').right,controls:at('nav').height,footer:at('footer').bottom
      };
    });
    assert.ok(fit.scrollWidth<=fit.width && fit.controls<32 && fit.lastRow<=fit.tableBottom &&
      fit.closeRight<=fit.width && fit.footer<=fit.height,JSON.stringify(fit));
    await child.locator('#more').click();
    assert.ok(await child.locator('#highlight').isVisible());
    await child.locator('#more').click();
    await child.locator('#rows tr').first().click();
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B4');
    await child.keyboard.press('ArrowRight');
    await child.waitForFunction(()=>document.querySelectorAll('#rows tr').length===5);
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B2');
    await child.keyboard.press('ArrowUp');
    await active('Cash Flow!B4');
    await child.locator('#sidebar').click();
    await pane.waitForFunction(()=>window.visible && localStorage.getItem('formulaTrace.explorerView')==='sidebar');
    assert.equal(await pane.locator('#rows tr').count(),5);
    await pane.keyboard.press('Escape');
    await pane.waitForFunction(()=>window.active==='Summary!B2' && !window.visible);
    await pane.evaluate(()=>{
      localStorage.setItem('formulaTrace.explorerView','window');
      return commands.TraceUsers();
    });
    await opened();
    assert.equal(await child.locator('#dependents').getAttribute('aria-pressed'),'true');
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B7');
    await observe(()=>tinted>0,'tinted cell');
    await expectFocus(()=>pane.evaluate(()=>window.manualSelection('Debt!B4')));
    await child.waitForFunction(()=>document.querySelector('#step').textContent.includes('Grid selection'));
    await expectFocus(()=>pane.evaluate(()=>window.manualSelection('Debt!B3')));
    await expectFocus(()=>pane.evaluate(()=>window.manualSelection('Cash Flow!B2')));
    // Clicking the selected cell can resign the key window without a new
    // Excel selection event. The native request must still refocus the trace.
    await expectFocus(()=>relay.input({token,value:'{"action":"check-selection"}'}));
    assert.equal(await pane.evaluate(()=>window.active),'Cash Flow!B2');
    await observe(()=>tinted===0,'cleared tint');

    // A cell editor can temporarily reject Excel.run(). Do not steal its
    // keyboard, and do not lose the following successful selection change.
    const prior=focused(), redraws=countAction('state');
    await pane.evaluate(()=>{
      const original=Excel.run;
      Excel.run=async()=>{
        Excel.run=original;
        window.editorRejected=true;
        throw Error('Excel is in cell edit mode');
      };
    });
    relay.input({token,value:'{"action":"check-selection"}'});
    await pane.waitForFunction(()=>window.editorRejected);
    await observe(()=>countAction('state')>redraws,'completed busy selection check');
    await pending;
    assert.equal(focused(),prior);
    await expectFocus(()=>pane.evaluate(()=>window.manualSelection('Debt!B2')));

    // Hold a read open, issue two rapid worksheet clicks, and verify that
    // one fresh selection check follows the one already in flight.
    await pane.evaluate(()=>{
      const original=Excel.run;
      window.reads=0;
      Excel.run=async fn=>{
        if (++window.reads===1) await new Promise(resolve=>{window.releaseRead=resolve;});
        if (window.reads===2) Excel.run=original;
        return original(fn);
      };
      window.manualSelection('Cash Flow!B4');
    });
    await pane.waitForFunction(()=>typeof window.releaseRead==='function');
    const before=focused();
    await pane.evaluate(()=>{
      window.manualSelection('Debt!B3');
      window.manualSelection('Cash Flow!B2');
      window.releaseRead();
    });
    await pane.waitForFunction(()=>window.reads===2);
    await observe(()=>focused()>=before+2,'two separate in-flight selection reads');
    assert.equal(await pane.evaluate(()=>window.active),'Cash Flow!B2');
    const closed=child.waitForEvent('close',{timeout:5000});
    await child.keyboard.press('Escape');
    await closed;
    await pane.waitForFunction(()=>window.active==='Summary!B2' && !window.visible);
    await pane.evaluate(()=>commands.TraceInputs());
    await opened();
    const immediate=child.waitForEvent('close',{timeout:5000});
    await child.keyboard.press('Escape');
    await immediate;
    await pane.waitForFunction(()=>window.active==='Summary!B2' && !window.visible);
    await observe(()=>tinted===0,'cleared tint on immediate Escape');
    await pane.evaluate(()=>commands.TraceInputs());
    await opened();
    // An immediate click can happen before the first arrow key. The
    // representative selection must never be re-applied over that click.
    await expectFocus(()=>pane.evaluate(()=>window.manualSelection('Debt!B3')));
    await child.waitForFunction(()=>document.querySelector('#step').textContent.includes('Grid selection'));
    const manual=child.waitForEvent('close',{timeout:5000});
    await child.keyboard.press('Escape');
    await manual;
    await pane.waitForFunction(()=>window.active==='Summary!B2' && !window.visible);

    // The compact explorer also receives shortcuts directly. Verify the
    // complete transition without a pane click or a second panel.
    await pane.evaluate(()=>commands.TraceInputs());
    await opened();
    const initialToken=token;
    await child.keyboard.press('Control+Shift+q');
    await child.waitForFunction(()=>document.querySelector('#dependents').getAttribute('aria-pressed')==='true');
    assert.deepEqual(await child.locator('#rows tr td:last-child').allTextContents(),
      ['Summary!B2','Cash Flow!B7','Debt!B7']);
    assert.deepEqual(await child.locator('#rows tr td:nth-child(3)').allTextContents(),['1.50x','0.50x','Pass']);
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B7');
    await observe(()=>tinted>0,'dependent highlighted');
    relay.input({token,value:'{"action":"pause-tint"}'});
    await observe(()=>tinted===0,'hidden window cleared its tint');
    await active('Cash Flow!B7');
    relay.input({token,value:'{"action":"resume-tint"}'});
    await observe(()=>tinted>0,'visible window resumed its tint');
    assert.equal(token,initialToken);
    const keep=child.waitForEvent('close',{timeout:5000});
    await child.keyboard.press('Enter');
    await keep;
    await observe(()=>tinted===0,'Enter cleared tint');
    assert.equal(await pane.evaluate(()=>window.active),'Cash Flow!B7');
    await pane.evaluate(()=>commands.ReturnCell());
    await pane.waitForFunction(()=>window.active==='Summary!B2' && !window.visible);

    // A click on the active cell need not generate an Excel event. The
    // native loss-of-focus check must restore keyboard focus on its own.
    await pane.evaluate(()=>commands.TraceInputs());
    await opened();
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B4');
    await expectFocus(()=>relay.input({token,value:'{"action":"check-selection"}'}));
    assert.equal(await child.locator('#step').textContent(),'Precedent 1 of 2 · Cash Flow!B4');
    const sameCell=child.waitForEvent('close',{timeout:5000});
    await child.keyboard.press('Escape');
    await sameCell;
    await pane.waitForFunction(()=>window.active==='Summary!B2' && !window.visible);
    await observe(()=>tinted===0,'same-cell Escape cleared tint');

    await pane.evaluate(()=>commands.TraceInputs());
    await opened();
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B4');
    const switched=child.waitForEvent('close',{timeout:5000});
    relay.input({token,value:'{"action":"inactive"}'});
    await switched;
    assert.equal(await pane.evaluate(()=>window.active),'Cash Flow!B4');
    assert.equal(await pane.evaluate(()=>window.formatAccesses),0);
    await observe(()=>tinted===0,'cleared tint');
    assert.ok(tintHistory.includes(1));
    assert.equal(opens.length,7);
    assert.ok(messages.includes('focus'));
    assert.deepEqual(errors,[]);
    console.log('Mac panel passed 580 × 195 layout, local messages, docking, keyboard, immediate and repeated grid Escape, same-cell refocus, fast clicks, busy Excel, Control+Shift+Q, Enter, return shortcut, tint pause, cleanup and workbook switch.');
  } finally {
    relay.close();
    await pending;
    await context.close();
    server.closeAllConnections();
    server.close();
    if(errors.length) console.error(errors.slice(0,3));
  }
}
