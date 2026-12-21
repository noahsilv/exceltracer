import assert from 'node:assert/strict';
import { testLongFormula } from './long-formula.mjs';
import { testPanelDensity } from './panel-density.mjs';
import {verifyVisuals,checkDisclosure,checkNumbers,saveScreen,checkPreviewVisuals} from './visuals.mjs';
import { once,EventEmitter } from 'node:events';
import { readFile } from 'node:fs/promises';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

// Exercise the real loopback route, compiled pane and isolated child renderer.
// The native side is simulated here. AppKit position and the embedded WebView
// are checked separately by the Mac build. All addresses below are synthetic.
export async function testMacPanel(browser,host,resources=resolve('.'),scenario) {
  const resource=file=>pathToFileURL(join(resources,file));
  const publicText=file=>readFile(resource('public/'+file),'utf8');
  const {createPanelBridge}=await import(resource('scripts/mac-panel.mjs'));
  const {launcherOverlay}=await import(resource('scripts/mac-direct.mjs'));
  const {createPaneServer}=await import(resource('scripts/pane-server.mjs'));
  const {default:issuer}=await import(resource('portable/certificate.cjs'));
  const context=await browser.newContext({ignoreHTTPSErrors:true,viewport:{width:345,height:625},deviceScaleFactor:scenario?2:1});
  const pane=await context.newPage();
  const errors=[],opens=[],messages=[];
  const notifications=new EventEmitter();
  const countAction=action=>messages.filter(m=>m===action).length;
  let probe=0;
  const replies=new Map();
  let nativeFocusRequests=0;
  pane.on('request',req=>{
    if (req.url().endsWith('/panel') && req.postDataJSON()?.op==='focus') nativeFocusRequests++;
  });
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
  async function gridCheck(doIt,ready=true) {
    if (doIt) await doIt();
    const id=++probe;
    relay.input({token,value:JSON.stringify({action:'check-selection',probe:id})});
    await observe(()=>replies.has(id),'worksheet validation '+id);
    await pending;
    assert.equal(replies.get(id),ready?'grid-ready':'grid-busy');
    assert.equal(nativeFocusRequests,0,'a click in Excel must never reactivate the panel');
  }
  const [pageSource,styles,script]=await Promise.all(['window.html','mac-window.css','build/dialog.js'].map(publicText));
  const markup='<!doctype html><html><head><meta charset="utf-8"><style>'+styles+'</style></head><body data-mac-toolbar>'+
    pageSource.split('<body>')[1].split('</body>')[0]+'<script type="module">'+script+'</script></body></html>';
  let child,token,pending=Promise.resolve();
  const record=page=>page.on('pageerror',e=>errors.push(e.message));
  record(pane);
  await pane.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({contentType:'text/javascript',body:host}));
  const relay=createPanelBridge(event=>{
    pending=pending.then(async()=>{
      if (event.action==='grid-ready' || event.action==='grid-busy') {
        assert.equal(event.token,token);
        replies.set(Number(event.value),event.action);
      }
      messages.push(event.action);
      notifications.emit('update');
      if (event.action==='open') {
        assert.equal(await pane.evaluate(()=>window.visible),false);
        token=event.token;
        const win=child=await context.newPage();
        opens.push(win);
        record(win);
        await win.setViewportSize({width:464,height:250});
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
  let overlayCalls=0;
  const overlay=launcherOverlay(()=>{overlayCalls++;});
  const control=async visible=>pane.waitForFunction(shown=>
    !!document.getElementById('tint')?.textContent===shown,visible,{timeout:3500});
  const ruleCount=async count=>pane.waitForFunction(n=>window.colorRules.length===n,count,{timeout:3500});
  const server=createPaneServer(issuer.createIdentity(),overlay,{strictLocal:true,panel:relay});
  server.listen(0,'localhost');
  await once(server,'listening');
  async function active(target) {
    await pane.waitForFunction(key=>window.active===key,target,{timeout:5000});
    await child.waitForFunction(key=>document.querySelector('#rows tr[aria-current=true] td:nth-child(4)')?.textContent===key,target,{timeout:5000});
  }
  async function opened() {
    await pane.waitForFunction(()=>!window.visible && localStorage.getItem('formulaTrace.explorerView')==='window',undefined,{timeout:6500});
    await pending;
    assert.ok(child,errors.join(' '));
    await active('Summary!B2');
    assert.equal(await child.evaluate(()=>typeof window.Office),'undefined');
  }
  try {
    if (scenario) {
      const action=action=>relay.input({token,value:JSON.stringify({action})});
      const childView=async()=>{
        await observe(()=>!!child,'native window');
        await pending;
        return child;
      };
      await scenario({pane,childView,action,ruleCount,markup,context,url:'https://localhost:'+server.address().port+'/index.html'});
      assert.deepEqual(errors,[]);
      return;
    }
    await testPanelDensity(context,markup);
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
    assert.ok(!fit.controls,'AppKit owns the toolbar, leaving room for the table');
    assert.ok(await child.locator('#keep').isVisible());
    assert.ok(await child.locator('.summary #list').isVisible());
    const colors=[];
    for(const scheme of ['dark','light']) {
      await child.emulateMedia({colorScheme:scheme});
      await child.setViewportSize({width:464,height:160});
      await child.evaluate(()=>new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done()))));
      colors.push(await child.evaluate(()=>{
        const s=selector=>document.querySelector(selector).getBoundingClientRect();
        if (s('#rows tr:last-child').bottom>s('#scroll').bottom || s('footer').bottom>innerHeight ||
            s('#close').right>innerWidth || document.documentElement.scrollWidth>innerWidth)
          throw Error('Mac window overflows at its minimum size '+JSON.stringify({
            row:s('#rows tr:last-child').bottom,table:s('#scroll').bottom,footer:s('footer').bottom,
            close:s('#close').right,width:document.documentElement.scrollWidth
          }));
        const root=getComputedStyle(document.documentElement);
        return [root.backgroundColor,root.color];
      }));
    }
    for (const i of [0,1]) assert.notEqual(colors[0][i],colors[1][i]);
    await child.setViewportSize({width:464,height:250});
    await child.locator('#rows tr').first().click();
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B4');
    await checkDisclosure(child,['true','false','false']);
    await verifyVisuals(child,'panel','selection');
    await checkPreviewVisuals(pane,child,'panel');
    await child.keyboard.press('ArrowRight');
    await child.waitForFunction(()=>document.querySelectorAll('#rows tr').length===5);
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B2');
    await checkDisclosure(child,['true','true',null,null,'false']);
    await verifyVisuals(child,'panel','nested');
    await child.keyboard.press('ArrowUp');
    await active('Cash Flow!B4');
    relay.input({token,value:'{"action":"sidebar"}'});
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
    await checkDisclosure(child,['true',null,null]);
    await pane.evaluate(()=>hiddenRows.add('Cash Flow!6'));
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B7');
    assert.equal(await pane.evaluate(()=>hiddenRows.size),0);
    await control(true);
    await pane.evaluate(()=>{window.allowColors=true;});
    await child.locator('#tint').click();
    await ruleCount(1);
    assert.equal(await pane.evaluate(()=>colorRules[0].custom.format.fill.color),'#AEECC4');
    await child.waitForFunction(()=>document.querySelector('#tint').textContent==='Clear colors');
    assert.ok(await child.locator('#tint').evaluate(button=>button.scrollWidth<=button.clientWidth+1 &&
      button.getBoundingClientRect().bottom<=innerHeight && button.getAttribute('aria-pressed')==='true'));
    await saveScreen(child,'panel-dependents-colors');
    relay.input({token,value:'{"action":"pause-tint"}'});
    await ruleCount(0);
    await pane.waitForFunction(()=>hiddenRows.has('Cash Flow!6'),undefined,{timeout:3000});
    relay.input({token,value:'{"action":"resume-tint"}'});
    await child.waitForFunction(()=>!document.querySelector('#tint').disabled);
    assert.equal(await pane.evaluate(()=>hiddenRows.has('Cash Flow!6')),true,'returning must not unhide a row in the background');
    await gridCheck(()=>pane.evaluate(()=>window.manualSelection('Debt!B4')));
    await child.waitForFunction(()=>document.querySelector('#step').textContent.includes('Grid selection'));
    assert.equal(await child.locator('#tint').textContent(),'');
    assert.equal(await child.locator('#tint').isVisible(),false);
    await saveScreen(child,'panel-dependents-cleared');
    assert.equal(await pane.evaluate(()=>hiddenRows.delete('Cash Flow!6')),true);
    assert.equal(await child.locator('#step').textContent(),'Grid selection · Esc returns');
    await gridCheck(()=>pane.evaluate(()=>window.manualSelection('Debt!B3')));
    await gridCheck(()=>pane.evaluate(()=>window.manualSelection('Cash Flow!B2')));
    // Clicking the selected cell can resign the key window without a new
    // Excel selection event. The reply must enable Escape without a focus request.
    await gridCheck();
    assert.equal(await pane.evaluate(()=>window.active),'Cash Flow!B2');
    await ruleCount(0);

    // A cell editor can temporarily reject Excel.run(). Do not steal its
    // keyboard, and do not lose the following successful selection change.
    const redraws=countAction('state');
    await pane.evaluate(()=>{
      const original=Excel.run;
      Excel.run=async()=>{
        Excel.run=original;
        window.editorRejected=true;
        throw Error('Excel is in cell edit mode');
      };
    });
    await gridCheck(undefined,false);
    await pane.waitForFunction(()=>window.editorRejected);
    assert.equal(countAction('state'),redraws,'readiness checks must not redraw the panel');
    await gridCheck(()=>pane.evaluate(()=>window.manualSelection('Debt!B2')));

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
    await pane.evaluate(()=>{
      window.manualSelection('Debt!B3');
      window.manualSelection('Cash Flow!B2');
      window.releaseRead();
    });
    await pane.waitForFunction(()=>window.reads===2);
    await gridCheck();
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
    await control(false);
    await pane.evaluate(()=>commands.TraceInputs());
    await opened();
    // An immediate click can happen before the first arrow key. The
    // representative selection must never be re-applied over that click.
    // A page-directed Escape can pass even when Excel has the keyboard.
    // Put the WebView in the background and route this close through the
    // Mac shortcut callback's message instead. No row may reclaim focus.
    await child.evaluate(()=>{
      Object.defineProperty(document,'hasFocus',{value:()=>false});
      window.focusCalls=0;
      window.focus=()=>{window.focusCalls++;};
      const focus=HTMLElement.prototype.focus;
      HTMLElement.prototype.focus=function(...args){
        window.focusCalls++;
        return focus.apply(this,args);
      };
    });
    await gridCheck(()=>pane.evaluate(()=>window.manualSelection('Summary!A5')));
    await child.waitForFunction(()=>document.querySelector('#step').textContent.includes('Grid selection'));
    await gridCheck(()=>pane.evaluate(()=>window.manualSelection('Summary!A6')));
    assert.equal(await pane.evaluate(()=>window.active),'Summary!A6');
    assert.equal(await child.evaluate(()=>window.focusCalls),0,'WebView redraw must leave focus in Excel');
    const manual=child.waitForEvent('close',{timeout:5000});
    const previousToken=token;
    relay.input({token,value:'{"action":"escape"}'});
    await manual;
    await pane.waitForFunction(()=>window.active==='Summary!B2' && !window.visible);

    // The compact explorer also receives shortcuts directly. Verify the
    // complete transition without a pane click or a second panel.
    await pane.evaluate(()=>commands.TraceInputs());
    await opened();
    const initialToken=token;
    assert.notEqual(initialToken,previousToken);
    relay.input({token:previousToken,value:'{"action":"escape"}'});
    await gridCheck();
    await child.keyboard.press('Control+Shift+q');
    await child.waitForFunction(()=>document.querySelector('#dependents').getAttribute('aria-pressed')==='true');
    assert.deepEqual(await child.locator('#rows tr td:nth-child(4)').allTextContents(),
      ['Summary!B2','Cash Flow!B7','Debt!B7']);
    assert.deepEqual(await child.locator('#rows tr td:nth-child(3)').allTextContents(),['1.50x','0.50x','Pass']);
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B7');
    await control(true);
    await child.locator('#tint').click();
    await ruleCount(1);
    relay.input({token,value:'{"action":"pause-tint"}'});
    await control(false);
    await ruleCount(0);
    await active('Cash Flow!B7');
    relay.input({token,value:'{"action":"resume-tint"}'});
    await control(true);
    await ruleCount(1);
    assert.equal(token,initialToken);
    const keep=child.waitForEvent('close',{timeout:5000});
    await child.keyboard.press('Enter');
    await keep;
    await control(false);
    await ruleCount(0);
    assert.equal(await pane.evaluate(()=>window.active),'Cash Flow!B7');
    await pane.evaluate(()=>commands.ReturnCell());
    await pane.waitForFunction(()=>window.active==='Summary!B2' && !window.visible);

    // A click on the active cell need not generate an Excel event. The
    // native readiness check must leave the keyboard with the worksheet.
    await pane.evaluate(()=>commands.TraceInputs());
    await opened();
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B4');
    await gridCheck();
    assert.equal(await child.locator('#step').textContent(),'Summary!B2');
    assert.equal(await child.locator('#step').getAttribute('title'),'Precedent 1 of 2 · Cash Flow!B4');
    const sameCell=child.waitForEvent('close',{timeout:5000});
    await child.keyboard.press('Escape');
    await sameCell;
    await pane.waitForFunction(()=>window.active==='Summary!B2' && !window.visible);
    await control(false);

    await pane.evaluate(()=>commands.TraceInputs());
    await opened();
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B4');
    const switched=child.waitForEvent('close',{timeout:5000});
    relay.input({token,value:'{"action":"inactive"}'});
    await switched;
    assert.equal(await pane.evaluate(()=>window.active),'Cash Flow!B4');
    assert.equal(await pane.evaluate(()=>window.formatAccesses),0);
    await control(false);
    assert.equal(overlayCalls,0);
    assert.equal(opens.length,7);
    assert.equal(nativeFocusRequests,0);
    assert.equal(messages.includes('focus'),false);
    assert.ok(messages.includes('grid-ready') && messages.includes('grid-busy'));

    // Excel's ribbon can reveal the existing task pane without sending
    // the visibility callback that follows an explicit Dock command.
    // Simulate a hidden native panel, a stale WebKit visibility flag and a
    // real pointer interaction in the now-visible Excel pane.
    const openFromRibbon=async()=>{
      await pane.evaluate(()=>{
        manualSelection('Summary!B2');
        localStorage.setItem('formulaTrace.explorerView','window');
        return commands.TraceUsers();
      });
      await opened();
      await control(true);
      relay.input({token,value:'{"action":"pause-tint"}'});
      await control(false);
      await pane.evaluate(()=>{
        window.visible=true;
        Object.defineProperty(document,'hidden',{configurable:true,value:true});
      });
    };
    await openFromRibbon();
    const fromRibbon=child;
    await pane.locator('#inputs').click();
    await pane.waitForFunction(()=>document.querySelector('#rows tr:last-child').textContent.includes('Debt!B4'));
    await pane.waitForFunction(()=>localStorage.getItem('formulaTrace.explorerView')==='sidebar',undefined,{timeout:2500});
    await pending;
    if (!fromRibbon.isClosed()) await fromRibbon.waitForEvent('close',{timeout:2500});
    assert.equal(child,undefined,'interacting in a re-exposed pane must detach the old panel');
    await checkDisclosure(pane,['true','false','false']);
    await pane.evaluate(()=>{delete document.hidden;});
    await pane.keyboard.press('ArrowDown');
    await pane.waitForFunction(()=>window.active==='Cash Flow!B4');
    await pane.keyboard.press('Escape');
    await pane.waitForFunction(()=>!window.visible && window.active==='Summary!B2');
    await openFromRibbon();
    const closeFromRibbon=child;
    await pane.locator('#close').click();
    await pane.waitForFunction(()=>!window.visible && window.active==='Summary!B2',undefined,{timeout:3000});
    await pane.evaluate(()=>{delete document.hidden;localStorage.setItem('formulaTrace.explorerView','window');});
    await pending;
    if (!closeFromRibbon.isClosed()) await closeFromRibbon.waitForEvent('close',{timeout:2500});
    assert.equal(child,undefined,'Close must dismiss both the stale panel and the visible pane');
    await openFromRibbon();
    const escFromRibbon=child;
    await pane.locator('#rows tr').first().focus();
    await pane.keyboard.press('Escape');
    await pane.waitForFunction(()=>!window.visible && window.active==='Summary!B2',undefined,{timeout:3000});
    if (!escFromRibbon.isClosed()) await escFromRibbon.waitForEvent('close',{timeout:2500});
    await pane.evaluate(()=>{delete document.hidden;localStorage.setItem('formulaTrace.explorerView','window');});
    assert.equal(child,undefined,'Escape as the first key in the revealed pane must close both views');
    assert.equal(nativeFocusRequests,0);
    console.log('Ribbon recovery passed without a visibility callback, including real arrows, Escape and Close.');
    // Closing the Mac panel retires its native rectangles. A renewal can
    // race that teardown, so each new viewport needs its own validated draw.
    const localFrames=[];
    let waitingForHeaders=false;
    await pane.route('**/cell-preview',route=>{
      const frame=route.request().postDataJSON();
      localFrames.push(frame);
      notifications.emit('update');
      if (waitingForHeaders && frame.areas.length)
        return route.fulfill({status:425,headers:{'X-Trace-Viewport':'12,222,500,251'},body:''});
      return route.fulfill({status:200,body:''});
    });
    await pane.evaluate(()=>{
      window.testAutoSave=true;
      window.allowColors=false;
      localStorage.removeItem('formulaTrace.autoColors');
      manualSelection('Summary!B2');
      return commands.TraceInputs();
    });
    await opened();
    assert.equal(localFrames.filter(frame=>frame.claim).length,1,'one draw on direct floating launch');
    // Excel can publish the selected address before it exposes the new
    // worksheet's headers. Its shared task pane is hidden in this view.
    await pane.evaluate(()=>Object.defineProperty(document,'hidden',{configurable:true,value:true}));
    waitingForHeaders=true;
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B4');
    await observe(()=>localFrames.some(f=>f.claim && f.areas[0]?.[0]===4),'local B4');
    const beforeDock=localFrames.find(f=>f.claim && f.areas[0]?.[0]===4).token;
    await child.waitForFunction(()=>document.querySelector('#tint').textContent==='Color cells',undefined,{timeout:3500});
    const sent=localFrames.length;
    waitingForHeaders=false;
    await observe(()=>localFrames.slice(sent).some(f=>!f.claim && f.token===beforeDock && f.areas.length),
      'recovered local B4 in the floating window without a focus event');
    await child.waitForFunction(()=>document.querySelector('#tint').textContent==='Clear colors',undefined,{timeout:3500});
    assert.deepEqual(await pane.evaluate(()=>[active,formatAccesses,colorRules.length]),['Cash Flow!B4',0,0]);
    assert.equal(localFrames.filter(f=>f.token===beforeDock && f.claim).length,1);
    await pane.evaluate(()=>{delete document.hidden;});
    console.log('Floating window recovered late Excel headers with the same owner and no worksheet writes.');
    const checkMove=async previous=>{
      await observe(()=>localFrames.some(f=>f.token===previous && !f.areas.length),'old local preview released');
      await observe(()=>localFrames.at(-1)?.token!==previous && localFrames.at(-1)?.areas.length,'new local preview');
      assert.deepEqual(localFrames.at(-1).areas,[[4,2,4,2,0]]);
      assert.deepEqual(await pane.evaluate(()=>[active,formatAccesses,colorRules.length]),['Cash Flow!B4',0,0]);
    };
    // In desktop Excel at 75% zoom, docking can cover a right-edge
    // reference. Simulate B4 visible in the window, then hidden behind
    // the pane. Only the scroll column may change before repainting.
    await pane.evaluate(()=>{
      window.dockScrolls=[];
      window.lastSelection={};
      const run=Excel.run;
      window.restoreDockHost=()=>{Excel.run=run;};
      Excel.run=fn=>run(ctx=>{
        const win=ctx.workbook.application.activeWindow;
        win.splitColumn=1;
        win.splitRow=1;
        if (window.visible) win.visibleRange.width=window.dockWidth;
        for (const prop of ['scrollColumn','scrollRow'])
          Object.defineProperty(win,prop,{set:n=>window.dockScrolls.push([prop,n])});
        return fn(ctx);
      });
    });
    const cycles=process.env.FT_BROWSER_STRESS==='1'?24:1;
    let currentFrame=beforeDock;
    for (let i=0;i<cycles;i++) {
      const covered=i%2===0;
      await pane.evaluate(small=>{window.dockScrolls=[];window.dockWidth=small?50:800;},covered);
      relay.input({token,value:'{"action":"sidebar"}'});
      await pane.waitForFunction(()=>window.visible);
      await checkMove(currentFrame);
      assert.deepEqual(await pane.evaluate(()=>[dockScrolls,lastSelection]),[covered?[['scrollColumn',2]]:[],{}],
        'docking must reveal only the covered cell before redrawing, without reselecting or moving a frozen axis');
      const beforeUndock=localFrames.at(-1).token;
      await pane.locator('#pop-out').click();
      await checkMove(beforeUndock);
      await pending;
      await active('Cash Flow!B4');
      await child.waitForFunction(()=>document.querySelector('#tint').textContent==='Clear colors');
      currentFrame=localFrames.at(-1).token;
    }
    await pane.evaluate(()=>window.restoreDockHost());
    console.log(cycles+' dock and undock cycles preserved the selection and redrew the local preview.');
    await child.locator('#tint').click();
    await child.waitForFunction(()=>document.querySelector('#tint').textContent==='Color cells');
    const paused=localFrames.length;
    relay.input({token,value:'{"action":"sidebar"}'});
    await pane.waitForFunction(()=>window.visible && document.querySelector('#tint').textContent==='Color cells');
    await pane.keyboard.press('Escape');
    await pane.waitForFunction(()=>!window.visible && window.active==='Summary!B2');
    assert.equal(localFrames.length,paused,'switching views cannot restart paused colors');
    await pane.unroute('**/cell-preview');
    console.log('Local color survives both view changes, preserves pause and never writes worksheet formatting.');
    // A brand-new workbook can dispatch the shortcut before the shared
    // runtime has loaded. Exercise that order with the window preference
    // already saved, an unfocused hidden pane and a cold tint renderer.
    for (const [command,expected] of [['TraceInputs','Debt!B4'],['TraceUsers','Debt!B7']]) {
      const initialOpens=opens.length;
      const gate=Promise.withResolvers();
      await pane.route('**/build/pane.js',async route=>{await gate.promise;await route.continue();},{times:1});
      await pane.route('https://appsforoffice.microsoft.com/**',route=>route.fulfill({
        contentType:'text/javascript',body:host+`
          window.visible=false;
          window.allowColors=true;
          localStorage.removeItem('formulaTrace.autoColors');
          localStorage.setItem('formulaTrace.explorerView','window');
          window.hiddenFocus=0;
          window.paneShows=0;
          window.focus=()=>window.hiddenFocus++;
          Object.defineProperty(document,'hasFocus',{value:()=>false});
          Object.defineProperty(document,'hidden',{value:true});
          HTMLElement.prototype.focus=function(){window.hiddenFocus++;};
          Office.addin.showAsTaskpane=async()=>{window.paneShows++;hostVisibility(true);};
        `
      }),{times:1});
      await pane.reload({waitUntil:'commit'});
      try {
        await pane.waitForFunction(cmd=>!!window.commands?.[cmd],command,{timeout:4500});
        await pane.evaluate(cmd=>{window.firstAction=window.commands[cmd]();},command);
      } finally { gate.resolve(); }
      await pane.evaluate(()=>window.firstAction);
      await opened();
      await child.waitForFunction(location=>document.querySelector('#rows tr:last-child td:nth-child(4)')?.textContent===location,expected,{timeout:4500});
      await control(true);
      await ruleCount(1);
      assert.deepEqual(await pane.evaluate(()=>colorRules.map(r=>[r.key,r.custom.format.fill.color])),
        [['Summary!B2','#F9BED2']]);
      assert.equal(await child.locator('#tint').textContent(),'Clear colors');
      assert.equal(opens.length-initialOpens,1,'a first command must create exactly one explorer');
      assert.deepEqual(await pane.evaluate(()=>[hiddenFocus,paneShows]),[0,0],'a hidden pane must not take focus');
      assert.equal(nativeFocusRequests,0);
      const gone=child.waitForEvent('close',{timeout:4500});
      await child.keyboard.press('Escape');
      await gone;
      await control(false);
      await ruleCount(0);
      assert.equal(overlayCalls,0,'a stale screen tint could draw over the wrong cell');
      await pane.waitForFunction(()=>!window.visible && window.active==='Summary!B2');
    }
    console.log('Cold workbook shortcuts opened once, with no hidden pane focus and no old tint on Escape.');
    // A native close hides its panel immediately. If temporary cleanup is
    // rejected, the user must be able to retry in the sidebar, even if the
    // original panel has stopped accepting input. Preserve the saved view.
    await pane.evaluate(()=>{
      window.allowColors=true;
      localStorage.setItem('formulaTrace.autoColors','on');
      window.manualSelection('Summary!B2');
      return commands.TraceInputs();
    });
    await opened();
    await child.keyboard.press('ArrowDown');
    await active('Cash Flow!B4');
    await ruleCount(1);
    await pane.evaluate(()=>{
      const rule=colorRules[0],remove=rule.delete;
      rule.delete=()=>{rule.delete=remove;throw Error('Excel is editing');};
    });
    const goneOnError=child.waitForEvent('close',{timeout:5000});
    await child.keyboard.press('Escape');
    await goneOnError;
    await pane.waitForFunction(()=>window.visible && document.querySelector('#status').textContent.includes('press Esc again'),undefined,{timeout:4000});
    assert.equal(await pane.evaluate(()=>localStorage.getItem('formulaTrace.explorerView')),'window');
    assert.equal(await pane.evaluate(()=>colorRules.length),1);
    await pane.keyboard.press('Escape');
    await pane.waitForFunction(()=>!window.visible && window.active==='Summary!B2' && !colorRules.length);
    await pane.evaluate(()=>localStorage.removeItem('formulaTrace.autoColors'));
    console.log('Failed floating Escape preserved the pending cleanup, with a visible retry and no stranded color.');
    await checkNumbers(pane,async()=>{await opened();return child;},'panel');
    await testLongFormula(pane,async()=>{await opened();return child;},'Mac panel',
      action=>relay.input({token,value:JSON.stringify({action})}));
    assert.deepEqual(errors,[]);
    console.log('Mac panel passed 464 × 250 and 464 × 160 in light and dark, local messages, docking, keyboard, immediate and repeated grid Escape, grid focus retention, same-cell Escape, fast clicks, busy Excel, Control+Shift+Q, Enter, return shortcut, tint pause, cleanup and workbook switch.');
  } finally {
    overlay.close();
    relay.close();
    await pending;
    await context.close();
    server.closeAllConnections();
    server.close();
    if(errors.length) console.error(errors.slice(0,3));
  }
}
