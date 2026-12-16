import assert from 'node:assert/strict';
import { testLongFormula } from './long-formula.mjs';
import {verifyVisuals,checkDisclosure,checkNumbers} from './visuals.mjs';

// Two separate WebKit pages, with only the same Office messages available to
// each side. The dialog has no Excel object and no direct DOM access to the pane.
export async function testWindow(browser,base,host) {
  const context=await browser.newContext({ignoreHTTPSErrors:true,viewport:{width:345,height:650},screen:{width:1440,height:900}});
  const pane=await context.newPage();
  const errors=[];
  // Office queues accepted messages before the dialog is torn down.
  // WebKit's close() can reject an in-flight evaluate before isClosed()
  // reflects it. Drain this child's accepted messages and keep all errors.
  const inFlight=new Map();
  async function closeChild(child) {
    if (!child) return;
    if (win===child) win=undefined;
    await Promise.all(inFlight.get(child) || []);
    if (!child.isClosed()) await child.close();
    inFlight.delete(child);
  }
  let win, lastOptions, count=0;
  const parentHost=host+String.raw`
Office.EventType={DialogMessageReceived:'message',DialogEventReceived:'closed'};
Office.AsyncResultStatus={Succeeded:'success'};
Office.context.ui={
  displayDialogAsync(url,options,callback){
    // macOS returns focus to the sheet if hide() runs after opening a
    // dialog. Only allow the new dialog to open with the pane hidden.
    if (window.visible || window.rejectDialog) return callback({status:'failed'});
    window.dialogActive=false;
    const handlers=window.handlers={};
    const dialog={
      addEventHandler(name,handler){ handlers[name]=handler; },
      messageChild(text,options){ window.dialogActive=true; void passDown(text,options); },
      close(){window.dialogActive=false;void dropDialog();}
    };
    callback({status:'success',value:dialog});
    void openDialog(url,options);
  }
};`;
  const childHost=String.raw`
window.Office={
  onReady:fn=>fn(),AsyncResultStatus:{Succeeded:'success'},
  EventType:{DialogParentMessageReceived:'parent'},
  context:{ui:{
    addHandlerAsync(name,fn,ready){window.receiveFromParent=fn;ready({status:'success'});},
    messageParent(text){void passUp(text);}
  }}
};`;
  await context.route('https://appsforoffice.microsoft.com/**',route=>route.fulfill({
    contentType:'text/javascript',body:route.request().frame().page()===pane ? parentHost : childHost
  }));
  const record=page=>page.on('pageerror',error=>errors.push(error.message));
  record(pane);
  await pane.exposeFunction('openDialog',async(url,options)=>{
    assert.equal(url,base+'/window.html');
    lastOptions=options;
    const child=win=await context.newPage();
    count++;
    record(child);
    inFlight.set(child,new Set());
    await child.setViewportSize({width:580,height:250});
    await child.exposeFunction('passUp',async text=>{
      if (win===child && !pane.isClosed()) await pane.evaluate(text=>{
        window.handlers.message({message:text,origin:location.origin});
      },text);
    });
    await child.goto(url);
  });
  await pane.exposeFunction('passDown',async(text,options)=>{
    if (options) assert.equal(options.targetOrigin,base);
    const child=win;
    if (!child || child.isClosed()) return;
    const jobs=inFlight.get(child);
    const job=child.evaluate(text=>{
      window.receiveFromParent({message:text,origin:location.origin});
    },text).catch(e=>{errors.push(e.message);});
    jobs.add(job);
    try { await job; } finally { jobs.delete(job); }
  });
  await pane.exposeFunction('dropDialog',async()=>{
    await closeChild(win);
  });
  const row='#rows tr[aria-current=true]';
  const at=async target=>{
    await pane.waitForFunction(address=>window.active===address,target,{timeout:5000});
    await win.waitForFunction(address=>document.querySelector('#rows tr[aria-current=true] td:last-child')?.textContent===address,target,{timeout:5000});
  };
  const opened=async()=>{
    await pane.waitForFunction(()=>!window.visible && window.dialogActive && localStorage.getItem('formulaTrace.explorerView')==='window',undefined,{timeout:6000});
    await win.locator(row).first().waitFor({timeout:5000});
    assert.equal(await win.evaluate(()=>typeof window.Excel),'undefined');
    assert.equal(await win.getByRole('group',{name:'Open traces in'}).count(),1);
    assert.equal(await win.getByRole('button',{name:'Floating window',exact:true}).getAttribute('aria-pressed'),'true');
    assert.equal(await win.getByRole('button',{name:'Right pane',exact:true}).getAttribute('aria-pressed'),'false');
    const screen=await pane.evaluate(()=>[window.screen.availWidth,window.screen.availHeight]);
    assert.ok(lastOptions.width>lastOptions.height);
    assert.ok(Math.abs(screen[0]*lastOptions.width/100-580)<10 || lastOptions.width===92);
    assert.ok(Math.abs(screen[1]*lastOptions.height/100-195)<10 || lastOptions.height===70);
    assert.equal(lastOptions.displayInIframe,false);
    assert.ok(await win.evaluate(()=>document.documentElement.scrollWidth<=innerWidth && document.querySelector('#scroll').clientHeight>=95));
  };
  try {
    await pane.goto(base+'/index.html');
    await pane.waitForFunction(()=>document.querySelectorAll('#rows tr').length===3);
    assert.equal(await pane.getByRole('group',{name:'Open traces in'}).count(),1);
    assert.equal(await pane.getByRole('button',{name:'Right pane',exact:true}).getAttribute('aria-pressed'),'true');
    assert.equal(await pane.getByRole('button',{name:'Floating window',exact:true}).getAttribute('aria-pressed'),'false');
    await pane.evaluate(()=>commands.TraceInputs());
    await pane.getByRole('button',{name:'Floating window',exact:true}).click();
    await opened();
    await at('Summary!B2');
    await win.keyboard.press('ArrowDown');
    await at('Cash Flow!B4');
    await checkDisclosure(win,['true','false','false']);
    await verifyVisuals(win,'dialog','selection');
    await win.keyboard.press('ArrowRight');
    await win.waitForFunction(()=>document.querySelectorAll('#rows tr').length===5);
    await win.keyboard.press('ArrowDown');
    await at('Cash Flow!B2');
    await checkDisclosure(win,['true','true',null,null,'false']);
    await verifyVisuals(win,'dialog','nested');
    await win.keyboard.press('ArrowUp');
    await at('Cash Flow!B4');
    await win.getByRole('button',{name:'Right pane',exact:true}).click();
    await pane.waitForFunction(()=>window.visible && localStorage.getItem('formulaTrace.explorerView')==='sidebar');
    assert.equal(await pane.locator('#rows tr').count(),5);
    assert.equal(await pane.locator(row+' td:last-child').textContent(),'Cash Flow!B4');
    await pane.locator('#pop-out').click();
    await opened();
    await at('Cash Flow!B4');
    await pane.evaluate(()=>window.handlers.message({origin:'https://invalid.example',message:'{"action":"escape"}'}));
    assert.equal(await win.locator('#rows tr').count(),5);
    await win.keyboard.press('Escape');
    await pane.waitForFunction(()=>window.active==='Summary!B2' && !window.visible);
    await pane.evaluate(()=>commands.TraceUsers());
    await opened();
    assert.equal(await win.locator('#dependents').getAttribute('aria-pressed'),'true');
    await win.keyboard.press('ArrowDown');
    await at('Cash Flow!B7');
    await pane.evaluate(()=>window.manualSelection('Debt!B4'));
    await win.waitForFunction(()=>document.querySelector('#step')?.textContent.includes('Grid selection'));
    await win.keyboard.press('Escape');
    await pane.waitForFunction(()=>window.active==='Summary!B2' && !window.visible);
    await pane.evaluate(()=>commands.TraceInputs());
    await opened();
    await win.locator('#rows tr').nth(2).click();
    await at('Debt!B4');
    await win.keyboard.press('Enter');
    await pane.waitForFunction(()=>!window.visible && window.active==='Debt!B4');
    await pane.evaluate(()=>commands.ReturnCell());
    await pane.evaluate(()=>commands.TraceInputs());
    await opened();
    await win.keyboard.press('ArrowDown');
    await at('Cash Flow!B4');
    await closeChild(win);
    await pane.evaluate(()=>window.handlers.closed({error:12006}));
    await pane.waitForFunction(()=>window.active==='Summary!B2');
    await pane.evaluate(()=>{window.rejectDialog=true;return commands.TraceInputs();});
    await pane.waitForFunction(()=>window.visible && document.getElementById('status').textContent.includes('right pane'));
    assert.equal(await pane.evaluate(()=>window.formatAccesses),0);
    assert.equal(count,5);
    assert.equal(await pane.evaluate(()=>localStorage.getItem('formulaTrace.explorerView')),'sidebar');
    // A different workbook changes the saved preference. Honor it on the
    // next opening even though this shared runtime has already initialized.
    await pane.locator('#close').click();
    await pane.waitForFunction(()=>!window.visible);
    await pane.evaluate(()=>{
      window.rejectDialog=false;
      localStorage.setItem('formulaTrace.explorerView','window');
      return commands.TraceUsers();
    });
    await opened();
    assert.equal(await win.locator('#dependents').getAttribute('aria-pressed'),'true');
    const closed=win.waitForEvent('close',{timeout:5000});
    await win.keyboard.press('Escape');
    await closed;
    await pane.waitForFunction(()=>!window.visible && !window.dialogActive && window.active==='Summary!B2');
    await pane.evaluate(()=>window.hostVisibility(true));
    await opened();
    await at('Summary!B2');
    await win.locator('#sidebar').click();
    await pane.waitForFunction(()=>window.visible && localStorage.getItem('formulaTrace.explorerView')==='sidebar');
    await pane.locator('#close').click();
    await pane.waitForFunction(()=>!window.visible);
    await pane.evaluate(()=>commands.TraceUsers());
    await pane.waitForFunction(()=>window.visible && document.querySelector('#dependents').getAttribute('aria-pressed')==='true');
    assert.equal(count,7);
    await pane.locator('#close').click();
    await pane.waitForFunction(()=>!window.visible);
    await pane.evaluate(()=>localStorage.setItem('formulaTrace.explorerView','window'));
    await checkNumbers(pane,async()=>{await opened();return win;},'dialog');
    await testLongFormula(pane,async()=>{await opened();return win;},'Office dialog');
    assert.deepEqual(errors,[]);
    console.log('Wide dialog passed cross-sheet navigation, docking, remembered view, Escape, Enter, native close and fallback.');
  } finally { await context.close(); }
}
