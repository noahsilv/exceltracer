import assert from 'node:assert/strict';
import {saveScreen} from './visuals.mjs';

// Simulate the longest formula Excel accepts. Both the 31-character sheet
// name and the long string literal are valid. Use a second page and give the
// last cell its own long formula to exercise all three scroll regions.
export async function testLongFormula(pane,getView,kind,nativeAction) {
  await pane.evaluate(()=>{
    const sheet='Forecast cash flow (North East)';
    const links=Array.from({length:198},(_,i)=>sheet+'!A'+(i+1));
    const addresses=links.map((_,i)=>"'"+sheet+"'!$A$"+(i+1));
    const formula='=SUM(N("'+'x'.repeat(171)+'"),'+addresses.join(',')+')';
    const last='=198+'+Array(6).fill('N("'+'y'.repeat(220)+'")').join('+');
    links.forEach((key,i)=>{sample[key]=[i===197?last:i+1,String(i+1),[]];});
    sample['Summary!B2']=[formula,'19,701',links];
    manualSelection('Summary!B2');
    return commands.TraceInputs();
  });
  const view=await getView();
  const surface=kind==='Right pane'?'pane':kind==='Mac panel'?'panel':'dialog';
  const wait=async fn=>view.waitForFunction(fn,undefined,{timeout:5000});
  await wait(()=>document.querySelector('#formula')?.textContent.length===8192);
  const grown=await view.evaluate(()=>{
    const f=document.getElementById('formula');
    return [f.clientHeight/parseFloat(getComputedStyle(f).lineHeight),f.scrollHeight>f.clientHeight,
      f.scrollWidth<=f.clientWidth+1,document.documentElement.scrollWidth<=innerWidth];
  });
  assert.ok(grown[0]>=1.9 && grown.slice(1).every(Boolean),kind+' formula growth '+JSON.stringify(grown));
  await saveScreen(view,surface+'-long-start');
  await view.keyboard.press('ArrowDown');
  await wait(()=>document.querySelector('tr.group[aria-current=true]'));
  await view.keyboard.press('ArrowRight');
  await wait(()=>document.querySelectorAll('#rows tr').length===100 && !document.querySelector('#next-page').disabled);
  await view.locator('#next-page').click();
  await wait(()=>document.querySelector('#next-page').disabled &&
    document.querySelector('#rows tr:last-child').textContent.includes('!A198'));
  await view.locator('#rows tr:last-child').click();
  await wait(()=>document.querySelector('#formula mark')?.textContent.endsWith('$A$198') &&
    document.querySelector('#target-formula').textContent.length>1300);
  const check=async()=>{
    const result=await view.evaluate(()=>{
      const el=id=>document.getElementById(id);
      const f=el('formula'),target=el('target-formula'),list=el('scroll');
      const active=list.querySelector('tr[aria-current=true]').getBoundingClientRect();
      const head=list.querySelector('thead').getBoundingClientRect().height;
      const listTop=list.getBoundingClientRect().top+list.clientTop;
      const area=f.getBoundingClientRect(),mark=f.querySelector('mark').getClientRects()[0];
      return {
        full:f.textContent.length===8192 && target.textContent.endsWith('y")'),
        reached:f.scrollTop>0 && mark.top>=area.top-1 && mark.bottom<=area.bottom+1,
        fits:document.documentElement.scrollWidth<=innerWidth+1 &&
          f.scrollWidth<=f.clientWidth+1 && target.scrollWidth<=target.clientWidth+1,
        scrolls:target.scrollHeight>target.clientHeight && list.scrollHeight>list.clientHeight && list.scrollTop>0,
        row:active.top>=listTop+head-1 && active.bottom<=listTop+list.clientHeight+1,
        controls:el('close').getBoundingClientRect().bottom<=innerHeight+1
      };
    });
    assert.ok(Object.values(result).every(Boolean),kind+' last element '+JSON.stringify(result));
  };
  await check();
  const original=view.viewportSize();
  const sizes=view===pane?[[270,500],[304,242],[420,710]]:
    kind==='Mac panel'?[[464,160],[464,250],[720,320]]:[[580,250],[760,340]];
  for (const [width,height] of [...sizes,[original.width,original.height]]) {
    await view.setViewportSize({width,height});
    await view.evaluate(()=>new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done()))));
    await check();
    await saveScreen(view,surface+'-long-'+width+'-'+height);
  }
  assert.equal(await view.evaluate(()=>{
    const [f,list,target]=['formula','scroll','target-formula'].map(id=>document.getElementById(id));
    const current=list.scrollTop;
    f.scrollTop=50;
    target.scrollTop=65;
    return f.scrollTop===50 && target.scrollTop===65 && list.scrollTop===current;
  }),true);
  if (nativeAction) {
    const lastColor=async()=>{
      await wait(()=>document.getElementById('tint').dataset.mode==='colored');
      assert.deepEqual(await pane.evaluate(()=>colorRules.map(r=>[r.key,r.custom.format.fill.color])),
        [['Forecast cash flow (North East)!A198','#ACD9FF']]);
    };
    await lastColor();
    nativeAction('pause-tint');
    await wait(()=>!document.getElementById('tint').textContent);
    await pane.waitForFunction(()=>colorRules.length===0,undefined,{timeout:4000});
    assert.deepEqual(await view.evaluate(()=>['formula','target-formula'].map(id=>document.getElementById(id).scrollTop)),[50,65]);
    // Scrolling to an unchecked region while the window is hidden must not
    // issue new Excel requests. Reopening resumes at that exact interval.
    const middle=await view.evaluate(async()=>{
      const list=document.getElementById('scroll');
      const row=list.querySelectorAll('tbody tr')[50];
      list.scrollTop=row.offsetTop-row.offsetHeight;
      await new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>requestAnimationFrame(()=>done()))));
      return row.cells[3].textContent;
    });
    assert.ok(middle.endsWith('!A149'));
    assert.equal(await pane.evaluate(key=>window.childCounts.some(([address])=>address===key),middle),false);
    nativeAction('resume-tint');
    await lastColor();
    await pane.waitForFunction(key=>window.childCounts.some(([address])=>address===key),middle,{timeout:4000});
    assert.equal(await pane.evaluate(()=>window.active.endsWith('!A198')),true,'a disclosure check must not select the cell');
    await view.evaluate(()=>{const list=document.getElementById('scroll');list.scrollTop=list.scrollHeight;});
  }
  await view.keyboard.press('ArrowUp');
  await wait(()=>document.querySelector('#formula mark')?.textContent.endsWith('$A$197') &&
    !document.querySelector('#target-formula').textContent);
  await view.keyboard.press('Home');
  await wait(()=>document.querySelector('#rows .source[aria-current=true]') && !document.querySelector('#formula').scrollTop);
  // The formula tree has more rows than the deduplicated links. Its last
  // two arguments need a third page. Keep their original character spans.
  if (nativeAction) nativeAction('tree');
  else {
    if (view!==pane && await view.locator('#more').isVisible()) await view.locator('#more').click();
    await view.locator('#expression-view').check();
  }
  await wait(()=>document.querySelector('#scroll').dataset.tree==='true' &&
    document.querySelectorAll('#rows tr').length===100 && !document.querySelector('#next-page').disabled);
  await view.locator('#next-page').click();
  await wait(()=>document.querySelector('#prev-page').disabled===false &&
    document.querySelector('#rows tr:first-child').textContent.includes('!A97'));
  await view.locator('#next-page').click();
  await wait(()=>document.querySelectorAll('#rows tr').length===2 &&
    document.querySelector('#rows tr[aria-current=true]').textContent.includes('!A197'));
  await view.keyboard.press('ArrowDown');
  await wait(()=>document.querySelector('#formula mark')?.textContent.endsWith('$A$198') &&
    document.querySelector('#rows tr[aria-current=true] td:nth-child(2)').textContent===
      (document.body.hasAttribute('data-mac-toolbar')?'Arg 199':'Argument 199'));
  assert.equal(await view.evaluate(()=>document.getElementById('formula').scrollTop>0),true);
  await wait(()=>document.querySelector('#rows tr[aria-current=true]').getAttribute('aria-expanded')==='false');
  assert.equal(await view.locator('#target-formula').evaluate(el=>el.scrollTop),0,
    'revisiting a long reference must show the start of its formula');
  assert.equal(await view.locator('#rows tr').first().getAttribute('aria-expanded'),null);
  await saveScreen(view,surface+'-tree-final');
  const closed=view===pane?undefined:view.waitForEvent('close',{timeout:5000});
  // Escape closes the child on keydown. WebKit may have torn down its
  // remote target before Playwright can deliver the keyup.
  // isClosed() may still be false when the protocol error arrives.
  // Require the actual close event as well as the restored workbook.
  const escape=view.keyboard.press('Escape').catch(error=>{
    if (!closed || !/Page closed|Target closed|has been closed/.test(error.message)) throw error;
  });
  await Promise.all([escape,closed]);
  await pane.waitForFunction(()=>!window.visible && window.active==='Summary!B2',undefined,{timeout:5000});
  assert.equal(await pane.evaluate(()=>colorRules.length),0,'closing must remove all preview rules');
  assert.equal(await pane.evaluate(()=>window.formatAccesses),0);
  console.log(kind+' passed 8,192 characters, 198 references, separate scroll regions, Up, Home and Escape.');
}
