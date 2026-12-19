import assert from 'node:assert/strict';
import { chromium } from 'playwright';

// Only an isolated Chromium test page gets these optional measurements.
// Explicit GC makes WeakRef a useful regression check here. No production
// runtime, browser profile, workbook or private pane state is inspected.
export async function testPaneRetention(url,host) {
  assert.match(url,/^https:\/\/localhost:\d+$/);
  const browser=await chromium.launch({executablePath:process.env.CHROMIUM_EXECUTABLE,
    args:['--js-flags=--expose-gc','--enable-precise-memory-info']});
  try { await measure(browser,url,host); }
  finally { await browser.close(); }
}

async function measure(browser,url,host) {
  const rounds=process.env.FT_BROWSER_STRESS==='1'?59:10,cycles=60;
  const page=await browser.newPage({ignoreHTTPSErrors:true,viewport:{width:350,height:625}});
  const errors=[];
  page.on('pageerror',e=>errors.push(e.message));
  page.setDefaultTimeout(5000);
  try {
    await page.route('**/*',request=>{
      const target=request.request().url();
      if (target.startsWith(url+'/')) return request.continue();
      if (target==='https://appsforoffice.microsoft.com/lib/1/hosted/office.js')
        return request.fulfill({contentType:'text/javascript',body:host+'\nwindow.allowColors=true;'});
      return request.abort();
    });
    await page.goto(url);
    await page.waitForFunction(()=>!!window.commands.ReturnCell && document.querySelectorAll('#rows tr').length===3);
    await page.evaluate(async()=>{
      if (typeof gc!=='function' || !performance.memory) throw Error('Missing Chromium memory test flags');
      await commands.ReturnCell();
      window.oldRows=[];
    });
    const samples=[];
    let checked=0;
    for (let pass=0;pass<=rounds;pass++) {
      const batch=await page.evaluate(async count=>{
        let visited=0;
        for (let i=0;i<count;i++) {
          // Include repeated 100-row screens as well as formatted, grouped,
          // spill and cross-sheet cells. Keep this one shared runtime alive.
          const [address,direction]=[
            ['Summary!B2','TraceInputs'],['Summary!B2','TraceUsers'],
            ['Spill!F2','TraceInputs'],['Many links!A1','TraceUsers'],
            ['Repeat!A1','TraceInputs'],['Group demo!A1','TraceInputs']
          ][i%6];
          window.childCounts.length=0;
          manualSelection(address);
          await commands[direction]();
          if (address==='Many links!A1') await commands.TraceUsers();
          const rows=Array.from(document.querySelectorAll('#rows tr'));
          if (rows.length<2 || (address==='Many links!A1' && rows.length!==100)) throw Error('unexpected rows '+address);
          for (const row of rows) window.oldRows.push(new WeakRef(row));
          visited+=rows.length;
          await commands.ReturnCell();
          if (window.active!==address || window.visible || document.querySelector('#rows tr') ||
              document.querySelector('#formula').textContent || colorRules.length) throw Error('trace still open '+address);
        }
        return visited;
      },cycles);
      checked+=batch;
      // Navigation schedules a short delayed focus recovery. Let it expire
      // and drop the test host's observations before collecting the page.
      await page.waitForTimeout(150);
      await page.evaluate(()=>{window.childCounts.length=0;gc();});
      // Chromium can finish a cross-heap DOM collection in a later task.
      // A dereferenced WeakRef stays alive to the end of the current job.
      // Keep the same references, yield between checks and require *every*
      // row to disappear before the next batch. Never retry a connected row.
      const collect=()=>page.evaluate(()=>{
        gc();
        const heap=performance.memory.usedJSHeapSize;
        const live=window.oldRows.map(ref=>ref.deref()).filter(Boolean);
        if (live.some(row=>row.isConnected)) throw Error('closed trace still has attached rows');
        return {live:live.length,heap};
      });
      let result=await collect();
      const initial=result.live;
      for (const delay of [32,120,250,500]) {
        if (!result.live) break;
        await page.waitForTimeout(delay);
        result=await collect();
      }
      console.log('Pane batch',pass+1,'initial',initial,'row references still live',result.live,
        'JS heap MiB',(result.heap/1048576).toFixed(2));
      assert.equal(result.live,0,'detached trace rows still reachable');
      await page.evaluate(()=>{window.oldRows=[];});
      samples.push(result);
    }
    assert.deepEqual(errors,[]);
    const growth=(samples.at(-1).heap-samples[0].heap)/1048576;
    assert.ok(growth<8,'more than 8 MiB of page heap accumulated');
    console.log('Shared pane',cycles*(rounds+1),'sessions,',checked,'row references checked. JS heap change',growth.toFixed(2),'MiB.');
  } finally { await page.close(); }
}
