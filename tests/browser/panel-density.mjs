import assert from 'node:assert/strict';
import {saveScreen} from './visuals.mjs';

// Measure the content under the native toolbar. No live Office runtime or
// workbook is used. Render enough rows to check both sides of the viewport.
export async function testPanelDensity(context,markup) {
  const page=await context.newPage();
  const errors=[];
  page.on('pageerror',error=>errors.push(error.message));
  try {
    await page.evaluate(()=>Object.defineProperty(window,'webkit',{
      value:{messageHandlers:{formulaTracePanel:{postMessage(){}}}}
    }));
    await page.setContent(markup);
    await page.waitForFunction(()=>typeof window.traceReceive==='function');
    const formula="=SUM(F8:H11)+SUM(J8:M11)+SUM(P28:Q29)+M33+N34+SUM(T36:V39)+AA8+AD17+SUM(Y30:Z31)+SUM(C55:J94)+'Cash Flow'!B4+Debt!B4";
    const cases=[
      ['one',"='Cash Flow'!B4/Debt!B4+SUM(B8:H8)",'',4],
      ['two','=SUM(F8:H11)+SUM(J8:M11)+SUM(P28:Q29)+M33+N34+SUM(T36:V39)+AA8+AD17','',4],
      ['three',formula,'',3],
      ['both',formula,'=SUM('+Array(45).fill('A24').join(',')+')',2]
    ];
    const sizes=[[580,180],[480,160],[720,320]];
    if (process.env.FT_BROWSER_STRESS==='1') {
      for (const height of [161,169,176,177,178,179,181,185,195,225,257,300]) sizes.push([537,height]);
    }
    let count=0;
    for (const [width,height] of sizes) {
      await page.setViewportSize({width,height});
      for (const colorScheme of ['light','dark']) {
        await page.emulateMedia({colorScheme});
        for (const [name,source,target,expected] of cases) {
          const result=await page.evaluate(async({source,target})=>{
            const labels=[['R35','52,147','Summary!R35'],['Links','10 refs','Summary'],
              ['F8:H11','78','Summary!F8:H11'],['J8:M11','136','Summary!J8:M11']];
            const rows=Array.from({length:100},(_,i)=>{
              const [ref,value,address]=labels[i] || ['C'+(i+9),i%2?'(9,043.20)':'12.50%','Model!C'+(i+9)];
              return {cells:[ref,'',value,address],source:i===0,group:i===1,active:false,
                level:Math.min(i+1,3),arrow:i<2?'▾':'',expanded:i<2?'true':null};
            });
            const model={revision:0,source:'Summary!R35',step:'Exploring Summary!R35',formula:[[source,false]],
              target,rows,mode:'inputs',tree:false,highlight:false,backDisabled:true,highlightDisabled:false,
              status:'Temporary colors · Close before saving',tint:'Clear colors',list:'Collapse all',previous:false,next:false};
            const rect=e=>e.getBoundingClientRect();
            const $=selector=>document.querySelector(selector);
            const draw=i=>{
              model.revision++;
              for (const row of rows) row.active=false;
              rows[i].active=true;
              window.traceReceive(JSON.stringify(model));
            };
            draw(0);
            await document.fonts.ready;
            await new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done())));
            const area=rect($('#scroll')),head=rect($('thead')).height;
            const top=area.top+head, bottom=area.bottom;
            const rowHeight=rect($('#rows tr')).height;
            const capacity=Math.round((bottom-top)/rowHeight);
            let worst=0,hidden=0;
            for (const active of [0,1,2,3,4,27,98,99,98,3,0]) {
              draw(active);
              const row=rect($('tr[aria-current=true]'));
              hidden=Math.max(hidden,top-row.top,row.bottom-bottom);
              // The viewport should start and finish on complete rows even
              // after a scroll to a non-integral multiple of the row height.
              const offset=($('#scroll').scrollTop%rowHeight);
              worst=Math.max(worst,Math.min(offset,rowHeight-offset));
            }
            return {capacity,worst,hidden,rowHeight,font:getComputedStyle($('#rows td')).fontSize,
              controls:rect($('#close')).bottom<=innerHeight+1 && document.documentElement.scrollWidth<=innerWidth,
              formula:$('#formula').textContent===source && $('#target-formula').textContent===target};
          },{source,target});
          const label=[width,height,colorScheme,name,JSON.stringify(result)].join(' ');
          if (width===580) assert.ok(result.capacity>=expected,label);
          assert.ok(result.rowHeight>=20 && result.worst<=.75 && result.hidden<=.75 &&
            result.controls && result.formula && result.font==='13px',label);
          if (width===580 && name==='three') await saveScreen(page,'panel-density-'+colorScheme);
          count++;
        }
      }
    }
    assert.deepEqual(errors,[]);
    console.log('Floating row layout passed',count,'cases with 100 rows, mixed formula lengths, both directions and both appearances.');
  } finally { await page.close(); }
}
