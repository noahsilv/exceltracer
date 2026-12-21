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
      ['one',"='Cash Flow'!B4/Debt!B4+SUM(B8:H8)",'',8],
      ['two','=SUM(F8:H11)+SUM(J8:M11)+SUM(P28:Q29)+M33+N34+SUM(T36:V39)+AA8+AD17','',8],
      ['long',formula,'',6],
      ['both',formula,'=SUM('+Array(45).fill('A24').join(',')+')',4]
    ];
    const sizes=[[464,250],[464,160],[580,180],[720,320]];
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
            // Keep the cell end visible even in the deepest level, with
            // a long sheet name and the optional Info column.
            const deep=rows[99];
            deep.level=11;
            deep.expanded='false';
            deep.arrow='▸';
            const fits=(cell,node)=>{
              const range=document.createRange();
              range.selectNodeContents(node);
              const text=rect(range);
              return text.left>=rect(cell).left-.5 && text.right<=rect(cell).right+.5;
            };
            let readable=true,clipped;
            for (const tree of [false,true]) for (const address of ['XFD1048576','WWM1048576']) {
              deep.cells=[address,'Ref','(9,043.20)','Forecast cash flow (North East)!'+address];
              model.tree=tree;
              draw(99);
              const cells=$('#rows tr:last-child').cells;
              const arrow=rect(cells[0].querySelector('.twisty'));
              const label=cells[0].querySelector('.reference > :last-child') || cells[0];
              const row=rect(cells[0]);
              // A text Range can report a clipped width when CSS ellipsizes.
              readable &&= label.scrollWidth<=label.clientWidth && fits(cells[0],label.lastChild) &&
                fits(cells[3],cells[3].firstChild.lastChild) && fits(cells[2],cells[2].lastChild) &&
                arrow.top>=row.top-.5 && arrow.bottom<=row.bottom+.5;
              if (!readable && !clipped) clipped={address,width:label.clientWidth,needs:label.scrollWidth,
                element:fits(cells[0],label.lastChild),location:fits(cells[3],cells[3].firstChild.lastChild),
                value:fits(cells[2],cells[2].lastChild),bounds:[arrow.top-row.top,row.bottom-arrow.bottom]};
            }
            // Exercise the live footer after expanding enough ranges to
            // paginate. A tooltip is not a visible reminder to close before saving.
            model.list='Expand all';
            draw(0);
            const steady=Math.abs(rect($('#scroll')).bottom-area.bottom)<=.75 && rect($('.summary')).top>=area.bottom-.5;
            model.list='Collapse all';
            const save='Temporary colors · Close before saving';
            const notices=[save,'Hidden cells shown · Close trace before saving',
              'No direct precedents · Close before saving'];
            const status=$('#status');
            let footer=steady;
            for (const [i,message] of notices.entries()) {
              model.previous=i!==0;
              model.next=i!==2;
              model.status=message;
              model.target=i===0?'=A1+A123':i===1?'=1+AC9999999':target;
              draw(0);
              const actions=Array.from(document.querySelectorAll('footer button')).filter(e=>e.offsetWidth);
              footer &&= actions.length===5 && actions.every(e=>rect(e).right<=innerWidth+.5 &&
                rect(e).bottom<=innerHeight+.5 && e.clientWidth+1>=e.scrollWidth) &&
                $('#prev-page').title==='Previous page' && $('#next-page').title==='Next page' &&
                status.title===message && status.getAttribute('aria-label')===message &&
                /Close (trace )?before saving/.test(status.innerText) &&
                status.scrollWidth<=status.clientWidth && rect(status).left>=0 &&
                rect(status).bottom<=innerHeight+.5 && rect(status).height>=10;
            }
            model.previous=model.next=false;
            model.status=save;
            model.target=target;
            model.tree=false;
            draw(0);
            return {capacity,worst,hidden,rowHeight,readable,clipped,footer,font:getComputedStyle($('#rows td')).fontSize,
              controls:rect($('#close')).bottom<=innerHeight+1 && document.documentElement.scrollWidth<=innerWidth,
              formula:$('#formula').textContent===source && $('#target-formula').textContent===target};
          },{source,target});
          const label=[width,height,colorScheme,name,JSON.stringify(result)].join(' ');
          if (width===464 && height===250) assert.ok(result.capacity>=expected,label);
          assert.ok(result.rowHeight>=20 && result.worst<=.75 && result.hidden<=.75 &&
            result.readable && result.footer && result.controls && result.formula && result.font==='12px',label);
          if (width===464 && height===250 && name==='long') await saveScreen(page,'panel-density-'+colorScheme);
          count++;
        }
      }
    }
    assert.deepEqual(errors,[]);
    console.log('Floating row layout passed',count,'cases with 100 rows, mixed formula lengths, both directions and both appearances.');
  } finally { await page.close(); }
}
