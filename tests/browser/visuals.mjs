// Geometry checks use synthetic Office cells. Optional local images contain
// the add-in's own content only, never a real workbook or desktop screenshot.
import assert from 'node:assert/strict';
import {mkdir} from 'node:fs/promises';
import {join} from 'node:path';

export async function saveScreen(view,name) {
  const output=process.env.TRACE_VISUAL_DIR;
  if (!output) return;
  await mkdir(output,{recursive:true});
  await view.screenshot({path:join(output,name+'.png')});
}

export async function checkDisclosure(view,expected) {
  // A disabled or invisible chevron on a leaf is still misleading in a
  // screen reader. Require both the visual control and ARIA to agree.
  await view.waitForFunction(states=>{
    const rows=document.querySelectorAll('#rows tr');
    return rows.length===states.length && states.every((state,i)=>{
      const row=rows[i],control=row.querySelector('.twisty');
      return row.getAttribute('aria-expanded')===state &&
        control.textContent===(state===null?'':state==='true'?'▾':'▸') &&
        (state!==null || ['none','normal'].includes(getComputedStyle(control,'::before').content));
    });
  },expected,{timeout:4500});
}

export async function verifyVisuals(view,kind,stage) {
  const output=process.env.TRACE_VISUAL_DIR;
  const starting=view.viewportSize();
  const scheme=await view.evaluate(()=>matchMedia('(prefers-color-scheme:dark)').matches?'dark':'light');
  const sizes=kind==='pane'?[[270,500],[304,242],[350,625],[400,800]]:
    kind==='panel'?[[464,160],[464,250],[580,180],[720,320]]:[[580,250],[760,340]];
  for (const [width,height] of sizes) {
    await view.setViewportSize({width,height});
    for (const colorScheme of ['light','dark']) {
      if (kind==='dialog' && colorScheme==='dark') continue;
      await view.emulateMedia({colorScheme});
      await view.evaluate(()=>document.fonts.ready.then(()=>new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done())))));
      const name=[kind,stage,width,height,colorScheme].join('-');
      await saveScreen(view,name);
      const measures=await view.evaluate(()=>{
        const rect=e=>e.getBoundingClientRect();
        const text=e=>{
          const r=document.createRange();
          r.selectNodeContents(e);
          return r.getBoundingClientRect();
        };
        const middle=r=>(r.top+r.bottom)/2;
        const heads=Array.from(document.querySelectorAll('thead th'));
        const index=heads.findIndex(e=>e.textContent==='Value');
        const cells=Array.from(document.querySelectorAll('#rows tr'),r=>r.cells[index]);
        const values=cells.filter(e=>e.textContent && e.clientWidth>=e.scrollWidth);
        const edges=[heads[index],...values].map(e=>text(e).right);
        const drifts=values.map(e=>Math.abs(middle(rect(e))-middle(text(e))));
        const rowDrifts=values.map(e=>{
          const r=e.parentElement;
          return Math.abs(middle(text(r.cells[0].querySelector('.reference > :last-child') || r.cells[0].lastChild))-middle(text(e)));
        });
        const formula=document.querySelector('#formula');
        const line=parseFloat(getComputedStyle(formula).lineHeight);
        const codeBox=rect(formula);
        const small=codeBox.height<=line+18 && !formula.textContent.includes('\n') && formula.scrollHeight<=formula.clientHeight+1;
        const positions=Array.from(formula.childNodes).filter(n=>n.textContent).map(n=>middle(text(n)));
        const controls=Array.from(document.querySelectorAll('button, #tree-option')).filter(e=>e.offsetWidth);
        const mac=document.documentElement.classList.contains('mac-pane');
        const chevrons=Array.from(document.querySelectorAll('tr[aria-expanded] .twisty'));
        return {
          infoOverlap:mac ? controls.filter(c=>rect(c).top<34 && rect(c).right>innerWidth-34).map(c=>c.id) : [],
          caretDrift:mac || document.body.hasAttribute('data-mac-toolbar')
            ? Math.max(0,...chevrons.map(c=>Math.abs(middle(rect(c))-middle(rect(c.closest('tr')))))) : 0,
          edgeSpread:Math.max(...edges)-Math.min(...edges),drift:Math.max(...drifts,0),
          clippedValues:cells.length-values.length,
          rowSpread:Math.max(...rowDrifts,0),
          formulaDrift:small?Math.abs(middle(text(formula))-middle(codeBox)):0,
          baseline:small && positions.length?Math.max(...positions)-Math.min(...positions):0,
          overflow:Math.max(0,document.documentElement.scrollWidth-innerWidth,formula.scrollWidth-formula.clientWidth),
          cut:controls.filter(e=>rect(e).left<-.5 || rect(e).right>innerWidth+.5 || e.scrollWidth>e.clientWidth+1).map(e=>e.id),
          closeBottom:rect(document.querySelector('#close')).bottom-innerHeight
        };
      });
      if (output) console.log(name,JSON.stringify(measures));
      assert.ok(measures.overflow<=1 && !measures.cut.length && !measures.infoOverlap.length &&
        measures.caretDrift<=.5 && measures.closeBottom<=1,name+' '+JSON.stringify(measures));
      assert.ok(measures.edgeSpread<=.5 && measures.rowSpread<=.5 && measures.drift<=1 &&
        measures.formulaDrift<=1 && measures.baseline<=.5,name+' misalignment '+JSON.stringify(measures));
      if (stage==='colors') {
        const warning=await view.locator('#status').evaluate((el,panel)=>
          el.scrollWidth>el.clientWidth+1 ? (panel?'':el.title) : el.innerText,kind==='panel');
        assert.match(warning,/Close (trace )?before saving/,name);
      }
      if (stage==='numbers') assert.equal(measures.clippedValues,0,name+' clipped a formatted value');
    }
  }
  await view.setViewportSize(starting);
  await view.emulateMedia({colorScheme:scheme});
}

// Recheck the same cross-sheet precedent with its shading active. The
// longer Clear colors label must fit. The native floating window must
// keep the save warning visible, including at its minimum width. Reset
// the fixture before the remaining selection-only regression checks.
export async function checkPreviewVisuals(pane,view,kind) {
  await pane.evaluate(()=>{window.allowColors=true;});
  await view.locator('#tint').click();
  await view.waitForFunction(()=>document.querySelector('#tint').textContent==='Clear colors');
  assert.deepEqual(await pane.evaluate(()=>colorRules.map(r=>[r.key,r.custom.format.fill.color])),
    [['Cash Flow!B4','#ACD9FF']]);
  await verifyVisuals(view,kind,'colors');
  await view.locator('#tint').click();
  await view.waitForFunction(()=>document.querySelector('#tint').textContent==='Color cells');
  assert.equal(await pane.evaluate(()=>{window.allowColors=false;return colorRules.length;}),0);
  await view.locator('#rows tr[aria-current=true]').focus();
}

export async function checkNumbers(pane,getView,kind) {
  await pane.evaluate(()=>{
    document.querySelectorAll('details[open]').forEach(e=>e.open=false);
    const refs=['C1','C2','C3','C4','C5'].map(a=>'Summary!'+a);
    sample['Summary!B2']=['=SUM(C1,C2,C3,C4,C5)','1,239.88',refs];
    sample[refs[0]]=['=C5/2','0.50',[refs[4]]];
    sample[refs[1]]=['=1/8','12.50%',[]];
    sample[refs[2]]=[-12,'(12.00)',[]];
    sample[refs[3]]=[1250.25,'\u20071,250.25\u00a0',[]];
    sample[refs[4]]=[1,'1.00',[]];
    window.childCounts=[];
    manualSelection('Summary!B2');
    return commands.TraceInputs();
  });
  const view=await getView();
  await view.waitForFunction(()=>document.querySelectorAll('#rows tr').length===6);
  await checkDisclosure(view,['true','false',null,null,null,null]);
  await view.keyboard.press('ArrowDown');
  await view.waitForFunction(()=>document.querySelector('#formula mark')?.textContent==='C1');
  await view.keyboard.press('ArrowDown');
  await view.waitForFunction(()=>document.querySelector('#formula mark')?.textContent==='C2');
  await pane.waitForFunction(()=>window.childCounts.some(([cell])=>cell==='Summary!C2'));
  await view.keyboard.press('ArrowRight');
  await pane.waitForFunction(()=>document.querySelector('#status').textContent.includes('No direct precedents for Summary!C2.'));
  await checkDisclosure(view,['true','false',null,null,null,null]);
  assert.equal(await pane.evaluate(()=>window.active),'Summary!C2');
  const value=kind==='panel'?'td:last-child':'td:nth-child(3)';
  assert.deepEqual(await view.locator('#rows tr '+value).allTextContents(),
    ['1,239.88','0.50','12.50%','(12.00)','1,250.25','1.00']);
  await verifyVisuals(view,kind,'numbers');
  if (kind==='pane') {
    await view.locator('#expression-view').check();
    await view.waitForFunction(()=>document.querySelector('#rows tr[aria-current=true]')?.getAttribute('aria-expanded')==='false');
    await view.keyboard.press('ArrowRight');
    await view.waitForFunction(()=>document.querySelector('#formula').textContent==='=1/8');
    await view.locator('#expression-view').uncheck();
    await view.waitForFunction(()=>document.querySelector('#scroll').dataset.tree==='false');
    assert.equal(await view.locator('#rows tr[aria-current=true]').getAttribute('aria-expanded'),null);
  }
  const gone=pane===view?undefined:view.waitForEvent('close',{timeout:5000});
  const escape=view.keyboard.press('Escape').catch(error=>{
    if (!gone || !/Page closed|Target closed|has been closed/.test(error.message)) throw error;
  });
  await Promise.all([gone,escape]);
  await pane.waitForFunction(()=>!window.visible && window.active==='Summary!B2');
  console.log(kind+' passed mixed formatting, reference-free formulas, terminal cells and alignment.');
}
