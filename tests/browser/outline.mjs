import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import {testMacPanel} from './panel.mjs';
import {checkDisclosure,saveScreen} from './visuals.mjs';

// All values mirror make-outline-fixture.py. The parent and child use the
// production Mac bridge. Only Excel and the native toolbar are simulated.
export async function testOutline(browser,resources,before=false) {
  function fixture() {
    window.namedReferences={workbook:{FX:'Inputs!F4',Scale:'Ops!D5',Volumes:'Inputs!D5:D7',LocalRate:'Inputs!F4'},
      Summary:{LocalRate:'Ops!E9'},'Debt Model':{FX:'Debt Model!F4'}};
    for (const [key,n] of Object.entries({'Inputs!B5':1280,'Ops!C9':320,'Inputs!F4':2,'Ops!D5':10,
      'Inputs!D5':10,'Inputs!D6':20,'Inputs!D7':30,'Ops!E9':3,'Debt Model!F4':5,'Forecast cash flow (North East)!F12':720})) {
      sample[key]=[n,String(n),[]];
    }
    sample['Summary!B2']=['=(Inputs!B5+Ops!C9)/FX/Scale','80',['Inputs!B5','Ops!C9','Inputs!F4','Ops!D5']];
    sample['Summary!B3']=["=('Forecast cash flow (North East)'!F12+Inputs!B5)/FX/Scale",'100',
      ['Forecast cash flow (North East)!F12','Inputs!B5','Inputs!F4','Ops!D5']];
    sample['Summary!B4']=['=(Inputs!B5+(Ops!C9*FX))/Scale','192',['Inputs!B5','Ops!C9','Inputs!F4','Ops!D5']];
    sample['Summary!B5']=['=SUM(Volumes)/Scale','6',['Inputs!D5:D7','Ops!D5']];
    sample['Summary!B6']=['=LocalRate+FX','5',['Ops!E9','Inputs!F4']];
    sample['Summary!B7']=['=B2+10','90',['Summary!B2']];
    sample['Summary!B8']=['=IF(TRUE,FX+FX+2,0)','6',['Inputs!F4']];
    sample['Debt Model!B8']=['=IF(TRUE,FX+FX+2,0)','12',['Debt Model!F4']];
    Object.defineProperty(document,'hidden',{configurable:true,get:()=>!window.visible});
  }
  const host=await readFile(new URL('office-double.js',import.meta.url),'utf8')+
    '\nwindow.visible=false;localStorage.setItem("formulaTrace.autoColors","off");'+
    (before?'localStorage.setItem("formulaTrace.explorerView","window");':
      'localStorage.removeItem("formulaTrace.explorerView");')+'('+fixture.toString()+')();';
  await testMacPanel(browser,host,resources,async({pane,childView,action,url})=>{
    pane.setDefaultTimeout(5500);
    await pane.goto(url);
    await pane.waitForFunction(()=>!!window.commands?.TraceInputs);
    let view;
    const grid=key=>pane.waitForFunction(k=>window.active===k,key);
    const tabular=()=>view.locator('#rows tr').evaluateAll(rows=>rows.map(tr=>
      [tr.getAttribute('aria-level'),tr.getAttribute('aria-expanded'),
        tr.querySelector('.operator')?.textContent,tr.querySelector('.reference > :last-child')?.textContent,
        ...Array.from(tr.cells,c=>c.textContent)]));
    const row=i=>view.locator('#rows tr').nth(i);
    const layout=()=>view.locator('thead th').evaluateAll(heads=>heads.map(h=>h.getBoundingClientRect().width));
    const grip=i=>view.locator('thead th .divider').nth(i);
    const setting=()=>pane.evaluate(()=>JSON.parse(localStorage.getItem('formulaTrace.columnWidths')));
    const changed=previous=>pane.waitForFunction(p=>JSON.stringify(p)!==JSON.stringify(
      JSON.parse(localStorage.getItem('formulaTrace.columnWidths'))),previous);
    async function aligned() {
      const geometry=await view.evaluate(()=>{
        const heads=Array.from(document.querySelectorAll('th'));
        const rows=Array.from(document.querySelectorAll('#rows tr'));
        const rect=el=>el.getBoundingClientRect();
        return {
          err:Math.max(...rows.flatMap(row=>Array.from(row.cells,(c,i)=>Math.abs(rect(c).right-rect(heads[i]).right)))),
          label:rows.map(tr=>rect(tr.querySelector('.reference > :last-child')).x),
          slots:rows.map(tr=>rect(tr.querySelector('.twisty')).x),
          table:rect(heads[3]).right<=innerWidth && rect(heads[0]).left>=0,
          rule:rows.every(r=>Array.from(r.cells).every((c,i)=>(getComputedStyle(c).backgroundImage!=='none')===(i<3))),
          footer:rect(document.querySelector('.summary')).top>=rect(document.querySelector('#scroll')).bottom-.5
        };
      });
      assert.ok(geometry.err<1 && geometry.table && geometry.footer && geometry.rule,JSON.stringify(geometry));
      return geometry;
    }
    async function resize() {
      const defaults=await layout();
      assert.equal(await view.locator('[role=separator][aria-orientation=vertical]').count(),4);
      for (const i of [0,1,2,3]) {
        const start=await layout(),previous=await setting();
        const {x,y,width,height}=await grip(i).boundingBox();
        // Playwright sends real pointer input, including capture and release.
        const delta=i===3?8:12;
        await view.mouse.move(x+width/2,y+height/2);
        await view.mouse.down();
        await view.mouse.move(x+width/2+delta,y+height/2,{steps:3});
        await view.mouse.up();
        const end=await layout();
        assert.ok(Math.abs(end[i]-start[i]-delta)<1.5,JSON.stringify({i,start,end}));
        await changed(previous);
        await aligned();
        const saved=await setting();
        assert.equal(saved.length,4);
        assert.ok(saved.every(Number.isInteger));
        await grip(i).focus();
        await view.keyboard.press('ArrowLeft');
        await changed(saved);
        assert.ok(Math.abs((await layout())[i]-end[i]+6)<1.5);
        await ready(1);
        await view.keyboard.press('Home');
        await pane.waitForFunction(()=>!localStorage.getItem('formulaTrace.columnWidths'));
        assert.ok((await layout()).every((v,j)=>Math.abs(v-defaults[j])<1.5));
      }
      await grip(3).dblclick();
      await changed(null);
      const fitted=await layout();
      assert.ok(fitted[3]<defaults[3]-5,'Location fits its short labels');
      await view.setViewportSize({width:680,height:358});
      await view.waitForFunction(()=>document.querySelector('table').clientWidth>600);
      await aligned();
      await view.setViewportSize({width:464,height:250});
      await view.waitForFunction(()=>document.querySelector('table').clientWidth<480);
      await aligned();
      return fitted;
    }
    async function ready(i) {
      await view.waitForFunction(n=>document.querySelectorAll('#rows tr')[n]?.getAttribute('aria-current')==='true',i);
    }
    const launch=async(n=2,dep=false,sheet='Summary')=>{
      await pane.evaluate(({n,dep,sheet})=>{
        window.manualSelection(sheet+'!B'+n);
        return dep?commands.TraceUsers():commands.TraceInputs();
      },{n,dep,sheet});
      view=await childView();
      view.setDefaultTimeout(5000);
      await ready(0);
      if (before) {
        action('tree');
        await view.waitForFunction(()=>document.querySelector('#expression-view')?.checked);
      }
    };
    const close=async(n,key='Escape')=>{
      await Promise.all([view.waitForEvent('close'),view.keyboard.press(key)]);
      await grid(typeof n==='number'?'Summary!B'+n:n);
    };
    const shot=async tag=>{
      if (!process.env.TRACE_VISUAL_DIR) return;
      await view.mouse.move(0,0);
      for (const colorScheme of ['light','dark']) {
        await view.emulateMedia({colorScheme});
        await view.evaluate(()=>document.fonts.ready.then(()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))));
        await saveScreen(view,(before?'before-':'after-')+tag+'-'+colorScheme);
      }
    };
    try {
      await launch();
      if (!before) {
        await checkDisclosure(view,['true','true',null,null,null,null]);
        const rows=await tabular();
        assert.deepEqual(rows.map(r=>[r[0],r[2],r[3],r[5],r[7]]),[
          ['1','','B2','Result','Summary!B2'],['2','','(B5 + C9)','Sum',''],
          ['3','','B5','Cell','Inputs!B5'],['3','+','C9','Cell','Ops!C9'],
          ['2','/','FX','Name','Inputs!F4'],['2','/','Scale','Name','Ops!D5']]);
        assert.equal(rows[1][6].replace(/\D/g,''),'1600');
        assert.deepEqual(await view.locator('th').allTextContents(),['Element','Info','Value','Location']);
        const {label,slots}=await aligned();
        for (const xs of [label,slots]) {
          assert.ok(xs[0]<xs[1] && xs[1]<xs[2] && xs[2]===xs[3] && xs[1]===xs[4] && xs[4]===xs[5]);
          assert.ok(Math.abs(xs[1]-xs[0]-xs[2]+xs[1])<1);
        }
      }
      if (!before) {
        await view.keyboard.press('ArrowRight');
        await ready(1);
        assert.deepEqual(await setting(),null,'first Right navigates without resizing');
        await view.keyboard.press('ArrowLeft');
        await checkDisclosure(view,['true','false',null,null]);
        await view.keyboard.press('Space');
        await checkDisclosure(view,['true','true',null,null,null,null]);
        await view.keyboard.press('Shift+Tab');
        assert.ok(await grip(3).evaluate(el=>document.activeElement===el),'keyboard can reach dividers');
        await view.keyboard.press('Tab');
        assert.ok(await row(1).evaluate(el=>document.activeElement===el));
      }
      const group=before?3:1;
      await row(group).click();
      await ready(group);
      await shot('expanded');
      await view.keyboard.press('ArrowLeft');
      await view.waitForFunction(i=>document.querySelectorAll('#rows tr')[i]?.getAttribute('aria-expanded')==='false',group);
      await shot('collapsed');
      if (before) {
        await close(2);
        return;
      }
      await checkDisclosure(view,['true','false',null,null]);
      assert.deepEqual((await tabular()).map(r=>r[3]),['B2','(B5 + C9)','FX','Scale']);
      assert.equal(await view.locator('#formula mark').textContent(),'(Inputs!B5+Ops!C9)');
      await view.keyboard.press('Space');
      await checkDisclosure(view,['true','true',null,null,null,null]);
      await view.keyboard.press('ArrowRight');
      await ready(2);
      await grid('Inputs!B5');
      await view.keyboard.press('ArrowDown');
      await ready(3);
      await grid('Ops!C9');
      await row(1).locator('.twisty').click();
      await checkDisclosure(view,['true','false',null,null]);
      await ready(1);
      assert.equal(await row(1).evaluate(r=>document.activeElement===r),true,'collapse returns focus to parent');
      await view.keyboard.press('ArrowRight');
      await checkDisclosure(view,['true','true',null,null,null,null]);
      await view.keyboard.press('ArrowRight');
      await ready(2);
      await view.keyboard.press('ArrowLeft');
      await ready(1);
      await row(4).click();
      await ready(4);
      await grid('Inputs!F4');
      assert.equal(await view.locator('#formula mark').textContent(),'FX');
      await view.keyboard.press('ArrowUp');
      await ready(3);
      await grid('Ops!C9');
      await view.locator('#list').click();
      await checkDisclosure(view,['true','false',null,null]);
      await ready(1);
      assert.equal(await row(1).evaluate(r=>document.activeElement===r),true);
      await view.keyboard.press('ArrowRight');
      await checkDisclosure(view,['true','true',null,null,null,null]);
      const fitted=await resize();
      await close(2);
      await launch();
      assert.ok((await layout()).every((v,j)=>Math.abs(v-fitted[j])<1.5),'remember relative widths across traces');
      await grip(0).focus();
      await view.keyboard.press('Home');
      await pane.waitForFunction(()=>!localStorage.getItem('formulaTrace.columnWidths'));
      await row(5).click();
      await ready(5);
      await grid('Ops!D5');
      await close('Ops!D5','Enter');
      await launch(3);
      await row(2).click();
      await ready(2);
      await grid('Forecast cash flow (North East)!F12');
      await shot('long');
      assert.equal(await row(2).locator('td').nth(3).getAttribute('title'),'Forecast cash flow (North East)!F12');
      assert.equal(await view.locator('#formula').evaluate(el=>{
        const selection=getSelection();
        selection.selectAllChildren(el);
        const value=selection.toString();
        selection.removeAllRanges();
        return value;
      }),"=('Forecast cash flow (North East)'!F12+Inputs!B5)/FX/Scale");
      await grip(3).dblclick();
      await changed(null);
      assert.ok((await layout())[3]>180);
      await aligned();
      await shot('long-fit');
      await grip(3).focus();
      await view.keyboard.press('Home');
      await pane.waitForFunction(()=>!localStorage.getItem('formulaTrace.columnWidths'));
      await close(3);
      await launch(4);
      await checkDisclosure(view,['true','true',null,'true',null,null,null]);
      assert.deepEqual((await tabular()).map(r=>r[0]),['1','2','3','3','4','4','2']);
      await row(3).click();
      await ready(3);
      await shot('nested');
      await close(4);
      await launch(5);
      await checkDisclosure(view,['true','true','false',null]);
      assert.equal((await tabular())[2][7],'Inputs!D5:D7');
      await row(2).click();
      await ready(2);
      await grid('Inputs!D5:D7');
      await shot('range');
      await close(5);
      await launch(6);
      assert.deepEqual((await tabular()).map(r=>r[7]),['Summary!B6','Ops!E9','Inputs!F4']);
      await close(6);
      for (const [sheet,location,value,expected] of [['Summary','Inputs!F4','2','6'],['Debt Model','Debt Model!F4','5','12']]) {
        await launch(8,false,sheet);
        await checkDisclosure(view,['true','true',null,'true',null,null,null,null]);
        const rows=await tabular();
        assert.equal(rows[0][6],expected);
        assert.equal(rows[3][6],expected);
        assert.deepEqual([rows[2][5],rows[3][5],rows[7][5]],['Test','If true','If false']);
        assert.ok(await view.locator('#rows tr td:nth-child(2)').evaluateAll(cells=>cells.every(c=>c.scrollWidth<=c.clientWidth+1)));
        assert.deepEqual(rows.slice(4,6).map(r=>[r[2],r[3],r[6],r[7]]),[['','FX',value,location],['+','FX',value,location]]);
        for (const i of [4,5]) {
          await row(i).click();
          await ready(i);
          await grid(location);
          const marked=await view.locator('#formula mark').evaluate(mark=>{
            const range=document.createRange();
            range.setStart(mark.parentElement,0);
            range.setEndBefore(mark);
            return [mark.textContent,range.toString().length];
          });
          assert.deepEqual(marked,['FX',i===4?9:12]);
        }
        await shot(sheet==='Summary'?'global-fx':'local-fx');
        await close(sheet+'!B8');
      }
      await launch(2,true);
      await view.waitForFunction(()=>document.querySelector('#scroll').dataset.direction==='dependents');
      assert.ok((await tabular()).some(r=>r[7]==='Summary!B7'));
      await close(2);
      assert.deepEqual(await pane.evaluate(()=>[window.formatAccesses,window.colorRules.length]),[0,0]);
      console.log('Floating outline passed: first use, names, group focus, shortcuts, footer, four dividers and retained widths.');
    } catch (error) {
      console.error('Grid',await pane.evaluate(()=>[window.active,window.visible,document.getElementById('status')?.textContent]));
      if (view && !view.isClosed()) {
        console.error('Panel',await view.evaluate(()=>[document.activeElement?.outerHTML?.slice(0,220),document.body.innerText.slice(0,480)]));
      }
      throw error;
    }
  });
}
