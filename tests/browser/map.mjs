import assert from 'node:assert/strict';

// The same 24 cells as map-fixture.py, expressed as Excel's R1C1 readout.
// Keep the simulated worksheet and its rule snapshots outside the production
// pane. The keyboard, ribbon command, options and range writer are real.
function mapHost(saved) {
  const rules=saved??[{type:'Custom',address:'D4:F6',formula:'=$B4=13',fill:'#AC88DF'}];
  const matrix=[
    ['Map test'],
    ['Unit price','', '',3,4,5],
    [],
    ...[10,12,13].map((n,y)=>['Copied row',n,'',...[0,1,2].map(x=>
      y===1 && x===1?'=RC2+R2C':'=RC2*R2C')]),
    [],
    ['Sheet / constant / input','','',"='Cash Flow'!R4C2",'=SUM(1,2)',42]
  ].map(row=>Array.from({length:6},(_,i)=>row[i]??''));
  const coord=(r,c)=>({rowIndex:r,columnIndex:c,rowCount:1,columnCount:1});
  const cells={Constants:[],Formulas:[],DataValidations:[coord(4,1)]};
  const types=matrix.map((row,r)=>row.map((v,c)=>{
    if (v==='') return 'Empty';
    const formula=String(v).startsWith('=');
    (formula?cells.Formulas:cells.Constants).push(coord(r,c));
    return formula || typeof v==='number' ? 'Double':'String';
  }));
  const wrapper=({address,type,formula,fill,ink,stop})=>({
    address,type,stopIfTrue:stop,custom:{rule:{formula,load(){}},format:{fill:{color:fill},font:{color:ink}}}
  });
  const list=rules.map(wrapper);
  const sheet={
    name:'Summary',load(){},
    getRange:()=>({conditionalFormats:{load(){},get items(){
      return list.map((rule,priority)=>({...rule,priority,delete(){list.splice(priority,1);}}));
    }}}),
    getUsedRangeOrNullObject:()=>({rowIndex:0,columnIndex:0,rowCount:8,columnCount:6,load(){}}),
    getRangeByIndexes:()=>({load(){},formulasR1C1:matrix,valueTypes:types,
      getSpecialCellsOrNullObject:type=>({areas:{items:cells[type],load(){}}})}),
    getRanges:address=>({conditionalFormats:{add(type){
      const rule=wrapper({type,address});
      // Model a Mac host that appends a rule at the end of the list.
      list.push(rule);
      Object.defineProperty(rule,'priority',{set(v){list.splice(list.indexOf(rule),1);list.splice(v,0,rule);}});
      return rule;
    }}})
  };
  window.mapSnapshot=()=>list.map(({type,address,custom,stopIfTrue})=>({type,address,
    formula:custom.rule.formula,fill:custom.format.fill.color,ink:custom.format.font.color,stop:stopIfTrue}));
  const run=Excel.run;
  Excel.run=fn=>run(ctx=>{
    ctx.workbook.worksheets.getActiveWorksheet=()=>sheet;
    const sync=ctx.sync;
    ctx.sync=async()=>{
      await sync();
      if (window.blockMap && list.length>1) {
        window.blockMap=false;
        await new Promise(resolve=>{window.continueMap=resolve;});
      }
    };
    return fn(ctx);
  });
}

function inspect(rules) {
  const last=rules.at(-1);
  assert.deepEqual([last.address,last.formula,last.fill],['D4:F6','=$B4=13','#AC88DF']);
  const result={};
  for (const rule of rules.slice(0,-1)) {
    assert.equal(rule.formula,'="FormulaTrace.Map.030c881e"="FormulaTrace.Map.030c881e"');
    assert.equal(rule.ink,'#000000');
    assert.equal(rule.stop,false);
    for (const addr of rule.address.split(',')) {
      const [from,to=from]=addr.split(':');
      for(let r=+from[1];r<=+to[1];r++) for(let c=from.charCodeAt(0);c<=to.charCodeAt(0);c++) {
        const key=String.fromCharCode(c)+r;
        assert.ok(!result[key],'overlap at '+key);
        // HTML color inputs normalize hex letters to lowercase.
        result[key]=rule.fill.toUpperCase();
      }
    }
  }
  return result;
}

async function checkControls(page) {
  const start=page.viewportSize();
  const name=()=>page.locator('#colors>div:visible label').allTextContents();
  const legend=page.locator('#legend');
  for(const [width,height] of [[270,500],[304,242],[350,700],[400,800]]) {
    await page.setViewportSize({width,height});
    for(const colorScheme of ['light','dark']) {
      await page.emulateMedia({colorScheme});
      for(const unique of [false,true]) {
        await page.locator('#map-unique').setChecked(unique);
        assert.equal((await name()).length,unique?4:11);
        const layout=await legend.evaluate(el=>({
          overflow:el.scrollWidth-el.clientWidth,
          clipped:[...el.querySelectorAll('#colors>div:not([hidden])')].filter(row=>row.scrollWidth>row.clientWidth+1).length
        }));
        assert.ok(layout.overflow<=1 && !layout.clipped,JSON.stringify({width,height,unique,layout}));
        await page.locator('#reset-map').click();
        assert.ok(!await page.locator('#map-unique').isChecked());
      }
    }
  }
  await page.setViewportSize(start);
  await page.emulateMedia({colorScheme:'light'});
  console.log('Formula Map 16 layouts passed with all categories, scrolling and reset.');
}

export async function testMap(browser,url,host) {
  const page=await browser.newPage({ignoreHTTPSErrors:true,viewport:{width:326,height:538}});
  const errors=[];
  page.on('pageerror',e=>errors.push(e.message));
  page.setDefaultTimeout(6000);
  try {
    await page.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({
      contentType:'text/javascript',body:host+'\nwindow.testAutoSave=true;'
    }));
    const open=async rules=>{
      await page.goto(url);
      await page.waitForFunction(()=>!!window.commands.MapFromRibbon && document.querySelectorAll('#rows tr').length===3);
      await page.evaluate(mapHost,rules);
    };
    const snapshot=()=>page.evaluate(()=>mapSnapshot());
    const expectStatus=text=>page.waitForFunction(value=>document.querySelector('#status').textContent===value,text);
    const keyboard=()=>page.keyboard.press('Control+Shift+m');
    await open();
    await keyboard();
    await expectStatus('Mapped 24 cells on Summary.');
    const saved=await snapshot();
    const text='#E3EFF2',number='#FFF98A',gold='#FFC75C',across='#B7CDE7',down='#D9E5B3';
    assert.deepEqual(inspect(saved),{A1:text,A2:text,D2:number,E2:number,F2:number,
      A4:text,B4:number,D4:gold,E4:across,F4:across,
      A5:text,B5:'#A7E8DA',D5:down,E5:gold,F5:down,
      A6:text,B6:number,D6:down,E6:across,F6:'#CDC5AA',
      A8:text,D8:'#FFAB70',E8:'#E3CAF4',F8:number});
    // Rebuild the proxy collection from a serialized snapshot. No live
    // conditional format object is shared with the previous pane.
    await open(saved);
    await page.evaluate(()=>commands.MapFromRibbon({completed(){window.ribbonDone=(window.ribbonDone||0)+1;}}));
    await page.waitForFunction(()=>window.ribbonDone===1);
    await expectStatus('Map removed from Summary.');
    assert.deepEqual(inspect(await snapshot()),{});
    await page.locator('#legend summary').click();
    if (process.env.FT_BROWSER_STRESS==='1') await checkControls(page);
    await page.locator('#map-unique').check();
    await page.locator('#map-analyze').uncheck();
    await page.locator('#map').click();
    await expectStatus('Mapped 4 cells on Summary.');
    assert.deepEqual(inspect(await snapshot()),{D4:gold,E5:gold,D8:gold,E8:gold});
    await page.evaluate(()=>commands.ToggleMap());
    await expectStatus('Map removed from Summary.');
    await page.locator('#reset-map').click();
    await page.locator('#map-empty-on').check();
    await page.locator('#map').click();
    await expectStatus('Mapped 48 cells on Summary.');
    const all=inspect(await snapshot());
    assert.equal(Object.keys(all).length,48);
    assert.equal(Object.values(all).filter(v=>v==='#E8EDF2').length,24);
    await page.locator('#map').click();
    await expectStatus('Map removed from Summary.');
    await page.evaluate(()=>{window.blockMap=true;});
    await page.locator('#map').click();
    await page.waitForFunction(()=>!!window.continueMap);
    await page.keyboard.press('Escape');
    await page.evaluate(()=>window.continueMap());
    await page.waitForFunction(()=>!window.visible && !document.querySelector('#rows tr'));
    assert.deepEqual(inspect(await snapshot()),{});
    assert.deepEqual(await page.evaluate(()=>[window.active,window.ribbonDone,window.colorRules.length]),['Summary!B2',1,0]);
    assert.deepEqual(errors,[]);
    console.log('Formula Map keyboard, ribbon removal after reload, 24 default, 4 unique, 48 with blanks, Escape rollback passed.');
  } finally { await page.close(); }
}
