// Test-only Office host. Selecting a cell requires its sheet to be active and blurs the pane.
// Most fixtures explicitly exercise the right pane. The native first-use
// test removes this preference before Excel dispatches the first command.
if (!localStorage.getItem('formulaTrace.explorerView')) localStorage.setItem('formulaTrace.explorerView','sidebar');
window.commands = {};
window.active = 'Summary!B2';
window.activeSheet = 'Summary';
window.lastSelection = {};
window.visible = true;
window.formatAccesses = 0;
window.mapChecks = 0;
window.hiddenRows = new Set();
window.hiddenColumns = new Set();
window.hiddenSheets = new Set();
const protection={protected:false,load(){}};
function stripe(id,rowIndex,columnIndex,rowCount=1) {
  const rows=Array.from({length:rowCount},(_,i)=>id+'!'+(rowIndex+i));
  const col=id+'!'+columnIndex;
  return {rowIndex,columnIndex,load(){},
    get rowHidden(){return rows.every(r=>hiddenRows.has(r))?true:rows.some(r=>hiddenRows.has(r))?null:false;},
    set rowHidden(hidden){for (const r of rows) hidden?hiddenRows.add(r):hiddenRows.delete(r);},
    get columnHidden(){return hiddenColumns.has(col);},
    set columnHidden(hidden){hidden?hiddenColumns.add(col):hiddenColumns.delete(col);}};
}
let onVisibility, onSelection;
window.hostVisibility = shown => {
  window.visible = shown;
  onVisibility?.({visibilityMode:shown ? 'Taskpane' : 'Hidden'});
};
window.manualSelection = key => {
  window.active=key;
  window.activeSheet=key.split('!')[0];
  onSelection?.();
};
const sample = {
  // Empty cells used to verify that a worksheet click and Down retain grid focus.
  'Summary!A5': ['', '', []],
  'Summary!A6': ['', '', []],
  'Blank!A1': ['', '', []],
  'Blank!B2': ['=D4+F7+SUM(H4:J5)', '0', ['Blank!D4','Blank!F7','Blank!H4:J5']],
  'Blank!D4': ['', '', []],
  'Blank!F7': ['', '', []],
  'Blank!H4': ['', '', []],
  'Summary!B2': ["='Cash Flow'!B4/Debt!B4", '1.50x', ['Cash Flow!B4', 'Debt!B4']],
  'Cash Flow!B4': ['=B2-B3', '150', ['Cash Flow!B2', 'Cash Flow!B3']],
  'Debt!B4': ['=B2+B3', '100', ['Debt!B2', 'Debt!B3']],
  'Debt!B2': [25, '25', []],
  'Debt!B3': [75, '75', []],
  'Cash Flow!B2': [200, '200', []],
  'Cash Flow!B3': [50, '50', []],
  'Cash Flow!B7': ['=Summary!B2-1', '0.50x', ['Summary!B2']],
  'Debt!B7': ['=IF(Summary!B2>=1,"Pass","Fail")', 'Pass', ['Summary!B2']],
  'Map example!G6': ['=E4+B4+Debt!B4', '230', ['Map example!E4','Map example!B4','Debt!B4']],
  'Map example!E4': [80, '80', []],
  'Map example!B4': [50, '50', []]
};
sample['Repeat!A1']=['=B1+$B$1+B1%','2.01',['Repeat!B1']];
sample['Repeat!B1']=[1,'1',[]];
sample['Many links!A1']=[10,'10',[]];
for(let i=1;i<=103;i++)sample['Many links!B'+i]=['=$A$1','10',['Many links!A1']];
// Multi-selection with a blank branch, two overlapping ranges and a shared
// cell on a different worksheet. Both directions have seven unique links.
for (let i=2;i<=7;i++) sample['Report!B'+i]=[10*i,String(10*i),[]];
sample['Other!B2']=[450,'450',[]];
sample['Start!B2']=['=SUM(Report!B2:B5)+Other!B2','590',['Report!B2:B5','Other!B2']];
sample['Start!B3']=['=SUM(Report!B4:B7)+Other!B2','670',['Report!B4:B7','Other!B2']];
sample['Start!C8']=['','',[]];
for (let i=2;i<=7;i++) sample['Totals!D'+i]=i<4 ? ['=Start!B2','590',['Start!B2']] :
  i>5 ? ['=Start!B3','670',['Start!B3']] : ['=Start!B2+Start!B3','1260',['Start!B2','Start!B3']];
sample['Cross!D2']=['=Start!B2+Start!B3','1260',['Start!B2','Start!B3']];
const sparse=[];
for (const name of ['North Team','South']) {
  for (let i=2;i<=12;i+=2) {
    const key=name+'!A'+i;
    sparse.push(key);
    sample[key]=[i,String(i),[]];
  }
}
sample['Group demo!A1']=['=SUM('+sparse.map(k=>k.replace('North Team',"'North Team'")).join(',')+')','84',sparse];
sample['Group demo!A2']=["=SUM('North Team'!D1:D103)",'5356',['North Team!D1:D103']];
for (let i=1;i<=103;i++) sample['North Team!D'+i]=[i,String(i),[]];
let empty = false;
window.childCounts=[];
sample['Spill!F2']=['=B2+C4','7',['Spill!B2','Spill!C4']];
sample['Spill!B2']=['=SEQUENCE(3,2)','1',[]];
sample['Spill!C4']=[6,'6',[]];
window.colorRules=[];
let seq=0;
function formats(key) {
  if (!window.allowColors) {window.formatAccesses++;throw Error('Unexpected formatting rule');}
  return {load(){},get items(){return colorRules.filter(rule=>rule.key===key);},add(type){
    const rule={id:String(++seq),type,key,load(){},custom:{rule:{load(){}},format:{fill:{},font:{}}},
      delete(){colorRules.splice(colorRules.indexOf(rule),1);}};
    colorRules.push(rule);
    return rule;
  }};
}

function definedNames(scope='workbook') {
  return {getItemOrNullObject(name) {
    const key=window.namedReferences?.[scope]?.[name];
    return {load(){}, isNullObject:!key, type:'Range',getRangeOrNullObject:()=>range(key)};
  }};
}
function sheet(id) {
  return {
    id, name: id, names:definedNames(id), load() {}, protection,
    get visibility(){return hiddenSheets.has(id)?'Hidden':'Visible';},
    set visibility(value){if (value==='Hidden') hiddenSheets.add(id);else hiddenSheets.delete(id);},
    autoFilter:{isDataFiltered:false,load(){}},tables:{load(){},items:[]},
    getRangeByIndexes:(row,col,count)=>stripe(id,row,col,count),
    activate() { if (hiddenSheets.has(id)) throw Error('Hidden sheet');window.activeSheet = id; },
    getRange: address => address===undefined ? {conditionalFormats:{items:colorRules,load(){}}} : range(id + '!' + address),
    getRanges: address => group(address.split(',').map(a => range(id + '!' + a)))
  };
}

function group(items) {
  return {
    worksheet: items[0].worksheet,
    areas: {items, load() {}},
    get conditionalFormats(){return items[0].conditionalFormats;},
    select() {
      items[0].select();
      window.active=window.activeSheet+'!'+items.map(item=>item.address.split('!')[1]).join(',');
    }
  };
}

function related(keys,key,mode) {
  if (!keys.length) empty = true;
  return {ranges: {items: keys.map(range), load() {}, getCount(){
    window.childCounts.push([key,mode]);
    return {value:keys.length};
  }}};
}

function range(key) {
  const [name, address] = key.split('!');
  const firstKey=key.split(':')[0];
  const [formula, value, precedents] = sample[firstKey];
  const rows=address.split(':').map(cell=>Number(cell.match(/\d+$/)[0]));
  return {
    ...stripe(name,rows[0]-1,address.charCodeAt(0)-65,rows.at(-1)-rows[0]+1),
    worksheet: sheet(name), address: "'" + name + "'!" + address,
    get format() { window.formatAccesses++; throw Error('Trace touched formatting'); },
    get conditionalFormats() {return formats(key);},
    hasSpill:key==='Spill!B2' || key==='Spill!C4',
    getSpillParentOrNullObject(){return key==='Spill!C4'?range('Spill!B2'):{isNullObject:true};},
    getSpillingToRangeOrNullObject(){return key==='Spill!B2'?range('Spill!B2:C4'):{isNullObject:true,load(){}};},
    text: [[value]], values:[[typeof formula==='number'?formula:value]], formulas: [[formula]], rowCount: rows.at(-1)-rows[0]+1,
    columnCount:address.split(':').at(-1).charCodeAt(0)-address.charCodeAt(0)+1,
    left:(address.charCodeAt(0)-65)*50,top:(rows[0]-1)*18+17,width:45,
    height:18*(rows.at(-1)-rows[0]+1),load(){},getCell:()=>range(firstKey),
    select() {
      if (window.activeSheet !== name) throw Error('Wrong sheet active');
      if (window.rejectCell===key) throw Error('Cell unavailable');
      window.active = key;
      window.lastSelection[name]=address;
      document.activeElement?.blur();
      onSelection?.();
    },
    getDirectPrecedents: () => related(key==='Cash Flow!B4'?['Cash Flow!B2:B3']:precedents,key,'inputs'),
    getDirectDependents: () => related(Object.keys(sample).filter(k => sample[k][2].includes(key)),key,'dependents')
  };
}

window.Office = {
  HostType: {Excel: 'Excel'},
  PlatformType: {Mac:'Mac'},
  context: {platform:'Mac',requirements: {isSetSupported: () => true}},
  actions: {
    associate(id, fn) { window.commands[id] = fn; },
    async getShortcuts() {
      return {TraceInputs:'Ctrl+Q',TraceUsers:'Ctrl+Shift+Q',ReturnCell:'Ctrl+Alt+B',ToggleMap:null,...window.userKeys};
    },
    async replaceShortcuts(update) {
      window.userKeys ||= {};
      window.lastUpdate=update;
      for (const [action,key] of Object.entries(update)) {
        if (key===null) delete window.userKeys[action];
        else window.userKeys[action]=key;
      }
    }
  },
  VisibilityMode: {hidden:'Hidden', taskpane:'Taskpane'},
  addin: {
    async showAsTaskpane() { window.hostVisibility(true); },
    async hide() { window.hostVisibility(false); },
    async onVisibilityModeChanged(fn) { onVisibility=fn; return async()=>{onVisibility=undefined;}; }
  },
  onReady: fn => fn({host: 'Excel'})
};
window.Excel = {
  run: fn => fn({
    workbook: {
      names:definedNames(),load(){}, autoSave:window.testAutoSave??false,readOnly:window.testReadOnly??false,protection,
      getSelectedRanges: () => sheet(window.activeSheet).getRanges(window.active.split('!')[1]),
      getActiveCell:()=>range(window.active.split(':')[0]),
      onSelectionChanged:{add(fn){ onSelection=fn; }},
      onAutoSaveSettingChanged:{add(fn){window.changeAutoSave=fn;}},
      onActivated:{add(){}},
      worksheets: {getItem: sheet,getItemOrNullObject:sheet,onActivated:{add(){}},
        onChanged:{add(fn){window.workbookChanged=fn;}},getActiveWorksheet:()=>({
        id:window.activeSheet,name:'Empty sheet',load(){},
        getRange:()=>({conditionalFormats:{load(){},items:[]}}),
        getUsedRangeOrNullObject(){window.mapChecks++;return {isNullObject:true,load(){}};}
      })},
      application: {activeWindow: {
        load(){}, scrollIntoView() {},split:true,freezePanes:true,zoom:75,showHeadings:true,
        smallScroll(...delta){(window.layoutRefreshes??=[]).push(delta);},
        visibleRange:{left:0,getCell:()=>range(window.activeSheet+'!A1'),get top(){
          const row=Number(window.active.split('!').at(-1).match(/\d+/)?.[0]||1);
          return Math.max(0,row-8)*18;
        },width:800,height:400,load(){}},
        pointsToScreenPixelsX:x=>({value:x+35}), pointsToScreenPixelsY(y){return {value:y+244-this.visibleRange.top};}
      }}
    },
    async sync() {
      // Errors belong to the request sent now. A simultaneous highlight
      // round trip must not consume an empty child-count result.
      const missing=empty;
      empty=false;
      await new Promise(resolve => setTimeout(resolve, 2));
      if (missing) {
        throw Object.assign(Error('No results'), {code: 'ItemNotFound'});
      }
    }
  })
};
