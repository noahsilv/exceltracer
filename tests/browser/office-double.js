// Test-only Office host. Selecting a cell requires its sheet to be active and blurs the pane.
window.commands = {};
window.active = 'Summary!B2';
window.activeSheet = 'Summary';
window.lastSelection = {};
window.visible = true;
window.formatAccesses = 0;
window.mapChecks = 0;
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
sample['Many links!A1']=[10,'10',[]];
for(let i=1;i<=103;i++)sample['Many links!B'+i]=['=$A$1','10',['Many links!A1']];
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

function sheet(id) {
  return {
    id, name: id, load() {},
    activate() { window.activeSheet = id; },
    getRange: address => range(id + '!' + address),
    getRanges: address => group(address.split(',').map(a => range(id + '!' + a)))
  };
}

function group(items) {
  return {
    worksheet: items[0].worksheet,
    areas: {items, load() {}},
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
    worksheet: sheet(name), address: "'" + name + "'!" + address,
    get format() { window.formatAccesses++; throw Error('Trace touched formatting'); },
    get conditionalFormats() { window.formatAccesses++; throw Error('Trace touched rules'); },
    text: [[value]], formulas: [[formula]], rowCount: rows.at(-1)-rows[0]+1, columnCount: 1,
    left: 50, top: 35, width: 45, height: 18, load() {}, getCell: () => range(firstKey),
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
      getSelectedRanges: () => sheet(window.activeSheet).getRanges(window.active.split('!')[1]),
      onSelectionChanged:{add(fn){ onSelection=fn; }},
      onActivated:{add(){}},
      worksheets: {getItem: sheet,onActivated:{add(){}},getActiveWorksheet:()=>({
        name:'Empty sheet',load(){},
        getRange:()=>({conditionalFormats:{load(){},items:[]}}),
        getUsedRangeOrNullObject(){window.mapChecks++;return {isNullObject:true,load(){}};}
      })},
      application: {activeWindow: {
        load(){}, scrollIntoView() {},
        visibleRange:{left:0,top:0,width:800,height:400,load(){}},
        pointsToScreenPixelsX:x=>({value:x+35}), pointsToScreenPixelsY:y=>({value:y+244})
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
