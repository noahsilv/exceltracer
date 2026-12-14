// Test-only Office host. Selecting a cell requires its sheet to be active and blurs the pane.
window.commands = {};
window.active = 'Summary!B2';
window.activeSheet = 'Summary';
window.visible = true;
window.formatAccesses = 0;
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
let empty = false;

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

function related(keys) {
  if (!keys.length) empty = true;
  return {ranges: {items: keys.map(range), load() {}}};
}

function range(key) {
  const [name, address] = key.split('!');
  const adjacent=key==='Cash Flow!B2:B3';
  const [formula, value, precedents] = sample[adjacent?'Cash Flow!B2':key];
  return {
    worksheet: sheet(name), address: "'" + name + "'!" + address,
    get format() { window.formatAccesses++; throw Error('Trace touched formatting'); },
    get conditionalFormats() { window.formatAccesses++; throw Error('Trace touched rules'); },
    text: [[value]], formulas: [[formula]], rowCount: adjacent?2:1, columnCount: 1,
    left: 50, top: 35, width: 45, height: 18, load() {}, getCell: () => range(adjacent?'Cash Flow!B2':key),
    select() {
      if (window.activeSheet !== name) throw Error('Wrong sheet active');
      window.active = key;
      document.activeElement?.blur();
      onSelection?.();
    },
    getDirectPrecedents: () => related(key==='Cash Flow!B4'?['Cash Flow!B2:B3']:precedents),
    getDirectDependents: () => related(Object.keys(sample).filter(k => sample[k][2].includes(key)))
  };
}

window.Office = {
  HostType: {Excel: 'Excel'},
  PlatformType: {Mac:'Mac'},
  context: {platform:'Mac',requirements: {isSetSupported: () => true}},
  actions: {
    associate(id, fn) { window.commands[id] = fn; },
    async getShortcuts() { return {TraceInputs:'Ctrl+Q',TraceUsers:'Ctrl+Shift+Q'}; }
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
      worksheets: {getItem: sheet,onActivated:{add(){}}},
      application: {activeWindow: {
        load(){}, scrollIntoView() {},
        visibleRange:{left:0,top:0,width:800,height:400,load(){}},
        pointsToScreenPixelsX:x=>({value:x+35}), pointsToScreenPixelsY:y=>({value:y+244})
      }}
    },
    async sync() {
      await new Promise(resolve => setTimeout(resolve, 2));
      if (empty) {
        empty = false;
        throw Object.assign(Error('No results'), {code: 'ItemNotFound'});
      }
    }
  })
};
