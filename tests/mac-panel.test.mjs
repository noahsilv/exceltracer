import assert from 'node:assert/strict';
import test from 'node:test';
import { EventEmitter } from 'node:events';
import { Readable } from 'node:stream';
import { setTimeout as wait } from 'node:timers/promises';
import { createPanelBridge } from '../scripts/mac-panel.mjs';

const token='1'.repeat(32), foreign='2'.repeat(32);
const example={
  rows:[{level:1,cells:['B2','','150','Summary!B2'],expanded:'true',arrow:'▾'}],
  mode:'inputs',revision:1,step:'Summary!B2',target:'',status:'2 precedents',tint:'',list:'',
  formula:[['=300/2',false]]
};
function fixture(t,options) {
  const sent=[];
  const panel=createPanelBridge(data=>sent.push(data),options);
  t.after(panel.close);
  async function request(op,values={},headers={},method='POST') {
    const body=Buffer.from(JSON.stringify({token,op,...values}));
    const req=Readable.from([body]);
    req.method=method;
    req.socket={localPort:3000};
    req.headers={host:'localhost:3000',origin:'https://localhost:3000',
      'content-type':'application/json','x-formula-trace':'panel-1','content-length':body.length,...headers};
    return new Promise((resolve,reject)=>{
      const res=new EventEmitter();
      res.writeHead=status=>{res.status=status;};
      res.end=value=>{res.writableEnded=true;resolve({status:res.status,value});res.emit('close');};
      panel.handle(req,res).catch(reject);
    });
  }
  const input=(action,detail={},owner=token)=>panel.input({token:owner,value:JSON.stringify({action,...detail})});
  async function open() {
    const pending=request('open');
    await new Promise(resolve=>setImmediate(resolve));
    input('ready');
    assert.equal((await pending).status,204);
  }
  return {sent,panel,request,input,open};
}

test('native panel rejects cross-origin, malformed, stale and competing sessions', async t=>{
  const {sent,request,input,open}=fixture(t);
  assert.equal((await request('open',{},{} ,'GET')).status,405);
  for (const headers of [{origin:'null'},{origin:'https://wrong.example'},{host:'127.0.0.1:3000'},{'x-formula-trace':''}]) {
    assert.equal((await request('open',{},headers)).status,403);
  }
  assert.equal((await request('open',{token:'no'})).status,400);
  assert.equal((await request('open',{},{'content-length':2_000_001})).status,413);
  assert.equal((await request('open',{},{'content-type':'text/plain'})).status,415);
  assert.deepEqual(sent,[]);
  await open();
  assert.equal((await request('open',{token:foreign})).status,409);
  for (const op of ['events','state','focus','grid-ready','grid-busy','close']) assert.equal((await request(op,{token:foreign})).status,410);
  assert.equal((await request('state',{model:{...example,rows:Array(101).fill(example.rows[0])}})).status,400);
  assert.equal((await request('state',{model:{...example,rows:[{...example.rows[0],cells:[1,2,3,4]}]}})).status,400);
  assert.equal((await request('state',{model:{...example,source:{}}})).status,400);
  assert.equal((await request('state',{model:{...example,source:'S'.repeat(1025)}})).status,400);
  assert.equal((await request('state',{model:example})).status,204);
  assert.equal((await request('focus')).status,204);
  input('escape',{},foreign);
  input('eval');
  input('preview',{index:-1,revision:1});
  input('preview',{index:0,revision:1,formula:'must never be returned'});
  const events=await request('events');
  assert.deepEqual(JSON.parse(events.value),[{action:'preview',index:0,revision:1,repeat:false}]);
  assert.equal((await request('close')).status,204);
  assert.deepEqual(sent.map(x=>x.action),['open','state','close']);
  assert.equal((await request('events')).status,410);
});

test('column widths are four bounded numbers and carry no workbook text',async t=>{
  const {input,request,open}=fixture(t);
  await open();
  for (const widths of [[2],['2',2,2,2],[1,2,3,0],[NaN,1,1,2],[1.5,3,4,5],[1,2,3,10001]]) {
    input('columns',{widths});
    assert.equal((await request('state',{model:{...example,widths}})).status,400);
  }
  input('ArrowDown');
  assert.deepEqual(JSON.parse((await request('events')).value),[{action:'ArrowDown',repeat:false}]);
  const widths=[3650,1200,1800,3350];
  input('columns',{widths,ignored:'sheet name'});
  assert.deepEqual(JSON.parse((await request('events')).value),[{action:'columns',repeat:false,widths}]);
  input('columns',{widths:[]});
  assert.deepEqual(JSON.parse((await request('events')).value),[{action:'columns',repeat:false,widths:[]}]);
});

test('viewport messages are bounded and coalesced without dropping navigation',async t=>{
  const {request,input,open}=fixture(t);
  await open();
  for (const args of [{last:2},{index:2,last:0},{index:0,last:100},{index:1,last:1.5},{index:-1,last:1}])
    input('viewport',{revision:1,...args});
  input('ArrowDown');
  for (let i=0;i<98;i++) input('viewport',{revision:2,index:i,last:i+2,irrelevant:'omit'});
  const result=JSON.parse((await request('events')).value);
  assert.deepEqual(result,[{action:'ArrowDown',repeat:false},{action:'viewport',revision:2,index:97,last:99,repeat:false}]);
  await request('close');
});

test('one event wait per trace, bounded queue, immediate Escape and shutdown cleanup',async t=>{
  const {request,input,open,panel}=fixture(t);
  await open();
  const pending=request('events');
  assert.equal((await request('events')).status,409);
  input('ArrowDown');
  assert.equal(JSON.parse((await pending).value)[0].action,'ArrowDown');
  const burst=process.env.FT_STRESS==='1'?100000:200;
  for (let i=0;i<burst;i++) input('ArrowUp',{repeat:true});
  assert.equal(JSON.parse((await request('events')).value).length,16);
  input('escape');
  assert.deepEqual(JSON.parse((await request('events')).value),[{action:'escape',repeat:false}]);
  const next=request('events');
  await new Promise(resolve=>setImmediate(resolve));
  panel.close();
  assert.equal((await next).status,410);
});

test('loss of focus cancels queued arrows without dropping a pending close or restoration',async t=>{
  const {open,request,input}=fixture(t);
  await open();
  for(let i=0;i<64;i++) input('ArrowDown',{repeat:true});
  input('pause-tint');
  input('resume-tint');
  assert.deepEqual(JSON.parse((await request('events')).value).map(item=>item.action),['pause-tint','resume-tint']);
  input('escape');
  input('pause-tint');
  assert.deepEqual(JSON.parse((await request('events')).value).map(item=>item.action),['escape']);
});

test('selection checks stay with this trace and cannot outrun Escape',async t=>{
  const {open,request,input}=fixture(t);
  await open();
  input('check-selection',{text:'discarded'},foreign);
  input('check-selection',{text:'discarded'});
  assert.deepEqual(JSON.parse((await request('events')).value),[{action:'check-selection',repeat:false}]);
  input('check-selection');
  input('ArrowUp');
  input('escape');
  assert.deepEqual(JSON.parse((await request('events')).value),[{action:'escape',repeat:false}]);
});

test('a crashed pane releases its window and a fresh session can open',async t=>{
  const {request,open,sent,input}=fixture(t,{openWait:70,pollWait:12,idle:65});
  const failed=request('open');
  await new Promise(resolve=>setImmediate(resolve));
  input('unavailable');
  assert.equal((await failed).status,503);
  await open();
  assert.equal((await request('events')).status,204);
  await wait(90);
  assert.deepEqual(sent.map(x=>x.action),['open','close','open','check','close']);
  await open();
  assert.equal((await request('close')).status,204);
});

test('Mac grid readiness sends bounded probes back to the owner without any refocus command',async t=>{
  const {request,open,input,sent}=fixture(t);
  await open();
  for (const probe of [-1,1.2,0x100000000,'3',null]) {
    input('check-selection',{probe});
    assert.equal((await request('grid-ready',{probe})).status,400);
    assert.equal((await request('grid-busy',{probe})).status,400);
  }
  input('check-selection',{probe:14});
  assert.deepEqual(JSON.parse((await request('events')).value),[{action:'check-selection',repeat:false,probe:14}]);
  assert.equal((await request('grid-ready',{probe:14})).status,204);
  assert.equal((await request('focus')).status,204);
  assert.equal((await request('grid-busy',{probe:15})).status,204);
  assert.deepEqual(sent.slice(1).map(({action,value})=>[action,value]),[['grid-ready','14'],['grid-busy','15']]);
  assert.equal((await request('close')).status,204);
  assert.equal((await request('grid-ready',{probe:14})).status,410);
});
