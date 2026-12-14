import assert from 'node:assert/strict';
import test from 'node:test';
import https from 'node:https';
import { once, EventEmitter } from 'node:events';
import { PassThrough } from 'node:stream';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { createMacOverlay, validFrame } from '../scripts/mac-overlay.mjs';
import { createPaneServer } from '../scripts/pane-server.mjs';
import issuer from '../portable/certificate.cjs';
import { screenAreas, intersect } from '../public/build/tint.js';

const source='a'.repeat(32), other='b'.repeat(32);
const frame={token:source,claim:true,areas:[[231,289,100,15,0]]};

test('Mac tint code type-checks without opening a window', {skip:process.platform!=='darwin'},()=>{
  execFileSync('/usr/bin/xcrun',['swiftc','-typecheck',fileURLToPath(new URL('../scripts/trace-overlay.swift',import.meta.url))]);
});

test('only a bounded list of numeric rectangles is sent to the helper',()=>{
  assert.equal(validFrame(frame),true);
  for (const bad of [[],[[0,0,0,5,0]],[[0,0,10,10,2]],[[0,1,2,3,'text']],Array(25).fill([0,1,10,5,0])]) {
    assert.equal(validFrame({...frame,areas:bad}),bad.length===0);
  }
  const child=new EventEmitter();
  child.stdin=new PassThrough();
  child.stdout=new PassThrough();
  const overlay=createMacOverlay(()=>child);
  assert.equal(overlay.update({...frame,token:'invalid'}),400);
  assert.equal(overlay.update({...frame,claim:false}),409);
  assert.equal(overlay.update({...frame,unneeded:'ignored'}),202);
  const msg=JSON.parse(child.stdin.read().toString());
  assert.deepEqual(Object.keys(msg).sort(),['areas','until']);
  assert.deepEqual(msg.areas,frame.areas);
  assert.ok(msg.until>Date.now() && msg.until<=Date.now()+1250);
  child.stdout.write('1\n');
  assert.equal(overlay.update({...frame,claim:false}),200);
  assert.equal(overlay.update({...frame,token:other}),200);
  assert.equal(overlay.update({...frame,claim:false,areas:[]}),409);
  assert.equal(overlay.update({...frame,token:other,claim:false,areas:[]}),200);
  assert.equal(overlay.update({...frame,token:other,claim:false}),409);
  overlay.close();
  assert.equal(child.stdin.writableEnded,true);
  assert.equal(overlay.update(frame),501);
  child.stdout.end();
});

test('HTTPS overlay endpoint only accepts small same-origin JSON posts',async t=>{
  const identity=issuer.createIdentity(), received=[];
  const server=createPaneServer(identity,{update(body){received.push(body);return 200;}});
  server.listen(0,'localhost');
  await once(server,'listening');
  t.after(()=>server.close());
  const port=server.address().port;
  async function request({method='POST',origin='https://localhost:'+port,type='application/json',data=JSON.stringify(frame)}={}) {
    return new Promise((resolve,reject)=>{
      const req=https.request({hostname:'localhost',port,method,ca:identity.cert,path:'/highlight',
        headers:{origin,'content-type':type,'content-length':Buffer.byteLength(data)}},res=>{
        res.resume();
        resolve(res.statusCode);
      });
      req.on('error',reject);
      req.end(data);
    });
  }
  assert.equal(await request({method:'GET',data:''}),405);
  assert.equal(await request({origin:'https://example.com'}),403);
  assert.equal(await request({origin:'null'}),403);
  assert.equal(await request({type:'text/plain'}),415);
  assert.equal(await request({data:'x'.repeat(4097)}),413);
  assert.equal(await request({data:'{'}),400);
  assert.equal(await request(),200);
  assert.deepEqual(received,[frame]);
});

test('convert only the selected cells and visible source into clipped Mac rectangles',async()=>{
  const view={left:100,top:30,width:200,height:160,load(){}};
  const active={left:120,top:75,width:55,height:15,address:"'Debt'!B4"};
  const root={left:265,top:50,width:80,height:15,load(){}};
  const otherSheet={sheetId:'Summary',address:'B2'}, ref={sheetId:'Debt',address:'B4'};
  const selected={worksheet:{id:'Debt',load(){},getRange(){return root;}},areas:{items:[active],load(){}}};
  const win={load(){},visibleRange:view,pointsToScreenPixelsX:x=>({value:(x-view.left)*2+35}),
    pointsToScreenPixelsY:y=>({value:(y-view.top)*2+244})};
  globalThis.Excel={run:fn=>fn({workbook:{application:{activeWindow:win},
    getSelectedRanges:()=>selected},sync:async()=>{}})};
  assert.deepEqual(await screenAreas({ref,source:otherSheet,atSource:false}),[[75,334,110,30,0]]);
  assert.deepEqual(await screenAreas({ref,source:{sheetId:'Debt',address:'C5'},atSource:false}),
    [[365,284,70,30,1],[75,334,110,30,0]]);
  assert.deepEqual(await screenAreas({ref,source:ref,atSource:true}),[[75,334,110,30,1]]);
  assert.deepEqual(await screenAreas({ref:otherSheet,atSource:true}),[]);
  assert.equal(intersect(view,{left:1,top:30,width:10,height:50}),undefined);
  win.split=true;
  assert.deepEqual(await screenAreas({ref,atSource:false}),[]);
});
