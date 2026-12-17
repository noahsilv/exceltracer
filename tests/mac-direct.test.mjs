import assert from 'node:assert/strict';
import { EventEmitter, once } from 'node:events';
import { mkdir, mkdtemp, readFile, readdir, rm, symlink, unlink, writeFile } from 'node:fs/promises';
import https from 'node:https';
import { createServer } from 'node:net';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { PassThrough } from 'node:stream';
import test from 'node:test';
import issuer from '../portable/certificate.cjs';
import { bridge, launcherOverlay, serveDirect, validCells } from '../scripts/mac-direct.mjs';
import { directFolder, inspectLeaf, macTrust, profile } from '../scripts/mac-identity.mjs';
import { catalog } from '../scripts/mac-catalog.mjs';

const id = '030c881e-c1db-4256-b653-21a708cec84d';
const xml = await readFile(new URL('../manifest.xml',import.meta.url),'utf8');
async function fixture(t) {
  const home = await mkdtemp(join(tmpdir(),'Trace test '));
  const state = directFolder(home);
  const file = join(state,'localhost.cer');
  const folder = join(home,'Library/Containers/com.microsoft.Excel/Data/Documents/wef');
  const auto = join(folder,id+'.manifest.xml');
  const manual = join(folder,'manifest.xml');
  const keys = new Map(), calls = [];
  let trusted = '';
  const vault = async (op,hash,value)=>{
    calls.push(op);
    assert.match(hash,/^[0-9A-F]{64}$/);
    if (op === 'put') {
      assert.ok(!keys.has(hash));
      keys.set(hash,value);
    } else if (op === 'get') return keys.get(hash);
    else if (op === 'drop') keys.delete(hash);
    else assert.fail(op);
  };
  const trust = {
    async approve(path) {
      assert.equal(path,file);
      calls.push('approve');
      trusted = (await readFile(file,'utf8'));
    },
    async verify(path) { assert.equal(path,file); calls.push('verify'); return trusted === (await readFile(file,'utf8')); },
    async revoke(path,hash) {
      assert.equal(path,file);
      if (trusted) assert.equal(inspectLeaf(trusted).hash,hash);
      calls.push('revoke');
      trusted = '';
    }
  };
  const options = {home,port:0,trust,vault};
  const start = async (operation,extra={})=>{
    const app = await serveDirect({...options,operation,...extra});
    t.after(app.close);
    return app;
  };
  t.after(()=>rm(home,{recursive:true,force:true}));
  return {options,start,keys,calls,home,state,file,auto,manual,folder,trust};
}

test('first run, quiet restarts and removal use one key, one approval and no automatic catalog access',async t=>{
  const {start,keys,calls,home,state,file,auto,folder} = await fixture(t);
  await assert.rejects(start('start'),{code:'setup'});
  assert.deepEqual(calls,[]);
  const app = await start('setup');
  assert.equal(app.status,'installed');
  assert.deepEqual(calls,['put','approve','verify']);
  assert.equal(await readFile(auto,'utf8'),xml);
  const pem = await readFile(file,'utf8');
  const {leaf,hash} = inspectLeaf(pem);
  assert.equal(leaf.ca,false);
  assert.equal(leaf.checkHost('localhost'),'localhost');
  assert.equal(leaf.checkHost('other.localhost'),undefined);
  assert.equal(leaf.checkIP('127.0.0.1'),undefined);
  assert.ok(leaf.validToDate-Date.now() > 360*86400000);
  assert.deepEqual([...keys.keys()],[hash]);
  for (const name of await readdir(state)) assert.doesNotMatch(await readFile(join(state,name),'utf8'),/PRIVATE KEY/);
  const legacy = join(state,'..','localhost.cer');
  await writeFile(legacy,'unrelated legacy receipt');
  const unrelated = join(folder,'other.xml');
  await writeFile(unrelated,'other add-in');
  await app.check();
  const {port} = app;
  app.close();
  for (let i=0;i<3;i++) {
    const next = await start('start',{port,catalogAction:async(h,action)=>{
      assert.equal(action,'status');
      return catalog(h,action);
    }});
    assert.equal(next.expires,app.expires);
    next.close();
  }
  assert.deepEqual(calls.slice(3),['verify','get','verify','get','verify','get']);
  const recheck = await start('setup');
  assert.equal(recheck.status,'ready');
  recheck.close();
  assert.equal(calls.filter(x=>x==='approve').length,1);
  assert.equal(calls.filter(x=>x==='revoke').length,0);
  const result = await start('remove');
  assert.equal(result.status,'removed');
  assert.equal(keys.size,0);
  assert.deepEqual(await readdir(state),[]);
  assert.deepEqual(await readdir(folder),['other.xml']);
  assert.equal(await readFile(legacy,'utf8'),'unrelated legacy receipt');
  await start('remove');
  assert.equal(calls.filter(x=>x==='revoke').length,1);
  await assert.rejects(start('start'),{code:'setup'});
});

test('managed host rejects other origins, wrong hosts, write requests, secrets and non-public paths', async t=>{
  const {file,start} = await fixture(t);
  const frames=[];
  const {port} = await start('setup',{overlay:{close(){},update(frame){frames.push(frame);return 202;}}});
  const ca = await readFile(file);
  async function request(path,{method='GET',host='localhost:'+port,origin='https://localhost:'+port}={}) {
    const data = method === 'POST' ? '{}' : '';
    return new Promise((accept,reject)=>{
      const req = https.request({host:'::1',port,path,servername:'localhost',ca,method,agent:false,
        headers:{host,origin,'content-length':data.length,'content-type':'application/json'}},r=>{
        r.resume();
        accept(r.statusCode);
      });
      req.on('error',reject);
      req.end(data);
    });
  }
  assert.equal(await request('/'),200);
  assert.equal(await request('/index.html',{host:'other.localhost:'+port}),403);
  assert.equal(await request('/index.html',{method:'POST'}),405);
  assert.equal(await request('/highlight',{method:'POST',origin:'https://other.example'}),403);
  assert.equal(await request('/highlight',{method:'POST'}),202);
  assert.equal(frames.length,1);
  for (const path of ['/localhost.cer','/manifest.xml','/../scripts/mac-direct.mjs','/portable/certificate.cjs','/key']) {
    assert.equal(await request(path),404);
  }
});

test('busy port in either family aborts before changes, releasing the other family',async t=>{
  const {start,calls} = await fixture(t);
  for (const host of ['127.0.0.1','::1']) {
    const busy = createServer();
    busy.listen(0,host);
    await once(busy,'listening');
    const {port} = busy.address();
    try {
      await assert.rejects(start('setup',{port}),{code:'EADDRINUSE'});
      assert.deepEqual(calls,[]);
      assert.ok(busy.listening);
      const other = createServer();
      other.listen(port,host === '::1' ? '127.0.0.1' : '::1');
      await once(other,'listening');
      other.close();
    } finally { busy.close(); }
  }
});

test('declining trust or partial trust rolls back only the new key and public receipt',async t=>{
  const {start,calls,keys,trust,state} = await fixture(t);
  const approve = trust.approve;
  trust.approve = async path=>{await approve(path);throw Error('declined');};
  await assert.rejects(start('setup'),{code:'trust'});
  assert.deepEqual(calls,['put','approve','revoke','drop']);
  assert.equal(keys.size,0);
  assert.deepEqual(await readdir(state),[]);
  await assert.rejects(start('start'),{code:'setup'});
});

test('expired, revoked, corrupt or inaccessible keys never cause a silent re-enrollment',async t=>{
  const {start,options,trust,calls,keys,file} = await fixture(t);
  const profileState = profile(options);
  const old = await profileState.open({setup:true});
  const {leaf,hash} = inspectLeaf(old.cert);
  await assert.rejects(profile({...options,now:()=>leaf.validToDate.getTime()+1}).open(),{code:'expired'});
  await assert.rejects(profile({...options,now:()=>0}).open(),{code:'clock'});
  keys.set(hash,'fake');
  await assert.rejects(start('start'),{code:'vault'});
  keys.set(hash,old.key);
  const realVerify = trust.verify;
  trust.verify = ()=>false;
  await assert.rejects(start('start'),{code:'untrusted'});
  await assert.rejects(start('setup'),{code:'untrusted'});
  trust.verify = realVerify;
  assert.equal(calls.filter(x=>x==='approve').length,1);
  await writeFile(file,issuer.createIdentity().cert);
  await assert.rejects(start('remove'),{code:'receipt'});
  assert.equal(keys.size,1);
  await writeFile(file,old.cert);
  await unlink(file);
  await symlink('/dev/null',file);
  await assert.rejects(start('remove'),{code:'receipt'});
  await unlink(file);
  await writeFile(file,old.cert);
  const next = await start('renew');
  next.close();
  assert.ok(!keys.has(hash));
  assert.equal(keys.size,1);
  assert.equal(calls.filter(x=>x==='approve').length,2);
  assert.equal(calls.filter(x=>x==='revoke').length,1);
});

test('failures during removal retain the receipt for a safe retry',async t=>{
  const {start,trust,file,keys} = await fixture(t);
  (await start('setup')).close();
  const original = trust.revoke;
  trust.revoke = ()=>{throw Error('No access');};
  await assert.rejects(start('remove'),{code:'cleanup'});
  assert.ok(await readFile(file));
  assert.equal(keys.size,1);
  trust.revoke = original;
  await start('remove');
  assert.equal(keys.size,0);
});

test('protected catalog, Finder registration, modified and unrelated manifests are preserved',async t=>{
  for (const kind of ['manual','unrelated','edited','preexisting','blocked','linked']) {
    const {folder,manual,auto,state,home} = await fixture(t);
    await mkdir(state,{recursive:true});
    await mkdir(folder,{recursive:true});
    if (kind==='blocked') {
      await rm(folder,{recursive:true});
      await writeFile(folder,'protected');
    } else if (kind==='linked') await symlink('/dev/null',auto);
    else if (kind==='preexisting') await writeFile(auto,xml);
    else if (kind!=='edited') await writeFile(manual,kind==='manual'? xml:'other add-in');
    const status = await catalog(home,'install');
    if (kind==='manual' || kind==='preexisting') assert.equal(status,'existing');
    if (kind==='unrelated' || kind==='edited') assert.equal(status,'installed');
    if (kind==='blocked' || kind==='linked') assert.equal(status,'review');
    if (kind==='edited') await writeFile(auto,xml+'\n');
    const removed = await catalog(home,'remove');
    if (kind==='unrelated') {assert.equal(await readFile(manual,'utf8'),'other add-in');assert.equal(removed,'removed');}
    if (kind==='edited') {assert.equal(await readFile(auto,'utf8'),xml+'\n');assert.equal(removed,'kept');}
    if (kind==='manual') assert.equal(await readFile(manual,'utf8'),xml);
    if (kind==='preexisting') assert.equal(await readFile(auto,'utf8'),xml);
    if (kind==='blocked') assert.equal(await readFile(folder,'utf8'),'protected');
  }
});

test('trust arguments are user-only SSL, exact localhost, deletion by full fingerprint only',()=>{
  const hash = 'A'.repeat(64), file='/tmp/test-public.cer', calls=[];
  let active=false;
  const trust = macTrust('/fake',(tool,args)=>{
    assert.equal(tool,'/usr/bin/security');
    calls.push(args);
    if (args[0]==='add-trusted-cert') active=true;
    if (args[0]==='verify-cert' && !active) throw Error('untrusted');
    if (args[0]==='find-certificate') return 'SHA-256 hash: '+(active ? hash : hash+'0')+'\n';
    if (args[0]==='delete-certificate') active=false;
    return '';
  });
  trust.approve(file);
  assert.ok(trust.verify(file));
  trust.revoke(file,hash);
  const chain='/fake/Library/Keychains/login.keychain-db';
  assert.deepEqual(calls[0],['add-trusted-cert','-r','trustRoot','-p','ssl','-s','localhost','-k',chain,file]);
  assert.deepEqual(calls[1],['verify-cert','-c',file,'-p','ssl','-n','localhost','-L','-q']);
  assert.deepEqual(calls[3],['delete-certificate','-t','-Z',hash,chain]);
  assert.ok(!active);
});

test('local AutoSave colors accept only bounded grid cells and reject stale or cross-workbook replies',async()=>{
  const sent=[],overlay=launcherOverlay(msg=>sent.push(msg),500,true);
  const token='e'.repeat(32);
  const frame={grid:true,token,claim:true,areas:[[2,2,2,2,1],[4,8,5,10,0]]};
  assert.ok(validCells(frame));
  assert.ok(validCells({...frame,areas:[[1,1,1048576,16384,2]]}));
  for (const patch of [{grid:false},{areas:[]},{areas:[[4,3,1,2,2]]},{areas:[[2,2,2,2,3]]},
    {areas:[[0,1,3,3,0]]},{areas:[[1,1,1,16385,0]]},{areas:[[1,1,1048577,1,0]]},
    {areas:[[1,1.5,3,3,0]]},{areas:[['A1',2,3,4,0]]},{areas:Array(25).fill([1,1,1,1,1])}]) {
    assert.equal(overlay.update({...frame,...patch}),400);
  }
  const first=overlay.update({...frame,value:'never forward',sheetName:'Private'});
  const payload=JSON.parse(sent[0].value);
  assert.deepEqual(Object.keys(payload).sort(),['areas','grid','owner','until']);
  assert.deepEqual(payload.areas,frame.areas);
  assert.equal(payload.owner,token);
  assert.ok(payload.until>Date.now() && payload.until<=Date.now()+2350);
  overlay.input({token:'stale',value:'visible'});
  overlay.input({token:sent[0].token,value:'access'});
  assert.equal(await first,428);
  const cold=overlay.update(frame);
  overlay.input({token:sent.at(-1).token,value:'grid-pending'});
  assert.equal(await cold,425);
  const recovered=overlay.update({...frame,claim:false});
  assert.equal(JSON.parse(sent.at(-1).value).owner,token);
  overlay.input({token:sent.at(-1).token,value:'visible'});
  assert.equal(await recovered,200);
  const layout=[[500,251,23,22,1,1,100],Array(9).fill(53),Array(16).fill(15)];
  assert.ok(!validCells({...frame,layout}));
  for (const bad of [[],[[],[],[]],[layout[0],[Infinity],[15]],
    [layout[0],[null],[15]], [layout[0],[-1],[15]], [layout[0],['formula'],[15]],
    [layout[0],Array(193).fill(2),[15]], [layout[0],[3],Array(257).fill(1)],
    [[500,251,23,22,16384,1,100],[53,53],[15]],
    [[500,251,23,22,1,1048576,100],[53],[15,15]],
    [[500,251,23,22,50,1,401],[53],[15]]]) {
    assert.equal(overlay.update({...frame,claim:false,layout:bad}),400);
  }
  const scoped=overlay.update({...frame,claim:false});
  overlay.input({token:sent.at(-1).token,value:'grid-pending,12,222,500,251'});
  assert.deepEqual(await scoped,{status:425,viewport:'12,222,500,251'});
  const sized=overlay.update({...frame,claim:false,layout,arbitrary:'never passed'});
  const nextBody=JSON.parse(sent.at(-1).value);
  assert.deepEqual(nextBody.layout,layout);
  assert.deepEqual(Object.keys(nextBody).sort(),['areas','grid','layout','owner','until']);
  overlay.input({token:sent.at(-1).token,value:'measured'});
  assert.equal(await sized,201);
  const inactive=overlay.update({...frame,claim:false});
  overlay.input({token:sent.at(-1).token,value:'inactive'});
  assert.equal(await inactive,203);
  const next=overlay.update({...frame,token:'f'.repeat(32)});
  assert.equal(overlay.update({...frame,claim:false}),409);
  assert.equal(overlay.update({...frame,claim:false,areas:[]}),409);
  overlay.input({token:sent.at(-1).token,value:'unavailable'});
  assert.equal(await next,422);
  overlay.close();
});

test('cold tint uses the existing app and only acknowledges the matching frame',async()=>{
  const sent=[], overlay=launcherOverlay(msg=>sent.push(msg));
  const source='1'.repeat(32), other='2'.repeat(32);
  const frame={token:source,claim:true,areas:[[120,240,72,21,1]]};
  assert.equal(overlay.update({...frame,areas:[[0,0,1,1,7]]}),400);
  const first=overlay.update(frame);
  assert.equal(sent[0].event,'tint');
  const payload=JSON.parse(sent[0].value);
  assert.deepEqual(Object.keys(payload).sort(),['areas','until']);
  assert.deepEqual(payload.areas,frame.areas);
  assert.ok(payload.until>Date.now());
  assert.notEqual(sent[0].token,source);
  overlay.input({token:'wrong',value:'hidden'});
  overlay.input({token:sent[0].token,value:'visible'});
  assert.equal(await first,200);
  const second=overlay.update({...frame,token:other});
  assert.equal(overlay.update({...frame,claim:false,areas:[]}),409);
  const clear=overlay.update({token:other,claim:false,areas:[]});
  assert.equal(await second,202);
  assert.deepEqual(JSON.parse(sent[2].value).areas,[]);
  overlay.input({token:sent[1].token,value:'visible'});
  overlay.input({token:sent[2].token,value:'hidden'});
  assert.equal(await clear,200);
  assert.equal(overlay.update({...frame,token:other,claim:false}),409);
  overlay.close();
  assert.equal(overlay.update(frame),501);
});

test('a slow launcher coalesces tints, expires stalled draws and releases pending requests',async()=>{
  const sent=[],overlay=launcherOverlay(msg=>sent.push(msg),25);
  const frame={token:'a'.repeat(32),claim:true,areas:[[50,30,75,15,0]]};
  const first=overlay.update(frame), middle=overlay.update(frame), last=overlay.update(frame);
  assert.equal(await middle,202);
  assert.equal(sent.length,1);
  overlay.input({token:sent[0].token,value:'hidden'});
  assert.equal(await first,202);
  assert.equal(sent.length,2);
  assert.equal(await last,202);
  const one=overlay.update(frame),two=overlay.update(frame);
  overlay.close();
  assert.deepEqual(await Promise.all([one,two]),[501,501]);
});

test('tint responses can never complete a vault request or a panel action',async()=>{
  const input=new PassThrough(),output=new PassThrough(),host=new EventEmitter();
  let launch,gotKey=false;
  output.on('data',chunk=>{
    const msg=JSON.parse(chunk.toString());
    if (msg.event==='vault') {
      input.write(JSON.stringify({event:'tint',token:'1',value:'visible',ok:true})+'\n');
      input.write(JSON.stringify({ok:true,value:'test-only'})+'\n');
    }
    if (msg.event==='tint') {
      input.write(JSON.stringify({event:'tint',token:msg.token,value:'visible'})+'\n');
    }
  });
  await bridge({operation:'start',input,output,host,start:async({overlay,vault})=>{
    assert.equal(await vault('get','a'.repeat(64)),'test-only');
    gotKey=true;
    launch=overlay;
    return {status:'existing',close:()=>overlay.close()};
  }});
  assert.ok(gotKey);
  assert.equal(await launch.update({token:'c'.repeat(32),claim:true,areas:[[30,20,100,15,1]]}),200);
  input.end();
});

test('private command pipe closes the helper, even if stopped during enrollment',async()=>{
  for (const interrupt of [true,false]) {
    const input = new PassThrough(), output = new PassThrough(), host = new EventEmitter();
    let closed = false, ready = false;
    output.on('data',chunk=>{
      const msg=JSON.parse(chunk.toString());
      if (msg.event==='vault') {
        if (interrupt) input.end();
        else input.write('{"ok":true,"value":"test-only"}\n');
      }
      if (msg.event==='ready') ready=true;
    });
    await bridge({operation:'start',input,output,host,start:async({vault})=>{
      assert.equal(await vault('get','A'.repeat(64)),'test-only');
      return {status:'ready',close(){closed=true;}};
    }});
    if (!interrupt) {assert.ok(ready);input.end();await once(input,'end');assert.ok(closed);}
    else assert.equal(ready,false);
    assert.equal(host.listenerCount('SIGTERM'),0);
  }
});

test('a restored file with identical XML or a folder replaced by a symlink stays untouched',async t=>{
  const {start,auto,folder,home} = await fixture(t);
  (await start('setup')).close();
  const {rename} = await import('node:fs/promises');
  await rename(auto,auto+'.original');
  await writeFile(auto,xml);
  assert.equal((await start('remove')).status,'kept');
  assert.equal(await readFile(auto,'utf8'),xml);
  await unlink(auto);
  await rename(auto+'.original',auto);
  await rename(folder,join(home,'moved'));
  await symlink(join(home,'moved'),folder);
  assert.equal((await start('remove')).status,'kept');
  assert.equal(await readFile(auto,'utf8'),xml);
});

test('Finder recovery survives a preexisting copy and records no new credential during silent start',async t=>{
  const {start,home,manual,folder,calls} = await fixture(t);
  await mkdir(folder,{recursive:true});
  await writeFile(manual,xml);
  let app = await start('setup');
  assert.equal(app.status,'existing');
  app.close();
  app = await start('start');
  assert.equal(app.status,'existing');
  app.close();
  assert.equal(calls.filter(i=>i==='put').length,1);
  assert.equal((await start('remove')).status,'kept');
  assert.equal(await readFile(manual,'utf8'),xml);
  assert.deepEqual(await readdir(directFolder(home)),[]);
});

test('a denied Keychain read does not replace the existing certificate or touch Excel',async t=>{
  const {start,keys,file,calls} = await fixture(t);
  (await start('setup')).close();
  const before = await readFile(file,'utf8');
  await assert.rejects(start('start',{
    vault(){throw Object.assign(Error(),{code:'vault'});},
    catalogAction(){assert.fail('unexpected catalog access');}
  }),{code:'vault'});
  assert.equal(await readFile(file,'utf8'),before);
  assert.equal(keys.size,1);
  assert.equal(calls.filter(i=>i==='approve').length,1);
  assert.equal(calls.filter(i=>i==='revoke').length,0);
});


test('upgraded app requests one read of its own key without re-enrolling or accessing Excel',async t=>{
  const {start,keys,file,calls} = await fixture(t);
  await assert.rejects(start('authorize'),{code:'setup'});
  assert.deepEqual(calls,[]);
  (await start('setup')).close();
  const before = await readFile(file,'utf8');
  calls.length=0;
  const catalogAction=async (_home,op)=>{assert.equal(op,'status');return 'existing';};
  const session=await start('authorize',{catalogAction});
  await session.check();
  session.close();
  assert.deepEqual(calls,['verify','get']);
  assert.equal(await readFile(file,'utf8'),before);
  assert.equal(keys.size,1);
  let attempts=0;
  await assert.rejects(start('authorize',{catalogAction,vault(){attempts++;throw Object.assign(Error(),{code:'vault'});}}),{code:'vault'});
  assert.equal(attempts,1);
  assert.deepEqual(calls,['verify','get','verify']);
});

test('a quiet upgrade check never reserves a port, prompts, installs or changes the existing identity',async t=>{
  const {start,calls,keys,file,home,trust}=await fixture(t);
  await assert.rejects(start('preflight'),{code:'setup'});
  assert.deepEqual(calls,[]);
  const live=await start('setup');
  const saved=await readFile(file);
  calls.length=0;
  const options={port:live.port,catalogAction(){assert.fail('Preflight touched Excel');}};
  const trial=await start('preflight',options);
  assert.equal(trial.status,'passed');
  trial.close();
  assert.deepEqual(calls,['verify','get']);
  await live.check();
  const closed=async op=>{assert.equal(op,'get');throw Object.assign(Error('denied'),{code:'vault'});};
  await assert.rejects(start('preflight',{...options,vault:closed}),{code:'vault'});
  assert.equal(keys.size,1);
  assert.deepEqual(await readFile(file),saved);
  assert.deepEqual(calls,['verify','get','verify']);
  const output=new PassThrough(),input=new PassThrough();
  const result=[];
  output.on('data',chunk=>{
    const message=JSON.parse(chunk);
    result.push(message.event);
    if (message.event==='vault') {
      assert.equal(message.action,'get');
      assert.equal(message.value,undefined);
      input.write(JSON.stringify({ok:true,value:keys.get(message.hash)})+'\n');
    } else assert.deepEqual(message,{event:'checked',status:'passed'});
  });
  await bridge({operation:'preflight',input,output,host:new EventEmitter(),options:{home,trust,...options}});
  assert.deepEqual(result,['vault','checked']);
  await live.check();
});
