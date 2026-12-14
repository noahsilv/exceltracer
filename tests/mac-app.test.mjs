import test from 'node:test';
import assert from 'node:assert/strict';
import { EventEmitter, once } from 'node:events';
import { PassThrough } from 'node:stream';
import { mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { installManifest, startMac } from '../scripts/mac.mjs';
import { serveApp } from '../scripts/mac-app.mjs';

async function sandbox(t) {
  const dir=await mkdtemp(join(tmpdir(),'Formula Trace tests '));
  t.after(()=>rm(dir,{force:true,recursive:true}));
  return dir;
}

test('Launcher respects Finder sideloads, stale copies and unrelated manifests',async t=>{
  const catalog=await sandbox(t);
  const manifest=await readFile(new URL('../manifest.xml',import.meta.url),'utf8');
  const manual=join(catalog,'manifest.xml');
  await writeFile(manual,manifest);
  assert.equal(await installManifest(catalog),'ready');
  assert.deepEqual(await readdir(catalog),['manifest.xml']);
  await writeFile(manual,manifest+'\n');
  assert.equal(await installManifest(catalog),'review');
  assert.equal(await readFile(manual,'utf8'),manifest+'\n');
  await writeFile(manual,'other add-in');
  assert.equal(await installManifest(catalog),'installed');
  const file=join(catalog,(await readdir(catalog)).find(name=>name.endsWith('.manifest.xml')));
  assert.equal(await readFile(file,'utf8'),manifest);
  assert.equal(await installManifest(catalog),'ready');
  await writeFile(manual,manifest);
  assert.equal(await installManifest(catalog),'review');
  await writeFile(manual,'other add-in');
  await writeFile(file,'unrelated file');
  assert.equal(await installManifest(catalog),'review');
  assert.equal(await readFile(file,'utf8'),'unrelated file');
  assert.equal(await readFile(manual,'utf8'),'other add-in');
});

test('App can start with protected catalog and no auto-open, busy port cannot touch trust',async t=>{
  const userHome=await sandbox(t);
  const calls=[];
  const run=(cmd,args)=>{calls.push(args[0]);return '';};
  const app=await startMac({userHome,openSample:false,port:0,run,install:async()=>{
    throw Object.assign(Error('blocked'),{code:'EACCES'});
  }});
  t.after(()=>{app.cleanup();app.server.close();});
  assert.equal(app.manifestStatus,'manual');
  assert.deepEqual(calls,['add-trusted-cert']);
  await assert.rejects(startMac({userHome,openSample:false,port:app.server.address().port,run}),{code:'EADDRINUSE'});
  assert.deepEqual(calls,['add-trusted-cert']);
  assert.ok(app.server.listening);
});

test('Declining trust closes the new server and checks for partial trust without launching Excel',async t=>{
  const userHome=await sandbox(t);
  const calls=[];
  await assert.rejects(startMac({userHome,port:0,run:(cmd,args)=>{
    calls.push(args[0]);
    if (args[0]==='add-trusted-cert') throw Error('declined');
    return '';
  }}),/declined/);
  assert.deepEqual(calls,['add-trusted-cert','find-certificate']);
});

test('Closing the app during startup, after startup or via a signal cleans up exactly once',async()=>{
  for (const scenario of ['starting','ready','signal','pipe error','cleanup failure']) {
    const input=new PassThrough(), onSignal=new EventEmitter(), transcript=[];
    const report=line=>transcript.push(line);
    const start=async options=>{
      assert.equal(options.openSample,false);
      assert.equal(options.serveOnly,true);
      assert.equal(typeof options.overlay.update,'function');
      if (scenario==='starting') {input.end();await once(input,'end');}
      return {
        manifestStatus:'skipped',
        cleanup(){transcript.push('cleanup');if (scenario==='cleanup failure') throw Error('denied');},
        server:{close(){transcript.push('stop');},closeAllConnections(){transcript.push('disconnect');}}
      };
    };
    await serveApp({input,onSignal,report,start,serveOnly:true});
    if (scenario==='signal') onSignal.emit('SIGTERM');
    else if (scenario==='pipe error') {input.destroy();await once(input,'close');}
    else if (scenario!=='starting') {input.end();await once(input,'end');}
    onSignal.emit('exit');
    assert.deepEqual(transcript,[
      ...(scenario==='starting'?[]:['READY skipped']),'cleanup',
      ...(scenario==='cleanup failure'?['ERROR cleanup']:[]),'stop','disconnect'
    ]);
    assert.equal(onSignal.exitCode,scenario==='cleanup failure'?2:undefined);
  }
});

test('Busy and denied startup are visible to the app without exposing local paths',async()=>{
  for (const code of ['EADDRINUSE','EACCES']) {
    const input=new PassThrough(), onSignal=new EventEmitter(), transcript=[];
    await serveApp({input,onSignal,report:s=>transcript.push(s),start:async()=>{
      throw Object.assign(Error('sensitive local path'),{code});
    }});
    assert.deepEqual(transcript,[code==='EADDRINUSE'?'ERROR busy':'ERROR startup']);
    assert.equal(onSignal.exitCode,code==='EADDRINUSE'?3:1);
    assert.equal(onSignal.listenerCount('exit'),0);
    input.destroy();
  }
});
