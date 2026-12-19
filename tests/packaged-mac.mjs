// Run with the *extracted app's* copy of Node. Use the real launcher and
// loopback HTTPS. No writes to the user's Keychain, Excel or Applications.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readdir, readFile, realpath, lstat, mkdtemp, rm } from 'node:fs/promises';
import https from 'node:https';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const contents=await realpath(resolve(process.argv[2],'Contents'));
const root=join(contents,'Resources');
assert.equal(await realpath(process.execPath),join(contents,'Helpers/node'));
assert.equal(process.version,'v24.24.0');
const files=[
  'index.html','window.html','window.css','help.html','pane.css','mac-pane.css','shortcuts.json','icon-16.png','icon-32.png','icon-80.png',
  ...['excel','expression','map','navigation','pane','rows','tint','preview','grid-check','dialog','floating','mac-panel'].map(name=>'build/'+name+'.js')
];
const copied=['manifest.xml','public/mac-window.css','portable/certificate.cjs','portable/forge-LICENSE.txt',
  'examples/Debt-Model-Mac.xlsx','scripts/mac-direct.mjs','scripts/mac-identity.mjs','scripts/mac-catalog.mjs','scripts/mac-overlay.mjs','scripts/mac-panel.mjs',
  'scripts/pane-server.mjs',...files.map(file=>'public/'+file)];
const expected=new Set(['Helpers/node','MacOS/FormulaTrace','Info.plist',
  '_CodeSignature/CodeResources','Resources/licenses/Node.rtf','Resources/FormulaTrace.icns',
  ...copied.map(path=>'Resources/'+path)]);
for (const file of await readdir(contents,{recursive:true})) {
  const info=await lstat(join(contents,file));
  if (info.isDirectory()) continue;
  assert.ok(info.isFile() && expected.delete(file),'Unexpected packaged item: '+file);
}
assert.deepEqual([...expected],[]);
for (const file of copied) {
  assert.ok((await readFile(join(root,file))).equals(await readFile(file)),'Out of date: '+file);
}
assert.ok((await readFile(join(root,'licenses/Node.rtf'))).length>10000);
const {serveDirect} = await import(pathToFileURL(join(root,'scripts/mac-direct.mjs')));
const home=await mkdtemp(join(tmpdir(),'Formula Trace package check '));
const keys = new Map();
let session,ca,prompts=0;
const options = {
  home, port:0,
  vault(op,hash,value) {
    if (op === 'put') keys.set(hash,value);
    else if (op === 'get') return keys.get(hash);
    else if (op === 'drop') keys.delete(hash);
    else assert.fail(op);
  },
  trust:{
    async approve(path){ca=await readFile(path);prompts++;},
    async verify(path){return ca && ca.equals(await readFile(path));},
    revoke(){ca=undefined;}
  }
};
async function request(file,status=200,agent=false) {
  const response=await new Promise((accept,reject)=>{
    https.get({hostname:'localhost',port:session.port,path:'/'+file,ca,agent},accept).on('error',reject);
  });
  assert.equal(response.statusCode,status,file);
  const data=[];
  for await (const chunk of response) data.push(chunk);
  return Buffer.concat(data);
}
async function cycleAssets() {
  // Use only this test's ephemeral port, synthetic trust receipt and mock
  // Keychain. The installed app and its production port stay untouched.
  const expected=new Map();
  for (const file of files) expected.set(file,await readFile('public/'+file));
  const rounds=20, requestsPerFile=5, streams=4;
  const samples=[];
  assert.ok(global.gc,'Pass --expose-gc with --stress');
  for (let round=0; round<rounds; ++round) {
    const agent=new https.Agent({keepAlive:true,maxSockets:streams,maxFreeSockets:streams});
    const total=files.length*requestsPerFile;
    try {
      await Promise.all(Array.from({length:streams},async(_,index)=>{
        for (let n=index;n<total;n+=streams) {
          const file=files[n%files.length];
          assert.ok((await request(file,200,agent)).equals(expected.get(file)),file);
        }
      }));
    } finally {
      agent.destroy();
      session.close();
    }
    // Let the close callbacks run before sampling this process's descriptors.
    await new Promise(resolve=>setTimeout(resolve,75));
    global.gc();
    const descriptors=(await readdir('/dev/fd')).length;
    const listeners=process.getActiveResourcesInfo().filter(kind=>kind==='TCPServerWrap').length;
    assert.equal(listeners,0,'a closed helper still owns a listener');
    samples.push({descriptors,heap:process.memoryUsage().heapUsed});
    session=await serveDirect({...options,operation:'start'});
    assert.equal(prompts,1,'restart requested another approval');
    assert.equal(keys.size,1,'unexpected stored identity count');
  }
  const first=samples[0],last=samples.at(-1);
  const heap=(last.heap-first.heap)/1048576;
  const maximum=Math.max(...samples.map(item=>item.descriptors));
  console.log(rounds*files.length*requestsPerFile,'verified HTTPS reads over',rounds,
    'isolated restarts. Open descriptors',first.descriptors,'→',last.descriptors,
    'peak',maximum,'post-GC heap change',heap.toFixed(2),'MiB.');
  assert.ok(last.descriptors<=first.descriptors+4 && maximum<=first.descriptors+8,'descriptors accumulated');
  assert.ok(heap<12,'more than 12 MiB retained across isolated restarts');
}
try {
  session=await serveDirect({...options,operation:'setup'});
  assert.equal(session.status,'installed');
  const catalog=join(home,'Library/Containers/com.microsoft.Excel/Data/Documents/wef');
  const [manifest]=await readdir(catalog);
  assert.ok((await readFile(join(catalog,manifest))).equals(await readFile('manifest.xml')));
  for (const file of files) assert.ok((await request(file)).equals(await readFile('public/'+file)),file);
  for (const file of ['manifest.xml','../scripts/mac-direct.mjs','portable/certificate.cjs','localhost.cer']) {
    await request(file,404);
  }
  session.close();
  session=await serveDirect({...options,operation:'start'});
  await session.check();
  assert.equal(prompts,1);
  if (process.argv[3]==='--stress') await cycleAssets();
  const before=process.cpuUsage(), start=performance.now(), rss=process.memoryUsage.rss();
  await new Promise(resolve=>setTimeout(resolve,2000));
  const cpu=process.cpuUsage(before);
  const percent=((cpu.user+cpu.system)/1000/(performance.now()-start)*100).toFixed(2);
  console.log('Isolated helper test process idle for 2 s, '+percent+'% of a core, RSS '+
    (rss/1048576).toFixed(1)+' → '+(process.memoryUsage.rss()/1048576).toFixed(1)+' MiB.');
  session.close();
  session=await serveDirect({...options,operation:'remove'});
  assert.equal(keys.size,0);
  assert.equal(ca,undefined);
  assert.deepEqual(await readdir(catalog),[]);
  // Exercise the actual native entry point, including pipes to bundled Node.
  // The diagnostic path never creates a login item or invokes a trust prompt.
  const check=execFileSync(join(contents,'MacOS/FormulaTrace'),['--diagnose'],{
    encoding:'utf8',timeout:25000,env:{PATH:'/usr/bin:/bin:/usr/sbin:/sbin',HOME:home}
  });
  assert.match(check,/passed isolated setup, HTTPS, restart and removal/);
  console.log(check.trim());
  assert.deepEqual(await readdir(join(contents,'Helpers')),['node'],'No separate AppKit process can take focus');
  console.log('Verified the asset list, private runtime, in-app shading, manifest and shutdown.');
} finally {
  session?.close();
  await rm(home,{recursive:true,force:true});
}
