// Run with the *extracted app's* copy of Node. Use the real launcher and
// loopback HTTPS. No writes to the user's Keychain, Excel or Applications.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { X509Certificate } from 'node:crypto';
import { once, EventEmitter } from 'node:events';
import { readFileSync } from 'node:fs';
import { readdir, readFile, realpath, lstat, mkdtemp, rm } from 'node:fs/promises';
import https from 'node:https';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { PassThrough } from 'node:stream';
import { pathToFileURL } from 'node:url';

const contents=await realpath(resolve(process.argv[2],'Contents'));
const root=join(contents,'Resources');
assert.equal(await realpath(process.execPath),join(contents,'Helpers/node'));
assert.equal(process.version,'v24.24.0');
const files=[
  'index.html','help.html','pane.css','shortcuts.json','icon-16.png','icon-32.png','icon-80.png',
  ...['excel','expression','map','navigation','pane','rows','tint'].map(name=>'build/'+name+'.js')
];
const copied=['manifest.xml','portable/certificate.cjs','portable/forge-LICENSE.txt',
  'examples/Debt-Model-Mac.xlsx','scripts/mac.mjs','scripts/mac-app.mjs','scripts/mac-overlay.mjs',
  'scripts/pane-server.mjs',...files.map(file=>'public/'+file)];
const expected=new Set(['Helpers/node','Helpers/TraceOverlay','MacOS/FormulaTrace','Info.plist',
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
const {serveApp}=await import(pathToFileURL(join(root,'scripts/mac-app.mjs')));
const {startMac}=await import(pathToFileURL(join(root,'scripts/mac.mjs')));
const userHome=await mkdtemp(join(tmpdir(),'Formula Trace package check '));
const input=new PassThrough(), onSignal=new EventEmitter(), transcript=[], calls=[];
let session,ca,hash;
function run(tool,args) {
  assert.equal(tool,'/usr/bin/security');
  assert.ok(args.includes(join(userHome,'Library/Keychains/login.keychain-db')));
  calls.push(args[0]);
  switch (args[0]) {
    case 'add-trusted-cert':
      ca=readFileSync(args.at(-1));
      hash=new X509Certificate(ca).fingerprint256.replaceAll(':','');
      break;
    case 'find-certificate': return 'SHA-256 hash: '+hash;
    case 'delete-certificate': assert.equal(args[3],hash); break;
    default: assert.fail('Unexpected security command');
  }
  return '';
}
async function request(file,status=200) {
  const response=await new Promise((accept,reject)=>{
    https.get({hostname:'localhost',port:session.server.address().port,path:'/'+file,ca},accept).on('error',reject);
  });
  assert.equal(response.statusCode,status,file);
  const data=[];
  for await (const chunk of response) data.push(chunk);
  return Buffer.concat(data);
}
try {
  await serveApp({input,onSignal,report:s=>transcript.push(s),
    start:async options=>(session=await startMac({...options,port:0,run,userHome}))});
  assert.deepEqual(transcript,['READY installed']);
  assert.ok(['127.0.0.1','::1'].includes(session.server.address().address));
  const catalog=join(userHome,'Library/Containers/com.microsoft.Excel/Data/Documents/wef');
  const [manifest]=await readdir(catalog);
  assert.ok((await readFile(join(catalog,manifest))).equals(await readFile('manifest.xml')));
  for (const file of files) assert.ok((await request(file)).equals(await readFile('public/'+file)),file);
  for (const file of ['manifest.xml','../scripts/mac.mjs','portable/certificate.cjs','localhost.cer']) {
    await request(file,404);
  }
  const closed=once(session.server,'close');
  input.end();
  await closed;
  assert.deepEqual(calls,['add-trusted-cert','find-certificate','delete-certificate']);
  assert.equal(onSignal.exitCode,undefined);
  assert.deepEqual(transcript,['READY installed']);
  // Feed an empty, expired frame through the compiled helper. It must not
  // display or capture anything, and must quit cleanly when the pipe closes.
  const output=execFileSync(join(contents,'Helpers/TraceOverlay'),[],{
    input:'{"areas":[],"until":0}\n',encoding:'utf8',timeout:12000
  });
  assert.equal(output.trim(),'0');
  console.log('Verified files, bundled runtime, native overlay, HTTPS, manifest and shutdown.');
} finally {
  if (session?.server.listening) { session.cleanup(); session.server.close(); }
  await rm(userHome,{recursive:true,force:true});
}
