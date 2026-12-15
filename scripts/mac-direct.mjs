// Per-user helper. The bundled app talks to this process over private pipes.
// HTTPS exposes the asset allowlist and two same-origin, bounded UI channels.
import { spawn, execFileSync } from 'node:child_process';
import { once } from 'node:events';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import https from 'node:https';
import { homedir, tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { createInterface } from 'node:readline';
import { pathToFileURL } from 'node:url';
import { createPanelBridge } from './mac-panel.mjs';
import { catalog } from './mac-catalog.mjs';
import { failure, profile } from './mac-identity.mjs';
import { createMacOverlay } from './mac-overlay.mjs';
import { createPaneServer } from './pane-server.mjs';

const routes = ['index.html','build/pane.js','build/floating.js','build/mac-panel.js','window.html','build/dialog.js','window.css','shortcuts.json'];
const addresses = ['127.0.0.1','::1'];
const native = join(dirname(process.execPath),'TraceOverlay');

// End the native tint process after five quiet seconds, including a crashed
// pane. The next selection starts a fresh one. No idle screen polling.
export function lazyOverlay(make = () => createMacOverlay(() =>
  spawn(native,[String(process.ppid)],{stdio:['pipe','pipe','ignore']})), grace = 5000) {
  let overlay, timer;
  function close() { clearTimeout(timer); overlay?.close(); overlay = undefined; }
  return {close,update(frame) {
    overlay ??= make();
    const result = overlay.update(frame);
    if (!timer || [200,202].includes(result)) {
      clearTimeout(timer);
      timer = setTimeout(()=>{timer=undefined;close();}, grace);
      timer.unref();
    }
    return result;
  }};
}

async function fetchLocal(host, port, ca, file) {
  const expected = await readFile(new URL('../public/'+file,import.meta.url));
  const response = await new Promise((accept,reject)=>{
    const req = https.get({host,port,servername:'localhost',ca,agent:false,path:'/'+file,
      headers:{host:'localhost:'+port}, timeout:4000}, accept);
    req.on('error',reject).on('timeout',()=>req.destroy(failure('health')));
  });
  const chunks = [];
  for await (const chunk of response) chunks.push(chunk);
  if (response.statusCode !== 200 || !Buffer.concat(chunks).equals(expected)) throw failure('health');
}

// Reserve both literal loopback addresses before changing trust or Excel.
// A busy IPv4 or IPv6 socket aborts the whole start, including on upgrade.
export async function serveDirect({home, operation, vault, trust, port = 3000,
    panel, overlay = lazyOverlay(), stopped = () => false, catalogAction = catalog}) {
  const identity = profile({home,vault,trust});
  const servers = [];
  function close() {
    panel?.close();
    overlay.close();
    for (const server of servers) if (server.listening) {
      server.close();
      server.closeAllConnections();
    }
  }
  try {
    if (operation === 'preflight') {
      // Test a prospective update with its own signature, without taking a
      // production port, touching Excel or presenting any Keychain UI.
      await identity.open();
      return {status:'passed',close};
    }
    if (operation === 'remove') {
      await identity.remove();
      return {status:await catalogAction(home,'remove'),close};
    }
    if (!['setup','start','authorize','renew'].includes(operation)) throw failure('mode');
    for (const host of addresses) {
      const server = createPaneServer({minVersion:'TLSv1.2',handshakeTimeout:5000},overlay,{strictLocal:true,panel});
      servers.push(server);
      server.maxConnections = 48;
      server.headersTimeout = 6000;
      server.requestTimeout = 10000;
      server.setTimeout(12000, socket=>socket.destroy());
      server.listen({host,port,ipv6Only:host==='::1',exclusive:true});
      await once(server,'listening');
      port = server.address().port;
    }
    if (stopped()) throw failure('closed');
    // An upgrade can request key access without reinstalling the Excel
    // manifest, prompting for certificate trust or changing login settings.
    const setup = operation === 'setup' || operation === 'renew';
    const {cert,key,expires} = await identity.open({setup,renew:operation==='renew'});
    if (stopped()) throw failure('closed');
    for (const server of servers) server.setSecureContext({cert,key,minVersion:'TLSv1.2'});
    const check = async () => {
      try {
        await Promise.all(addresses.flatMap(host=>routes.map(file=>fetchLocal(host,port,cert,file))));
      } catch { throw failure('health'); }
    };
    await check();
    if (stopped()) throw failure('closed');
    const status = await catalogAction(home,setup ? 'install' : 'status');
    return {check,close,port,expires,status};
  } catch (e) {
    close();
    throw e;
  }
}

const messages = new Set(['vault','trust','receipt','expired','untrusted','clock','cleanup',
  'setup','health','closed','EADDRINUSE','EADDRNOTAVAIL','EACCES','EPERM']);
function errorName(e) { return messages.has(e.code) ? e.code : 'startup'; }

// The launcher is the only reader. Never print key material to a terminal,
// file, diagnostic log or command line. No helper is started by the installer.
export async function bridge({operation, input = process.stdin, output = process.stdout,
    host = process, start = serveDirect, options = {home:homedir()}}) {
  if (input.isTTY || output.isTTY) throw failure('mode');
  const lines = createInterface({input});
  const report = data => output.write(JSON.stringify(data)+'\n');
  const panel=createPanelBridge(report);
  let pending, session, stopping = false;
  const signals = ['SIGINT','SIGTERM','SIGHUP'];
  function stop() {
    if (stopping) return;
    stopping = true;
    session?.close();
    if (pending) { pending.reject(failure('vault')); pending = undefined; }
    lines.close();
    input.pause();
    for (const signal of signals) host.off(signal,stop);
  }
  function vault(action,hash,value) {
    if (stopping || pending) throw failure('vault');
    return new Promise((resolve,reject)=>{
      pending = {resolve,reject};
      report({event:'vault',action,hash,value});
    });
  }
  for (const signal of signals) host.once(signal,stop);
  input.once('error',stop);
  output.once('error',stop);
  lines.once('close',stop);
  lines.on('line',line=>{
    if (line.length > 8192) return stop();
    let reply;
    try { reply = JSON.parse(line); } catch { return stop(); }
    // The private UI channel is active only after setup has finished. It
    // can never answer a vault request or expose a key to the panel.
    if (reply?.event==='panel') {
      if (session && !pending && !stopping) panel.input(reply);
      return;
    }
    if (!pending) return stop();
    const current = pending;
    pending = undefined;
    if (reply?.ok === true) current.resolve(reply.value);
    else current.reject(failure('vault'));
  });
  try {
    session = await start({...options,operation,vault,panel,stopped:()=>stopping});
    if (stopping) { session.close(); return; }
    if (operation === 'remove' || operation === 'diagnose' || operation === 'preflight') {
      report({event:operation === 'remove' ? 'removed' : 'checked',status:session.status});
      stop();
    } else report({event:'ready',status:session.status,expires:session.expires});
  } catch (e) {
    if (!stopping) { report({event:'error',status:errorName(e)}); host.exitCode = 1; }
    stop();
  }
}

// A zero-install check of the actual packaged entry point. Swift provides
// an in-memory vault, macOS verifies the leaf with an explicit temporary root.
// No real login item, trust addition, Excel registration or fixed port.
async function diagnose({vault,stopped}) {
  const home = await mkdtemp(join(tmpdir(),'Formula Trace check '));
  let trusted = false;
  const trust = {
    approve(file) {
      execFileSync('/usr/bin/security',['verify-cert','-c',file,'-r',file,'-p','ssl','-n','localhost','-L','-N','-q'],
        {stdio:'ignore',timeout:12000});
      trusted = true;
    },
    verify:()=>trusted,
    revoke() { trusted = false; }
  };
  const config = {home,port:0,trust,vault,stopped};
  let live;
  try {
    for (const operation of ['setup','start','remove']) {
      live = await serveDirect({...config,operation});
      live.close();
      if (({setup:'installed',start:'installed',remove:'removed'})[operation] !== live.status) throw failure('health');
    }
    if (trusted) throw failure('cleanup');
    return {status:'passed',close(){}};
  } finally {
    live?.close();
    await rm(home,{force:true,recursive:true});
  }
}

if (process.argv[1] && pathToFileURL(resolve(process.argv[1])).href === import.meta.url) {
  const operation = process.argv[2];
  await bridge({operation,start:operation === 'diagnose' ? diagnose : serveDirect});
}
