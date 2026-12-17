// Per-user helper. The bundled app talks to this process over private pipes.
// HTTPS exposes the asset allowlist and two same-origin, bounded UI channels.
import { execFileSync } from 'node:child_process';
import { once } from 'node:events';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import https from 'node:https';
import { homedir, tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { createInterface } from 'node:readline';
import { pathToFileURL } from 'node:url';
import { createPanelBridge } from './mac-panel.mjs';
import { catalog } from './mac-catalog.mjs';
import { failure, profile } from './mac-identity.mjs';
import { validFrame } from './mac-overlay.mjs';
import { createPaneServer } from './pane-server.mjs';

const routes = ['index.html','build/pane.js','build/tint.js','build/preview.js','build/grid-check.js','build/floating.js','build/mac-panel.js','window.html','build/dialog.js','window.css','pane.css','mac-pane.css','shortcuts.json'];
const addresses = ['127.0.0.1','::1'];

// The packaged launcher already owns AppKit. Starting a second application
// here can steal focus from the trace just as the first frame arrives.
// Keep at most one outstanding frame and one replacement. The serial is
// local to this pipe and cannot be used to authorize a workbook request.
// A missing-header response can be answered only on renewal. The client
// may describe row and column sizes, never send a screen rectangle.
function validLayout(layout) {
  if (!Array.isArray(layout) || layout.length!==3 ||
      !layout.every(part=>Array.isArray(part) && part.every(Number.isSafeInteger))) return false;
  const [spec,columns,rows]=layout;
  const [w,h,x,y,c,r,z]=spec;
  return spec.length===7 && w>=48 && w<=16384 && h>=48 && h<=16384 &&
    x>=8 && x<=160 && x<w && y>=8 && y<=160 && y<h && z>=10 && z<=400 &&
    c>=1 && columns.length>0 && columns.length<=192 && c+columns.length-1<=16384 &&
    r>=1 && rows.length>0 && rows.length<=256 && r+rows.length-1<=1048576 &&
    [...columns,...rows].every(size=>size>=0 && size<=8192);
}
export function validCells(body) {
  return body?.grid===true && typeof body.token==='string' && /^[a-f0-9]{32}$/.test(body.token) &&
    typeof body.claim==='boolean' && Array.isArray(body.areas) && body.areas.length<=24 &&
    (body.layout===undefined || (!body.claim && body.areas.length>0 && validLayout(body.layout))) &&
    (!body.claim || !!body.areas.length) && body.areas.every(area=>{
      if (!Array.isArray(area) || area.length!==5 || !area.every(Number.isSafeInteger)) return false;
      const [r,c,lastR,lastC,kind]=area;
      return r>=1 && r<=lastR && lastR<=1048576 && c>=1 && c<=lastC && lastC<=16384 &&
        kind>=0 && kind<=2;
    });
}
export function launcherOverlay(report, timeout=800, cellsOnly=false) {
  let owner, pending, next, serial=0, closed=false;
  function dispatch(frame) {
    const token=String(++serial);
    const timer=setTimeout(()=>finish(202),timeout);
    pending={...frame,token,timer};
    report({event:'tint',token,value:JSON.stringify({areas:frame.areas,until:frame.until,
      ...(cellsOnly?{grid:true,owner:frame.owner,layout:frame.layout}:{})})});
  }
  function finish(status) {
    if (!pending) return;
    clearTimeout(pending.timer);
    pending.resolve(status);
    pending=undefined;
    const following=next;
    next=undefined;
    if (following) dispatch(following);
  }
  return {
    update(frame) {
      if (closed) return 501;
      if (!(cellsOnly?validCells(frame):validFrame(frame))) return 400;
      const {token,claim,areas}=frame;
      if (claim && areas.length) owner=token;
      if (owner!==token) return 409;
      if (!areas.length) owner=undefined;
      return new Promise(resolve=>{
        const item={areas,owner:token,layout:cellsOnly?frame.layout:undefined,
          until:Date.now()+(cellsOnly?2350:1100),resolve};
        if (!pending) dispatch(item);
        else if (!areas.length) {
          // A close must remove the tint immediately, even if its preceding
          // draw has not acknowledged yet. Ignore that old reply by serial.
          next?.resolve(202);
          next=undefined;
          finish(202);
          dispatch(item);
        } else {
          next?.resolve(202);
          next=item;
        }
      });
    },
    input({token,value}) {
      if (!pending || token!==pending.token) return;
      if (cellsOnly && value==='measured' && pending.layout) {finish(201);return;}
      if (cellsOnly && typeof value==='string' &&
          /^grid-pending,-?\d{1,6},-?\d{1,6},\d{2,5},\d{2,5}$/.test(value)) {
        finish({status:425,viewport:value.slice('grid-pending,'.length)});return;
      }
      if (cellsOnly && value==='access') { finish(428);return; }
      if (cellsOnly && value==='inactive') { finish(203);return; }
      if (cellsOnly && value==='grid-pending') { finish(425);return; }
      if (cellsOnly && value==='unavailable') { finish(422);return; }
      if (value==='visible' || value==='hidden') {
        finish(value==='visible' || !pending.areas.length ? 200 : 202);
      }
    },
    close() {
      closed=true;
      owner=undefined;
      next?.resolve(501);
      next=undefined;
      finish(501);
    }
  };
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
    panel, overlay, cells, stopped = () => false, catalogAction = catalog}) {
  const identity = profile({home,vault,trust});
  const servers = [];
  function close() {
    panel?.close();
    overlay?.close();
    cells?.close();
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
      const server = createPaneServer({minVersion:'TLSv1.2',handshakeTimeout:5000},overlay,{strictLocal:true,panel,cells});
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
    host = process, start = serveDirect, options = {home:homedir()}, cellsOnly=false}) {
  if (input.isTTY || output.isTTY) throw failure('mode');
  const lines = createInterface({input});
  const report = data => output.write(JSON.stringify(data)+'\n');
  const panel=createPanelBridge(report);
  const overlay=launcherOverlay(report,cellsOnly?1050:800,cellsOnly);
  let pending, session, stopping = false;
  const signals = ['SIGINT','SIGTERM','SIGHUP'];
  function stop() {
    if (stopping) return;
    stopping = true;
    session?.close();
    overlay.close();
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
    if (reply?.event==='panel' || reply?.event==='tint') {
      if (session && !pending && !stopping) (reply.event==='panel'?panel:overlay).input(reply);
      return;
    }
    if (!pending) return stop();
    const current = pending;
    pending = undefined;
    if (reply?.ok === true) current.resolve(reply.value);
    else current.reject(failure('vault'));
  });
  try {
    session = await start({...options,operation,vault,panel,overlay,stopped:()=>stopping});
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
  // Always refuse old panes that supplied estimated screen coordinates.
  await bridge({operation,cellsOnly:true,start:operation === 'diagnose' ? diagnose :
    options=>serveDirect({...options,overlay:undefined,cells:options.overlay})});
}
