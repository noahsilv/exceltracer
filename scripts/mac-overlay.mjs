import { execFileSync, spawn } from 'node:child_process';
import { createInterface } from 'node:readline';
import { fileURLToPath } from 'node:url';

const source = fileURLToPath(new URL('./trace-overlay.swift',import.meta.url));

function launch() {
  // Avoid triggering a development tools installation for a portable user.
  if (process.platform !== 'darwin') return;
  execFileSync('/usr/bin/xcode-select',['-p'],{stdio:'ignore'});
  return spawn('/usr/bin/swift',[source],{stdio:['pipe','pipe','inherit']});
}

export function validFrame(body) {
  return body && typeof body.token==='string' && /^[0-9a-f]{32}$/.test(body.token) &&
    typeof body.claim==='boolean' && Array.isArray(body.areas) && body.areas.length<=24 &&
    body.areas.every(area=>Array.isArray(area) && area.length===5 && area.every(Number.isSafeInteger) &&
      Math.abs(area[0])<=65536 && Math.abs(area[1])<=65536 && area[2]>0 && area[2]<=8192 &&
      area[3]>0 && area[3]<=8192 && (area[4]===0 || area[4]===1));
}

// One helper per local launcher, started on demand. Only the active trace
// can renew its own rectangles. A late close from another workbook is ignored.
export function createMacOverlay(start=launch) {
  let child, owner, unavailable=false, visible=-1;
  function disable() {
    if (!unavailable) console.warn('Colored cell previews unavailable. Excel selection remains enabled.');
    unavailable=true;
    child?.stdin.end();
  }
  function update(body) {
    if (!validFrame(body)) return 400;
    if (unavailable) return 501;
    const {token,claim,areas}=body;
    if (claim && areas.length) owner=token;
    if (owner!==token) return 409;
    if (!areas.length) owner=undefined;
    if (!child) {
      try { child=start(); } catch { disable(); return 501; }
      if (!child) { disable(); return 501; }
      child.once('error',disable);
      child.once('exit',disable);
      child.stdin.on('error',disable);
      createInterface({input:child.stdout}).on('line',line=>{
        if (/^\d+$/.test(line)) visible=Number(line);
      });
    }
    // Never buffer stale geometry indefinitely while the helper is starting.
    if (!child.stdin.writableNeedDrain) child.stdin.write(JSON.stringify({until:Date.now()+1100,areas})+'\n');
    return !areas.length || visible>0 ? 200 : 202;
  }
  return {update, close() { unavailable=true;child?.stdin.end(); }};
}
