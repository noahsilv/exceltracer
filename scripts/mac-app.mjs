import { spawn } from 'node:child_process';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { startMac } from './mac.mjs';
import { createMacOverlay } from './mac-overlay.mjs';

// The app owns the write end of the pipe. EOF covers Stop, Quit and the
// launcher disappearing while macOS is still showing its certificate prompt.
export async function serveApp({input=process.stdin, report=line=>console.log(line),
    start=startMac, serveOnly=false, onSignal=process}={}) {
  let session, stopping=false, finished=false;
  const signals=['SIGINT','SIGTERM','SIGHUP'];
  function detach() {
    input.off('end',stop);
    input.off('close',stop);
    input.off('error',stop);
    input.pause();
    for (const signal of signals) onSignal.off(signal,stop);
    onSignal.off('exit',finalCleanup);
  }
  function finalCleanup() {
    try { session?.cleanup(); }
    catch { report('ERROR cleanup'); return false; }
    return true;
  }
  function stop() {
    stopping=true;
    if (!session || finished) return;
    finished=true;
    // Remove only this session's certificate while the port is still ours.
    const ok=finalCleanup();
    session.server.close();
    session.server.closeAllConnections();
    detach();
    if (!ok) onSignal.exitCode=2;
  }
  input.once('end',stop);
  input.once('close',stop);
  input.once('error',stop);
  for (const signal of signals) onSignal.once(signal,stop);
  onSignal.once('exit',finalCleanup);
  input.resume();
  const helper=join(dirname(process.execPath),'TraceOverlay');
  const overlay=createMacOverlay(()=>spawn(helper,[],{stdio:['pipe','pipe','inherit']}));
  try {
    session=await start({openSample:false,serveOnly,overlay});
    if (stopping || input.readableEnded) stop();
    else report('READY '+session.manifestStatus);
  } catch (error) {
    detach();
    report(error.code==='EADDRINUSE' ? 'ERROR busy' : 'ERROR startup');
    onSignal.exitCode=error.code==='EADDRINUSE' ? 3 : 1;
  }
}

if (process.argv[1] && pathToFileURL(resolve(process.argv[1])).href===import.meta.url) {
  // The parent may have closed its read end before certificate setup finished.
  process.stdout.on('error',()=>process.stdin.destroy());
  await serveApp({serveOnly:process.argv.includes('--serve-only')});
}
