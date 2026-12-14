import { execFileSync } from 'node:child_process';
import { X509Certificate } from 'node:crypto';
import { once } from 'node:events';
import { mkdir, readFile, rename, writeFile } from 'node:fs/promises';
import { homedir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import issuer from '../portable/certificate.cjs';
import { createPaneServer } from './pane-server.mjs';
import { createMacOverlay } from './mac-overlay.mjs';

const project = fileURLToPath(new URL('../', import.meta.url));
const name = 'Formula Trace localhost';
function fingerprint(pem) {
  const cert = new X509Certificate(pem);
  if (cert.subject !== 'CN=' + name || cert.ca || cert.subjectAltName !== 'DNS:localhost' ||
      !cert.verify(cert.publicKey)) throw Error('Unrecognized previous Formula Trace certificate.');
  return cert.fingerprint256.replaceAll(':', '');
}

export async function installManifest(catalog) {
  const manifest = await readFile(join(project, 'manifest.xml'), 'utf8');
  const identifier = xml=>/<Id>\s*([0-9a-f-]{36})\s*<\/Id>/i.exec(xml)?.[1].toLowerCase();
  const id = identifier(manifest);
  if (!id) throw Error('Missing Formula Trace manifest ID.');
  await mkdir(catalog, {recursive:true});
  const installed = join(catalog, id + '.manifest.xml');
  async function existing(file) {
    try { return await readFile(file,'utf8'); }
    catch (error) { if (error.code!=='ENOENT') throw error; }
  }
  // A Finder sideload normally keeps the original filename. Never register
  // a second copy of it or replace an unrelated file in Excel's catalog.
  const finder = await existing(join(catalog,'manifest.xml'));
  const current = await existing(installed);
  if (finder && identifier(finder)===id) {
    return finder===manifest && current===undefined ? 'ready' : 'review';
  }
  if (current===manifest) return 'ready';
  if (current!==undefined && identifier(current)!==id) return 'review';
  if (current===undefined) {
    await writeFile(installed, manifest, {flag:'wx'});
  } else {
    await writeFile(installed + '.new', manifest, {flag:'wx'});
    await rename(installed + '.new', installed);
  }
  return 'installed';
}

// Inject the native command boundary in tests. Key generation, HTTPS and sideload files are real.
export async function startMac({ userHome = homedir(), port = 3000, run = execFileSync, serveOnly = false,
    install = installManifest, overlay = createMacOverlay(), openSample = true } = {}) {
  const library = join(userHome, 'Library');
  const keychain = join(library, 'Keychains', 'login.keychain-db');
  const state = join(library, 'Application Support', 'Formula Trace');
  const receipt = join(state, 'localhost.cer');
  const catalog = join(library, 'Containers/com.microsoft.Excel/Data/Documents/wef');
  const identity = issuer.createIdentity();
  const current = fingerprint(identity.cert);
  const security = (...args) => run('/usr/bin/security', args, { encoding:'utf8' });
  function removeCertificate(hash) {
    let listed;
    try { listed = security('find-certificate', '-a', '-Z', '-c', name, keychain); }
    catch (error) { if (error.status === 44) return; throw error; }
    if (listed.toUpperCase().includes(hash)) security('delete-certificate', '-t', '-Z', hash, keychain);
  }

  const server = createPaneServer(identity,overlay);
  server.once('close',()=>overlay.close());
  server.listen(port, 'localhost');
  await once(server, 'listening');
  let attemptedTrust = false;
  const cleanup = () => {
    overlay.close();
    if (!attemptedTrust) return;
    removeCertificate(current);
    attemptedTrust = false;
  };
  try {
    await mkdir(state, {recursive:true, mode:0o700});
    let prior;
    try { prior = await readFile(receipt); } catch (error) { if (error.code !== 'ENOENT') throw error; }
    if (prior) removeCertificate(fingerprint(prior));
    await writeFile(receipt + '.new', identity.cert, {mode:0o600});
    await rename(receipt + '.new', receipt);
    console.log('Allow the macOS Keychain request for the Formula Trace localhost certificate.');
    attemptedTrust = true;
    security('add-trusted-cert', '-r', 'trustRoot', '-p', 'ssl', '-s', 'localhost', '-k', keychain, receipt);
    let manifestStatus='skipped';
    if (!serveOnly) {
      try {
        manifestStatus=await install(catalog);
        if (manifestStatus==='review') console.warn('Check for an older or duplicate Formula Trace manifest in '+catalog);
      } catch (error) {
        if (!['EPERM','EACCES'].includes(error.code)) throw error;
        manifestStatus='manual';
        // Respect macOS container protection. A Finder sideload may already be in place.
        console.warn('Excel’s add-in folder is protected. The server is running. If needed, copy manifest.xml with Finder to '+catalog);
      }
      if (openSample) run('/usr/bin/open', ['-a', 'Microsoft Excel', join(project, 'examples/Debt-Model-Mac.xlsx')]);
    }
    return {server, cleanup, manifestStatus};
  } catch (error) {
    server.close();
    try { cleanup(); } catch (failure) { console.error('Certificate cleanup:', failure.message); }
    throw error;
  }
}

if (process.argv[1] && pathToFileURL(resolve(process.argv[1])).href === import.meta.url) {
  try {
    if (process.platform !== 'darwin') throw Error('Open Start Formula Trace.command on a Mac.');
    const args = process.argv.slice(2);
    if (args.length && (args.length !== 1 || args[0] !== '--serve-only')) {
      throw Error('Usage: Start Formula Trace.command [--serve-only]');
    }
    const {cleanup} = await startMac({serveOnly:args.includes('--serve-only')});
    console.log('Select Home → Add-ins → Formula Trace. Keep this window open. Press Control+C to stop.');
    process.once('exit', () => {
      try { cleanup(); } catch (error) { console.error('Certificate cleanup:', error.message); }
    });
    for (const signal of ['SIGINT','SIGTERM','SIGHUP']) process.once(signal, () => process.exit(0));
  } catch (error) {
    console.error(error.code === 'EADDRINUSE' ? 'Port 3000 is in use. Close the previous launcher and retry.' : error.message);
    process.exitCode = 1;
  }
}
