// A setup creates one non-CA leaf. Its public receipt is also the recovery
// record for interrupted setup. Only the native app can access the private key.
import { execFileSync } from 'node:child_process';
import { createPrivateKey, X509Certificate } from 'node:crypto';
import { lstat, mkdir, readFile, unlink, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import issuer from '../portable/certificate.cjs';

const subject = 'Formula Trace for Excel localhost';
const day = 86_400_000;
export const failure = code => Object.assign(new Error(code), {code});
export const directFolder = home => join(home, 'Library', 'Application Support', 'Formula Trace', 'Direct');

export function inspectLeaf(pem) {
  let leaf;
  try { leaf = new X509Certificate(pem); } catch { throw failure('receipt'); }
  if (leaf.subject !== 'CN=' + subject || leaf.issuer !== leaf.subject || leaf.ca ||
      !leaf.verify(leaf.publicKey) || leaf.subjectAltName !== 'DNS:localhost' ||
      leaf.keyUsage?.join() !== '1.3.6.1.5.5.7.3.1' ||
      leaf.validToDate - leaf.validFromDate > 366 * day ||
      leaf.toString().trim() !== pem.replaceAll('\r\n','\n').trim()) throw failure('receipt');
  return {leaf, hash:leaf.fingerprint256.replaceAll(':', '')};
}

async function checked(path, directory = false) {
  let entry;
  try { entry = await lstat(path); }
  catch (e) { if (e.code === 'ENOENT') return false; throw e; }
  if (entry.uid !== process.getuid() || (directory ? !entry.isDirectory() :
      !entry.isFile() || entry.nlink !== 1 || entry.size > 8192)) throw failure('receipt');
  return true;
}

export function macTrust(home, run = execFileSync) {
  const chain = join(home, 'Library/Keychains/login.keychain-db');
  const security = (...args) => run('/usr/bin/security', args,
    {encoding:'utf8', stdio:['ignore','pipe','pipe'], timeout:120_000});
  const verify = file => {
    try { security('verify-cert','-c',file,'-p','ssl','-n','localhost','-L','-q'); return true; }
    catch { return false; }
  };
  function present(hash) {
    let matches;
    try { matches = security('find-certificate','-a','-Z','-c',subject,chain); }
    catch (e) { if (e.status === 44) return false; throw e; }
    return matches.toUpperCase().split(/\r?\n/).some(row=>row.trim() === 'SHA-256 HASH: '+hash);
  }
  return {
    verify,
    approve(file) {
      security('add-trusted-cert','-r','trustRoot','-p','ssl','-s','localhost','-k',chain,file);
    },
    revoke(file,hash) {
      // Never match by name alone or touch the portable launcher's receipt.
      if (present(hash)) security('delete-certificate','-t','-Z',hash,chain);
      else if (verify(file)) security('remove-trusted-cert',file);
      if (present(hash) || verify(file)) throw failure('cleanup');
    }
  };
}

// Only explicit setup may enroll a certificate. Quiet startup is read-only,
// including if the Keychain is locked, trust was revoked or the cert expired.
export function profile({home, vault, trust = macTrust(home), now = Date.now}) {
  const dir = directFolder(home), file = join(dir, 'localhost.cer');
  async function read() {
    if (!(await checked(join(dir,'..'),true)) || !(await checked(dir,true)) || !(await checked(file))) return;
    const cert = await readFile(file, 'utf8');
    return {cert,...inspectLeaf(cert)};
  }
  async function discard(record) {
    if (!record) return;
    try {
      // Keep the public receipt if either step fails, for a precise retry.
      await trust.revoke(file,record.hash);
      await vault('drop',record.hash);
      await unlink(file);
    } catch { throw failure('cleanup'); }
  }
  async function open({setup = false, renew = false} = {}) {
    let current = await read(), createdKey;
    if (current && setup && renew) {
      await discard(current);
      current = undefined;
    }
    if (!current) {
      if (!setup) throw failure('setup');
      await mkdir(dir, {mode:0o700, recursive:true});
      await checked(join(dir,'..'),true);
      await checked(dir,true);
      const {key,cert} = issuer.createIdentity({managed:true});
      current = {cert,...inspectLeaf(cert)};
      await writeFile(file,cert,{flag:'wx',mode:0o600,flush:true});
      try {
        await vault('put',current.hash,key);
        // Use the key we just enrolled for this session. Reading it back
        // immediately can generate another OS prompt during setup.
        createdKey = key;
        await trust.approve(file);
        if (!await trust.verify(file)) throw failure('trust');
      } catch (e) {
        await discard(current);
        throw failure(e.code === 'vault' ? 'vault' : 'trust');
      }
    } else {
      if (now() >= current.leaf.validToDate.getTime()) throw failure('expired');
      if (now() < current.leaf.validFromDate.getTime()) throw failure('clock');
      if (!await trust.verify(file)) throw failure('untrusted');
    }
    const key = createdKey ?? await vault('get',current.hash);
    try {
      if (!current.leaf.checkPrivateKey(createPrivateKey(key))) throw failure('vault');
    } catch { throw failure('vault'); }
    return {key, cert:current.cert, expires:current.leaf.validToDate.toISOString().slice(0,10)};
  }
  return {open, remove:async()=>discard(await read())};
}
