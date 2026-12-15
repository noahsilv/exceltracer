import { createHash, randomUUID } from 'node:crypto';
import { lstat, mkdir, readFile, rename, unlink, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { directFolder } from './mac-identity.mjs';

// Only a file created by this setup may be removed by it. Finder copies,
// older installs and files edited after setup remain under user control.
const id = '030c881e-c1db-4256-b653-21a708cec84d';
const digest = data => createHash('sha256').update(data).digest('hex');
const ours = xml => /<Id>\s*([0-9a-f-]{36})\s*<\/Id>/i.exec(xml)?.[1].toLowerCase() === id;
const readOptional = async file => {
  try {
    const meta = await lstat(file);
    if (!meta.isFile() || meta.nlink !== 1 || meta.size > 65536) throw Error('review');
    return await readFile(file,'utf8');
  } catch (e) { if (e.code !== 'ENOENT') throw e; }
};

export async function catalog(home, operation) {
  const folder = join(home,'Library/Containers/com.microsoft.Excel/Data/Documents/wef');
  const auto = join(folder,id+'.manifest.xml');
  const marker = join(directFolder(home),'manifest.receipt');
  async function receipt(data) {
    const entry = await lstat(auto, {bigint:true});
    if (!entry.isFile() || entry.nlink !== 1n || entry.uid !== BigInt(process.getuid())) throw Error('review');
    return [entry.dev,entry.ino,entry.birthtimeNs,digest(data)].join(':');
  }
  async function record(file,value) {
    const next = file+'.'+randomUUID();
    await writeFile(next,value,{mode:0o600,flag:'wx'});
    await rename(next,file);
  }
  const guide = join(directFolder(home),'catalog.status');
  const manual = join(folder,'manifest.xml');
  async function status() {
    try {
      const saved = await readOptional(guide);
      return ['existing','installed','ready','manual','review'].includes(saved) ? saved : 'manual';
    } catch { return 'review'; }
  }
  if (operation === 'status') return status();
  try {
    const manifest = await readFile(new URL('../manifest.xml',import.meta.url),'utf8');
    if (!ours(manifest)) return 'review';
    if (operation === 'remove') {
      const prior = await status(), owned = await readOptional(marker);
      const saved = await readOptional(guide);
      if (!owned) {
        if (saved) await unlink(guide);
        return saved && ['manual','existing','review'].includes(prior) ? 'kept' : 'removed';
      }
      let kept = false;
      try {
        if (!(await lstat(folder)).isDirectory()) return 'kept';
        const actual = await readOptional(auto);
        if (actual !== undefined && (!ours(actual) || await receipt(actual) !== owned)) return 'kept';
        if (actual !== undefined) await unlink(auto);
        kept = ours(await readOptional(manual) || '');
      } catch (e) { if (e.code !== 'ENOENT') throw e; }
      await unlink(marker);
      if (saved) await unlink(guide);
      return kept ? 'kept' : 'removed';
    }
    if (operation !== 'install') throw Error('Invalid operation');
    async function register() {
      try {
        await mkdir(folder,{recursive:true});
        if (!(await lstat(folder)).isDirectory()) return 'review';
        const finder = await readOptional(manual), existing = await readOptional(auto);
        if (finder && ours(finder)) return finder === manifest && existing === undefined ? 'existing' : 'review';
        if (existing !== undefined) {
          if (existing !== manifest) return 'review';
          return (await readOptional(marker)) === await receipt(manifest) ? 'ready' : 'existing';
        }
        await writeFile(auto,manifest,{mode:0o600,flag:'wx'});
        await record(marker,await receipt(manifest));
        return 'installed';
      } catch (e) { return ['EACCES','EPERM'].includes(e.code) ? 'manual' : 'review'; }
    }
    const result = await register();
    // Stored for display only, so login never accesses Excel's container.
    await record(guide,result);
    return result;
  } catch (e) {
    if (operation === 'remove') return 'kept';
    return 'review';
  }
}
