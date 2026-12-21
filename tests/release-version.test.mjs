import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const read = path => readFileSync(new URL('../' + path, import.meta.url), 'utf8');
const { version } = JSON.parse(read('package.json'));

test('the lockfile, pane and help show the package version', () => {
  const lock = JSON.parse(read('package-lock.json'));
  assert.equal(lock.version, version);
  assert.equal(lock.packages[''].version, version);
  for (const path of ['public/index.html', 'public/help.html']) {
    assert.ok(read(path).includes('Formula Trace ' + version + '<'), path);
  }
});

test('both download guides pair the published installer with its checksum', () => {
  const published = read('README.md').match(/Download Formula Trace (\d+\.\d+\.\d+) for Mac/)[1];
  if (published !== version) {
    assert.ok(read('README.md').includes(version + ' source preview'), 'Explain an unreleased version');
  }
  const url = 'https://github.com/noahsilv/exceltracer/releases/download/v' + published + '/Formula-Trace-' + published + '.pkg';
  for (const path of ['README.md', 'installers/README.md']) {
    for (const suffix of [')', '.sha256)']) assert.ok(read(path).includes(url + suffix), path + suffix);
  }
  const line = read('README.md').split('\n').find(row => /^[a-f0-9]{64}  Formula-Trace-/.test(row));
  assert.equal(line?.slice(66), 'Formula-Trace-' + published + '.pkg');
});
