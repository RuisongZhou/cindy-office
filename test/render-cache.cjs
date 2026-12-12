'use strict';
// Exercise the render snapshot and hash path without starting an Office application.
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const fsp = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const root = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'office-render-')));
Object.assign(process.env, { HOME: root, USERPROFILE: root, LOCALAPPDATA: root, TMPDIR: root, TMP: root, TEMP: root });
const { stageRenderSource } = require('../node/lib/ops/shared.cjs');
const { verifyRecordedFile } = require('../node/lib/paths.cjs');
const { sha256File } = require('../node/lib/util.cjs');

async function run() {
  const record = { name: 'large.pptx', root, path: path.join(root, 'large.pptx') };
  const input = Buffer.alloc(16 * 1024 ** 2, 42);
  fs.writeFileSync(record.path, input);
  const digest = () => crypto.createHash('sha256').update(input).digest('hex');
  const expected = digest();
  const stage = () => stageRenderSource(verifyRecordedFile(record), 'impress', record.name);
  const source = await stage();
  let scans = 0;
  const open = fsp.open;
  fsp.open = async (file, ...args) => {
    const handle = await open(file, ...args);
    if (file === source.path) {
      const stream = handle.createReadStream.bind(handle);
      handle.createReadStream = (...options) => { scans++; return stream(...options); };
    }
    return handle;
  };
  try {
    const start = performance.now();
    for (let page = 0; page < 12; page++) {
      const snapshot = await stage();
      const hashes = await Promise.all(Array.from({ length: 4 }, () => sha256File(snapshot.path)));
      assert(hashes.every(hash => hash === expected));
    }
    console.log(JSON.stringify({ scans, ms: Math.round(performance.now() - start) }));
    assert.equal(scans, 1);
    input[0]++;
    fs.writeFileSync(record.path, input);
    const next = await stage();
    assert.notEqual(next.path, source.path);
    assert.equal(await sha256File(next.path), digest());
  } finally { fsp.open = open; }
}
run().finally(() => fs.rmSync(root, { recursive: true, force: true }));
