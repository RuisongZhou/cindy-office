'use strict';
// Atomic change sets. A checkpoint replaces the journal only after its rename succeeds.
const fs = require('node:fs/promises');
const path = require('node:path');
const { randomUUID } = require('node:crypto');
const { dirs, homeDir } = require('../paths.cjs');
const { OfficeError } = require('../util.cjs');
const CHUNK = 100000;
const LIMIT = 8 * 1024 * 1024; // per change set, not the accumulated state
const uploads = new Map(), reads = new Map();
const tables = ['deliveries','routes','receipts','inbox','hidden'];
function check(ok) {
  if (!ok) throw new OfficeError('STORAGE_FAILED', 'Invalid Office collaboration data');
}
async function read(file) {
  try { return JSON.parse(await fs.readFile(file, 'utf8')); }
  catch (err) { if (err.code !== 'ENOENT') throw err; }
}
async function write(file, text) {
  const tmp = file + '.' + randomUUID() + '.tmp';
  try {
    await fs.writeFile(tmp, text, { flag: 'wx', mode: 0o600 });
    await fs.rename(tmp, file);
  } finally { await fs.unlink(tmp).catch(() => {}); }
}
function apply(state, changes) {
  for (const [table, key, value] of changes) {
    check(tables.includes(table) && /^[a-f0-9-]{24,36}$/.test(key));
    if (value === null) delete state[table][key];
    else state[table][key] = value;
  }
}
async function restore(dir, store, files) {
  const checkpoint = await read(path.join(dir, 'state.json'));
  const state = checkpoint?.state || await read(path.join(dirs().cache, 'collaboration', store + '.json')) ||
    { protocol: 'office-edit/2', deliveries: {}, routes: {}, receipts: {}, inbox: {}, hidden: {} };
  check(state.protocol === 'office-edit/2');
  for (const name of files) {
    if (checkpoint && name <= checkpoint.through) continue;
    apply(state, await read(path.join(dir, name)));
  }
  return state;
}
async function collaborationStore({ store, op, offset = 0, chunk, end }) {
  check(/^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/.test(store));
  check(Number.isSafeInteger(offset) && offset >= 0);
  const dir = path.join(homeDir(), '.cindy-office-kit', 'collaboration', store);
  const journal = async () => (await fs.readdir(dir)).filter(n => /^[0-9]{12}[.]delta$/.test(n)).sort();
  if (op === 'read') {
    if (!offset) {
      await fs.mkdir(dir, { recursive: true, mode: 0o700 });
      reads.set(store, JSON.stringify(await restore(dir, store, await journal())));
    }
    const text = reads.get(store);
    check(text && offset < text.length);
    const end = offset + CHUNK >= text.length;
    if (end) reads.delete(store);
    return {result: {chunk: text.slice(offset, offset + CHUNK), end}};
  }
  check(op === 'write' && typeof chunk === 'string' && chunk.length > 0 && chunk.length <= CHUNK && offset + chunk.length <= LIMIT);
  const prior = offset ? uploads.get(store) : '';
  check(prior?.length === offset);
  const text = prior + chunk;
  if (!end) { uploads.set(store, text); return {result: {}}; }
  uploads.delete(store);
  const changes = JSON.parse(text);
  apply(Object.fromEntries(tables.map(k => [k, {}])), changes);
  await fs.mkdir(dir, { recursive: true, mode: 0o700 });
  const files = await journal();
  // Keep the latest delta as a sequence marker even after compaction.
  const next = Number(files.at(-1)?.slice(0,12) || 0) + 1;
  const name = String(next).padStart(12,'0') + '.delta';
  if (files.length >= 64) {
    const state = await restore(dir, store, files);
    await write(path.join(dir, 'state.json'), JSON.stringify({through:files.at(-1), state}));
    for (const old of files.slice(0, -1)) await fs.unlink(path.join(dir, old));
  }
  await write(path.join(dir, name), text);
  return {result: {}};
}
module.exports = { collaborationStore };
