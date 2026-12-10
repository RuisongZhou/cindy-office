'use strict';

// Maintainer-only build step. The installed plugin uses these files offline.
const { createHash } = require('node:crypto');
const { createReadStream, createWriteStream } = require('node:fs');
const { chmod, lstat, mkdir, mkdtemp, readdir, rename, rm } = require('node:fs/promises');
const path = require('node:path');
const { Readable } = require('node:stream');
const { pipeline } = require('node:stream/promises');
const { version, assets, notices } = require('../node/vendor/officecli.lock.json');

const output = path.join(__dirname, '..', 'node', 'vendor', 'officecli');
const release = `https://github.com/iOfficeAI/OfficeCLI/releases/download/v${version}`;
const source = `https://raw.githubusercontent.com/iOfficeAI/OfficeCLI/v${version}`;

async function matches(file, expected) {
  try {
    if (!(await lstat(file)).isFile()) return false;
  } catch (error) {
    if (error.code === 'ENOENT') return false;
    throw error;
  }
  const hash = createHash('sha256');
  for await (const chunk of createReadStream(file)) hash.update(chunk);
  return hash.digest('hex') === expected;
}

async function prepare() {
  await mkdir(output, { recursive: true });
  const stage = await mkdtemp(path.join(output, '.prepare-'));
  try {
    const files = [
      ...Object.entries(assets).map(([name, sha]) => ({ name, sha, base: release, mode: 0o755 })),
      ...Object.entries(notices).map(([name, sha]) => ({ name, sha, base: source, mode: 0o644 })),
    ];
    const results = await Promise.allSettled(files.map(async ({ name, sha, base, mode }) => {
      const target = path.join(output, name);
      if (await matches(target, sha)) {
        await chmod(target, mode);
        return null;
      }
      const response = await fetch(`${base}/${name}`, { signal: AbortSignal.timeout(180000) });
      if (!response.ok || !response.body) throw new Error(`${name}: HTTP ${response.status}`);
      const staged = path.join(stage, name);
      await pipeline(Readable.fromWeb(response.body), createWriteStream(staged, { mode }));
      if (!await matches(staged, sha)) throw new Error(`${name}: SHA-256 mismatch`);
      await chmod(staged, mode);
      return { staged, target };
    }));
    const failures = results.filter((item) => item.status === 'rejected');
    if (failures.length) throw new AggregateError(failures.map((item) => item.reason), 'OfficeCLI preparation failed');
    for (const { value } of results) if (value) await rename(value.staged, value.target);
    // Binaries of platforms no longer bundled would otherwise still be packed.
    for (const name of await readdir(output)) {
      if (/^officecli-/.test(name) && !Object.hasOwn(assets, name)) await rm(path.join(output, name), { force: true });
    }
    console.log(`OfficeCLI ${version}: verified ${files.length} files in ${output}`);
  } finally {
    await rm(stage, { recursive: true, force: true });
  }
}

prepare().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
