#!/usr/bin/env node
'use strict';
// Check for new iOfficeAI/OfficeCLI releases, download & verify the bundled platform binaries + notices
// against upstream SHA256SUMS / GitHub asset digests, update node/vendor/officecli.lock.json,
// and optionally bump the patch version & releaseNotes in ghost.json.
//
// Usage:
//   node scripts/update-officecli.cjs --check [--version 1.0.165] [--github-output path]
//   node scripts/update-officecli.cjs --apply [--version 1.0.165] [--bump-patch] [--github-output path]

const { createHash } = require('node:crypto');
const { createReadStream, createWriteStream } = require('node:fs');
const { chmod, mkdir, mkdtemp, readFile, rename, rm, writeFile } = require('node:fs/promises');
const path = require('node:path');
const { Readable } = require('node:stream');
const { pipeline } = require('node:stream/promises');

const REPO = 'iOfficeAI/OfficeCLI';
const ROOT = path.join(__dirname, '..');
const LOCK_PATH = path.join(ROOT, 'node', 'vendor', 'officecli.lock.json');
const VENDOR_DIR = path.join(ROOT, 'node', 'vendor', 'officecli');
const MANIFEST_PATH = path.join(ROOT, 'ghost.json');

// Bundled platforms only (each binary adds about 12 MB to the package). Elsewhere users install
// OfficeCLI themselves and choose it in the plugin settings; Windows on Arm runs the x64 build.
const ASSET_NAMES = [
  'officecli-linux-x64',
  'officecli-mac-arm64',
  'officecli-win-x64.exe',
];

const NOTICE_NAMES = [
  'LICENSE',
  'NOTICE',
  'THIRD-PARTY-NOTICES.txt',
];

function parseArgs(argv) {
  const opts = { check: false, apply: false, bumpPatch: false, version: null, githubOutput: null };
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === '--check') opts.check = true;
    else if (arg === '--apply') opts.apply = true;
    else if (arg === '--bump-patch') opts.bumpPatch = true;
    else if (arg === '--version' && argv[i + 1]) opts.version = argv[++i].replace(/^v/i, '').trim();
    else if (arg === '--github-output' && argv[i + 1]) opts.githubOutput = argv[++i];
    else throw new Error(`Unknown argument: ${arg}`);
  }
  if (!opts.check && !opts.apply) opts.check = true;
  if (opts.version && !/^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$/.test(opts.version)) {
    throw new Error(`Invalid version: ${opts.version}`);
  }
  return opts;
}

function apiHeaders() {
  const headers = {
    Accept: 'application/vnd.github+json',
    'User-Agent': 'cindy-office-kit-updater',
  };
  const token = process.env.OFFICECLI_GITHUB_TOKEN || process.env.GITHUB_TOKEN;
  if (token) headers.Authorization = `Bearer ${token}`;
  return headers;
}

function compareSemver(a, b) {
  const pa = String(a).split('-')[0].split('.').map(Number);
  const pb = String(b).split('-')[0].split('.').map(Number);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const diff = (pa[i] || 0) - (pb[i] || 0);
    if (diff !== 0) return diff;
  }
  return 0;
}

async function sha256File(file) {
  const hash = createHash('sha256');
  for await (const chunk of createReadStream(file)) hash.update(chunk);
  return hash.digest('hex');
}

async function fetchJson(url) {
  const res = await fetch(url, { headers: apiHeaders(), signal: AbortSignal.timeout(30000) });
  if (!res.ok) throw new Error(`HTTP ${res.status} fetching ${url}`);
  return res.json();
}

async function fetchRelease(targetVersion) {
  const url = targetVersion
    ? `https://api.github.com/repos/${REPO}/releases/tags/v${targetVersion}`
    : `https://api.github.com/repos/${REPO}/releases/latest`;
  const data = await fetchJson(url);
  const tag = String(data.tag_name || '');
  const version = tag.replace(/^v/i, '');
  if (!version) throw new Error(`Release tag missing from ${url}`);
  return { tag, version, htmlUrl: data.html_url || `https://github.com/${REPO}/releases/tag/${tag}`, assets: data.assets || [] };
}

function parseSha256Sums(text) {
  const map = new Map();
  for (const line of String(text || '').split(/\r?\n/)) {
    const m = /^\s*([0-9a-fA-F]{64})\s+\*?(.+?)\s*$/.exec(line);
    if (m) map.set(path.basename(m[2]), m[1].toLowerCase());
  }
  return map;
}

async function downloadFile(url, target, mode) {
  const res = await fetch(url, {
    headers: { 'User-Agent': 'cindy-office-kit-updater' },
    signal: AbortSignal.timeout(180000),
  });
  if (!res.ok || !res.body) throw new Error(`HTTP ${res.status} downloading ${url}`);
  await pipeline(Readable.fromWeb(res.body), createWriteStream(target, { mode }));
  await chmod(target, mode);
  return sha256File(target);
}

async function writeGithubOutputs(filePath, pairs) {
  if (!filePath) return;
  const lines = Object.entries(pairs).map(([k, v]) => `${k}=${String(v ?? '').replace(/\r?\n/g, ' ')}`);
  await writeFile(filePath, `${lines.join('\n')}\n`, { flag: 'a' });
}

/** Binaries of platforms no longer bundled are removed, so they do not end up in the package. */
async function removeUnlisted(names) {
  const { readdir } = require('node:fs/promises');
  for (const name of await readdir(VENDOR_DIR).catch(() => [])) {
    if (/^officecli-/.test(name) && !names.includes(name)) await rm(path.join(VENDOR_DIR, name), { force: true });
  }
}

function bumpPatchVersion(version) {
  const m = /^(\d+)\.(\d+)\.(\d+)$/.exec(String(version || ''));
  if (!m) throw new Error(`Cannot bump non-semver version: ${version}`);
  return `${m[1]}.${m[2]}.${Number(m[3]) + 1}`;
}

async function applyUpdate(release, currentLock, bumpPatch) {
  const assetByName = new Map(release.assets.map((a) => [a.name, a]));
  for (const name of ASSET_NAMES) {
    if (!assetByName.has(name)) {
      throw new Error(`Upstream release ${release.tag} is missing required asset ${name}`);
    }
  }

  let expectedSums = new Map();
  const sumsAsset = assetByName.get('SHA256SUMS');
  if (sumsAsset && sumsAsset.browser_download_url) {
    const res = await fetch(sumsAsset.browser_download_url, {
      headers: { 'User-Agent': 'cindy-office-kit-updater' },
      signal: AbortSignal.timeout(30000),
    });
    if (!res.ok) throw new Error(`HTTP ${res.status} fetching SHA256SUMS`);
    expectedSums = parseSha256Sums(await res.text());
  }

  await mkdir(VENDOR_DIR, { recursive: true });
  const stage = await mkdtemp(path.join(VENDOR_DIR, '.update-'));
  try {
    const newAssets = {};
    const newNotices = {};
    const stagedFiles = [];

    for (const name of ASSET_NAMES) {
      const asset = assetByName.get(name);
      const staged = path.join(stage, name);
      const sha = await downloadFile(asset.browser_download_url, staged, 0o755);
      const sumExpected = expectedSums.get(name);
      if (sumExpected && sha !== sumExpected) {
        throw new Error(`${name}: SHA-256 mismatch vs SHA256SUMS (got ${sha}, expected ${sumExpected})`);
      }
      const apiDigest = typeof asset.digest === 'string' && asset.digest.startsWith('sha256:')
        ? asset.digest.slice('sha256:'.length).toLowerCase()
        : null;
      if (apiDigest && sha !== apiDigest) {
        throw new Error(`${name}: SHA-256 mismatch vs GitHub API digest (got ${sha}, expected ${apiDigest})`);
      }
      newAssets[name] = sha;
      stagedFiles.push({ staged, target: path.join(VENDOR_DIR, name) });
    }

    const rawBase = `https://raw.githubusercontent.com/${REPO}/${release.tag}`;
    for (const name of NOTICE_NAMES) {
      const staged = path.join(stage, name);
      const sha = await downloadFile(`${rawBase}/${name}`, staged, 0o644);
      newNotices[name] = sha;
      stagedFiles.push({ staged, target: path.join(VENDOR_DIR, name) });
    }

    for (const { staged, target } of stagedFiles) {
      await rename(staged, target);
    }
    await removeUnlisted(ASSET_NAMES);

    const lock = {
      version: release.version,
      assets: newAssets,
      notices: newNotices,
    };
    await writeFile(LOCK_PATH, `${JSON.stringify(lock, null, 2)}\n`, 'utf8');

    const manifest = JSON.parse(await readFile(MANIFEST_PATH, 'utf8'));
    let pluginVersion = manifest.version;
    if (bumpPatch) {
      pluginVersion = bumpPatchVersion(manifest.version);
      manifest.version = pluginVersion;
      manifest.releaseNotes = `升级内置 OfficeCLI 至 ${release.version}（前版本 ${currentLock.version}）。`;
      await writeFile(MANIFEST_PATH, `${JSON.stringify(manifest, null, 2)}\n`, 'utf8');
    }
    return { pluginVersion, lock };
  } finally {
    await rm(stage, { recursive: true, force: true });
  }
}

async function main() {
  const opts = parseArgs(process.argv.slice(2));
  const currentLock = JSON.parse(await readFile(LOCK_PATH, 'utf8'));
  const manifest = JSON.parse(await readFile(MANIFEST_PATH, 'utf8'));
  const release = await fetchRelease(opts.version);
  const updateAvailable = opts.version
    ? release.version !== currentLock.version
    : compareSemver(release.version, currentLock.version) > 0;

  const summary = {
    current: currentLock.version,
    latest: release.version,
    updateAvailable,
    updated: false,
    pluginVersion: manifest.version,
    releaseUrl: release.htmlUrl,
  };

  if (opts.apply && (updateAvailable || opts.version)) {
    const applied = await applyUpdate(release, currentLock, opts.bumpPatch);
    summary.updated = true;
    summary.pluginVersion = applied.pluginVersion;
  }

  await writeGithubOutputs(opts.githubOutput, {
    current_version: summary.current,
    latest_version: summary.latest,
    update_available: String(summary.updateAvailable),
    updated: String(summary.updated),
    plugin_version: summary.pluginVersion,
    release_url: summary.releaseUrl,
  });

  console.log(JSON.stringify(summary, null, 2));
}

main().catch((error) => {
  console.error(error && error.stack ? error.stack : String(error));
  process.exitCode = 1;
});
