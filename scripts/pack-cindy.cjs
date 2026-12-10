#!/usr/bin/env node
'use strict';
// Package the plugin into <id>-<version>.cindy for CI / local release artifacts.
// Mirrors Cindy Forge's package layout and enforces the Cindy plugin limits
// (<= 2048 files, <= 256 MiB unpacked, <= 128 MiB .cindy archive, executable bit 0755 on binaries).
//
// Usage:
//   node scripts/pack-cindy.cjs [--out <path>]

const { spawnSync } = require('node:child_process');
const { createHash } = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');

const ROOT = path.join(__dirname, '..');
const MAX_FILES = 2048;
const MAX_UNPACKED_BYTES = 256 * 1024 * 1024;
const MAX_ARCHIVE_BYTES = 128 * 1024 * 1024;
const MAX_ICON_BYTES = 180 * 1024;

const IGNORE_TOP = new Set(['dist', 'node_modules']);

function parseArgs(argv) {
  let out = null;
  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === '--out' && argv[i + 1]) out = path.resolve(argv[++i]);
    else throw new Error(`Unknown argument: ${argv[i]}`);
  }
  return { out };
}

function readSkillDescription(skillDir) {
  const md = fs.readFileSync(path.join(ROOT, skillDir, 'SKILL.md'), 'utf8');
  const fm = /^---\r?\n([\s\S]*?)\r?\n---/.exec(md);
  if (!fm) return null;
  const line = /^description:\s*(.+)$/m.exec(fm[1]);
  return line ? line[1].trim().replace(/^["']|["']$/g, '') : null;
}

function collectFiles(dir, rel = '', acc = []) {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    if (!rel && (IGNORE_TOP.has(entry.name) || entry.name.startsWith('.'))) continue;
    if (entry.name === '.DS_Store') continue;
    if (!rel && entry.name.endsWith('.cindy')) continue;
    if (entry.name.endsWith('.cindy.sha256')) continue;
    if (entry.name.startsWith('.prepare-') || entry.name.startsWith('.update-')) continue;
    const full = path.join(dir, entry.name);
    const nextRel = rel ? `${rel}/${entry.name}` : entry.name;
    if (entry.isDirectory()) collectFiles(full, nextRel, acc);
    else if (entry.isFile()) acc.push({ full, rel: nextRel, size: fs.statSync(full).size });
  }
  return acc;
}

function main() {
  const { out } = parseArgs(process.argv.slice(2));
  const manifest = JSON.parse(fs.readFileSync(path.join(ROOT, 'ghost.json'), 'utf8'));
  const lock = JSON.parse(fs.readFileSync(path.join(ROOT, 'node', 'vendor', 'officecli.lock.json'), 'utf8'));

  // 1. Verify icon size
  if (manifest.icon) {
    const iconSize = fs.statSync(path.join(ROOT, manifest.icon)).size;
    if (iconSize > MAX_ICON_BYTES) {
      throw new Error(`Icon ${manifest.icon} is ${iconSize} bytes (limit ${MAX_ICON_BYTES})`);
    }
  }

  // 2. Verify skill descriptions match SKILL.md frontmatter
  for (const item of (manifest.skill && manifest.skill.items) || []) {
    const actual = readSkillDescription(item.dir);
    if (actual !== item.description) {
      throw new Error(`Skill ${item.dir} description mismatch between ghost.json and SKILL.md`);
    }
  }

  // 3. Verify bundled OfficeCLI binaries exist and have executable permissions
  for (const name of Object.keys(lock.assets || {})) {
    const file = path.join(ROOT, 'node', 'vendor', 'officecli', name);
    if (!fs.existsSync(file)) {
      throw new Error(`Missing bundled binary ${file}. Run: node scripts/prepare-officecli.cjs`);
    }
    if (process.platform !== 'win32') fs.chmodSync(file, 0o755);
  }
  for (const name of Object.keys(lock.notices || {})) {
    const file = path.join(ROOT, 'node', 'vendor', 'officecli', name);
    if (!fs.existsSync(file)) {
      throw new Error(`Missing notice file ${file}. Run: node scripts/prepare-officecli.cjs`);
    }
  }

  // 4. Collect files and enforce unpacked limits
  const files = collectFiles(ROOT).sort((a, b) => a.rel.localeCompare(b.rel));
  const totalUnpacked = files.reduce((sum, f) => sum + f.size, 0);
  if (files.length > MAX_FILES) throw new Error(`Too many files: ${files.length} (limit ${MAX_FILES})`);
  if (totalUnpacked > MAX_UNPACKED_BYTES) {
    throw new Error(`Unpacked size ${(totalUnpacked / 1024 / 1024).toFixed(1)} MiB exceeds 256 MiB limit`);
  }

  const archivePath = out || path.join(ROOT, `${manifest.id}-${manifest.version}.cindy`);
  fs.mkdirSync(path.dirname(archivePath), { recursive: true });
  if (fs.existsSync(archivePath)) fs.rmSync(archivePath);

  // 5. Pack with system zip (preserves Unix executable permissions)
  const list = files.map((f) => f.rel).join('\n');
  const res = spawnSync('zip', ['-9', '-q', archivePath, '-@'], {
    cwd: ROOT,
    input: list,
    encoding: 'utf8',
  });
  if (res.status !== 0) {
    throw new Error(`zip failed (${res.status}): ${res.stderr || res.stdout}`);
  }

  const archiveSize = fs.statSync(archivePath).size;
  if (archiveSize > MAX_ARCHIVE_BYTES) {
    fs.rmSync(archivePath, { force: true });
    throw new Error(`Archive size ${(archiveSize / 1024 / 1024).toFixed(1)} MiB exceeds 128 MiB limit`);
  }

  const sha = createHash('sha256').update(fs.readFileSync(archivePath)).digest('hex');
  const shaPath = `${archivePath}.sha256`;
  fs.writeFileSync(shaPath, `${sha}  ${path.basename(archivePath)}\n`, 'utf8');

  console.log(JSON.stringify({
    archive: archivePath,
    sha256File: shaPath,
    sha256: sha,
    files: files.length,
    unpackedMiB: Number((totalUnpacked / 1024 / 1024).toFixed(2)),
    archiveMiB: Number((archiveSize / 1024 / 1024).toFixed(2)),
    officecliVersion: lock.version,
    pluginVersion: manifest.version,
  }, null, 2));
}

main();
