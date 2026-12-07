'use strict';
// Minimal zip reading and rewriting for OOXML packages, with Node's own zlib.
// Rewriting copies every unchanged entry byte for byte (still compressed), so slides, media,
// charts and everything else the editor does not touch stay exactly as they were.
// ZIP64 packages and encrypted entries are refused rather than guessed at.

const fsp = require('node:fs/promises');
const zlib = require('node:zlib');
const { OfficeError } = require('./util.cjs');
const { t } = require('./i18n.cjs');

const MAX_ENTRY_BYTES = 64 * 1024 * 1024;

let crcTable = null;
function crc32(buf) {
  if (!crcTable) {
    crcTable = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      crcTable[n] = c >>> 0;
    }
  }
  let crc = 0xffffffff;
  for (let i = 0; i < buf.length; i++) crc = crcTable[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

function bad(detail) {
  return new OfficeError('INVALID_DOCUMENT', t('deckUnreadable', detail));
}

/**
 * The entries of a zip file, in central-directory order:
 * [{ name, method, flags, crc, compressedSize, size, time, date, raw (compressed bytes), external, internalAttr, versionMadeBy, extra }].
 */
function parse(buf) {
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw bad('no zip directory');
  const count = buf.readUInt16LE(eocd + 10);
  let offset = buf.readUInt32LE(eocd + 16);
  if (count === 0xffff || offset === 0xffffffff) throw bad('ZIP64 is not supported');
  const entries = [];
  for (let n = 0; n < count; n++) {
    if (offset + 46 > buf.length || buf.readUInt32LE(offset) !== 0x02014b50) throw bad('broken directory');
    const versionMadeBy = buf.readUInt16LE(offset + 4);
    const flags = buf.readUInt16LE(offset + 8);
    const method = buf.readUInt16LE(offset + 10);
    const time = buf.readUInt16LE(offset + 12);
    const date = buf.readUInt16LE(offset + 14);
    const crc = buf.readUInt32LE(offset + 16);
    const compressedSize = buf.readUInt32LE(offset + 20);
    const size = buf.readUInt32LE(offset + 24);
    const nameLen = buf.readUInt16LE(offset + 28);
    const extraLen = buf.readUInt16LE(offset + 30);
    const commentLen = buf.readUInt16LE(offset + 32);
    const internalAttr = buf.readUInt16LE(offset + 36);
    const external = buf.readUInt32LE(offset + 38);
    const local = buf.readUInt32LE(offset + 42);
    const nameBytes = buf.subarray(offset + 46, offset + 46 + nameLen);
    offset += 46 + nameLen + extraLen + commentLen;
    if (flags & 1) throw bad('encrypted entries are not supported');
    if (compressedSize === 0xffffffff || size === 0xffffffff || local === 0xffffffff) throw bad('ZIP64 is not supported');
    if (local + 30 > buf.length || buf.readUInt32LE(local) !== 0x04034b50) throw bad('broken entry');
    const dataStart = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    if (dataStart + compressedSize > buf.length) throw bad('truncated entry');
    entries.push({
      name: nameBytes.toString('utf8'), nameBytes, versionMadeBy, flags, method, time, date, crc, compressedSize, size,
      internalAttr, external, raw: buf.subarray(dataStart, dataStart + compressedSize),
    });
  }
  return entries;
}

async function readEntries(file) {
  return parse(await fsp.readFile(file));
}

/** Uncompressed bytes of an entry. */
function inflate(entry) {
  if (entry.size > MAX_ENTRY_BYTES) throw bad(`${entry.name} is too large`);
  if (entry.method === 0) return Buffer.from(entry.raw);
  if (entry.method === 8) return zlib.inflateRawSync(entry.raw, { maxOutputLength: MAX_ENTRY_BYTES });
  throw bad(`unsupported compression in ${entry.name}`);
}

/** Map name -> text for the entries whose name passes `want`. */
function texts(entries, want) {
  const out = new Map();
  for (const entry of entries) if (want(entry.name)) out.set(entry.name, inflate(entry).toString('utf8'));
  return out;
}

/**
 * A new zip: every entry of `entries` in order, with `replace` (name -> Buffer) swapped in.
 * Replaced entries are deflated again; all others are copied as they are.
 */
function build(entries, replace) {
  const locals = [];
  const central = [];
  let offset = 0;
  for (const entry of entries) {
    let { method, crc, compressedSize, size, raw } = entry;
    let flags = entry.flags & ~0x0008; // sizes go in the local header; no data descriptor
    if (replace && replace.has(entry.name)) {
      const data = replace.get(entry.name);
      raw = zlib.deflateRawSync(data, { level: 6 });
      method = 8;
      crc = crc32(data);
      size = data.length;
      compressedSize = raw.length;
    }
    const nameBytes = entry.nameBytes;
    const header = Buffer.alloc(30);
    header.writeUInt32LE(0x04034b50, 0);
    header.writeUInt16LE(20, 4);
    header.writeUInt16LE(flags, 6);
    header.writeUInt16LE(method, 8);
    header.writeUInt16LE(entry.time, 10);
    header.writeUInt16LE(entry.date, 12);
    header.writeUInt32LE(crc, 14);
    header.writeUInt32LE(compressedSize, 18);
    header.writeUInt32LE(size, 22);
    header.writeUInt16LE(nameBytes.length, 26);
    header.writeUInt16LE(0, 28);
    locals.push(header, nameBytes, raw);

    const dir = Buffer.alloc(46);
    dir.writeUInt32LE(0x02014b50, 0);
    dir.writeUInt16LE(entry.versionMadeBy || 20, 4);
    dir.writeUInt16LE(20, 6);
    dir.writeUInt16LE(flags, 8);
    dir.writeUInt16LE(method, 10);
    dir.writeUInt16LE(entry.time, 12);
    dir.writeUInt16LE(entry.date, 14);
    dir.writeUInt32LE(crc, 16);
    dir.writeUInt32LE(compressedSize, 20);
    dir.writeUInt32LE(size, 24);
    dir.writeUInt16LE(nameBytes.length, 28);
    dir.writeUInt16LE(0, 30);
    dir.writeUInt16LE(0, 32);
    dir.writeUInt16LE(0, 34);
    dir.writeUInt16LE(entry.internalAttr || 0, 36);
    dir.writeUInt32LE(entry.external || 0, 38);
    dir.writeUInt32LE(offset, 42);
    central.push(dir, nameBytes);
    offset += 30 + nameBytes.length + raw.length;
    if (offset > 0xfffffff0) throw new OfficeError('INPUT_TOO_LARGE', t('deckTooLarge'));
  }
  const centralSize = central.reduce((n, b) => n + b.length, 0);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(centralSize, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, ...central, end]);
}

module.exports = { crc32, parse, readEntries, inflate, texts, build };
