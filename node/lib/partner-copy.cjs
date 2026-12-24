'use strict';
// Device Sync can save a full Office file in our own storage. Only a new, writable
// source-task call can mirror that file beside the original. Both use the editor queue.
const fs = require('node:fs/promises');
const path = require('node:path');
const crypto = require('node:crypto');
const { OfficeError, randomId, removeQuietly, sha256Handle } = require('./util.cjs');
const { t } = require('./i18n.cjs');
const { partnerFolder, realpath, isPartnerFile, verifyEditedTarget, verifyRecordedFile,
  currentRecordedFile, statRecordedPath, withRecordedFile, sameFile } = require('./paths.cjs');

function conflict() { throw new OfficeError('VERSION_CONFLICT', t('editorVersionConflict')); }
function identity(record) {
  const { stat } = verifyRecordedFile(record);
  return crypto.createHash('sha256').update(JSON.stringify([
    record.path, stat.dev, stat.ino, stat.size, stat.mtimeMs, stat.ctimeMs,
  ])).digest('hex');
}
function privateAccess(record, access) {
  if (!access?.partnerCopy) return false;
  if (access.sessionId !== record.sessionId || access.partnerCopy !== identity(record)) conflict();
  return true;
}
function checkBase(record, partner) {
  const { target, prior, source } = partner;
  verifyEditedTarget({ ...record, partner: null }, target);
  if (identity(record) !== source || realpath(path.dirname(target)) !== path.dirname(target)) conflict();
  if (prior ? !sameFile(verifyRecordedFile(record, target).stat, prior) : statRecordedPath(target, record.name)) conflict();
}
async function plan(record, access, proposed, current) {
  if (!privateAccess(record, access) && !record.partner) return { target: proposed };
  const partner = record.partner || { target: proposed, source: access.partnerCopy,
    prior: proposed === current.file ? current.stat : null };
  checkBase(record, partner);
  const dir = partnerFolder(record);
  for (const folder of [path.dirname(path.dirname(dir)), path.dirname(dir), dir]) {
    try { await fs.mkdir(folder, { mode: 0o700 }); } catch (e) { if (e.code !== 'EEXIST') throw e; }
    if (realpath(folder) !== folder) conflict();
  }
  const target = path.join(dir, path.basename(partner.target));
  if (target === record.path || target === partner.target) conflict();
  return { target, partner };
}
function display(record, target) {
  return isPartnerFile(record, target) ? 'Office · ' + path.basename(target) : path.relative(record.root, target);
}
async function publish(record, access, update) {
  const p = record.partner;
  if (!p) return {};
  if (access?.local !== true || access.readOnly !== false || access.archived || access.sessionId !== record.sessionId ||
      realpath(access.workdir || '') !== record.root) throw new OfficeError('READ_ONLY', t('deckReadOnly'));
  const file = currentRecordedFile(record);
  if (!isPartnerFile(record, file.path)) conflict();
  const { target } = p;
  verifyEditedTarget({ ...record, partner: null }, target);
  if (identity(record) !== p.source) conflict();
  // A restart after rename but before the index update is safe to finish by content.
  const exists = statRecordedPath(target, record.name);
  const matches = exists && await withRecordedFile(verifyRecordedFile(record, target), sha256Handle) ===
    await withRecordedFile(file, sha256Handle);
  if (!matches) {
    checkBase(record, p);
    const tmp = path.join(path.dirname(target), '.office-' + randomId(10) + '.tmp');
    try {
      const bytes = await withRecordedFile(file, h => h.readFile());
      await fs.writeFile(tmp, bytes, { flag: 'wx', mode: 0o600 });
      checkBase(record, p);
      if (!sameFile(currentRecordedFile(record).stat, file.stat)) conflict();
      if (p.prior) await fs.rename(tmp, target);
      else await fs.link(tmp, target);
    } finally { await removeQuietly(tmp); }
  }
  const { stat } = verifyRecordedFile(record, target);
  const editDisplay = path.relative(record.root, target);
  await update({ partner: null, editPath: target, editDisplay, mtimeMs: stat.mtimeMs, size: stat.size });
  await removeQuietly(file.path);
  return { published: true, editing: editDisplay };
}
module.exports = { identity, privateAccess, plan, display, publish, checkBase };
