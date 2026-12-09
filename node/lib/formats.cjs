'use strict';
// Modern Office file families and supported conversion / recalculation targets.

const path = require('node:path');

const FAMILY_BY_EXT = {
  '.docx': 'writer', '.docm': 'writer', '.dotx': 'writer', '.doc': 'writer', '.rtf': 'writer',
  '.xlsx': 'calc', '.xlsm': 'calc', '.xltx': 'calc', '.xls': 'calc', '.xlsb': 'calc',
  '.pptx': 'impress', '.pptm': 'impress', '.potx': 'impress', '.ppsx': 'impress', '.ppt': 'impress',
  '.pdf': 'pdf',
};

const MODERN_OFFICE_EXTS = new Set(['.docx', '.xlsx', '.pptx']);

const FAMILY_LABEL = { writer: 'Word', calc: 'Excel', impress: 'PowerPoint', pdf: 'PDF' };

/** Allowed target formats per family for document_convert. */
const CONVERT_TARGETS = {
  writer: ['pdf', 'docx', 'doc', 'rtf', 'html'],
  calc: ['pdf', 'xlsx', 'xlsm', 'xls', 'html'],
  impress: ['pdf', 'pptx', 'ppt', 'html', 'svg'],
};

/** Workbook formats that document_recalculate can write. */
const RECALC_TARGETS = ['xlsx', 'xlsm', 'xls'];

function extOf(file) {
  return path.extname(file).toLowerCase();
}

function familyOf(file) {
  return FAMILY_BY_EXT[extOf(file)] || null;
}

function isModernOffice(file) {
  return MODERN_OFFICE_EXTS.has(extOf(file));
}

function supportedInputs() {
  return Object.keys(FAMILY_BY_EXT).map((e) => e.slice(1));
}

module.exports = {
  FAMILY_LABEL,
  CONVERT_TARGETS,
  RECALC_TARGETS,
  extOf,
  familyOf,
  isModernOffice,
  supportedInputs,
};
