'use strict';
// File families, conversion targets and the LibreOffice export filters for each.

const path = require('node:path');

const FAMILY_BY_EXT = {
  '.doc': 'writer', '.docx': 'writer', '.docm': 'writer', '.dot': 'writer', '.dotx': 'writer',
  '.odt': 'writer', '.ott': 'writer', '.rtf': 'writer', '.txt': 'writer', '.wpd': 'writer',
  '.xls': 'calc', '.xlsx': 'calc', '.xlsm': 'calc', '.xlsb': 'calc', '.xlt': 'calc', '.xltx': 'calc',
  '.ods': 'calc', '.ots': 'calc', '.csv': 'calc',
  '.ppt': 'impress', '.pptx': 'impress', '.pptm': 'impress', '.pps': 'impress', '.ppsx': 'impress',
  '.pot': 'impress', '.potx': 'impress', '.odp': 'impress', '.otp': 'impress',
  '.pdf': 'pdf',
};

const FAMILY_LABEL = { writer: 'Word', calc: 'Excel', impress: 'PowerPoint', pdf: 'PDF' };

/** Export filter per family and target format; null means "not offered for this family". */
const CONVERT_FILTERS = {
  writer: {
    pdf: 'pdf:writer_pdf_Export',
    docx: 'docx:MS Word 2007 XML',
    doc: 'doc:MS Word 97',
    odt: 'odt:writer8',
    rtf: 'rtf:Rich Text Format',
    txt: 'txt:Text (encoded):UTF8',
    html: 'html:HTML (StarWriter)',
  },
  calc: {
    pdf: 'pdf:calc_pdf_Export',
    xlsx: 'xlsx:Calc MS Excel 2007 XML',
    xls: 'xls:MS Excel 97',
    ods: 'ods:calc8',
    csv: 'csv',
    html: 'html:HTML (StarCalc)',
  },
  impress: {
    pdf: 'pdf:impress_pdf_Export',
    pptx: 'pptx:Impress MS PowerPoint 2007 XML',
    ppt: 'ppt:MS PowerPoint 97',
    odp: 'odp:impress8',
  },
};

/** Workbook formats that document_recalculate can write, with the filter that keeps macros. */
const RECALC_FILTERS = {
  xlsx: 'xlsx:Calc MS Excel 2007 XML',
  xlsm: 'xlsm:Calc MS Excel 2007 VBA XML',
  ods: 'ods:calc8',
  xls: 'xls:MS Excel 97',
};

function extOf(file) {
  return path.extname(file).toLowerCase();
}

function familyOf(file) {
  return FAMILY_BY_EXT[extOf(file)] || null;
}

function supportedInputs() {
  return Object.keys(FAMILY_BY_EXT).map((e) => e.slice(1));
}

/** CSV filter: comma, double quote, UTF-8, first line 1, keep formatted text; sheet is 1-based or -1 for all. */
function csvFilter(sheetNumber) {
  return `csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,${sheetNumber}`;
}

/** PDF filter used for rendering: spreadsheets export one page per sheet so a page maps to a sheet. */
function renderPdfFilter(family) {
  if (family === 'calc') {
    return 'pdf:calc_pdf_Export:{"SinglePageSheets":{"type":"boolean","value":"true"}}';
  }
  return CONVERT_FILTERS[family].pdf;
}

module.exports = {
  FAMILY_LABEL,
  CONVERT_FILTERS,
  RECALC_FILTERS,
  extOf,
  familyOf,
  supportedInputs,
  csvFilter,
  renderPdfFilter,
};
