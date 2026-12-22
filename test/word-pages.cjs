'use strict';
// Browser test of the Word page view: paper sizes, page breaks, page numbers, zoom, and saving
// edits from anywhere in a long document. Needs playwright-core and Chrome:
//   NODE_PATH=<directory containing playwright-core> node test/word-pages.cjs [screenshot folder]
// CHROME_PATH picks another Chromium, such as the version inside Cindy.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const zip = require('../node/lib/zip.cjs');
const editorTab = require('./editor-tab.cjs');

const shots = process.argv[2];
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const TEXT = '各部门应当明确责任分工，按照既定时间表推进工作；同时要加强沟通，及时反馈执行过程中遇到的困难。从2023年到2025年，系统的平均响应时间由320ms下降到85ms。';
const p = (text, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${text.startsWith('<') ? text : `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`}</w:p>`;
const paper = (w, h, extra = '', type = '') => `<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ''}<w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>${extra}</w:sectPr>`;
const A4 = [11906, 16838];
const GRID = '<w:docGrid w:type="lines" w:linePitch="312"/>';
const long = (n) => Array.from({ length: n }, (_, i) => p(`${i + 1}号 ${TEXT}`)).join('');

function table(rows) {
  const cell = (text) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${p(text)}</w:tc>`;
  return `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${
    Array.from({ length: rows }, (_, r) => `<w:tr>${r ? '' : '<w:trPr><w:tblHeader/></w:trPr>'}${cell(r ? `行${r}` : '表头')}${cell('内容')}</w:tr>`).join('')}</w:tbl>`;
}

/** The fixture with another body, so its styles and package parts stay real. */
function document(file, body) {
  const entries = zip.parse(fs.readFileSync(path.join(__dirname, 'fixtures', 'sample-report.docx')));
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>${body}</w:body></w:document>`;
  fs.writeFileSync(file, zip.build(entries, new Map([['word/document.xml', Buffer.from(xml)]])));
}

(async () => {
  const sandbox = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'office-kit-pages-')));
  for (const dir of ['home/work', 'tmp']) fs.mkdirSync(path.join(sandbox, dir), { recursive: true });
  const { page, errors, openFile, close, version } = await editorTab(sandbox);
  const ok = (label) => console.log(`ok   ${label}`);
  const shot = async (name) => { if (shots) { fs.mkdirSync(shots, { recursive: true }); await page.screenshot({ path: path.join(shots, `${name}.png`) }); } };
  const show = async (name, body) => {
    const file = path.join(sandbox, 'home/work', name);
    document(file, body);
    await openFile(file);
    await page.waitForFunction((n) => document.querySelector('#docs option:checked')?.textContent === n && document.querySelector('.de-sheet'), name);
    await page.waitForTimeout(300);
    return file;
  };
  const label = () => page.locator('.de-unit-title').innerText();
  const pages = () => page.locator('.de-sheet').count();
  /** Sheets as drawn, and the page (from 0) each paragraph's lines are on. */
  const layout = () => page.evaluate(() => {
    const sheets = [...document.querySelectorAll('.de-sheet')].map((el) => el.getBoundingClientRect());
    const on = (r) => sheets.findIndex((s) => r.top >= s.top - 1 && r.bottom <= s.bottom + 1);
    const lines = {};
    for (const row of document.querySelectorAll('.de-pw')) {
      lines[row.dataset.itemId] = [...new Set([...row.querySelector('.de-t').getClientRects()].map(on))];
    }
    return { sheets: sheets.map((s) => ({ width: s.width, height: s.height })), lines };
  });
  try {
    // ---- paper
    for (const [name, w, h, title] of [['a4', ...A4, 'A4'], ['a5', 8391, 11906, 'A5'], ['letter', 12240, 15840, 'Letter'], ['wide', 16838, 11906, 'A4 横向'], ['odd', 9000, 9000, '159 × 159 mm']]) {
      await show(`${name}.docx`, long(20) + p(TEXT.repeat(45)) + paper(w, h, GRID));
      const { sheets, lines } = await layout();
      assert(sheets.length > 1, `${name}: several pages`);
      for (const s of sheets) assert(Math.abs(s.height / s.width - h / w) < 0.01, `${name}: the sheet has the paper's proportions`);
      assert.equal(await label(), `${title} · ${sheets.length} 页`);
      assert(!Object.values(lines).flat().includes(-1), `${name}: every line is on a sheet`);
      assert(Object.values(lines).some((on) => on.length > 1), `${name}: a long paragraph goes on over several pages`);
    }
    ok('paper of any size, with lines that never fall between two sheets');

    // ---- the same breaks at every width
    await show('width.docx', long(40) + paper(...A4, GRID));
    const narrow = (await layout()).lines;
    await shot('1-a4');
    await page.setViewportSize({ width: 1000, height: 820 });
    await page.waitForTimeout(300);
    assert.deepEqual((await layout()).lines, narrow);
    await page.setViewportSize({ width: 460, height: 820 });
    await page.waitForTimeout(300);
    ok('pages break in the same places at every sidebar width');

    // ---- page numbers and zoom
    const count = await pages();
    assert.equal(await page.locator('#pageSelect option').count(), count);
    await page.locator('#next').click();
    await page.waitForFunction(() => document.querySelector('#pageSelect').selectedOptions[0].textContent.startsWith('2 / '));
    await page.selectOption('#pageSelect', `page:${count - 1}`);
    await page.waitForFunction(() => document.querySelector('#next').disabled);
    await page.selectOption('#pageSelect', 'page:1');
    const width = (await layout()).sheets[0].width;
    await page.locator('#zoomIn').click();
    await page.waitForTimeout(300);
    assert(Math.abs((await layout()).sheets[0].width / width - 1.25) < 0.01);
    assert.match(await page.locator('#pageSelect option:checked').innerText(), /^2 \//, 'zooming stays on the page');
    await page.locator('#zoomFit').click();
    // Several small pages fit in a tall view: the arrows still visit every one, both ways.
    await show('small.docx', long(20) + paper(11906, 5000));
    await page.setViewportSize({ width: 460, height: 1300 });
    await page.waitForTimeout(300);
    const small = await pages();
    const shown = async () => parseInt(await page.locator('#pageSelect option:checked').innerText(), 10);
    for (let i = 2; i <= small; i++) { await page.locator('#next').click(); await page.waitForTimeout(60); assert.equal(await shown(), i); }
    for (let i = small - 1; i >= 1; i--) { await page.locator('#prev').click(); await page.waitForTimeout(60); assert.equal(await shown(), i); }
    await page.setViewportSize({ width: 460, height: 820 });
    await show('width.docx', long(40) + paper(...A4, GRID));
    ok('page list, arrows and zoom');

    // ---- the AI's part of the document is named by its pages, not by paragraph numbers
    await page.selectOption('#pageSelect', 'page:0');
    assert.equal(await page.locator('.de-ai-scope').innerText(), '');
    await page.locator('.de-ai-head .de-primary').click();
    const title = page.locator('[data-role="ask-title"]');
    assert.match(await title.innerText(), /^AI 修改 · 第 1(–\d+)? 页附近$/);
    const near = await title.innerText();
    await page.selectOption('#pageSelect', `page:${count - 1}`);
    await page.waitForFunction((t) => document.querySelector('[data-role="ask-title"]').textContent !== t, near);
    assert((await title.innerText()).includes(`${count} 页附近`));
    await shot('3-ask');
    await page.locator('.de-ai .de-ghost').click();
    await page.selectOption('#pageSelect', 'page:0');
    ok('an AI request names the pages it is about and follows the view');

    // ---- typing
    const first = page.locator('.de-pw[data-item-id="p1"] .de-t');
    await first.fill(TEXT.repeat(20));
    await page.waitForFunction((n) => document.querySelectorAll('.de-sheet').length > n, count);
    assert(!Object.values((await layout()).lines).flat().includes(-1));
    await page.locator('.de-toolbar-actions .de-ghost').click();
    await page.waitForFunction((n) => document.querySelectorAll('.de-sheet').length === n, count);
    ok('typing moves the text after it to the next pages');

    // ---- breaks, sections, tables
    await show('sections.docx', p('甲') + p('<w:r><w:t>乙</w:t></w:r><w:r><w:br w:type="page"/></w:r>') + p('丙') + p('丁', '<w:pageBreakBefore/>')
      + p('', paper(...A4)) + p('戊', paper(...A4, '', 'continuous')) + p('己', paper(16838, 11906)) + p('庚') + table(60) + paper(...A4));
    const { sheets, lines } = await layout();
    const at = (id) => lines[id][0];
    assert.deepEqual([at('p1'), at('p2'), at('p3'), at('p4')], [0, 0, 1, 2], 'page breaks');
    assert.equal(at('p6'), 2, 'a continuous section stays on the page');
    assert.equal(at('p7'), 3, 'a landscape section starts a page');
    assert(sheets[3].width > sheets[3].height && sheets[2].width < sheets[2].height);
    assert.equal(at('p8'), 4);
    const rows = await page.evaluate(() => {
      const list = [...document.querySelectorAll('.de-sheet')].map((el) => el.getBoundingClientRect());
      return new Set([...document.querySelectorAll('.de-tbl tbody tr')].map((tr) => {
        const r = tr.getBoundingClientRect();
        return list.findIndex((s) => r.top >= s.top && r.top <= s.bottom);
      })).size;
    });
    assert(rows > 1, 'the table goes on over several pages');
    assert.equal(await page.locator('.de-tbl thead tr').count(), 1);
    await shot('2-table');
    ok('page breaks, continuous and landscape sections, tables over several pages');

    // ---- one save for edits far apart
    const file = await show('long.docx', long(460) + paper(...A4, GRID));
    assert.equal(await page.locator('.de-pw').count(), 460, 'the whole document is there');
    await page.locator('.de-pw[data-item-id="p2"] .de-t').fill('FirstEdit');
    await page.locator('.de-pw[data-item-id="p450"] .de-t').fill('FarEdit');
    const top = await page.locator('.de-workspace').evaluate((el) => el.scrollTop);
    await page.locator('.de-toolbar .de-primary').click();
    await page.waitForFunction(() => !document.querySelector('.is-dirty') && !document.querySelector('#docEditor').inert && !document.querySelector('#undo').disabled);
    const copy = file.replace(/\.docx$/, '.edited.docx');
    const saved = () => zip.inflate(zip.parse(fs.readFileSync(copy)).find((e) => e.name === 'word/document.xml')).toString();
    assert(saved().includes('FirstEdit') && saved().includes('FarEdit'));
    assert(Math.abs(await page.locator('.de-workspace').evaluate((el) => el.scrollTop) - top) < 40, 'saving keeps the place');
    await page.locator('#undo').click();
    await page.waitForFunction(() => document.querySelector('#undo').disabled && !document.querySelector('#docEditor').inert);
    assert(!saved().includes('FirstEdit') && !saved().includes('FarEdit'), 'and one undo takes both back');
    ok('edits anywhere in a long document save and undo together');

    // ---- a long document shared from a computer whose plugin saves one page view at a time
    await page.evaluate(() => {
      const { ask } = window.OfficePreview;
      window.saves = [];
      window.OfficePreview.ask = async (op, fields, ...rest) => {
        if (op === 'doc-save') window.saves.push([fields.unitId, ...fields.edits.map((e) => e.id)]);
        const reply = await ask(op, fields, ...rest);
        return op === 'doc-state' ? { ...reply, shared: true } : reply;
      };
    });
    const shared = await show('shared.docx', long(460) + paper(...A4, GRID));
    for (const id of ['p2', 'p5', 'p450']) await page.locator(`.de-pw[data-item-id="${id}"] .de-t`).fill(`Shared-${id}`);
    await page.locator('.de-toolbar .de-primary').click();
    await page.waitForFunction(() => !document.querySelector('.is-dirty') && !document.querySelector('#docEditor').inert && window.saves.length);
    const saves = await page.evaluate(() => window.saves);
    assert.deepEqual(saves.map((batch) => batch.slice(1)), [['p2', 'p5'], ['p450']], 'one save per page view');
    assert.notEqual(saves[0][0], saves[1][0]);
    const sharedCopy = zip.inflate(zip.parse(fs.readFileSync(shared.replace(/\.docx$/, '.edited.docx'))).find((e) => e.name === 'word/document.xml')).toString();
    for (const id of ['p2', 'p5', 'p450']) assert(sharedCopy.includes(`Shared-${id}`));
    ok('a shared long document saves page view by page view');
    assert.deepEqual(errors, []);
  } finally {
    await close();
    fs.rmSync(sandbox, { recursive: true, force: true });
  }
  console.log(`all checks passed (Chromium ${version})`);
})().catch((error) => { console.error(error); process.exit(1); });
