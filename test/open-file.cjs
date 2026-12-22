'use strict';
// Browser test of files opened from a conversation: the task's sidebar tab switches between the
// preview (ui/task.html) and the editor (ui/remote-panel.html). Needs playwright-core and Chrome:
//   NODE_PATH=<directory containing playwright-core> node test/open-file.cjs [screenshot folder]
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const editorTab = require('./editor-tab.cjs');

const SESSION = 'chat-task';
const shots = process.argv[2];

(async () => {
  const sandbox = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'office-kit-open-')));
  for (const dir of ['home/work', 'tmp', 'elsewhere']) fs.mkdirSync(path.join(sandbox, dir), { recursive: true });
  const file = (dir, name) => path.join(sandbox, dir, name);
  for (const name of ['sample-report.docx', 'budget.xlsx', 'deck.pptx']) {
    for (const dir of ['home/work', 'elsewhere']) fs.copyFileSync(path.join(__dirname, 'fixtures', name), file(dir, name));
  }
  const { page, errors, ask, openFile, close, nextId } = await editorTab(sandbox);
  try {
    const shot = async (name) => { if (shots) { fs.mkdirSync(shots, { recursive: true }); await page.screenshot({ path: path.join(shots, `${name}.png`) }); } };
    const title = () => page.locator('#docs option:checked').innerText();
    const ok = (label) => console.log(`ok   ${label}`);

    // ---- a tab that was not open yet
    await openFile(file('elsewhere', 'deck.pptx'));
    await page.waitForURL(/remote-panel\.html\?session=chat-task$/);
    await page.locator('.slide img').first().waitFor();
    assert.equal(await title(), 'deck.pptx');
    assert.equal(await page.locator('#browser').isVisible(), false, 'the file, not the file list');
    await shot('1-deck');
    await page.locator('.box:not(.locked)').first().click();
    await page.locator('.sbody').fill('FromTheConversation');
    await page.locator('[data-role="deck-save"]').click();
    await page.locator('#undo:enabled').waitFor();
    assert(fs.existsSync(file('elsewhere', 'deck.edited.pptx')));
    ok('a new tab opens the deck in the editor, and saving writes the copy');

    // ---- the open editor follows the next file
    await openFile(file('home/work', 'sample-report.docx'));
    await page.locator('.de-t[contenteditable]').first().waitFor();
    assert.equal(await title(), 'sample-report.docx');
    await shot('2-word');
    ok('the open editor switches to a Word file');

    // ---- unsaved text is not lost
    await page.locator('.de-t[contenteditable]').first().fill('NotSavedYet');
    await openFile(file('home/work', 'budget.xlsx'));
    await page.locator('#modal:not([hidden]) #dialog button').first().waitFor();
    assert.equal(await title(), 'sample-report.docx', 'asks before leaving');
    await page.waitForTimeout(shots ? 400 : 0);
    await shot('3-unsaved');
    await page.locator('#dialog button', { hasText: '取消' }).click();
    await page.locator('#modal[hidden]').waitFor({ state: 'attached' });
    assert((await page.locator('.de-t[contenteditable]').first().innerText()).includes('NotSavedYet'));
    ok('unsaved text asks first and is kept');
    await openFile(file('home/work', 'budget.xlsx'));
    await page.locator('#dialog button', { hasText: '保存' }).click();
    await page.locator('td.de-cell').first().waitFor();
    assert.equal(await title(), 'budget.xlsx');
    assert(!(await page.locator('#status').innerText()).includes('sample-report'), 'no message about the previous file');
    await shot('4-excel');
    ok('then switches to the workbook');

    // ---- the file list of the tab
    await page.locator('#browse').click();
    await page.locator('.fb-list .fb-row').first().waitFor();
    assert.equal(await page.locator('.fb-info-btn').count(), 0, 'no hint about the global panel');
    await shot('5-files');
    await openFile(file('home/work', 'budget.xlsx'));
    await page.locator('#browser').waitFor({ state: 'hidden' });
    ok('opening the file on screen closes the file list');

    // ---- the AI's preview and back
    const callId = `call-${nextId()}`;
    const preview = await ask(callId, { type: 'tool-call', callId, tool: 'document_preview', args: { input: 'deck.pptx',
      session_context: { session_id: SESSION, workdir: path.join(sandbox, 'home/work'), workdir_is_local: true, workdir_is_read_only: false } } });
    assert(preview.ok, preview.message);
    await page.waitForURL(/task\.html\?session=chat-task$/);
    await page.locator('#page:not([hidden])').waitFor();
    assert.equal(await title(), 'deck.pptx');
    await shot('6-preview');
    ok("the AI's preview shows the plain preview again");
    await openFile(file('home/work', 'budget.xlsx'));
    await page.waitForURL(/remote-panel\.html/);
    await page.locator('td.de-cell').first().waitFor();
    ok('and opening a file returns to the editor');
    await page.reload();
    await page.locator('td.de-cell').first().waitFor();
    assert.equal(await title(), 'budget.xlsx');
    ok('a reloaded tab shows the same file');
    assert.deepEqual(errors, []);
  } finally {
    await close();
    fs.rmSync(sandbox, { recursive: true, force: true });
  }
  console.log('all checks passed');
})().catch((error) => { console.error(error); process.exit(1); });
