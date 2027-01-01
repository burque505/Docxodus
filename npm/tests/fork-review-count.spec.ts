import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * (dAHKxodus fork) The Review tab counts tracked changes as Word does (measured, Word 16): what one person adds in one place
 * is one change however slowly it was typed, over Enter and in the cells of a new row too. Each letter typed a second after
 * the last was a change of its own, as each has its own time. Next, Accept and Reject take the whole change.
 */

test.describe.configure({ mode: 'parallel' });

const OTHER = 'w:id="7" w:author="Someone Else" w:date="2026-01-01T00:00:00Z"';
const R = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`, P = (content: string) => `<w:p>${content}</w:p>`;
const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${P(R(text))}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell('One')}${cell('Two')}</w:tr></w:tbl>`;

function docx(body: string): Uint8Array {
  const rel = (kind: string, target: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="d" Type="${R_NS}/${kind}" Target="${target}"/></Relationships>`;
  return storedZip(Object.entries({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    '_rels/.rels': rel('officeDocument', 'word/document.xml'),
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

async function open(page: Page, body = P(R('Rent is due.')) + P(R('The end.'))) {
  await page.setViewportSize({ width: 1500, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate((bytes) => {
    const w = window as any, host = document.createElement('div');
    host.id = 'host'; host.style.height = '860px'; document.body.prepend(host);
    const ribbon = w.ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', formatAtCaret: 'typing', showRevisions: true, trackedChanges: 1, revisionAuthor: 'Me' });
    ribbon.setExports(w.Docxodus); ribbon.open(new Uint8Array(bytes), 'a.docx');
    host.querySelectorAll('.dxr-loader').forEach((e) => e.remove());
    ribbon.editor.setPaginated(true);
    host.querySelector<HTMLElement>('[data-tab="review"]')!.click();
  }, Array.from(docx(body)));
}

const lines = (page: Page) => page.locator('#host .page-content [data-anchor][contenteditable="true"]');
async function caretAt(page: Page, line: number, at: number) {
  await lines(page).nth(line).evaluate((block, at) => {
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode() as Text | null, left = at; n; n = walker.nextNode() as Text | null) {
      if (left <= n.data.length) { getSelection()!.collapse(n, left); return; }
      left -= n.data.length;
    }
  }, at);
}
/** The keys, each stored before the next, and in another second. */
async function slowly(page: Page, keys: string) {
  for (const key of keys.split(' ')) { await page.keyboard.press(key); await page.waitForTimeout(1250); }
}
const count = (page: Page) => page.locator('#host [data-dxr="revcount"]').first().evaluate((e) => Number(/\d+/.exec(e.textContent ?? '')?.[0] ?? 0));
const review = (page: Page, op: string) => page.locator(`#host [data-rev="${op}"]`).first().evaluate((e) => (e as HTMLElement).click());
const texts = async (page: Page) => (await lines(page).allTextContents()).map((t) => t.replace(/[\u200e\u200f]/g, '').replace(/\u00a0/g, ' ').trim());
const selected = (page: Page) => page.evaluate(() => getSelection()!.toString().replace(/[\u200e\u200f]/g, ''));

test('letters typed slowly are one change, accepted and rejected whole', async ({ page }) => {
  await open(page);
  await caretAt(page, 0, 4);
  await slowly(page, 'a b c');
  await expect.poll(() => count(page)).toBe(1);
  await review(page, 'reject');
  await expect.poll(() => texts(page)).toEqual(['Rent is due.', 'The end.']);
  expect(await count(page)).toBe(0);
  await page.evaluate(() => (window as any).ribbon.editor.undo());
  await expect.poll(() => count(page)).toBe(1);
  await review(page, 'accept');
  await expect.poll(() => count(page)).toBe(0);
  expect(await texts(page)).toEqual(['Rentabc is due.', 'The end.']);
});

test('letters deleted slowly are one change', async ({ page }) => {
  await open(page);
  await caretAt(page, 0, 4);
  await slowly(page, 'Backspace Backspace Backspace');
  await expect.poll(() => count(page)).toBe(1);
  await review(page, 'accept');
  await expect.poll(() => texts(page)).toEqual(['R is due.', 'The end.']);
});

test('typing over Enter is one change, bold or not', async ({ page }) => {
  await open(page);
  await caretAt(page, 0, 12);
  await slowly(page, 'a Enter b Control+b c Control+b d');
  await expect.poll(() => count(page)).toBe(1);
  await review(page, 'reject');
  await expect.poll(() => texts(page)).toEqual(['Rent is due.', 'The end.']);
});

test('bold chosen for what is typed is no change of its own', async ({ page }) => {
  await open(page);
  await caretAt(page, 0, 12);
  await slowly(page, 'Control+b Control+b');
  await expect.poll(() => count(page)).toBe(0);
  await caretAt(page, 0, 4);
  await slowly(page, 'Control+b a b Control+b c');
  await expect.poll(() => count(page)).toBe(1);
  expect(await texts(page)).toEqual(['Rentabc is due.', 'The end.']);
  await review(page, 'reject');
  await expect.poll(() => texts(page)).toEqual(['Rent is due.', 'The end.']);
  expect(await count(page)).toBe(0);
});

test('changes with text between them, or of someone else, are several', async ({ page }) => {
  await open(page, P(`<w:ins ${OTHER}>${R('New. ')}</w:ins>${R('Rent is due.')}`) + P(R('The end.')));
  expect(await count(page)).toBe(1);
  await caretAt(page, 0, 5);
  await slowly(page, 'a b');
  await expect.poll(() => count(page)).toBe(2);
  await caretAt(page, 0, 11);
  await slowly(page, 'c d');
  await expect.poll(() => count(page)).toBe(3);
  await caretAt(page, 1, 0);
  await review(page, 'next');
  expect(await selected(page)).toBe('New. ');
  await review(page, 'next');
  expect(await selected(page)).toBe('ab');
  await review(page, 'next');
  expect(await selected(page)).toBe('cd');
  await review(page, 'prev');
  expect(await selected(page)).toBe('ab');
  await review(page, 'reject');
  await expect.poll(() => texts(page)).toEqual(['New. Rentcd is due.', 'The end.']);
  expect(await count(page)).toBe(2);
});

test('a new row and the text typed in it are one change', async ({ page }) => {
  await open(page, TABLE + P(R('The end.')));
  await caretAt(page, 0, 1);
  await page.evaluate(() => (window as any).ribbon.editor.insertTableRow('below'));
  await expect.poll(() => count(page)).toBe(1);
  await caretAt(page, 2, 0);
  await slowly(page, 'a b Tab c');
  await expect.poll(() => count(page)).toBe(1);
  expect(await texts(page)).toEqual(['One', 'Two', 'ab', 'c', 'The end.']);
  await review(page, 'reject');
  await expect.poll(() => texts(page)).toEqual(['One', 'Two', 'The end.']);
  expect(await count(page)).toBe(0);
});

test('the status bar shows the same number, whichever tab is open', async ({ page }) => {
  await open(page);
  const bar = () => page.locator('#host [data-dxr="railChanges"]').evaluate((e) => (e.closest('.dxr-cell') as HTMLElement).offsetWidth ? e.textContent : null);
  const tab = (name: string) => page.locator(`#host [data-tab="${name}"]`).first().evaluate((e) => (e as HTMLElement).click());
  expect(await bar()).toBe('No tracked changes');
  await tab('home');
  await caretAt(page, 0, 4);
  await page.keyboard.press('a');
  await expect.poll(bar, { timeout: 700 }).toBe('1 change');    // (before the typing pauses)
  await slowly(page, 'b');
  expect(await bar()).toBe('1 change');
  await caretAt(page, 1, 3);
  await slowly(page, 'c');
  expect(await bar()).toBe('2 changes');
  await page.keyboard.press('Control+z');
  await expect.poll(bar).toBe('1 change');
  await page.keyboard.press('Control+y');
  await expect.poll(bar).toBe('2 changes');
  await tab('review');
  expect(await count(page)).toBe(2);
  await page.locator('#host [data-dxr="trackchanges"]').evaluate((e) => (e as HTMLElement).click());
  expect(await bar()).toBe('2 changes');    // (there still, with tracking off)
  await review(page, 'acceptall');
  await expect.poll(bar).toBe(null);
  await caretAt(page, 0, 2);
  await slowly(page, 'd');
  expect(await bar()).toBe(null);
  await page.locator('#host [data-dxr="trackchanges"]').evaluate((e) => (e as HTMLElement).click());
  expect(await bar()).toBe('No tracked changes');
});
