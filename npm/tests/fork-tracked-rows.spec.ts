import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * Table rows deleted with Track Changes on, against Word 16: my own new row goes at once, and with it a table that is all
 * my own; an old row is struck; one someone else added is both, and is drawn as deleted. The page showed that one, and my
 * own, as added.
 */

test.describe.configure({ mode: 'parallel' });

const HOST = '#row-host';
const by = (who: string) => `w:id="${++id}" w:author="${who}" w:date="2026-01-01T00:00:00Z"`;
let id = 10;
const cell = (text: string, who = '') => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr><w:p>${who ? `<w:pPr><w:rPr><w:ins ${by(who)}/></w:rPr></w:pPr>` : ''}${text ? `${who ? `<w:ins ${by(who)}>` : ''}<w:r><w:t>${text}</w:t></w:r>${who ? '</w:ins>' : ''}` : ''}</w:p></w:tc>`;
const row = (a: string, b: string, who = '') => `<w:tr>${who ? `<w:trPr><w:ins ${by(who)}/></w:trPr>` : ''}${cell(a, who)}${cell(b, who)}</w:tr>`;
const table = (...rows: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const text = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;

function docx(body: string): Uint8Array {
  const rels = (kind: string, target: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="d" Type="${R_NS}/${kind}" Target="${target}"/></Relationships>`;
  return storedZip(Object.entries({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    '_rels/.rels': rels('officeDocument', 'word/document.xml'),
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body>${text('Before')}${body}${text('After')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

async function open(page: Page, body: string, paginated = true) {
  await page.setViewportSize({ width: 1500, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(({ bytes, host: name, paginated }) => {
    const w = window as any, host = document.createElement('div');
    host.id = name; host.style.height = '860px'; document.body.prepend(host);
    const ribbon = w.__ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', showRevisions: true, trackedChanges: 1, revisionAuthor: 'Me' });
    ribbon.setExports(w.Docxodus); ribbon.open(new Uint8Array(bytes), 'a.docx');
    host.querySelectorAll('.dxr-loader').forEach((e) => e.remove());
    ribbon.editor.setPaginated(paginated);
  }, { bytes: Array.from(docx(body)), host: HOST.slice(1), paginated });
}

/** The rows as the page shows them, and as the document would be saved: `+` added, `-` deleted, the text of each cell. */
async function rows(page: Page): Promise<{ page: string; saved: string }> {
  return page.evaluate((host) => {
    const w = window as any, W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', ed = w.__ribbon.editor;
    const kind = (ins: boolean, del: boolean) => (ins ? '+' : '') + (del ? '-' : '');
    const tidy = (s: string | null) => (s ?? '').replace(/[\u00a0\u200e\u200f\u00b6]/g, ' ').trim();
    const shown = Array.from(document.querySelectorAll<HTMLTableRowElement>(`${host} tr`)).filter((tr) => tr.offsetParent !== null && tr.closest('[data-anchor]') && !tr.closest('#pagination-staging'))
      .map((tr) => kind(tr.classList.contains('rev-row-ins'), tr.classList.contains('rev-row-del')) + `[${Array.from(tr.cells).map((c) => tidy(c.textContent)).join('|')}]`).join(' ');
    const s = w.Docxodus.openTypedSession(ed.save());
    try {
      const table = Object.keys(s.project().anchorIndex).find((i: string) => i.startsWith('tbl:'));
      if (!table) return { page: shown, saved: '' };
      const x = new DOMParser().parseFromString(s.raw.getXml(table), 'application/xml');
      const child = (e: Element | null | undefined, name: string) => Array.from(e?.children ?? []).find((c) => c.namespaceURI === W && c.localName === name) ?? null;
      const saved = Array.from(x.getElementsByTagNameNS(W, 'tr')).map((tr) => kind(!!child(child(tr, 'trPr'), 'ins'), !!child(child(tr, 'trPr'), 'del'))
        + `[${Array.from(tr.children).filter((c) => c.localName === 'tc').map((c) => tidy(Array.from(c.querySelectorAll('*')).filter((e) => e.localName === 't' || e.localName === 'delText').map((e) => e.textContent).join(''))).join('|')}]`).join(' ');
      return { page: shown, saved };
    } finally { s.close(); }
  }, HOST);
}

/** Click in the cell that shows `words`. */
async function clickIn(page: Page, words: string) {
  await page.locator(`${HOST} td`).filter({ hasText: words }).locator('visible=true').first().click();
}
/** Click in the first cell of row `n`, from 0. */
async function clickRow(page: Page, n: number) {
  await page.locator(`${HOST} tr`).locator('visible=true').nth(n).locator('td').first().click();
}
/** The text of the paragraph the caret is in. */
const caretIn = (page: Page) => page.evaluate(() => getSelection()!.focusNode!.parentElement!.closest('[data-anchor]')!.textContent!.replace(/[\u00a0\u200e\u200f]/g, ' ').trim());
const run = (page: Page, what: string, ...args: unknown[]) => page.evaluate(({ what, args }) => { const ed = (window as any).__ribbon.editor; ed[what](...args); }, { what, args });
const both = async (page: Page, want: string) => { expect((await rows(page)).saved).toBe(want); await expect.poll(async () => (await rows(page)).page).toBe(want); };
const START = table(row('a', 'b'), row('c', 'd'));

for (const paginated of [true, false]) test(`my own new row goes, and comes back with Undo${paginated ? '' : ', in continuous view'}`, async ({ page }) => {
  await open(page, START, paginated);
  await clickIn(page, 'a');
  await run(page, 'insertTableRow', 'below');
  await both(page, '[a|b] +[|] [c|d]');
  await clickRow(page, 1);
  await page.keyboard.type('new');
  await run(page, 'deleteTableRow');
  await both(page, '[a|b] [c|d]');
  await page.keyboard.type('Z');    // (the caret is in the row that took its place)
  expect((await rows(page)).saved).toBe('[a|b] [Zc|d]');
  await page.keyboard.press('Control+z');
  await both(page, '[a|b] [c|d]');
  await page.keyboard.press('Control+z');
  await both(page, '[a|b] +[new|] [c|d]');
  await page.keyboard.press('Control+y');
  await both(page, '[a|b] [c|d]');
});

test('the last row, my own, goes with the caret in it', async ({ page }) => {
  await open(page, START);
  await clickIn(page, 'd');
  await page.keyboard.press('Tab');    // (from the last cell: a new row)
  await page.keyboard.type('new');
  await both(page, '[a|b] [c|d] +[new|]');
  await run(page, 'deleteTableRow');
  await both(page, '[a|b] [c|d]');
  await page.keyboard.type('Z');    // (after the table)
  expect(await caretIn(page)).toBe('ZAfter');
});

test('an old row is struck, and one someone else added is drawn as deleted', async ({ page }) => {
  await open(page, table(row('a', 'b'), row('c', 'd', 'Someone Else'), row('e', 'f')));
  await both(page, '[a|b] +[c|d] [e|f]');
  await clickIn(page, 'c');
  await run(page, 'deleteTableRow');
  await both(page, '[a|b] +-[c|d] [e|f]');
  expect(await page.locator(`${HOST} .page-content tr.rev-row-del [contenteditable="true"]`).count()).toBe(0);
  expect(await page.locator(`${HOST} .page-content tr.rev-row-del`).evaluate((tr) => getComputedStyle(tr).textDecorationLine)).toBe('line-through');
  await clickIn(page, 'a');
  await run(page, 'deleteTableRow');
  await both(page, '-[a|b] +-[c|d] [e|f]');
});

test('my new table goes row by row, and whole', async ({ page }) => {
  await open(page, table(row('a', 'b', 'Me'), row('c', 'd', 'Me')));
  await clickIn(page, 'c');
  await run(page, 'deleteTableRow');
  await both(page, '+[a|b]');
  await clickIn(page, 'a');
  await run(page, 'deleteTableRow');
  await both(page, '');
  await page.keyboard.press('Control+z');
  await page.keyboard.press('Control+z');
  await both(page, '+[a|b] +[c|d]');
  await clickIn(page, 'a');
  await run(page, 'deleteTable');
  await both(page, '');
  await page.keyboard.type('Z');
  await page.keyboard.press('Control+z');
  await page.keyboard.press('Control+z');
  await both(page, '+[a|b] +[c|d]');
});

test('an old table deleted keeps its old rows, struck, and loses my new one', async ({ page }) => {
  await open(page, START);
  await clickIn(page, 'a');
  await run(page, 'insertTableRow', 'below');
  await clickRow(page, 1);
  await page.keyboard.type('new');
  await run(page, 'deleteTable');
  await both(page, '-[a|b] -[c|d]');
});

test('an old row and my new row selected and deleted together', async ({ page }) => {
  await open(page, START);
  await clickIn(page, 'a');
  await run(page, 'insertTableRow', 'below');
  await clickRow(page, 1);
  await page.keyboard.type('new');
  const from = await page.locator(`${HOST} td`).filter({ hasText: 'new' }).locator('visible=true').first().boundingBox();
  const to = await page.locator(`${HOST} td`).filter({ hasText: /^d/ }).locator('visible=true').last().boundingBox();
  await page.mouse.move(from!.x + 20, from!.y + from!.height / 2);
  await page.mouse.down();
  await page.mouse.move(to!.x + 20, to!.y + to!.height / 2, { steps: 8 });
  await page.mouse.up();
  await run(page, 'deleteTableRow');
  await both(page, '[a|b] -[c|d]');
});
