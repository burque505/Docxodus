import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';
import { readZipEntry } from './zip.js';

/** (dAHKxodus fork) Track Changes belongs to the document, as in Word: docs/ooxml_corner_cases.md, "Track Changes belongs to the
 *  document" (`trackingInDocument`). */

const ON = '<w:trackRevisions/>';

function docx(text: string, settings = ''): number[] {
  const main = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const rels = (x: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${x}</Relationships>`;
  return Array.from(storedZip(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${main}document.main+xml"/><Override PartName="/word/settings.xml" ContentType="${main}settings+xml"/></Types>`,
    '_rels/.rels': rels(`<Relationship Id="d" Type="${R_NS}/officeDocument" Target="word/document.xml"/>`),
    'word/_rels/document.xml.rels': rels(`<Relationship Id="s" Type="${R_NS}/settings" Target="settings.xml"/>`),
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
    'word/settings.xml': `<w:settings xmlns:w="${W_NS}"><w:zoom w:percent="100"/>${settings}</w:settings>`,
  }).map(([name, v]) => ({ name, data: xml(v) }))));
}

async function mount(page: Page, options: Record<string, unknown> = { trackingInDocument: true }) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate((options) => {
    const w = window as any, host = document.createElement('div');
    host.id = 'host'; host.style.height = '700px'; document.body.prepend(host);
    w.__ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', showRevisions: true, ...options });
    w.__ribbon.setExports(w.Docxodus);
  }, options);
}

const openIt = (page: Page, bytes: number[], way: 'open' | 'openAsync' = 'open') => page.evaluate(async ({ bytes, way }) => {
  await (window as any).__ribbon[way](new Uint8Array(bytes), 'made-up.docx');
  document.querySelectorAll('#host .dxr-loader').forEach((e) => e.remove());
}, { bytes, way });

const box = (page: Page) => page.locator('#host [data-dxr="trackchanges"]');
/** A click on the box, with the mouse, as a user's. */
const click = async (page: Page) => { await page.locator('#host .dxr-tab[data-tab="review"]').click(); await box(page).click(); };
const dirty = (page: Page) => page.evaluate(() => (window as any).__ribbon.isDirty as boolean);
const markSaved = (page: Page) => page.evaluate(() => (window as any).__ribbon.markSaved());

async function type(page: Page, text: string) {
  await page.locator('#host [data-anchor][contenteditable="true"]').first().click();
  await page.keyboard.press('End');
  await page.keyboard.type(text, { delay: 30 });
}

/** Whether the document saved now says that changes are tracked, and the text in it tracked as added. */
async function saved(page: Page): Promise<{ bytes: number[]; on: boolean; added: string; text: string }> {
  const bytes = await page.evaluate(() => Array.from((window as any).__ribbon.editor.save() as Uint8Array));
  const part = (name: string) => readZipEntry(Buffer.from(bytes), name);
  const words = (x: string) => x.replace(/<[^>]+>/g, ''), body = part('word/document.xml');
  return { bytes, text: words(body), on: part('word/settings.xml').includes('<w:trackRevisions'), added: [...body.matchAll(/<w:ins .*?<\/w:ins>/gs)].map((m) => words(m[0])).join('') };
}

for (const way of ['open', 'openAsync'] as const) {
  test(`a document that tracks its changes opens ticked, and what is typed is tracked (${way})`, async ({ page }) => {
    await mount(page);
    await openIt(page, docx('Made-up words', ON), way);
    await expect(box(page)).toBeChecked();
    expect(await dirty(page)).toBe(false);
    await type(page, ' more');
    expect(await saved(page)).toMatchObject({ on: true, added: ' more' });
  });

  test(`one that does not opens unticked, and what is typed is not (${way})`, async ({ page }) => {
    await mount(page);
    await openIt(page, docx('Made-up words', '<w:trackRevisions w:val="0"/>'), way);
    await expect(box(page)).not.toBeChecked();
    await type(page, ' more');
    expect((await saved(page)).added).toBe('');
  });
}

test('unticked, the file says so, with the changes still in it, and opens unticked', async ({ page }) => {
  await mount(page);
  await openIt(page, docx('Made-up words'));
  await click(page);
  await type(page, ' more');
  expect(await saved(page)).toMatchObject({ on: true, added: ' more' });
  await click(page);
  const after = await saved(page);
  expect(after).toMatchObject({ on: false, added: ' more' });
  await type(page, ' yet');
  expect(await saved(page)).toMatchObject({ on: false, added: ' more' });
  await openIt(page, after.bytes);
  await expect(box(page)).not.toBeChecked();
});

test('the switch alone is a change to save, and taken back it is none', async ({ page }) => {
  await mount(page);
  await openIt(page, docx('Made-up words'));
  expect(await dirty(page)).toBe(false);
  await click(page);
  expect(await dirty(page)).toBe(true);
  await click(page);
  expect(await dirty(page)).toBe(false);
  await click(page);
  expect((await saved(page)).on).toBe(true);
  await markSaved(page);
  expect(await dirty(page)).toBe(false);
  await click(page);
  expect(await dirty(page)).toBe(true);
  expect((await saved(page)).on).toBe(false);
});

test('Undo and Redo leave the switch and the setting', async ({ page }) => {
  await mount(page);
  await openIt(page, docx('Made-up words'));
  await type(page, ' one');
  await click(page);
  await type(page, ' two');
  await page.keyboard.press('Control+z');
  await page.keyboard.press('Control+z');
  await expect(box(page)).toBeChecked();
  expect(await saved(page)).toMatchObject({ on: true, added: '' });
  await page.keyboard.press('Control+y');
  await page.keyboard.press('Control+y');
  await click(page);
  await page.keyboard.press('Control+z');
  await page.keyboard.press('Control+y');
  expect(await saved(page)).toMatchObject({ on: false, added: ' two' });
});

for (const view of ['continuous', 'page'] as const) {
  test(`typing goes on after the switch without a click, each part as it was typed (${view} view)`, async ({ page }) => {
    await mount(page);
    await openIt(page, docx('Made-up words'));
    if (view === 'page') await page.evaluate(() => (window as any).__ribbon.editor.setPaginated(true));
    await type(page, ' one');
    await click(page);
    await page.keyboard.type(' two', { delay: 30 });
    await click(page);
    await page.keyboard.type(' three', { delay: 30 });
    expect(await saved(page)).toMatchObject({ on: false, added: ' two', text: 'Made-up words one two three' });
    await expect(page.locator('#host ins')).toHaveText([' ', 'two']);
    await click(page);
    await page.keyboard.press('Control+z');
    expect(await saved(page)).toMatchObject({ on: true, added: ' two', text: 'Made-up words one two ' });
  });
}

test('a macro that switches right after typing: what was typed before it is stored as it was typed', async ({ page }) => {
  await mount(page);
  const switchTo = (on: boolean) => page.evaluate((on) => (window as any).__ribbon.exec('trackChanges', { on }), on);
  await openIt(page, docx('Made-up words'));
  await type(page, ' one');
  await switchTo(true);
  await page.keyboard.type(' two');
  await switchTo(false);
  await page.keyboard.type(' three');
  expect(await saved(page)).toMatchObject({ added: ' two', text: 'Made-up words one two three' });
});

test('with the marks hidden the switch leaves them hidden, and typing goes on', async ({ page }) => {
  await mount(page, { trackingInDocument: true, showRevisions: false });
  await openIt(page, docx('Made-up words'));
  await type(page, ' one');
  await click(page);
  await page.keyboard.type(' two', { delay: 30 });
  expect(await saved(page)).toMatchObject({ on: true, added: ' two' });
  await expect(page.locator('#host ins')).toHaveCount(0);
});

test('the next document has its own switch, and so has a new one', async ({ page }) => {
  await mount(page);
  await openIt(page, docx('The first'));
  await click(page);
  await openIt(page, docx('The second'));
  await expect(box(page)).not.toBeChecked();
  await openIt(page, docx('The third', ON));
  await expect(box(page)).toBeChecked();
  await page.evaluate(() => (window as any).__ribbon.openBlank('new.docx'));
  await expect(box(page)).not.toBeChecked();
  expect(await dirty(page)).toBe(false);
});

test('the command trackChanges does the same', async ({ page }) => {
  await mount(page);
  await openIt(page, docx('Made-up words'));
  await page.evaluate(() => (window as any).__ribbon.exec('trackChanges', { on: true }));
  await expect(box(page)).toBeChecked();
  expect(await dirty(page)).toBe(true);
  expect((await saved(page)).on).toBe(true);
  await page.evaluate(() => (window as any).__ribbon.exec('trackChanges', { on: false }));
  expect((await saved(page)).on).toBe(false);
  expect(await dirty(page)).toBe(false);
});

test('without the option the setting is not read, and the ribbon keeps its switch for the next document', async ({ page }) => {
  await mount(page, {});
  await openIt(page, docx('Made-up words', ON));
  await expect(box(page)).not.toBeChecked();
  await click(page);
  expect(await dirty(page)).toBe(false);
  await openIt(page, docx('The next'));
  await expect(box(page)).toBeChecked();
});
