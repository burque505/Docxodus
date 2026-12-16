import { test, expect, type Page } from '@playwright/test';

/**
 * The editor's Update Field (F9, Ctrl+A F9, and a host's "update fields before printing"): when no
 * field changes the page view is left as it is, not laid out again (a whole layout of a long
 * document costs seconds); when one does, the view is rebuilt and shows the new result.
 */

const HOST = '#uf-host';

async function mount(page: Page) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(() => {
    const host = document.createElement('div');
    host.id = 'uf-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const r = (window as any).DocxodusEditor.mountRibbon(host, {});
    r.setExports((window as any).Docxodus);
    r.openBlank('uf.docx');
    r.loader.done();
    (window as any).__ribbon = r;
  });
  const blocks = page.locator(`${HOST} [data-anchor][contenteditable="true"]`);
  await blocks.first().click();
  await page.keyboard.type('One');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Two');
  await page.keyboard.press('Enter');
  await page.keyboard.type('See ');
  await page.evaluate(() => (window as any).__ribbon.editor.setPaginated(true));
  await expect(page.locator(`${HOST} .page-box [data-anchor][contenteditable="true"]`).first()).toBeVisible();
}

/** Mark the first page box, update every field, and say whether the mark survived (no new layout). */
const updateAll = (page: Page) => page.evaluate(() => {
  const r = (window as any).__ribbon;
  document.querySelector('#uf-host .page-box')!.setAttribute('data-probe', '1');
  const before = r.editor.version;
  const ok = r.updateFields('all');
  return { ok, kept: !!document.querySelector('#uf-host .page-box[data-probe]'), versionKept: r.editor.version === before };
});

const paragraphs = (page: Page) => page.evaluate(() =>
  Array.from(document.querySelectorAll<HTMLElement>('#uf-host .page-box [data-anchor][contenteditable="true"]'))
    .map((p) => p.textContent ?? ''));

test('a document with no field to update keeps its page view: no second layout, no undo step', async ({ page }) => {
  await mount(page);
  expect(await updateAll(page)).toEqual({ ok: true, kept: true, versionKept: true });
});

test('a field whose result changes is updated and the page view is rebuilt to show it', async ({ page }) => {
  await mount(page);
  // A cross-reference in the third paragraph to the whole first one.
  const inserted = await page.evaluate(() => {
    const e = (window as any).__ribbon.editor;
    const blocks = Array.from(document.querySelectorAll<HTMLElement>('#uf-host .page-box [data-anchor][contenteditable="true"]'));
    const target = e.anchorIdOf(blocks[0]);
    const at = e.anchorIdOf(blocks[2]);
    const end = (blocks[2].textContent ?? '').length;
    return e.insertCrossReference({ startAnchorId: at, startOffset: end, endAnchorId: at, endOffset: end }, { anchorId: target }, {}).ok;
  });
  expect(inserted).toBe(true);
  await expect.poll(async () => (await paragraphs(page))[2]).toBe('See One');
  // The first paragraph changes; the reference still shows what it had.
  await page.locator(`${HOST} .page-box [data-anchor][contenteditable="true"]`).first().click();
  await page.keyboard.press('End');
  await page.keyboard.type(' more');
  expect((await paragraphs(page))[2]).toBe('See One');

  const result = await updateAll(page);
  expect(result.ok).toBe(true);
  expect(result.versionKept).toBe(false);
  expect(result.kept).toBe(false);
  await expect.poll(async () => (await paragraphs(page))[2]).toBe('See One more');

  // Updated again with nothing left to change: the view stays.
  expect(await updateAll(page)).toEqual({ ok: true, kept: true, versionKept: true });
});
