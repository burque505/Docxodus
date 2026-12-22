import { test, expect, type Page } from '@playwright/test';

/**
 * Table of authorities in the editor (the fork's, for dAHKxodus Pro): Mark Citation leaves the text
 * as it is and the selection where it was, Mark All marks the later citations, Insert Table of
 * Authorities fills the table at once with the citations' pages, and a citation in a paragraph
 * that runs on to the next page takes that page when the pages are laid out as a print's are. A mark
 * made by mistake comes out again: Go To Mark shows each, Unmark takes out the ones in the selection,
 * Remove Authority all of one authority's.
 */

const HOST = '#toa-host';
const EDITABLE = `${HOST} .page-box [data-anchor][contenteditable="true"]`;

async function mount(page: Page, text: string) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(() => {
    const host = document.createElement('div');
    host.id = 'toa-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const r = (window as any).DocxodusEditor.mountRibbon(host, {});
    r.setExports((window as any).Docxodus);
    r.openBlank('toa.docx');
    r.loader.done();
    (window as any).__ribbon = r;
  });
  await page.locator(`${HOST} [data-anchor][contenteditable="true"]`).first().click();
  await page.evaluate((t) => (window as any).__ribbon.exec('pasteText', { text: t }), text);
  await page.evaluate(() => (window as any).__ribbon.editor.setPaginated(true));
  await expect(page.locator(EDITABLE).first()).toBeVisible();
}

/** The page view's paragraphs: anchor id and text. */
const blocks = (page: Page) => page.evaluate((sel) => {
  const e = (window as any).__ribbon.editor;
  return Array.from(document.querySelectorAll<HTMLElement>(sel))
    .map((p) => ({ id: e.anchorIdOf(p) as string, text: p.textContent ?? '' }));
}, EDITABLE);

/** Mark the citation `selected` in paragraph `index` (its first occurrence). */
const mark = (page: Page, index: number, selected: string, options: object) => page.evaluate(
  ({ sel, index, selected, options }) => {
    const e = (window as any).__ribbon.editor;
    const p = Array.from(document.querySelectorAll<HTMLElement>(sel))[index];
    const id = e.anchorIdOf(p);
    const start = (p.textContent ?? '').indexOf(selected);
    return e.markCitation(options, { startAnchorId: id, startOffset: start, endAnchorId: id, endOffset: start + selected.length });
  }, { sel: EDITABLE, index, selected, options });

/** Put the caret in paragraph `index` and insert a table of authorities before it. */
const insertTable = (page: Page, index: number, options: object) => page.evaluate(({ sel, index, options }) => {
  const r = (window as any).__ribbon;
  const p = Array.from(document.querySelectorAll<HTMLElement>(sel))[index];
  r.editor.placeCaretAt({ startAnchorId: r.editor.anchorIdOf(p), startOffset: 0, endAnchorId: r.editor.anchorIdOf(p), endOffset: 0 });
  return r.editor.insertTableOfAuthorities(options);
}, { sel: EDITABLE, index, options });

test('Mark Citation, Mark All and Insert Table of Authorities: the marks show nothing, the table lists the authority with its page', async ({ page }) => {
  await mount(page, 'Brief.\nThe court in Smith v. Jones, 1 F. 2 (2001) held so.\nLater, Smith said it again.');
  const before = await blocks(page);

  expect(await mark(page, 1, 'Smith v. Jones, 1 F. 2 (2001)', { shortCitation: 'Smith' })).toEqual({ ok: true });
  // The text is as it was, and the selection is still the citation.
  expect((await blocks(page)).map((b) => b.text)).toEqual(before.map((b) => b.text));
  expect(await page.evaluate(() => window.getSelection()?.toString())).toBe('Smith v. Jones, 1 F. 2 (2001)');
  expect(await page.evaluate(() => (window as any).__ribbon.editor.citations())).toEqual([{
    shortCitation: 'Smith', longCitation: 'Smith v. Jones, 1 F. 2 (2001)', category: 'cases', marks: 1, firstAnchorId: before[1].id,
  }]);

  // Mark All: the short citation in the third paragraph; the long one is marked already.
  expect(await page.evaluate(() => (window as any).__ribbon.editor.markAllCitations({ shortCitation: 'Smith' })))
    .toEqual({ ok: true, marked: 1 });
  expect(await page.evaluate(() => (window as any).__ribbon.editor.markAllCitations({ shortCitation: 'Smith' })))
    .toEqual({ ok: true, marked: 0 });

  // A citation is marked in one paragraph.
  const across = await page.evaluate(({ a, b }) => (window as any).__ribbon.editor.markCitation({ shortCitation: 'X' },
    { startAnchorId: a, startOffset: 0, endAnchorId: b, endOffset: 3 }), { a: before[1].id, b: before[2].id });
  expect(across.ok).toBe(false);

  expect(await insertTable(page, 0, { passim: true })).toBe(true);
  // (the field's end has a paragraph of its own, empty, as Word's has; the tab before the page shows no text)
  await expect.poll(async () => (await blocks(page)).map((b) => b.text.replace(/\s+/g, ' ').trim()).filter((t) => t).slice(0, 3))
    .toEqual(['Cases', 'Smith v. Jones, 1 F. 2 (2001)1', 'Brief.']);
});

test('a citation in a paragraph that runs on to the next page takes that page in a print\'s layout', async ({ page }) => {
  const long = 'Lorem ipsum dolor sit amet, consectetur adipiscing elit. '.repeat(160) + 'As held in Smith v. Jones, 1 F. 2.';
  await mount(page, `Brief.\n${long}`);
  expect((await mark(page, 1, 'Smith v. Jones, 1 F. 2', { shortCitation: 'Smith' })).ok).toBe(true);
  expect(await insertTable(page, 0, { categoryHeading: false })).toBe(true);

  // The print's pages: the long paragraph split, each later page's part keyed by the text before it.
  const layout = await page.evaluate(() => {
    const e = (window as any).__ribbon.editor;
    const p = Array.from(document.querySelectorAll<HTMLElement>('#toa-host .page-box [data-anchor][contenteditable="true"]'))
      .find((b) => (b.textContent ?? '').startsWith('Lorem'))!;
    const unid = p.getAttribute('data-anchor')!;
    const pages: Record<string, string> = e.pageMap(false, { splitParagraphs: true });
    const parts = Object.keys(pages).filter((k) => k.startsWith(`${unid}@`))
      .map((k) => ({ start: Number(k.slice(unid.length + 1)), page: pages[k] }));
    return { first: pages[unid], parts };
  });
  expect(layout.parts.length).toBeGreaterThan(0);
  const last = layout.parts.reduce((a, b) => (a.start > b.start ? a : b)).page;
  expect(Number(last)).toBeGreaterThan(Number(layout.first));

  expect(await page.evaluate(() => (window as any).__ribbon.editor.updateFields('all', null, { splitParagraphs: true }))).toBe(true);
  await expect.poll(async () => (await blocks(page)).map((b) => b.text.replace(/\s+/g, ' ').trim())[0])
    .toBe(`Smith v. Jones, 1 F. 2${last}`);
});

test('Next Citation selects the next text citations use, from the caret on, and starts over after the last', async ({ page }) => {
  await mount(page, 'Brief.\nSee Smith v. Jones here.\nThen 42 U.S.C. § 1983 applies.');
  const next = () => page.evaluate(() => {
    const ok = (window as any).__ribbon.editor.nextCitation();
    return { ok, selected: window.getSelection()?.toString() ?? '' };
  });
  await page.evaluate((sel) => {
    const e = (window as any).__ribbon.editor;
    const first = document.querySelector<HTMLElement>(sel)!;
    e.placeCaretAt({ startAnchorId: e.anchorIdOf(first), startOffset: 0, endAnchorId: e.anchorIdOf(first), endOffset: 0 });
  }, EDITABLE);
  expect(await next()).toEqual({ ok: true, selected: 'v.' });
  expect(await next()).toEqual({ ok: true, selected: 'U.S.C.' });
  expect(await next()).toEqual({ ok: true, selected: '§' });
  expect(await next()).toEqual({ ok: true, selected: 'v.' });
});

test('Go To Mark selects each marked citation in turn; Unmark and Remove Authority take marks out, each one undo step', async ({ page }) => {
  await mount(page, 'Brief.\nThe court in Smith v. Jones, 1 F. 2 (2001) held so.\nLater, Smith said it again.\nSmith once more.');
  const before = await blocks(page);
  const editor = (code: string) => page.evaluate((c) => new Function('e', `return ${c}`)((window as any).__ribbon.editor), code);
  expect(await mark(page, 1, 'Smith v. Jones, 1 F. 2 (2001)', { shortCitation: 'Smith' })).toEqual({ ok: true });
  expect(await editor("e.markAllCitations({ shortCitation: 'Smith' })")).toEqual({ ok: true, marked: 2 });
  const marks = await editor('e.citationMarks()') as Array<{ anchorId: string; isLong: boolean; shortCitation: string }>;
  expect(marks.map((m) => [m.anchorId, m.isLong, m.shortCitation]))
    .toEqual([[before[1].id, true, 'Smith'], [before[2].id, false, 'Smith'], [before[3].id, false, 'Smith']]);

  // Go To Mark: from the top, the citation each mark follows, then the first again.
  await page.evaluate((id) => (window as any).__ribbon.editor.placeCaretAt({ startAnchorId: id, startOffset: 0, endAnchorId: id, endOffset: 0 }), before[0].id);
  const go = () => page.evaluate(() => ({ ok: (window as any).__ribbon.editor.goToCitationMark('Smith'), selected: window.getSelection()?.toString() ?? '' }));
  expect(await go()).toEqual({ ok: true, selected: 'Smith v. Jones, 1 F. 2 (2001)' });
  expect(await go()).toEqual({ ok: true, selected: 'Smith' });
  expect(await go()).toEqual({ ok: true, selected: 'Smith' });
  expect(await go()).toEqual({ ok: true, selected: 'Smith v. Jones, 1 F. 2 (2001)' });
  expect(await editor("e.goToCitationMark('Nobody')")).toBe(false);

  // Unmark the wrong Mark All hit (the selection: the third paragraph's "Smith"); the text stays as it was.
  const third = { startAnchorId: before[2].id, startOffset: 7, endAnchorId: before[2].id, endOffset: 12 };
  expect(await page.evaluate((r) => (window as any).__ribbon.editor.unmarkCitations(r), third)).toEqual({ ok: true, removed: 1 });
  expect((await blocks(page)).map((b) => b.text)).toEqual(before.map((b) => b.text));
  expect((await editor('e.citationMarks()') as unknown[]).length).toBe(2);
  // (nothing marked there now: no change)
  expect(await page.evaluate((r) => (window as any).__ribbon.editor.unmarkCitations(r), third)).toEqual({ ok: true, removed: 0 });
  await editor('e.undo()');
  await expect.poll(async () => (await editor('e.citationMarks()') as unknown[]).length).toBe(3);

  // The long citation's mark out: the next mark gives the long citation now.
  const second = { startAnchorId: before[1].id, startOffset: 13, endAnchorId: before[1].id, endOffset: 42 };
  expect(await page.evaluate((r) => (window as any).__ribbon.editor.unmarkCitations(r), second)).toEqual({ ok: true, removed: 1 });
  expect(await editor('e.citations()')).toEqual([{
    shortCitation: 'Smith', longCitation: 'Smith v. Jones, 1 F. 2 (2001)', category: 'cases', marks: 2, firstAnchorId: before[2].id,
  }]);

  // Remove Authority: every mark, in one step.
  expect(await editor("e.removeCitation('Smith')")).toEqual({ ok: true, removed: 2 });
  expect(await editor('e.citations()')).toEqual([]);
  expect((await blocks(page)).map((b) => b.text)).toEqual(before.map((b) => b.text));
  await editor('e.undo()');
  await expect.poll(async () => (await editor('e.citationMarks()') as unknown[]).length).toBe(2);
});
