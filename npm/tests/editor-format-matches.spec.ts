import { test, expect, type Page } from '@playwright/test';

/**
 * (dAHKxodus fork) findMatches and formatMatches: a host lists a find's hits (paragraph, the session's offsets, text,
 * the paragraph's style) and formats the ones it picks, of several finds at once, as one undo step (Word's Replace with
 * Format), the selection left where it was; in the continuous view and in page view.
 */

const HOST = '#fm-host';

async function mount(page: Page, text: string, paginated: boolean) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(() => {
    const host = document.createElement('div');
    host.id = 'fm-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const r = (window as any).DocxodusEditor.mountRibbon(host, {});
    r.setExports((window as any).Docxodus);
    r.openBlank('fm.docx');
    r.loader.done();
    (window as any).__ribbon = r;
  });
  await page.locator(`${HOST} [data-anchor][contenteditable="true"]`).first().click();
  await page.evaluate((t) => (window as any).__ribbon.exec('pasteText', { text: t }), text);
  if (paginated) await page.evaluate(() => (window as any).__ribbon.editor.setPaginated(true));
  await expect(page.locator(editable(paginated)).first()).toBeVisible();
}

const editable = (paginated: boolean) => `${HOST} ${paginated ? '.page-box ' : ''}[data-anchor][contenteditable="true"]`;

/** Each paragraph's text drawn italic, and drawn highlighted (with its colour). */
const drawn = (page: Page, paginated: boolean) => page.evaluate((sel) => {
  return Array.from(document.querySelectorAll<HTMLElement>(sel)).map((p) => {
    let italic = '';
    const marked: string[] = [];
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const style = getComputedStyle(node.parentElement!);
      if (style.fontStyle === 'italic') italic += node.textContent;
      let bg = '';
      for (let el: HTMLElement | null = node.parentElement; el && el !== p; el = el.parentElement) {
        const c = getComputedStyle(el).backgroundColor;
        if (c && c !== 'rgba(0, 0, 0, 0)' && c !== 'transparent') { bg = c; break; }
      }
      if (bg) marked.push(`${node.textContent}=${bg}`);
    }
    return { text: p.textContent ?? '', italic, marked };
  });
}, editable(paginated));

const TEXT = 'Smith v. Jones held so; see Doe v. Roe.\nLater, Smith v. Jones again.';

for (const paginated of [false, true]) {
  const view = paginated ? 'page view' : 'continuous view';

  test(`findMatches lists the hits; formatMatches italicizes them all as one undo step (${view})`, async ({ page }) => {
    await mount(page, TEXT, paginated);
    const found = await page.evaluate(() => (window as any).__ribbon.editor.findMatches('Smith v\\. Jones', { regex: true }));
    expect(found.map((m: any) => [m.index, m.start, m.length, m.text])).toEqual([[0, 0, 14, 'Smith v. Jones'], [1, 7, 14, 'Smith v. Jones']]);
    expect(found[0].anchorId).toBeTruthy();
    expect(found[1].anchorId).not.toBe(found[0].anchorId);
    expect(found[0].styleId === null || typeof found[0].styleId === 'string').toBe(true);

    const before = await drawn(page, paginated);
    expect(before.map((p) => p.italic)).toEqual(['', '']);
    const made = await page.evaluate(() => (window as any).__ribbon.editor.formatMatches([
      { query: 'Smith v\\. Jones', options: { regex: true }, format: { italic: true } },
      { query: 'Doe v. Roe', format: { italic: true } },
    ]));
    expect(made).toBe(3);
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.italic)).toEqual(['Smith v. JonesDoe v. Roe', 'Smith v. Jones']);
    expect((await drawn(page, paginated)).map((p) => p.text)).toEqual(before.map((p) => p.text));

    // One undo step takes all three back.
    await page.evaluate(() => (window as any).__ribbon.editor.undo());
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.italic)).toEqual(['', '']);
  });

  test(`formatMatches formats only the hits picked, two colours in one undo step, the caret left where it was (${view})`, async ({ page }) => {
    await mount(page, TEXT, paginated);
    // The caret in the second paragraph, after "Later".
    await page.evaluate((sel) => {
      const e = (window as any).__ribbon.editor;
      const p = document.querySelectorAll<HTMLElement>(sel)[1];
      const id = e.anchorIdOf(p);
      e.placeCaretAt({ startAnchorId: id, startOffset: 5, endAnchorId: id, endOffset: 5 });
    }, editable(paginated));

    const made = await page.evaluate(() => (window as any).__ribbon.editor.formatMatches([
      { query: 'Smith v\\. Jones', options: { regex: true }, format: { highlight: 'green' }, indexes: [1] },
      { query: 'Doe v\\. Roe', options: { regex: true }, format: { highlight: 'yellow' } },
      { query: 'nothing like this', format: { highlight: 'yellow' } },
    ]));
    expect(made).toBe(2);
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.marked.map((m) => m.split('=')[0]).join('|')))
      .toEqual(['Doe v. Roe', 'Smith v. Jones']);
    const colours = (await drawn(page, paginated)).map((p) => p.marked.map((m) => m.split('=')[1])[0]);
    expect(colours[0]).not.toBe(colours[1]);

    // The caret is where it was: typing goes in after "Later".
    const at = await page.evaluate(() => (window as any).__ribbon.editor.selectionDocumentRange());
    const second = (await page.evaluate((sel) => {
      const e = (window as any).__ribbon.editor;
      return e.anchorIdOf(document.querySelectorAll<HTMLElement>(sel)[1]);
    }, editable(paginated)));
    expect(at).toMatchObject({ startAnchorId: second, startOffset: 5, endOffset: 5 });

    // "none" takes the highlighting off again; then one undo puts it back, a second both colours away.
    expect(await page.evaluate(() => (window as any).__ribbon.editor.formatMatches([
      { query: 'Smith v. Jones|Doe v. Roe', options: { regex: true }, format: { highlight: 'none' } },
    ]))).toBe(3);
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.marked.length)).toEqual([0, 0]);
    await page.evaluate(() => (window as any).__ribbon.editor.undo());
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.marked.length)).toEqual([1, 1]);
    await page.evaluate(() => (window as any).__ribbon.editor.undo());
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.marked.length)).toEqual([0, 0]);
  });
}

test('formatMatches with nothing to format changes nothing', async ({ page }) => {
  await mount(page, TEXT, false);
  expect(await page.evaluate(() => (window as any).__ribbon.editor.formatMatches([]))).toBe(0);
  expect(await page.evaluate(() => (window as any).__ribbon.editor.formatMatches([{ query: 'zzz', format: { italic: true } }]))).toBe(0);
  expect(await page.evaluate(() => (window as any).__ribbon.editor.formatMatches([{ query: 'Smith', format: { italic: true }, indexes: [7] }]))).toBe(0);
  expect(await page.evaluate(() => (window as any).__ribbon.editor.findMatches('zzz'))).toEqual([]);
});
