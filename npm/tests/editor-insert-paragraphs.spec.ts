import { test, expect, type Page } from '@playwright/test';

/**
 * (dAHKxodus fork) insertParagraphs: a host puts new paragraphs in after (or before) several body paragraphs as one
 * undo step, each with its own text, run formatting and paragraph formatting (a bold response heading and an indented
 * empty answer after each discovery request). In the continuous view and in page view.
 */

const HOST = '#ip-host';

async function mount(page: Page, text: string, paginated: boolean) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(() => {
    const host = document.createElement('div');
    host.id = 'ip-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const r = (window as any).DocxodusEditor.mountRibbon(host, {});
    r.setExports((window as any).Docxodus);
    r.openBlank('ip.docx');
    r.loader.done();
    (window as any).__ribbon = r;
  });
  await page.locator(`${HOST} [data-anchor][contenteditable="true"]`).first().click();
  await page.evaluate((t) => (window as any).__ribbon.exec('pasteText', { text: t }), text);
  if (paginated) await page.evaluate(() => (window as any).__ribbon.editor.setPaginated(true));
  await expect(page.locator(editable(paginated)).first()).toBeVisible();
}

const editable = (paginated: boolean) => `${HOST} ${paginated ? '.page-box ' : ''}[data-anchor][contenteditable="true"]`;

/** Each paragraph's text, whether its text is bold, and its left indent in px. */
const drawn = (page: Page, paginated: boolean) => page.evaluate((sel) => {
  return Array.from(document.querySelectorAll<HTMLElement>(sel)).map((p) => {
    const text = (p.textContent ?? '').replace(/\u00a0/g, ' ').trim();
    const leaf = Array.from(p.querySelectorAll<HTMLElement>('*')).find((e) => e.children.length === 0 && (e.textContent ?? '').trim() !== '') ?? p;
    const weight = Number.parseInt(getComputedStyle(leaf).fontWeight, 10);
    const indent = Number.parseFloat(getComputedStyle(p).marginLeft) + Number.parseFloat(getComputedStyle(p).paddingLeft);
    return { text, bold: weight >= 600, indent: Math.round(indent) };
  });
}, editable(paginated));

const TEXT = 'INTERROGATORY NO. 1: State your name.\nINTERROGATORY NO. 2: State your address.\nRespectfully submitted.';

/** The paragraphs that start with a request, by findMatches. */
const requests = (page: Page) => page.evaluate(() =>
  (window as any).__ribbon.editor.findMatches('^INTERROGATORY NO\\. \\d+', { regex: true }).map((m: any) => m.anchorId));

for (const paginated of [false, true]) {
  const view = paginated ? 'page view' : 'continuous view';

  test(`insertParagraphs puts a bold heading and an indented empty paragraph after each request, one undo step (${view})`, async ({ page }) => {
    await mount(page, TEXT, paginated);
    const anchors = await requests(page);
    expect(anchors).toHaveLength(2);
    const made = await page.evaluate((a) => (window as any).__ribbon.editor.insertParagraphs(
      a.map((anchorId: string) => ({ anchorId, paragraphs: [
        { text: 'ANSWER:', run: { bold: true } },
        { text: 'Objection: overly broad.', format: { leftIndent: 720 } },
        { text: '', format: { leftIndent: 720 } },
      ] }))), anchors);
    expect(made).toBe(6);
    const after = await drawn(page, paginated);
    expect(after.map((p) => p.text)).toEqual([
      'INTERROGATORY NO. 1: State your name.', 'ANSWER:', 'Objection: overly broad.', '',
      'INTERROGATORY NO. 2: State your address.', 'ANSWER:', 'Objection: overly broad.', '',
      'Respectfully submitted.',
    ]);
    expect(after[1].bold).toBe(true);
    expect(after[0].bold).toBe(false);
    expect(after[2].bold).toBe(false);
    expect(after[2].indent).toBeGreaterThan(after[1].indent + 40);
    expect(after[3].indent).toBe(after[2].indent);

    // One undo step takes every one of them out.
    await page.evaluate(() => (window as any).__ribbon.editor.undo());
    expect((await drawn(page, paginated)).map((p) => p.text)).toEqual([
      'INTERROGATORY NO. 1: State your name.', 'INTERROGATORY NO. 2: State your address.', 'Respectfully submitted.',
    ]);
  });

  test(`insertParagraphs puts paragraphs before a paragraph, and leaves out an item it can't put in (${view})`, async ({ page }) => {
    await mount(page, TEXT, paginated);
    const anchors = await requests(page);
    const made = await page.evaluate((a) => (window as any).__ribbon.editor.insertParagraphs([
      { anchorId: a[0], position: 'before', paragraphs: [{ text: 'INTERROGATORIES' }, { text: 'Answer each.' }] },
      { anchorId: 'p:body:no-such-paragraph', paragraphs: [{ text: 'lost' }] },
      { anchorId: a[1], paragraphs: [{ text: 'two\nlines' }] },
    ]), anchors);
    expect(made).toBe(2);
    expect((await drawn(page, paginated)).map((p) => p.text)).toEqual([
      'INTERROGATORIES', 'Answer each.',
      'INTERROGATORY NO. 1: State your name.', 'INTERROGATORY NO. 2: State your address.', 'Respectfully submitted.',
    ]);
    // Nothing to put in: 0, nothing changed.
    expect(await page.evaluate(() => (window as any).__ribbon.editor.insertParagraphs([]))).toBe(0);
  });
}
