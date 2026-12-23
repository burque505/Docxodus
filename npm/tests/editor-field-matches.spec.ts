import { test, expect, type Page } from '@playwright/test';

/**
 * (dAHKxodus fork) fieldMatches: a host replaces hits of finds with fields as one undo step (numbers typed by hand made
 * SEQ fields), each with its own code and the result it shows until fields are updated; findMatches says which hits are
 * inside a field's result, and a hit there replaces that whole field (no field inside another). In the continuous view
 * and in page view.
 */

const HOST = '#fx-host';

async function mount(page: Page, text: string, paginated: boolean) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(() => {
    const host = document.createElement('div');
    host.id = 'fx-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const r = (window as any).DocxodusEditor.mountRibbon(host, {});
    r.setExports((window as any).Docxodus);
    r.openBlank('fx.docx');
    r.loader.done();
    (window as any).__ribbon = r;
  });
  await page.locator(`${HOST} [data-anchor][contenteditable="true"]`).first().click();
  await page.evaluate((t) => (window as any).__ribbon.exec('pasteText', { text: t }), text);
  if (paginated) await page.evaluate(() => (window as any).__ribbon.editor.setPaginated(true));
  await expect(page.locator(editable(paginated)).first()).toBeVisible();
}

const editable = (paginated: boolean) => `${HOST} ${paginated ? '.page-box ' : ''}[data-anchor][contenteditable="true"]`;

/** Each paragraph's text, and the SEQ fields in it (identifier=shown number); nested fields counted apart. */
const drawn = (page: Page, paginated: boolean) => page.evaluate((sel) => {
  return Array.from(document.querySelectorAll<HTMLElement>(sel)).map((p) => ({
    text: (p.textContent ?? '').replace(/\u00a0/g, ' '),
    seq: Array.from(p.querySelectorAll<HTMLElement>('[data-field="SEQ"]')).map((f) => `${f.dataset.fieldTarget}=${f.textContent}`),
    nested: p.querySelectorAll('[data-field] [data-field]').length,
  }));
}, editable(paginated));

// (a request's label at the start of a paragraph, then its number: what a host numbering discovery requests looks for)
const QUERY = '(?<=(?:^|\\r)[ \\t]*INTERROGATORY NO\\.[ \\t]*)\\d+';
const TEXT = 'INTERROGATORY NO. 1: State your name.\nINTERROGATORY NO. 5: State your address.\nAnswer as in Interrogatory No. 2.';

const find = (page: Page) => page.evaluate((q) => (window as any).__ribbon.editor.findMatches(q, { regex: true }), QUERY);
const replace = (page: Page, fields: Array<{ index: number; code: string; result?: string }>) =>
  page.evaluate(([q, f]) => (window as any).__ribbon.editor.fieldMatches([{ query: q, options: { regex: true }, fields: f }]), [QUERY, fields] as const);

for (const paginated of [false, true]) {
  const view = paginated ? 'page view' : 'continuous view';

  test(`fieldMatches makes typed numbers SEQ fields as one undo step, the caret kept (${view})`, async ({ page }) => {
    await mount(page, TEXT, paginated);
    const found = await find(page);
    expect(found.map((m: any) => [m.index, m.text, m.field ?? null])).toEqual([[0, '1', null], [1, '5', null]]);

    // The caret in the second paragraph, after "State" (offset 26): the number before it grows from 5 to 12.
    await page.evaluate((sel) => {
      const e = (window as any).__ribbon.editor;
      const id = e.anchorIdOf(document.querySelectorAll<HTMLElement>(sel)[1]);
      e.placeCaretAt({ startAnchorId: id, startOffset: 26, endAnchorId: id, endOffset: 26 });
    }, editable(paginated));

    expect(await replace(page, [
      { index: 0, code: 'SEQ Interrogatory \\r 11', result: '11' },
      { index: 1, code: 'SEQ Interrogatory', result: '12' },
    ])).toBe(2);
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.seq)).toEqual([['Interrogatory=11'], ['Interrogatory=12'], []]);
    const after = await drawn(page, paginated);
    expect(after.map((p) => p.text)).toEqual([
      'INTERROGATORY NO. 11: State your name.', 'INTERROGATORY NO. 12: State your address.', 'Answer as in Interrogatory No. 2.']);
    expect(after.map((p) => p.nested)).toEqual([0, 0, 0]);
    const at = await page.evaluate(() => (window as any).__ribbon.editor.selectionDocumentRange());
    expect(at).toMatchObject({ startOffset: 27, endOffset: 27 });

    // findMatches now names the fields the numbers are in.
    expect((await find(page)).map((m: any) => m.field)).toEqual([{ kind: 'SEQ', target: 'Interrogatory' }, { kind: 'SEQ', target: 'Interrogatory' }]);

    // One undo step takes both back: typed numbers again.
    await page.evaluate(() => (window as any).__ribbon.editor.undo());
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.text)).toEqual([
      'INTERROGATORY NO. 1: State your name.', 'INTERROGATORY NO. 5: State your address.', 'Answer as in Interrogatory No. 2.']);
    expect((await drawn(page, paginated)).map((p) => p.seq.length)).toEqual([0, 0, 0]);
  });

  test(`fieldMatches replaces a whole field it finds a hit in; Update Fields agrees with the codes written (${view})`, async ({ page }) => {
    await mount(page, TEXT, paginated);
    expect(await replace(page, [
      { index: 0, code: 'SEQ Interrogatory', result: '1' },
      { index: 1, code: 'SEQ Interrogatory', result: '2' },
    ])).toBe(2);
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.seq)).toEqual([['Interrogatory=1'], ['Interrogatory=2'], []]);

    // The fields again, now starting at 26: each replaced whole, none nested in the old one.
    expect(await replace(page, [
      { index: 0, code: 'SEQ Interrogatory \\r 26', result: '26' },
      { index: 1, code: 'SEQ Interrogatory', result: '27' },
    ])).toBe(2);
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.seq)).toEqual([['Interrogatory=26'], ['Interrogatory=27'], []]);
    expect((await drawn(page, paginated)).map((p) => p.nested)).toEqual([0, 0, 0]);

    // The engine's Update Fields numbers them as the codes say (the \r 26 was written, the old fields are gone).
    expect(await page.evaluate(() => (window as any).__ribbon.editor.updateFields('all'))).toBe(true);
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.seq)).toEqual([['Interrogatory=26'], ['Interrogatory=27'], []]);
    expect((await drawn(page, paginated)).map((p) => p.text)).toEqual([
      'INTERROGATORY NO. 26: State your name.', 'INTERROGATORY NO. 27: State your address.', 'Answer as in Interrogatory No. 2.']);
  });
}

test('fieldMatches leaves out a hit cutting into a field, and does nothing with nothing to do', async ({ page }) => {
  await mount(page, TEXT, false);
  expect(await replace(page, [{ index: 0, code: 'SEQ Interrogatory', result: '1' }])).toBe(1);
  await expect.poll(async () => (await drawn(page, false))[0].seq).toEqual(['Interrogatory=1']);
  // "1:" begins inside the field and ends after it: left out.
  expect(await page.evaluate(() => (window as any).__ribbon.editor.fieldMatches([
    { query: '1:', fields: [{ index: 0, code: 'SEQ Other', result: '1:' }] },
  ]))).toBe(0);
  expect(await page.evaluate(() => (window as any).__ribbon.editor.fieldMatches([]))).toBe(0);
  expect(await page.evaluate(() => (window as any).__ribbon.editor.fieldMatches([{ query: 'zzz', fields: [{ index: 0, code: 'SEQ X' }] }]))).toBe(0);
  expect(await replace(page, [{ index: 7, code: 'SEQ Interrogatory' }])).toBe(0);
  expect(await replace(page, [{ index: 1, code: '' }])).toBe(0);
  expect((await drawn(page, false)).map((p) => p.seq)).toEqual([['Interrogatory=1'], [], []]);
});
