import { test, expect, type Page } from '@playwright/test';

/**
 * (dAHKxodus fork) fieldMatches: a host replaces hits of finds with fields as one undo step (numbers typed by hand made
 * SEQ fields), each with its own code and the result it shows until fields are updated; findMatches says which hits are
 * inside a field's result, and a hit there gives that field the new code, kept whole with the bookmarks around it (no
 * field inside another), so a cross-reference to a request's number follows it when the requests are numbered again
 * (with `updateFields`, in the same undo step). In the continuous view and in page view.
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
const replace = (page: Page, fields: Array<{ index: number; code: string; result?: string }>, options: { updateFields?: boolean } = {}) =>
  page.evaluate(([q, f, o]) => (window as any).__ribbon.editor.fieldMatches([{ query: q, options: { regex: true }, fields: f }], o),
    [QUERY, fields, options] as const);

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

  test(`fieldMatches gives a field it finds a hit in the new code, kept whole; updateFields shows the numbers at once (${view})`, async ({ page }) => {
    await mount(page, TEXT, paginated);
    expect(await replace(page, [
      { index: 0, code: 'SEQ Interrogatory', result: '1' },
      { index: 1, code: 'SEQ Interrogatory', result: '2' },
    ])).toBe(2);
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.seq)).toEqual([['Interrogatory=1'], ['Interrogatory=2'], []]);

    // New codes for the fields, now starting at 26: the same fields, none nested in another; the numbers wait for an update.
    expect(await replace(page, [
      { index: 0, code: 'SEQ Interrogatory \\r 26', result: '26' },
      { index: 1, code: 'SEQ Interrogatory', result: '27' },
    ])).toBe(2);
    expect((await drawn(page, paginated)).map((p) => p.seq)).toEqual([['Interrogatory=1'], ['Interrogatory=2'], []]);
    expect((await drawn(page, paginated)).map((p) => p.nested)).toEqual([0, 0, 0]);

    // The engine's Update Fields numbers them as the codes say (the \r 26 was written).
    expect(await page.evaluate(() => (window as any).__ribbon.editor.updateFields('all'))).toBe(true);
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.seq)).toEqual([['Interrogatory=26'], ['Interrogatory=27'], []]);
    expect((await drawn(page, paginated)).map((p) => p.text)).toEqual([
      'INTERROGATORY NO. 26: State your name.', 'INTERROGATORY NO. 27: State your address.', 'Answer as in Interrogatory No. 2.']);

    // With updateFields the numbers show at once, and one undo step takes codes and numbers back.
    expect(await replace(page, [
      { index: 0, code: 'SEQ Interrogatory \\r 3', result: '3' },
      { index: 1, code: 'SEQ Interrogatory', result: '4' },
    ], { updateFields: true })).toBe(2);
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.seq)).toEqual([['Interrogatory=3'], ['Interrogatory=4'], []]);
    await page.evaluate(() => (window as any).__ribbon.editor.undo());
    await expect.poll(async () => (await drawn(page, paginated)).map((p) => p.seq)).toEqual([['Interrogatory=26'], ['Interrogatory=27'], []]);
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

test('a cross-reference to a request\'s number follows it when the requests are numbered again', async ({ page }) => {
  await mount(page, TEXT, false);
  expect(await replace(page, [
    { index: 0, code: 'SEQ Interrogatory', result: '1' },
    { index: 1, code: 'SEQ Interrogatory', result: '2' },
  ])).toBe(2);
  await expect.poll(async () => (await drawn(page, false)).map((p) => p.seq)).toEqual([['Interrogatory=1'], ['Interrogatory=2'], []]);

  // The "2" typed in the third paragraph made a reference to the second request's number; then, after it, words and a
  // reference to the first request's number, in one undo step.
  const ids = (sel: string) => page.evaluate((s) => Array.from(document.querySelectorAll<HTMLElement>(s))
    .map((p) => (window as any).__ribbon.editor.anchorIdOf(p)), sel);
  let [first, second, third] = await ids(editable(false));
  expect(await page.evaluate(([second, third]) => (window as any).__ribbon.editor.insertCrossReference(
    { startAnchorId: third, startOffset: 31, endAnchorId: third, endOffset: 32 }, { anchorId: second, part: 'number' }, { hyperlink: true }).ok,
  [second, third])).toBe(true);
  [first, second, third] = await ids(editable(false));
  expect(await page.evaluate(([first, third]) => (window as any).__ribbon.editor.insertCrossReference(
    { startAnchorId: third, startOffset: 33, endAnchorId: third, endOffset: 33 }, { anchorId: first, part: 'number' }, { hyperlink: true },
    ' See also Interrogatory No. ').ok, [first, third])).toBe(true);
  const third$ = async () => (await drawn(page, false))[2].text;
  await expect.poll(third$).toBe('Answer as in Interrogatory No. 2. See also Interrogatory No. 1');
  const marks = await page.evaluate(() => (window as any).__ribbon.editor.bookmarks(true)
    .filter((b: any) => b.name.startsWith('_Ref')).map((b: any) => b.text).sort());
  expect(marks).toEqual(['1', '2']);
  await page.evaluate(() => (window as any).__ribbon.editor.undo());
  await expect.poll(third$).toBe('Answer as in Interrogatory No. 2.');
  await page.evaluate(() => (window as any).__ribbon.editor.redo());
  await expect.poll(third$).toBe('Answer as in Interrogatory No. 2. See also Interrogatory No. 1');

  // A new start for the requests: the references follow, in the same step.
  expect(await replace(page, [
    { index: 0, code: 'SEQ Interrogatory \\r 10', result: '10' },
    { index: 1, code: 'SEQ Interrogatory', result: '11' },
  ], { updateFields: true })).toBe(2);
  await expect.poll(async () => (await drawn(page, false)).map((p) => p.text)).toEqual([
    'INTERROGATORY NO. 10: State your name.', 'INTERROGATORY NO. 11: State your address.',
    'Answer as in Interrogatory No. 11. See also Interrogatory No. 10']);

  // A request typed in before the second, numbered as the others: its number a field, the later ones and the
  // references to them one more.
  [first] = await ids(editable(false));
  await page.evaluate((first) => {
    const e = (window as any).__ribbon.editor;
    e.placeCaretAt({ startAnchorId: first, startOffset: 1000000, endAnchorId: first, endOffset: 1000000 });
    e.insertText('\nINTERROGATORY NO. 0: State your age.');
  }, first);
  await expect.poll(async () => (await drawn(page, false)).length).toBe(4);
  expect((await find(page)).map((m: any) => [m.text, m.field?.kind ?? null])).toEqual([['10', 'SEQ'], ['0', null], ['11', 'SEQ']]);
  expect(await replace(page, [
    { index: 0, code: 'SEQ Interrogatory \\r 10', result: '10' },
    { index: 1, code: 'SEQ Interrogatory', result: '11' },
    { index: 2, code: 'SEQ Interrogatory', result: '12' },
  ], { updateFields: true })).toBe(3);
  await expect.poll(async () => (await drawn(page, false)).map((p) => p.text)).toEqual([
    'INTERROGATORY NO. 10: State your name.', 'INTERROGATORY NO. 11: State your age.', 'INTERROGATORY NO. 12: State your address.',
    'Answer as in Interrogatory No. 12. See also Interrogatory No. 10']);

  // The request referred to deleted, its paragraph selected to the next one's start: numbered again, the reference to it
  // says its source is gone, as Word's does.
  await page.locator(editable(false)).nth(2).focus();
  await page.evaluate((sel) => {
    const all = document.querySelectorAll<HTMLElement>(sel);
    const range = document.createRange();
    range.setStart(all[2], 0);
    range.setEnd(all[3], 0);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, editable(false));
  await page.keyboard.press('Delete');
  await expect.poll(async () => (await drawn(page, false)).length).toBe(3);
  expect(await replace(page, [
    { index: 0, code: 'SEQ Interrogatory \\r 10', result: '10' },
    { index: 1, code: 'SEQ Interrogatory', result: '11' },
  ], { updateFields: true })).toBe(2);
  await expect.poll(async () => (await drawn(page, false)).map((p) => p.text)).toEqual([
    'INTERROGATORY NO. 10: State your name.', 'INTERROGATORY NO. 11: State your age.',
    'Answer as in Interrogatory No. Error! Reference source not found.. See also Interrogatory No. 10']);
});
