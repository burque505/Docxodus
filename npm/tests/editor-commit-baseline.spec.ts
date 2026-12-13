import { test, expect, Page } from '@playwright/test';

// (dAHKxodus fork) A commit of the typing while the caret stays in the block (`commitTyping`: a host's save or autosave;
// a word's end or a pause with typingUndo "word"; the commit before Ctrl+Z) takes the block's text as its new baseline
// (`markCommitted`), as the blur commit does. With a stale baseline the next commit made the same edit again: typing went
// in twice, or the engine refused the edit, which stopped Ctrl+Z.

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const fc = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const code = (text: string) => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
const REF_PARAGRAPH = run('See ') + fc('begin') + code(' REF Target \\h ') + fc('separate') + run('Target text') + fc('end')
  + run(' here.');
const TARGET_PARAGRAPH = '<w:bookmarkStart w:id="0" w:name="Target"/>' + run('Target text') + '<w:bookmarkEnd w:id="0"/>';

/** An editor over a blank document whose paragraph holds `content`, with `after` as the next paragraph. */
async function open(page: Page, paginated: boolean, content: string, after?: string) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ paginated, content, after }) => {
    const w = window as any;
    const D = w.Docxodus;
    const s = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const anchor = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    const start = (s.raw.getXml(anchor) as string).match(/^<w:p\b[^>]*>/)![0].replace(/\/>$/, '>');
    const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    if (after && !s.raw.insertXml(anchor, 'after', `<w:p ${ns}>${after}</w:p>`).success) throw new Error('insert');
    if (!s.raw.replaceXml(anchor, `${start}${content}</w:p>`).success) throw new Error('replace');
    const bytes = s.save();
    s.close();
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = D.DocxEditor.open(container, bytes, D, { paginated, onEditFailed: (e: unknown) => w.failures.push(e) });
    w.block = () => container.querySelector<HTMLElement>('p[data-anchor][contenteditable="true"]');
  }, { paginated, content, after });
}

/** The first paragraph's text as the saved document holds it, and the edits the editor reported refused. */
const saved = (page: Page) => page.evaluate(() => {
  const w = window as any;
  const s = w.Docxodus.openTypedSession(w.editor.save());
  try {
    const id = Object.keys(s.project().anchorIndex).find((a) => a.startsWith('p:'))!;
    return { text: s.getAnchorInfo(id).visibleText as string, failures: w.failures as unknown[] };
  } finally { s.close(); }
});

const shown = (page: Page) => page.evaluate(() =>
  ((window as any).block().textContent ?? '').replace(/[‎‏]/g, '').replace(/ /g, ' '));

for (const paginated of [false, true]) {
  const view = paginated ? 'page view' : 'flowing';

  test(`typing committed while the caret stays, then more typing: Ctrl+Z and Ctrl+Y make each edit once (${view})`, async ({ page }) => {
    await open(page, paginated, run('Start'));
    await page.evaluate(() => (window as any).block().focus());
    await page.keyboard.press('End');
    await page.keyboard.type(' one');
    await page.evaluate(() => (window as any).editor.commitTyping()); // as a host's save does
    await page.keyboard.type(' two');
    await page.keyboard.press('Control+z');
    expect(await shown(page)).toBe('Start one');
    await page.keyboard.press('Control+y');
    expect(await saved(page)).toEqual({ text: 'Start one two', failures: [] });
  });

  test(`Backspace takes a cross-reference whole, a save commits it, and Ctrl+Z gives it back (${view})`, async ({ page }) => {
    await open(page, paginated, REF_PARAGRAPH, TARGET_PARAGRAPH);
    await page.evaluate(() => {
      const block: HTMLElement = (window as any).block();
      block.focus();
      const range = document.createRange();
      range.setStartAfter(block.querySelector('[data-field]')!);
      range.collapse(true);
      getSelection()!.removeAllRanges();
      getSelection()!.addRange(range);
    });
    await page.keyboard.press('Backspace');
    expect(await saved(page)).toEqual({ text: 'See  here.', failures: [] }); // (the save commits it)
    await page.keyboard.press('Control+z');
    expect(await shown(page)).toBe('See Target text here.');
    expect(await saved(page)).toEqual({ text: 'See Target text here.', failures: [] });
  });
}
