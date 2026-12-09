import { test, expect, type Page } from '@playwright/test';

/**
 * Page view's re-layout after an edit overfills a page lays out only the pages from that one on
 * (M13 pageSlice), not the whole document. The pages it leaves must be the pages a whole layout
 * makes: with `globalThis.docxodusVerifyPageSlice` the editor lays the whole document out right
 * after each slice and lists the pages that differ (`lastPageSliceVerify`; per page its numbers,
 * section, first and last block, header and footer text).
 *
 * The document: 200 lines; a continuous section starts at line 70 (it shares the page section 0
 * ends on, so the two flow as one run of pages) and a next-page section at line 150.
 */

/** Builds the document in a draft editor, then opens it in page view. `cfg`: lines, breaks
 *  ([line, start]), footer (a "page X of Y" footer), restartAt (a line whose section restarts
 *  its page numbers at 1). */
const BUILD = `
  async (cfg) => {
    const D = window.Docxodus;
    const exports = D.getWasmExports ? D.getWasmExports() : D;
    const scratch = document.createElement('div');
    document.body.appendChild(scratch);
    const draft = D.DocxEditor.openBlank(scratch, exports, {});
    const lines = Array.from({ length: cfg.lines }, (_, i) => 'Line ' + (i + 1) + ' of the document');
    scratch.querySelector('[data-anchor][contenteditable="true"]').focus();
    draft.exec('pasteText', { text: lines.join('\\n') });
    const caretAtEndOf = (line) => {
      const block = Array.from(scratch.querySelectorAll('[data-anchor][contenteditable="true"]'))
        .find((b) => (b.textContent || '').trim() === 'Line ' + line + ' of the document');
      block.focus();
      const range = document.createRange();
      range.selectNodeContents(block);
      range.collapse(false);
      getSelection().removeAllRanges();
      getSelection().addRange(range);
    };
    for (const [line, start] of cfg.breaks) {
      caretAtEndOf(line);
      draft.exec('sectionBreak', { start });
    }
    if (cfg.footer) {
      caretAtEndOf(1);
      draft.exec('pageNumber', { field: 'pageOfTotal' });
    }
    if (cfg.restartAt) {
      caretAtEndOf(cfg.restartAt);
      draft.exec('pageNumbering', { start: 1 });
    }
    const bytes = draft.save();
    draft.close();
    scratch.remove();
    const host = document.createElement('div');
    host.id = 'ps-host';
    host.style.height = '700px';
    host.style.overflow = 'auto';
    document.body.appendChild(host);
    globalThis.docxodusVerifyPageSlice = true;
    // (the anchors each single-block render was for, in window.__renders)
    const bridge = { ...exports.DocxSessionBridge };
    const renderBlock = bridge.RenderEditorBlockHtml;
    window.__renders = [];
    bridge.RenderEditorBlockHtml = (...args) => { window.__renders.push(args[1]); return renderBlock(...args); };
    window.__editor = await D.DocxEditor.openAsync(host, bytes, { ...exports, DocxSessionBridge: bridge }, {
      paginated: true, windowSize: 40, onPreview: () => {},
    });
  }`;

interface Build { lines: number; breaks: Array<[number, string]>; footer?: boolean; restartAt?: number }

/** 200 lines; a continuous section starts at line 70 (it shares the page section 0 ends on, so
 *  the two flow as one run of pages) and a next-page section at line 150. */
const RUNS: Build = { lines: 200, breaks: [[70, 'continuous'], [150, 'nextPage']] };

async function open(page: Page, cfg: Build = RUNS) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(`(${BUILD})(${JSON.stringify(cfg)})`);
  await expect(page.locator('#ps-host .page-box').nth(3)).toBeAttached();
}

/** The sections of the pages, in order. */
const pageSections = (page: Page) => page.evaluate(() =>
  Array.from(document.querySelectorAll<HTMLElement>('#ps-host .page-box')).map((b) => Number(b.dataset.sectionIndex)));

/** Click at the start of the second-to-last block of page `index`, then Enter four times. */
async function enterAtFootOf(page: Page, index: number) {
  const p = await page.evaluate((i) => {
    const box = document.querySelectorAll<HTMLElement>('#ps-host .page-box')[i]!;
    const bl = box.querySelectorAll<HTMLElement>('.page-content [data-anchor][contenteditable="true"]');
    const b = bl[bl.length - 2]!;
    b.scrollIntoView({ block: 'center' });
    const r = b.getBoundingClientRect();
    const e = (window as any).__editor;
    e.lastPageSliceSkip = null;
    e.lastPageSliceVerify = null;
    return { x: r.left + 4, y: r.top + r.height / 2 };
  }, index);
  await page.mouse.click(p.x, p.y);
  await page.keyboard.press('Home');
  for (let i = 0; i < 4; i++) await page.keyboard.press('Enter');
}

/** Waits for the re-layout, then: no fallback to the whole document, and the same pages as one. */
async function expectSlicedLikeWhole(page: Page) {
  await expect.poll(() => page.evaluate(() => {
    const e = (window as any).__editor;
    return e.lastPageSliceVerify !== null || e.lastPageSliceSkip !== null;
  }), { timeout: 10000 }).toBe(true);
  const { skip, verify } = await page.evaluate(() => {
    const e = (window as any).__editor;
    return { skip: e.lastPageSliceSkip, verify: e.lastPageSliceVerify };
  });
  expect(skip, 'fell back to the whole document').toBeNull();
  expect(verify).toEqual([]);
}

test.describe('DocxEditor — page view lays out only the pages from an overfilled one (page slice)', () => {
  test.beforeEach(async ({ page }) => { await open(page); });

  test('section 0, whose run goes on with the continuous section 1', async ({ page }) => {
    const sections = await pageSections(page);
    expect(sections).toContain(1);
    expect(sections[0]).toBe(0);
    await enterAtFootOf(page, 0);
    await expectSlicedLikeWhole(page);
  });

  test('a page of the continuous section 1 (past the page it shares with section 0)', async ({ page }) => {
    const sections = await pageSections(page);
    const index = sections.indexOf(1);
    expect(index).toBeGreaterThan(0);
    await enterAtFootOf(page, index);
    await expectSlicedLikeWhole(page);
  });

  test('Undo of the Enters takes the paragraphs off the pages and lays out only pages from there; Redo puts them back', async ({ page }) => {
    const count = () => page.evaluate(() => document.querySelectorAll('#ps-host .page-box .page-content [data-anchor][contenteditable="true"]').length);
    const before = await count();
    await enterAtFootOf(page, 0);
    await expectSlicedLikeWhole(page);
    expect(await count()).toBe(before + 4);
    for (const [key, expected] of [['Control+z', before], ['Control+y', before + 4]] as const) {
      await page.evaluate(() => {
        const e = (window as any).__editor;
        e.lastPageSliceSkip = null;
        e.lastPageSliceVerify = null;
        e.lastReconcileFallback = 'not yet';
      });
      // (Undo may take back the four Enters as one step or one at a time: until they are all back)
      for (let i = 0; i < 4 && await count() !== expected; i++) {
        await page.keyboard.press(key);
        const { fallback, skip, verify } = await page.evaluate(() => {
          const e = (window as any).__editor;
          return { fallback: e.lastReconcileFallback, skip: e.lastPageSliceSkip, verify: e.lastPageSliceVerify };
        });
        expect(fallback, `${key}: whole document (slice: ${skip})`).toBeNull();
        expect(verify).toEqual([]);
      }
      expect(await count()).toBe(expected);
    }
  });

  test('the last section, a run of its own', async ({ page }) => {
    const sections = await pageSections(page);
    const index = sections.indexOf(2);
    expect(index).toBeGreaterThan(0);
    await enterAtFootOf(page, index);
    await expectSlicedLikeWhole(page);
  });
});

/**
 * An Undo in page view swaps the paragraphs it changed where they are. A swapped paragraph carries
 * the render plan's signature, as a mount leaves every paragraph: without it the next Undo saw it
 * as changed again and rendered it once more (and every one after that), pages from the paragraph
 * that did change.
 */
test.describe('DocxEditor — page view Undo renders only the paragraphs it changes', () => {
  test('a paragraph one Undo put back is not rendered again by the next', async ({ page }) => {
    await open(page);
    await page.evaluate(() => {
      (window as any).__line = (n: number) => Array.from(document.querySelectorAll<HTMLElement>('#ps-host .page-box [data-anchor][contenteditable="true"]'))
        .find((b) => (b.textContent ?? '').trim().startsWith(`Line ${n} of the document`))!;
    });
    const typeAtEndOf = (line: number, text: string) => page.evaluate(([line, text]) => {
      const block = (window as any).__line(line) as HTMLElement;
      block.focus();
      const range = document.createRange();
      range.selectNodeContents(block);
      range.collapse(false);
      getSelection()!.removeAllRanges();
      getSelection()!.addRange(range);
      (window as any).__editor.exec('insertText', { text });
    }, [line, text] as const);
    // One Undo, and what it did: whether it fell back to the whole document, the anchors it
    // rendered, and line 5's and line 190's text, anchor and signature after it.
    const undo = () => page.evaluate(() => {
      const w = window as any;
      const e = w.__editor;
      e.lastReconcileFallback = 'not yet';
      w.__renders = [];
      e.exec('undo');
      const line = (n: number) => {
        const b = w.__line(n) as HTMLElement;
        return { text: (b.textContent ?? '').trim(), anchor: b.getAttribute('data-anchor')!, sig: b.getAttribute('data-render-sig') };
      };
      return { fallback: e.lastReconcileFallback as string | null, renders: (w.__renders as string[]).slice(), line5: line(5), line190: line(190) };
    });

    await typeAtEndOf(5, ' five');
    await typeAtEndOf(190, ' one ninety');
    const first = await undo();
    expect(first.fallback, 'first Undo: whole document').toBeNull();
    expect(first.line190.text).toBe('Line 190 of the document');
    expect(first.line5.text).toBe('Line 5 of the document five');
    expect(first.line190.sig, 'the paragraph the Undo put back has no signature').not.toBeNull();
    const second = await undo();
    expect(second.fallback, 'second Undo: whole document').toBeNull();
    expect(second.line5.text).toBe('Line 5 of the document');
    expect(second.renders.some((id) => id.endsWith(':' + second.line5.anchor)), `line 5 not rendered: ${second.renders}`).toBe(true);
    expect(second.renders.filter((id) => id.endsWith(':' + second.line190.anchor)), 'line 190 rendered again').toEqual([]);
  });
});

/**
 * The page count changes: 40 new lines in the short first section give it more pages, and their
 * Undo takes them away again. Only the first section's pages are laid out; every later page is
 * renumbered: its physical and displayed numbers, and its "page X of Y" footer.
 */
test.describe('DocxEditor — page slice: a section that gains or loses pages renumbers the pages after it', () => {
  const pageCount = (page: Page) => page.evaluate(() => document.querySelectorAll('#ps-host .page-box').length);

  async function growThenUndo(page: Page) {
    const before = await pageCount(page);
    await page.evaluate(() => {
      const e = (window as any).__editor;
      const block = Array.from(document.querySelectorAll<HTMLElement>('#ps-host .page-box [data-anchor][contenteditable="true"]'))
        .find((b) => (b.textContent ?? '').trim() === 'Line 10 of the document')!;
      block.focus();
      const range = document.createRange();
      range.selectNodeContents(block);
      range.collapse(false);
      getSelection()!.removeAllRanges();
      getSelection()!.addRange(range);
      e.lastPageSliceSkip = null;
      e.lastPageSliceVerify = null;
      e.exec('insertText', { text: '\n'.repeat(40) });
    });
    await expectSlicedLikeWhole(page);
    const grown = await pageCount(page);
    expect(grown).toBeGreaterThan(before);
    // (the 40 lines may come back as more than one Undo step: until the pages are as they were)
    for (let i = 0; i < 45 && await pageCount(page) !== before; i++) {
      await page.evaluate(() => {
        const e = (window as any).__editor;
        e.lastPageSliceSkip = null;
        e.lastPageSliceVerify = null;
        e.lastReconcileFallback = 'not yet';
        e.exec('undo');
      });
      const { fallback, skip, verify } = await page.evaluate(() => {
        const e = (window as any).__editor;
        return { fallback: e.lastReconcileFallback, skip: e.lastPageSliceSkip, verify: e.lastPageSliceVerify };
      });
      expect(fallback, `undo ${i + 1}: whole document (slice: ${skip})`).toBeNull();
      expect(verify ?? []).toEqual([]);
    }
    expect(await pageCount(page)).toBe(before);
  }

  test('numbers going on across the sections: every later page moves on, and back', async ({ page }) => {
    await open(page, { lines: 150, breaks: [[20, 'nextPage'], [100, 'nextPage']], footer: true });
    await growThenUndo(page);
  });

  test('a later section restarting at 1: its pages keep their displayed numbers, the page count changes', async ({ page }) => {
    await open(page, { lines: 150, breaks: [[20, 'nextPage'], [100, 'nextPage']], footer: true, restartAt: 120 });
    await growThenUndo(page);
  });
});
