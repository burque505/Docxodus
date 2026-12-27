import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * Page view lets a paragraph run on across a page boundary, as Word does (page-split.ts). The
 * paragraph stays ONE editable element: only its lines are parted, so the caret, a selection and
 * typing go through the boundary. A paragraph longer than a page used to be cut off at the page's
 * foot; one that did not fit used to move whole.
 */

const HOST = '#sp-host';
const WORDS = 'the holder of this note may declare the unpaid balance due and payable at once and without notice to the maker';
/** `count` words, numbered, so that a word names its place. */
const text = (count: number, tag = 'w') => {
  const words = WORDS.split(' ');
  return Array.from({ length: count }, (_, i) => `${words[i % words.length]}${tag}${i}`).join(' ');
};
const p = (t: string, pPr = '', rest = '') =>
  `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r><w:t xml:space="preserve">${t}</w:t></w:r>${rest}</w:p>`;
const lines = (from: number, to: number) =>
  Array.from({ length: to - from + 1 }, (_, i) => p(`Line ${from + i}`)).join('');

/** A Letter document with 1" margins, 12pt text, single spacing and widow control on. */
function docx(body: string, notes: string[] = []): number[] {
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const part = (name: string, kind: string) =>
    `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const mark = (id: number, type: string, el: string) => `<w:footnote w:type="${type}" w:id="${id}"><w:p><w:r><w:${el}/></w:r></w:p></w:footnote>`;
  const footnotes = `<w:footnotes xmlns:w="${W_NS}">${mark(-1, 'separator', 'separator')}${mark(0, 'continuationSeparator', 'continuationSeparator')}`
    + `${notes.map((n, i) => `<w:footnote w:id="${i + 1}"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${n}</w:t></w:r></w:p></w:footnote>`).join('')}</w:footnotes>`;
  return Array.from(storedZip([
    { name: '[Content_Types].xml', data: xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + part('document', 'document.main') + part('styles', 'styles') + (notes.length ? part('footnotes', 'footnotes') : '') + '</Types>') },
    { name: '_rels/.rels', data: xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId1', 'officeDocument', 'word/document.xml')}</Relationships>`) },
    { name: 'word/_rels/document.xml.rels', data: xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId1', 'styles', 'styles.xml')}${notes.length ? rel('rId2', 'footnotes', 'footnotes.xml') : ''}</Relationships>`) },
    { name: 'word/styles.xml', data: xml(`<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>`
      + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>') },
    ...(notes.length ? [{ name: 'word/footnotes.xml', data: xml(footnotes) }] : []),
    { name: 'word/document.xml', data: xml(`<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${body}`
      + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
      + '</w:body></w:document>') },
  ]));
}

async function open(page: Page, bytes: number[], options: Record<string, unknown> = {}) {
  await page.setViewportSize({ width: 1200, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(async ({ bytes, options }) => {
    const w = window as any;
    const host = document.createElement('div');
    host.id = 'sp-host';
    host.style.cssText = 'height:800px;overflow:auto';
    document.body.replaceChildren(host);
    w.docxodusVerifyPageSlice = true;
    // (as the ribbon opens a document: in windows, which keeps each block's HTML for laying out some of the pages)
    const exports = w.Docxodus.getWasmExports ? w.Docxodus.getWasmExports() : w.Docxodus;
    w.editor = await w.Docxodus.DocxEditor.openAsync(host, new Uint8Array(bytes), exports,
      { paginated: true, windowSize: 40, onPreview: () => {}, ...options });

    const blocks = () => Array.from(host.querySelectorAll<HTMLElement>('.page-box .page-content [data-anchor][contenteditable="true"]'));
    w.block = (start: string) => blocks().find((b) => (b.textContent ?? '').trim().startsWith(start))!;
    /** The lines of `block` as they stand on the pages: per page how many, and where the first and the last one is
     *  in the page's text area; `lost`: lines outside every page's text area. */
    w.linesOf = (block: HTMLElement) => {
      const range = document.createRange();
      range.selectNodeContents(block);
      const middles: number[] = [];
      for (const r of Array.from(range.getClientRects())) {
        const y = (r.top + r.bottom) / 2;
        if (r.width > 0 && r.height > 0 && !middles.some((m) => Math.abs(m - y) < 4)) middles.push(y);
      }
      const areas = Array.from(host.querySelectorAll<HTMLElement>('.page-box .page-content')).map((c) => c.getBoundingClientRect());
      const pages: Record<number, number> = {};
      let lost = 0, firstGap = -1;
      for (const y of middles) {
        const i = areas.findIndex((a) => y > a.top && y < a.bottom);
        if (i < 0) { lost++; continue; }
        if (Object.keys(pages).length === 1 && !(i + 1 in pages)) firstGap = y - areas[i].top;
        pages[i + 1] = (pages[i + 1] ?? 0) + 1;
      }
      return { pages, lost, firstGap };
    };
    /** Every page's blocks and their lines there: what a layout of the whole document must repeat. */
    w.layout = () => blocks().map((b) => `${(b.textContent ?? '').trim().slice(0, 12)} ${JSON.stringify(w.linesOf(b).pages)}`);
    w.pageOfCaret = () => w.editor.pageInfo()?.page;
    /** The caret before character `offset` of `block`. */
    w.caretAt = (block: HTMLElement, offset: number) => {
      block.focus({ preventScroll: true });
      const walk = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
      for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null) {
        if (offset <= n.length) { getSelection()!.collapse(n, offset); return; }
        offset -= n.length;
      }
    };
  }, { bytes, options });
  await expect(page.locator(`${HOST} .page-box`).first()).toBeVisible();
}

const linesOf = (page: Page, start: string) => page.evaluate((s) => {
  const w = window as any;
  return w.linesOf(w.block(s)) as { pages: Record<number, number>; lost: number; firstGap: number };
}, start);
const layout = (page: Page) => page.evaluate(() => (window as any).layout() as string[]);

/** The pages as they are now are the pages a layout of the whole document makes. */
async function expectWholeLayout(page: Page) {
  const now = await layout(page);
  await page.evaluate(() => { const e = (window as any).editor; e.setPaginated(false); e.setPaginated(true); });
  expect(now).toEqual(await layout(page));
}

/** One page holds 46 or 47 of these lines; the counts below leave room for either. */
const LONG = 'thew0';

test('a paragraph longer than two pages shows every line on a page, and the next one stands below its end', async ({ page }) => {
  await open(page, docx(p('Before') + p(text(1080)) + p('After')));
  const { pages, lost, firstGap } = await linesOf(page, LONG);
  expect(lost, 'lines outside the pages').toBe(0);
  expect(Object.keys(pages)).toEqual(['1', '2', '3']);
  expect(firstGap, 'the first line of page 2 stands at the top of its text area').toBeLessThan(20);
  // (one element, whole)
  expect(await page.locator(`${HOST} .page-content [data-page-split]`).count()).toBe(1);
  const after = await page.evaluate(() => {
    const w = window as any, block = w.block('thew0') as HTMLElement;
    const range = document.createRange();
    range.selectNodeContents(block);
    const rects = Array.from(range.getClientRects());
    return (w.block('After') as HTMLElement).getBoundingClientRect().top - Math.max(...rects.map((r) => r.bottom));
  });
  expect(after).toBeGreaterThan(-3);
  expect(after).toBeLessThan(6);
});

test('typing above the break moves the lines over it before the next frame; a whole layout gives the same pages', async ({ page }) => {
  await open(page, docx(lines(1, 30) + p(text(420)) + p('After')));
  const before = await linesOf(page, LONG);
  expect(before.lost).toBe(0);
  expect(Object.keys(before.pages)).toEqual(['1', '2']);
  await page.evaluate(() => {
    const w = window as any;
    w.firstBox = document.querySelector('#sp-host .page-box');
    w.caretAt(w.block('thew0'), 0);
  });
  // (more than three lines' worth, a key at a time)
  await page.keyboard.type('typed words '.repeat(26));
  const typed = await linesOf(page, 'typed words');
  expect(typed.lost).toBe(0);
  expect(typed.pages[1]).toBe(before.pages[1]);
  expect(typed.pages[2]).toBeGreaterThan(before.pages[2] + 1);
  expect(await page.evaluate(() => (window as any).firstBox === document.querySelector('#sp-host .page-box')), 'the pages were not laid out again').toBe(true);
  await page.waitForTimeout(900);
  await expectWholeLayout(page);
});

test('typing at the end takes the caret to the next page, and Backspace back', async ({ page }) => {
  await open(page, docx(lines(1, 40) + p('Tail')));
  await page.evaluate(() => { const w = window as any; w.caretAt(w.block('Tail'), 4); });
  expect(await page.evaluate(() => (window as any).pageOfCaret())).toBe(1);
  await page.keyboard.type(` ${text(150)}`);
  // (there was no next page: it comes once the typing pauses)
  await expect.poll(async () => (await linesOf(page, 'Tail')).lost).toBe(0);
  const long = await linesOf(page, 'Tail');
  expect(Object.keys(long.pages)).toEqual(['1', '2']);
  expect(await page.evaluate(() => (window as any).pageOfCaret())).toBe(2);
  // (the caret in sight)
  const caret = await page.evaluate(() => {
    const r = getSelection()!.getRangeAt(0).getClientRects()[0], host = document.querySelector('#sp-host')!.getBoundingClientRect();
    return r ? { below: r.top - host.top, above: host.bottom - r.bottom } : null;
  });
  expect(caret!.below).toBeGreaterThanOrEqual(0);
  expect(caret!.above).toBeGreaterThanOrEqual(0);
  await page.evaluate(() => {
    const w = window as any, block = w.block('Tail') as HTMLElement;
    w.caretAt(block, 4);
    getSelection()!.extend(block, block.childNodes.length);
  });
  await page.keyboard.press('Backspace');
  await expect.poll(async () => (await linesOf(page, 'Tail')).pages).toEqual({ 1: 1 });
  expect(await page.locator(`${HOST} [data-page-split], ${HOST} [data-page-split-rest]`).count()).toBe(0);
});

test('the lines on the second page take a click, the caret crosses the boundary, a selection spans it', async ({ page }) => {
  await open(page, docx(lines(1, 30) + p(text(420)) + p('After')));
  // a line near the top of page 2: its second
  const at = await page.evaluate(() => {
    const w = window as any, block = w.block('thew0') as HTMLElement;
    const content = document.querySelectorAll<HTMLElement>('#sp-host .page-box .page-content')[1];

    const range = document.createRange();
    range.selectNodeContents(block);
    const second = () => Array.from(range.getClientRects()).filter((r) => r.top > content.getBoundingClientRect().top - 4 && r.width > 0)[2];
    const host = document.querySelector<HTMLElement>('#sp-host')!;
    host.scrollTop += second().top - host.getBoundingClientRect().top - 300;
    const line = second();
    return { x: line.left + 60, y: (line.top + line.bottom) / 2 };
  });
  await page.mouse.click(at.x, at.y);
  expect(await page.evaluate(() => (window as any).pageOfCaret())).toBe(2);
  await page.keyboard.type('HERE');
  const typedAt = await page.evaluate(() => {
    const w = window as any, r = getSelection()!.getRangeAt(0).getClientRects()[0];
    return { y: (r.top + r.bottom) / 2, inBlock: w.block('thew0').contains(getSelection()!.focusNode) };
  });
  expect(typedAt.inBlock).toBe(true);
  expect(Math.abs(typedAt.y - at.y)).toBeLessThan(24);
  // up over the boundary and down again
  for (let i = 0; i < 2; i++) await page.keyboard.press('ArrowUp');
  expect(await page.evaluate(() => (window as any).pageOfCaret())).toBe(1);
  await page.keyboard.press('ArrowDown');
  expect(await page.evaluate(() => (window as any).pageOfCaret())).toBe(2);
  // from here to four lines above: one selection in one paragraph
  await page.keyboard.press('Home');
  for (let i = 0; i < 4; i++) await page.keyboard.press('Shift+ArrowUp');
  const selected = await page.evaluate(() => {
    const s = getSelection()!, w = window as any, block = w.block('thew0') as HTMLElement;
    return { words: s.toString().trim().split(/\s+/).length, inside: block.contains(s.anchorNode) && block.contains(s.focusNode) };
  });
  expect(selected.inside).toBe(true);
  expect(selected.words).toBeGreaterThan(20);
});

test('Enter in the part on the second page splits the paragraph there; Backspace joins it, Undo brings the pages back', async ({ page }) => {
  await open(page, docx(lines(1, 30) + p(text(420)) + p('After')));
  const before = await layout(page);
  const word = await page.evaluate(() => {
    const w = window as any, block = w.block('thew0') as HTMLElement, all = block.textContent ?? '';
    const offset = all.lastIndexOf(' ', Math.floor(all.length * 0.8)) + 1;
    w.caretAt(block, offset);
    return all.slice(offset).split(' ')[0];
  });
  await page.keyboard.press('Enter');
  const head = await linesOf(page, LONG), tail = await linesOf(page, word);
  expect([head.lost, tail.lost]).toEqual([0, 0]);
  expect(Object.keys(head.pages)).toEqual(['1', '2']);
  expect(Object.keys(tail.pages)).toEqual(['2']);
  await page.keyboard.press('Backspace');
  await expect.poll(() => layout(page)).toEqual(before);
  await page.keyboard.press('Control+z');
  await expect.poll(async () => (await linesOf(page, word))?.pages).toEqual(tail.pages);
  await page.keyboard.press('Control+z');
  await expect.poll(() => layout(page)).toEqual(before);
});

test('Enters above a split paragraph lay out only the pages from there, as a whole layout would', async ({ page }) => {
  await open(page, docx(lines(1, 30) + p(text(900)) + lines(31, 120)));
  await page.evaluate(() => { const w = window as any; w.editor.lastPageSliceVerify = w.editor.lastPageSliceSkip = null; w.caretAt(w.block('Line 20'), 7); });
  for (let i = 0; i < 6; i++) await page.keyboard.press('Enter');
  await page.waitForTimeout(1200);
  const { skip, verify } = await page.evaluate(() => {
    const e = (window as any).editor;
    return { skip: e.lastPageSliceSkip, verify: e.lastPageSliceVerify };
  });
  expect(skip).toBeNull();
  expect(verify ?? []).toEqual([]);
  expect((await linesOf(page, LONG)).lost).toBe(0);
  await expectWholeLayout(page);
});

test.describe('where a paragraph may not break', () => {
  test.describe.configure({ timeout: 150000 }); // (each opens several documents)
  /** `filler` one-line paragraphs, then `body`; how the paragraph starting with `start` stands on the pages. */
  async function standing(page: Page, filler: number, body: string, start: string, notes: string[] = []) {
    await open(page, docx(lines(1, filler) + body + p('After'), notes));
    return linesOf(page, start);
  }
  /** How many one-line paragraphs fill the first page. */
  async function pageful(page: Page): Promise<number> {
    await open(page, docx(lines(1, 70)));
    return page.locator(`${HOST} .page-box`).first().locator('.page-content [data-anchor][contenteditable="true"]').count();
  }

  test('widow control: no single line is left on either page', async ({ page }) => {
    const full = await pageful(page);
    const words = 36; // (three lines and a bit: four)
    const four = await standing(page, 0, p(text(words)), LONG);
    const count = four.pages[1];
    expect(count).toBeGreaterThanOrEqual(3);
    // room for one line only: all of it goes on
    expect((await standing(page, full - 1, p(text(words)), LONG)).pages).toEqual({ 2: count });
    // room for all but the last line: two go on
    const split = await standing(page, full - count + 1, p(text(words)), LONG);
    expect(split.pages).toEqual(count === 3 ? { 2: 3 } : { 1: count - 2, 2: 2 });
    // widow control off: the last line goes on by itself
    expect((await standing(page, full - count + 1, p(text(words), '<w:widowControl w:val="0"/>'), LONG)).pages).toEqual({ 1: count - 1, 2: 1 });
  });

  test('Keep lines together moves the paragraph whole', async ({ page }) => {
    const full = await pageful(page);
    const kept = await standing(page, full - 4, p(text(80), '<w:keepLines/>'), LONG);
    expect(Object.keys(kept.pages)).toEqual(['2']);
    expect(kept.lost).toBe(0);
  });

  test('a footnote stands on the page of the line that cites it', async ({ page }) => {
    const cite = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
    const full = await pageful(page);
    const split = await standing(page, full - 6, p(text(150), '', cite), LONG, ['The note.']);
    expect(Object.keys(split.pages)).toEqual(['1', '2']);
    expect(split.lost).toBe(0);
    const notes = await page.evaluate(() => Array.from(document.querySelectorAll<HTMLElement>('#sp-host .page-box'))
      .map((box) => /The note\./.test(box.textContent ?? '')));
    expect(notes.slice(0, 2)).toEqual([false, true]);
  });
});

test('the numbers a contents table takes are those of the pages shown, and a print breaks the paragraph at the same line', async ({ page }) => {
  await open(page, docx(lines(1, 30) + p(text(420)) + p('After')));
  const { view, print, unid } = await page.evaluate(() => {
    const w = window as any;
    return { view: w.editor.pageMap(), print: w.editor.pageMap(false, { splitParagraphs: true }), unid: w.block('thew0').getAttribute('data-anchor') };
  });
  const later = (map: Record<string, string>) => Object.entries(map).filter(([k]) => k.startsWith(`${unid}@`));
  expect(view[unid]).toBe('1');
  expect(later(view)).toHaveLength(1);
  expect(later(view)[0][1]).toBe('2');
  expect(later(view)).toEqual(later(print));
});

test('zoomed, every line is still on a page; without the option paragraphs stay whole, and come back', async ({ page }) => {
  await open(page, docx(lines(1, 30) + p(text(420)) + p('After')));
  const before = await linesOf(page, LONG);
  for (const zoom of [1.37, 0.8, 1]) {
    await page.evaluate((z) => (window as any).editor.setZoom(z), zoom);
    await expect.poll(async () => { const now = await linesOf(page, LONG); return { lost: now.lost, pages: now.pages }; }, `zoom ${zoom}`)
      .toEqual({ lost: 0, pages: before.pages });
  }
  await page.evaluate(() => (window as any).editor.setSplitParagraphs(false));
  expect(Object.keys((await linesOf(page, LONG)).pages)).toEqual(['2']);
  expect(await page.locator(`${HOST} [data-page-split]`).count()).toBe(0);
  await page.evaluate(() => (window as any).editor.setSplitParagraphs(true));
  expect((await linesOf(page, LONG)).pages).toEqual(before.pages);
});
