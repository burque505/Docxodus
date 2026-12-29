import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * (dAHKxodus fork) Ordinary editing in a header or footer, as fork-tabs-editing.spec.ts has it for the page's text: what is
 * typed, deleted or pasted goes where the caret is, the tabs stay, and every page shows it, each with its own page number.
 * With `typingUndo: 'word'`, as dAHKxodus mounts the editor, a finished word, a pause and a save store the typing while the
 * caret stays: the other pages kept the old text then, and closing the footer had nothing left to show on them.
 */

test.describe.configure({ mode: 'parallel' });

const HOST = '#hf-host';
const B = '<w:rPr><w:b/></w:rPr>';
const T = (text: string) => `<w:r>${B}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const TABS = (n: number) => `<w:r>${B}${'<w:tab/>'.repeat(n)}</w:r>`;
const LINE = T('Cedar Holdings LLC') + TABS(4) + T('Maple Harbor LLC ');
const FIRST = `${T('First Signer, authorized signatory')}${TABS(1)}${T('Second Signer, authorized signatory')}<w:r>${B}<w:br/></w:r>`;
const F = (code: string) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const STYLED = (inner: string) => `<w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr>${inner}</w:p>`;
const BANDS = ['footer', 'header'] as const;
const LAYOUTS: Record<string, string> = {
  'at the center and right tabs': STYLED(T('Cedar Holdings LLC') + TABS(2) + T('Maple Harbor LLC ')),
  'after a line break': STYLED(FIRST + T('Cedar Holdings LLC') + TABS(2) + T('Maple Harbor LLC ')),
  'before a page number': STYLED(T('Cedar Holdings LLC') + TABS(2) + T('Maple Page ') + F('PAGE') + T(' of ') + F('NUMPAGES')),
  'before a page number, after a line break': STYLED(T('Made-up file 12') + '<w:r><w:br/></w:r>' + T('Cedar Holdings LLC') + TABS(2) + T('Maple Page ') + F('PAGE') + T(' of ') + F('NUMPAGES')),
};
function docx(band: string, inner: string): Uint8Array {
  const type = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const rels = (r: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${r}</Relationships>`;
  const clauses = Array.from({ length: 60 }, (_, i) => `<w:p>${T(`Clause ${i + 1}. The Lender agrees to make the Loan to the Borrower on the terms of this made-up agreement.`)}</w:p>`).join('');
  const tag = band === 'footer' ? 'ftr' : 'hdr';
  return storedZip(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type('document', 'document.main')}${type('styles', 'styles')}${type(`${band}1`, band)}</Types>`,
    '_rels/.rels': rels(rel('d', 'officeDocument', 'word/document.xml')),
    'word/_rels/document.xml.rels': rels(rel('s', 'styles', 'styles.xml') + rel('b1', band, `${band}1.xml`)),
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${clauses}<w:sectPr><w:${band}Reference w:type="default" r:id="b1"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    [`word/${band}1.xml`]: `<w:${tag} xmlns:w="${W_NS}">${inner}</w:${tag}>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs></w:pPr></w:style></w:styles>`,
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

async function open(page: Page, band: string, layout: string, options: { marks?: boolean; paginated?: boolean } = {}) {
  await page.setViewportSize({ width: 1400, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(([bytes, marks, paginated]) => {
    const w = window as any, host = document.createElement('div');
    host.id = 'hf-host';
    host.style.height = '860px';
    document.body.prepend(host);
    const r = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word' });
    r.setExports(w.Docxodus);
    r.open(new Uint8Array(bytes as number[]), 'made-up.docx');
    r.loader.done();
    r.editor.setPaginated(paginated);
    r.editor.setShowFormattingMarks(marks);
    w.__ribbon = r;
  }, [Array.from(docx(band, LAYOUTS[layout])), options.marks ?? true, options.paginated ?? true] as const);
  await expect(page.locator(`${HOST} .dxr-loader`)).toBeHidden();
  await page.locator(`${HOST} .page-box [data-anchor][contenteditable="true"]`).first().waitFor();
  await page.evaluate((which) => (window as any).__ribbon.exec('goToHeaderFooter', { which, page: 2 }), band);
  await page.waitForTimeout(100);
  await page.evaluate(([host, band]) => { (window as any).__edited = () => Array.from(document.querySelectorAll<HTMLElement>(`${host} .page-${band}[data-hf-active] [data-anchor][contenteditable="true"]`)).find((p) => p.textContent!.includes('Cedar'))!; }, [HOST, band] as const);
}
/** The document's own page numbers are the last ones written, not a page's: not compared. */
const plain = (t: string | null) => t?.replace(/Page \d+ of \d+/, 'Page N of N') ?? null;
/** `line` as page `n` of `total` shows it. */
const onPage = (line: string, n: number, total: number) => line.replace('Page N of N', `Page ${n} of ${total}`);
/** The line on every page, the header or footer open or closed. */
const onEveryPage = (page: Page, band: string) => page.evaluate(([host, band]) => Array.from(document.querySelectorAll(`${host} .page-box`)).map((box) => {
  const copy = box.querySelector(`.page-${band}`)?.cloneNode(true) as HTMLElement | undefined;
  copy?.querySelectorAll('[data-docx-tab]').forEach((t) => { t.textContent = '\t'; });
  const text = (copy?.textContent ?? '').replace(/[\u200e\u200f]/g, '');
  return text.slice(text.indexOf('Cedar'));
}), [HOST, band] as const);

/** Its text from the first company on, tabs and breaks as characters. */
const read = (page: Page) => page.evaluate(() => {
  const copy = (window as any).__edited().cloneNode(true) as HTMLElement;
  copy.querySelectorAll('[data-docx-tab]').forEach((t) => { t.textContent = '\t'; });
  const text = copy.textContent!.replace(/[\u200e\u200f]/g, '');
  return text.slice(text.indexOf('Cedar'));
});
/** The same, as the document saved now has it. */
const saved = (page: Page) => page.evaluate(() => {
  const w = window as any, W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const s = w.Docxodus.openTypedSession(w.__ribbon.editor.save());
  try {
    for (const id of Object.keys(s.project().anchorIndex).filter((i) => /^(p|h|li):(ftr|hdr)/.test(i))) {
      const text = Array.from(new DOMParser().parseFromString(s.raw.getXml(id), 'application/xml').getElementsByTagNameNS(W, '*'))
        .map((e) => e.localName === 't' ? e.textContent : e.localName === 'tab' && e.parentElement!.localName === 'r' ? '\t' : '').join('');
      if (text.includes('Cedar')) return text.slice(text.indexOf('Cedar'));
    }
    return null;
  } finally { s.close(); }
});
/** Where the character `at` of that text begins on the screen (of the last text node holding `word`). */
const place = (page: Page, word: string, at: number) => page.evaluate(([word, at]) => {
  const walker = document.createTreeWalker((window as any).__edited(), NodeFilter.SHOW_TEXT);
  let text: Text | null = null;
  for (let n = walker.nextNode(); n; n = walker.nextNode()) if ((n as Text).data.includes(word as string)) text = n as Text;
  const from = text!.data.indexOf(word as string) + (at as number);
  const range = document.createRange();
  range.setStart(text!, Math.max(0, from - 1));
  range.setEnd(text!, from + 1);
  const rects = range.getClientRects(), r = rects[rects.length - 1];
  const edge = document.createRange();
  edge.setStart(text!, from);
  const e = edge.getClientRects()[0];
  return { x: (e?.left ?? r.left) + 0.5, y: r.top + r.height / 2 };
}, [word, at] as const);
const clickAt = async (page: Page, word: string, at: number) => { const p = await place(page, word, at); await page.mouse.click(p.x, p.y); };
const press = async (page: Page, key: string, times = 1) => { for (let i = 0; i < times; i++) await page.keyboard.press(key); };
const drag = async (page: Page, from: number, to: number) => {
  const a = await place(page, 'Maple', from), b = await place(page, 'Maple', to);
  await page.mouse.move(a.x, a.y);
  await page.mouse.down();
  await page.mouse.move((a.x + b.x) / 2, b.y, { steps: 4 });
  await page.mouse.move(b.x, b.y, { steps: 4 });
  await page.mouse.up();
};
/** A click in the room of the last tab, `across` of its width. */
const clickInLastTab = async (page: Page, across: number) => {
  const p = await page.evaluate((across) => {
    const tabs = (window as any).__edited().querySelectorAll('[data-docx-tab]'), r = tabs[tabs.length - 1].getBoundingClientRect();
    return { x: r.left + r.width * across, y: r.top - 4 };
  }, across);
  await page.mouse.click(p.x, p.y);
};
/** Longer than the pause after which what was typed is committed, and the paragraph drawn again. */
const pause = (page: Page) => page.waitForTimeout(1300);

/** The clipboard's HTML for `text` copied in dAHKxodus on Windows, as the program was given it. */
const WINDOWS_COPY = (text: string) => `<html>\r\n<body>\r\n<!--StartFragment--><span style="color: rgb(0, 0, 0); font-family: &quot;Times New Roman&quot;, serif; font-size: 16px; font-weight: 400; white-space: pre-wrap; display: inline !important; float: none;">${text}</span><!--EndFragment-->\r\n</body>\r\n</html>`;

/** What a person does (`right`: where the text after the tabs begins, `all`: the line's length), and the line it leaves. */
type Edit = [name: string, act: (page: Page, right: number, all: number) => Promise<void>, left: (line: string, right: number) => string];
/** `text` in place of the characters from `from` to `to` after the tabs (all of them without `to`). */
const instead = (text: string, from = 0, to?: number) => (line: string, right: number) =>
  line.slice(0, right + from) + text + (to === undefined ? '' : line.slice(right + to));
const WORD = 'Maple '.length;
const EDITS: Edit[] = [
  ['a click before the text after the tabs, typing', async (p) => { await clickAt(p, 'Maple', 0); await p.keyboard.type('Xy'); }, instead('Xy', 0, 0)],
  ['its first word taken by Backspace, another typed', async (p) => { await clickAt(p, 'Maple', WORD); await press(p, 'Backspace', WORD); await p.keyboard.type('Oak '); }, instead('Oak ', 0, WORD)],
  ['its first word taken by Delete, another typed', async (p) => { await clickAt(p, 'Maple', 0); await press(p, 'Delete', WORD); await p.keyboard.type('Oak '); }, instead('Oak ', 0, WORD)],
  ['its first word dragged over, Delete, another typed', async (p) => { await drag(p, 0, WORD); await press(p, 'Delete'); await p.keyboard.type('Oak '); }, instead('Oak ', 0, WORD)],
  ['its first word dragged over backward, Backspace, another typed', async (p) => { await drag(p, WORD, 0); await press(p, 'Backspace'); await p.keyboard.type('Oak '); }, instead('Oak ', 0, WORD)],
  ['its first word dragged over and typed over', async (p) => { await drag(p, 0, WORD); await p.keyboard.type('Oak '); }, instead('Oak ', 0, WORD)],
  ['its first word deleted, a pause, another typed', async (p) => { await drag(p, 0, WORD); await press(p, 'Delete'); await pause(p); await p.keyboard.type('Oak '); }, instead('Oak ', 0, WORD)],
  ['its first word taken by Ctrl+Backspace, another typed', async (p) => { await clickAt(p, 'Maple', WORD); await press(p, 'Control+Backspace'); await p.keyboard.type('Oak '); }, instead('Oak ', 0, WORD)],
  ['its first word taken by Ctrl+Delete, another typed', async (p) => { await clickAt(p, 'Maple', 0); await press(p, 'Control+Delete'); await p.keyboard.type('Oak '); }, instead('Oak ', 0, WORD)],
  ['all of it selected with Shift+End, Delete, new text', async (p) => { await clickAt(p, 'Maple', 0); await press(p, 'Shift+End'); await press(p, 'Delete'); await p.keyboard.type('Oak'); }, instead('Oak')],
  ['all of it taken by Backspace, new text', async (p, right, all) => { await clickAt(p, 'Maple', 2); await press(p, 'End'); await press(p, 'Backspace', all - right); await p.keyboard.type('Oak'); }, instead('Oak')],
  ['all of it taken by Backspace, a pause, new text, a pause, more', async (p, right, all) => { await clickAt(p, 'Maple', 2); await press(p, 'End'); await press(p, 'Backspace', all - right); await pause(p); await p.keyboard.type('Oak'); await pause(p); await p.keyboard.type(' Hill'); }, instead('Oak Hill')],
  ['Backspace before it takes a tab, typing', async (p) => { await clickAt(p, 'Maple', 0); await press(p, 'Backspace'); await p.keyboard.type('Xy'); }, (line, right) => line.slice(0, right - 1) + 'Xy' + line.slice(right)],
  // (Ctrl with them beside tabs: measured in Word 16, one tab a press, and spaces before the tab they follow)
  ['Ctrl+Backspace before it takes one tab, typing', async (p) => { await clickAt(p, 'Maple', 0); await press(p, 'Control+Backspace'); await p.keyboard.type('Xy'); }, instead('Xy', -1, 0)],
  ['Ctrl+Backspace twice takes its first word, then one tab, typing', async (p) => { await clickAt(p, 'Maple', WORD); await press(p, 'Control+Backspace', 2); await p.keyboard.type('Xy'); }, instead('Xy', -1, WORD)],
  ['spaces typed before it, Ctrl+Backspace takes them, typing', async (p) => { await clickAt(p, 'Maple', 0); await p.keyboard.type('  '); await press(p, 'Control+Backspace'); await p.keyboard.type('Xy'); }, instead('Xy', 0, 0)],
  ['Ctrl+Delete before the tabs takes one tab, typing', async (p) => { await clickAt(p, 'Cedar', 'Cedar Holdings '.length); await press(p, 'ArrowRight', 3); await press(p, 'Control+Delete'); await p.keyboard.type('Xy'); }, (line) => line.replace('LLC\t', 'LLCXy')],
  ['Left past a tab, typing', async (p) => { await clickAt(p, 'Maple', 0); await press(p, 'ArrowLeft'); await p.keyboard.type('Xy'); }, instead('Xy', -1, -1)],
  ['another tab before it, typing', async (p) => { await clickAt(p, 'Maple', 0); await press(p, 'Tab'); await p.keyboard.type('Xy'); }, instead('\tXy', 0, 0)],
  ['the end of the text before the tabs taken by Backspace, another typed', async (p) => { await clickAt(p, 'Cedar', 'Cedar Holdings '.length); await press(p, 'ArrowRight', 3); await press(p, 'Backspace', 3); await p.keyboard.type('Inc'); }, (line) => line.replace('LLC\t', 'Inc\t')],
  ['a click in the left half of the last tab, typing', async (p) => { await clickInLastTab(p, 0.2); await p.keyboard.type('Xy'); }, instead('Xy', -1, -1)],
  ['a click in the right half of the last tab, typing', async (p) => { await clickInLastTab(p, 0.8); await p.keyboard.type('Xy'); }, instead('Xy', 0, 0)],
  ['its first word cut and pasted back', async (p) => { await drag(p, 0, WORD); await press(p, 'Control+x'); await p.waitForTimeout(150); await press(p, 'Control+v'); await p.waitForTimeout(150); }, (line) => line],
  // (a paste: the line stayed whole in the page's text, and split in a header or footer, whose paragraphs have a style)
  ['a word copied from it pasted at its start, typing', async (p) => { await drag(p, 0, WORD); await press(p, 'Control+c'); await clickAt(p, 'Maple', 0); await press(p, 'Control+v'); await p.waitForTimeout(150); await p.keyboard.type('Xy'); }, instead('Maple Xy', 0, 0)],
  ['a word pasted as plain text in the first company, typing', async (p) => { await p.evaluate(() => navigator.clipboard.writeText('Hill ')); await clickAt(p, 'Cedar', 'Cedar '.length); await press(p, 'Control+v'); await p.waitForTimeout(150); await p.keyboard.type('Xy '); }, (line) => line.replace('Cedar ', 'Cedar Hill Xy ')],
  ['a word pasted over its first word', async (p) => { await p.evaluate(() => navigator.clipboard.writeText('Oak ')); await drag(p, 0, WORD); await press(p, 'Control+v'); await p.waitForTimeout(150); }, instead('Oak ', 0, WORD)],
  // (stored while the caret stays)
  ['two finished words', async (p) => { await clickAt(p, 'Maple', 0); await p.keyboard.type('Old Oak '); }, instead('Old Oak ', 0, 0)],
  ['a word, a pause', async (p) => { await clickAt(p, 'Maple', 0); await p.keyboard.type('Xy'); await pause(p); }, instead('Xy', 0, 0)],
  ['a word, a save', async (p) => { await clickAt(p, 'Maple', 0); await p.keyboard.type('Xy'); await p.evaluate(() => { (window as any).__ribbon.editor.save(); }); }, instead('Xy', 0, 0)],
  ['a word, a pause, a save, a finished word', async (p) => { await clickAt(p, 'Maple', 0); await p.keyboard.type('Xy'); await pause(p); await p.evaluate(() => { (window as any).__ribbon.editor.save(); }); await p.keyboard.type('z '); }, instead('Xyz ', 0, 0)],
  // (as Windows has a word copied from a page: that page's line breaks came along, a space either side of the word)
  ['a word pasted as Windows hands it over', async (p) => { await clickAt(p, 'Maple', 0); await p.evaluate((html) => (window as any).__ribbon.editor.pasteContent({ html, text: 'Hill ' }), WINDOWS_COPY('Hill ')); await p.keyboard.type('Xy'); }, instead('Hill Xy', 0, 0)],
  ['a word pasted inside another as Windows hands it over', async (p) => { await clickAt(p, 'Maple', 2); await p.evaluate((html) => (window as any).__ribbon.editor.pasteContent({ html, text: 'Hill' }), WINDOWS_COPY('Hill')); await p.keyboard.type('Xy'); }, instead('HillXy', 2, 2)],
  ['its first word deleted, Undo', async (p) => { await drag(p, 0, WORD); await press(p, 'Delete'); await press(p, 'Control+z'); }, (line) => line],
];

/** All of the edits in a footer; in a header, whose code is the same, on a line with a page number. */
for (const band of BANDS) for (const layout of Object.keys(LAYOUTS)) for (const [name, act, left] of EDITS) {
  if (band === 'header' && layout !== 'before a page number') continue;
  if (layout.includes('page number') && name.startsWith('all of it')) continue; // (a field takes a press of its own)
  test(`${band}, ${layout}: ${name}`, async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await open(page, band, layout);
    const line = await read(page), right = line.lastIndexOf('\t') + 1;
    expect(line, 'the line edited').toMatch(/^Cedar Holdings LLC\t\tMaple /);
    await act(page, right, line.length);
    const want = plain(left(line, right))!, total = await page.locator(`${HOST} .page-box`).count();
    expect(total).toBeGreaterThan(1);
    const all = Array.from({ length: total }, (_, i) => onPage(want, i + 1, total));
    expect(await read(page), 'on the page').toBe(all[1]);
    // While it is open the other pages follow the typing it stored, once that rests.
    if (/pause$|save$|finished words?$/.test(name)) await expect.poll(() => onEveryPage(page, band), { message: 'on every page, open' }).toEqual(all);
    await page.keyboard.press('Escape');
    await expect(page.locator('[data-hf-active]')).toHaveCount(0);
    expect(await onEveryPage(page, band), 'on every page, closed').toEqual(all);
    expect(plain(await saved(page)), 'in the document, closed').toBe(want);
  });
}

for (const pauses of [false, true]) for (const layout of ['at the center and right tabs', 'before a page number']) {
  test(`from one page's footer straight to another's, ${pauses ? 'with' : 'without'} pauses, ${layout}`, async ({ page }) => {
    await open(page, 'footer', layout);
    const total = await page.locator(`${HOST} .page-box`).count();
    expect(total).toBeGreaterThan(2);
    let line = plain(await read(page))!;
    await page.keyboard.type('Ab ');
    if (pauses) await pause(page);
    line = `Ab ${line}`;
    // (page 1's not opened yet, page 2's open before, page 3's not opened yet, page 1's open before)
    for (const [i, n] of [1, 2, 3, 1].entries()) {
      const at = await page.evaluate(async ([host, n]) => {
        const area = document.querySelectorAll<HTMLElement>(`${host} .page-footer`)[(n as number) - 1];
        area.scrollIntoView({ block: 'center' });
        await new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done)));
        const walker = document.createTreeWalker(area, NodeFilter.SHOW_TEXT);
        let text = walker.nextNode() as Text;
        while (!text.data.includes('LLC')) text = walker.nextNode() as Text;
        const range = document.createRange(), from = text.data.indexOf('LLC');
        range.setStart(text, from);
        range.setEnd(text, from + 1);
        const r = range.getBoundingClientRect();
        return { x: r.left + 0.3, y: r.top + r.height / 2 };
      }, [HOST, n] as const);
      await page.mouse.click(at.x, at.y);
      const caret = await page.evaluate((host) => {
        const at = document.getSelection()!, box = at.focusNode!.parentElement!.closest('.page-box');
        const before = document.createRange();
        before.setStart(at.focusNode!.parentElement!.closest('[data-anchor]')!, 0);
        before.setEnd(at.focusNode!, at.focusOffset);
        return { page: Array.from(document.querySelectorAll(`${host} .page-box`)).indexOf(box!) + 1, typing: !!document.activeElement?.closest('[data-hf-active]'), before: before.toString().replace(/[‎‏]/g, '') };
      }, HOST);
      expect(caret, `the caret, after a click in page ${n}'s`).toMatchObject({ page: n, typing: true });
      // (without a pause the page clicked gets the typing with the click, and its text moves on under the pointer)
      expect(line.startsWith(caret.before), caret.before).toBe(true);
      if (pauses) expect(caret.before, 'before the caret').toBe(line.slice(0, line.indexOf('LLC')));
      const word = `W${i} `;
      await page.keyboard.type(word);
      if (pauses) await pause(page);
      line = caret.before + word + line.slice(caret.before.length);
    }
    await page.keyboard.press('Escape');
    const shown = await page.evaluate((host) => Array.from(document.querySelectorAll(`${host} .page-footer`)).map((area) => {
      const copy = area.cloneNode(true) as HTMLElement;
      copy.querySelectorAll('[data-docx-tab]').forEach((t) => { t.textContent = '\t'; });
      return copy.textContent!.replace(/[\u200e\u200f]/g, '');
    }), HOST);
    expect(shown).toEqual(Array.from({ length: total }, (_, i) => onPage(line, i + 1, total)));
  });
}
