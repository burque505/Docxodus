import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * Editing beside tabs in the text, as in Word: what is typed goes where the caret was put, and the tabs stay. A signature
 * block is the case that matters most: two names side by side, a line break (Shift+Enter), the companies side by side, all
 * bold. There a click on the second company put the caret before the tabs, so its text was typed after the first one.
 */

test.describe.configure({ mode: 'parallel' });

const HOST = '#tab-host';
const B = '<w:rPr><w:b/></w:rPr>';
const T = (text: string) => `<w:r>${B}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const TABS = (n: number) => `<w:r>${B}${'<w:tab/>'.repeat(n)}</w:r>`;
const LINE = T('Cedar Holdings LLC') + TABS(4) + T('Maple Harbor LLC ');
const FIRST = `${T('First Signer, authorized signatory')}${TABS(1)}${T('Second Signer, authorized signatory')}<w:r>${B}<w:br/></w:r>`;
/** The line edited, in the kinds of paragraph the engine lays out in ways of their own. */
const LAYOUTS: Record<string, string> = {
  'after a line break': `<w:p>${FIRST}${LINE}</w:p>`,
  'in a paragraph of its own': `<w:p>${LINE}</w:p>`,
  // (a paste there split the line, as it did in every paragraph that has a style)
  'in a Body Text paragraph': `<w:p><w:pPr><w:pStyle w:val="BodyText"/></w:pPr>${LINE}</w:p>`,
  'at a tab stop': `<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="5040"/></w:tabs></w:pPr>${T('Cedar Holdings LLC')}${TABS(1)}${T('Maple Harbor LLC ')}</w:p>`,
  'all in one run, after a line break': `<w:p><w:r>${B}<w:t>First Signer</w:t><w:tab/><w:t>Second Signer</w:t><w:br/><w:t>Cedar Holdings LLC</w:t><w:tab/><w:tab/><w:tab/><w:tab/><w:t xml:space="preserve">Maple Harbor LLC </w:t></w:r></w:p>`,
  'in a paragraph with a tracked insertion': `<w:p><w:ins w:id="7" w:author="A" w:date="2026-01-01T00:00:00Z">${T('Dated: ')}</w:ins>${T('Cedar Holdings LLC')}${TABS(2)}${T('Maple Harbor LLC ')}</w:p>`,
  'in a table cell, after a line break': `<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr><w:p>${FIRST}${LINE}</w:p></w:tc></w:tr></w:tbl>`,
};
function docx(body: string): Uint8Array {
  const type = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rels = (id: string, kind: string, target: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/></Relationships>`;
  return storedZip(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type('document', 'document.main')}${type('styles', 'styles')}</Types>`,
    '_rels/.rels': rels('d', 'officeDocument', 'word/document.xml'),
    'word/_rels/document.xml.rels': rels('s', 'styles', 'styles.xml'),
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body><w:p>${T('IN WITNESS WHEREOF')}</w:p>${body}<w:p>${T('The end.')}</w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="120"/></w:pPr></w:style></w:styles>`,
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

async function open(page: Page, layout: string, options: { marks?: boolean; paginated?: boolean } = {}) {
  await page.setViewportSize({ width: 1400, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(([bytes, marks, paginated]) => {
    const w = window as any, host = document.createElement('div');
    host.id = 'tab-host';
    host.style.height = '860px';
    document.body.prepend(host);
    const r = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word' });
    r.setExports(w.Docxodus);
    r.open(new Uint8Array(bytes as number[]), 'made-up.docx');
    r.loader.done();
    r.editor.setPaginated(paginated);
    r.editor.setShowFormattingMarks(marks);
    w.__ribbon = r;
  }, [Array.from(docx(LAYOUTS[layout])), options.marks ?? true, options.paginated ?? true] as const);
  await expect(page.locator(`${HOST} .dxr-loader`)).toBeHidden();
  // The paragraph edited, found anew each time: Undo, a paste and the Tab key draw it again.
  await page.evaluate((host) => { (window as any).__edited = () => Array.from(document.querySelectorAll<HTMLElement>(`${host} [data-anchor][contenteditable="true"]`)).find((p) => p.textContent!.includes('Cedar'))!; }, HOST);
}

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
    for (const id of Object.keys(s.project().anchorIndex).filter((i) => /^(p|h|li):body:/.test(i))) {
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
  ['a word copied from it pasted at its start, typing', async (p) => { await drag(p, 0, WORD); await press(p, 'Control+c'); await clickAt(p, 'Maple', 0); await press(p, 'Control+v'); await p.waitForTimeout(150); await p.keyboard.type('Xy'); }, instead('Maple Xy', 0, 0)],
  ['a word pasted as plain text in the first company, typing', async (p) => { await p.evaluate(() => navigator.clipboard.writeText('Hill ')); await clickAt(p, 'Cedar', 'Cedar '.length); await press(p, 'Control+v'); await p.waitForTimeout(150); await p.keyboard.type('Xy '); }, (line) => line.replace('Cedar ', 'Cedar Hill Xy ')],
  // (as Windows has a word copied from a page: that page's line breaks came along, a space either side of the word)
  ['a word pasted as Windows hands it over', async (p) => { await clickAt(p, 'Maple', 0); await p.evaluate((html) => (window as any).__ribbon.editor.pasteContent({ html, text: 'Hill ' }), WINDOWS_COPY('Hill ')); await p.keyboard.type('Xy'); }, instead('Hill Xy', 0, 0)],
  ['a word pasted inside another as Windows hands it over', async (p) => { await clickAt(p, 'Maple', 2); await p.evaluate((html) => (window as any).__ribbon.editor.pasteContent({ html, text: 'Hill' }), WINDOWS_COPY('Hill')); await p.keyboard.type('Xy'); }, instead('HillXy', 2, 2)],
  ['its first word deleted, Undo', async (p) => { await drag(p, 0, WORD); await press(p, 'Delete'); await press(p, 'Control+z'); }, (line) => line],
];

for (const layout of Object.keys(LAYOUTS)) for (const [name, act, left] of EDITS) {
  if (layout.includes('table cell') && name.startsWith('another tab')) continue; // (Tab goes to the next cell there, as in Word)
  test(`${layout}: ${name}`, async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await open(page, layout);
    const line = await read(page), right = line.lastIndexOf('\t') + 1;
    await act(page, right, line.length);
    const want = left(line, right);
    expect(await read(page), 'on the page').toBe(want);
    expect(await saved(page), 'in the document').toBe(want);
  });
}

test('the arrow keys go over each tab, and typing at each stop goes there, forward and back', async ({ page }) => {
  await open(page, 'after a line break');
  const line = await read(page), right = line.lastIndexOf('\t') + 1, first = line.indexOf('\t');
  for (const back of [false, true]) for (let at = first; at <= right; at++) {
    if (back) { await clickAt(page, 'Maple', 2); await press(page, 'ArrowLeft', right + 2 - at); }
    else { await clickAt(page, 'Cedar', 'Cedar Holdings '.length); await press(page, 'ArrowRight', 3 + at - first); }
    await page.keyboard.type('X');
    expect(await read(page), `${back ? 'back' : 'forward'} to ${at}`).toBe(line.slice(0, at) + 'X' + line.slice(at));
    await press(page, 'Backspace');
    expect(await read(page), `Backspace at ${at}`).toBe(line);
  }
});

test('text typed after the tabs, in place of the text there, is as bold as it was', async ({ page }) => {
  await open(page, 'after a line break');
  await clickAt(page, 'Maple', 0);
  await press(page, 'Shift+End');
  await press(page, 'Delete');
  await page.keyboard.type('Oak');
  expect(await page.evaluate(() => getComputedStyle(getSelection()!.focusNode!.parentElement!).fontWeight)).toBe('700');
});

test('a click on the text of the second line stays there, where the first line has a tab above it', async ({ page }) => {
  await open(page, 'after a line break');
  const above = await page.evaluate(() => {
    const p = (window as any).__edited() as HTMLElement, tab = p.querySelector('[data-docx-tab]')!.getBoundingClientRect(), box = p.getBoundingClientRect();
    return { left: tab.left, right: tab.right, lineTwo: box.bottom - 5 };
  });
  await page.mouse.click((above.left + above.right) / 2, above.lineTwo);
  await page.keyboard.type('X');
  expect(await page.evaluate(() => (window as any).__edited().textContent!.startsWith('First Signer, authorized signatorySecond Signer, authorized signatory'))).toBe(true);
});