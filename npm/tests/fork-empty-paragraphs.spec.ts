import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';
import { readZipEntry } from './zip.js';

/**
 * Text typed in an empty paragraph that has formatting of its own (a bold blank line, a signature line in a larger size)
 * keeps it, and the spaces typed first, as in Word 16 (docs/ooxml_corner_cases.md, "Text typed in an empty paragraph").
 * Before, the spaces were lost where the paragraph was bold or italic, and any size, color, underline and highlight
 * everywhere: the page showed them until the text was stored. The page and the document are compared in one notation.
 */

test.describe.configure({ mode: 'parallel' });

const HOST = '#empty-host';
const T = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
const SIZED = '<w:color w:val="C00000"/><w:sz w:val="36"/><w:u w:val="single"/>';

/** The formatting of an empty paragraph's mark, and what text in it then has. */
const MARKS: Record<string, { mark: string; has: string; item?: boolean }> = {
  'plain': { mark: '', has: '' },
  'bold': { mark: '<w:b/>', has: 'b' },
  'italic': { mark: '<w:i/>', has: 'i' },
  'bold and larger': { mark: '<w:b/><w:sz w:val="36"/>', has: 'b 36' },
  'larger, colored and underlined': { mark: SIZED, has: 'u 36 C00000' },
  'a bold list item': { mark: '<w:b/>', has: 'b', item: true },
  'a larger, colored, underlined list item': { mark: SIZED, has: 'u 36 C00000', item: true },
};
const paragraph = ({ mark, item }: { mark: string; item?: boolean }, text = '') => `<w:p><w:pPr>${item ? ITEM : ''}${mark ? `<w:rPr>${mark}</w:rPr>` : ''}</w:pPr>${text}</w:p>`;

function docx(body: string): Uint8Array {
  const main = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const over = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="${main}${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const rels = (x: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${x}</Relationships>`;
  return storedZip(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${over('document', 'document.main')}${over('styles', 'styles')}${over('numbering', 'numbering')}</Types>`,
    '_rels/.rels': rels(rel('d', 'officeDocument', 'word/document.xml')),
    'word/_rels/document.xml.rels': rels(rel('s', 'styles', 'styles.xml') + rel('n', 'numbering', 'numbering.xml')),
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body><w:p>${T('The line before.')}</w:p>${body}<w:p>${T('The line after.')}</w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

async function open(page: Page, body: string, tracked: boolean) {
  await page.setViewportSize({ width: 1500, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(({ bytes, options, id }) => {
    const w = window as any, host = document.createElement('div');
    host.id = id; host.style.height = '860px'; document.body.prepend(host);
    w.__refused = [];
    const ribbon = w.__ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', onEditFailed: (e: any) => w.__refused.push(e?.code ?? 'error'), ...options });
    ribbon.setExports(w.Docxodus); ribbon.open(new Uint8Array(bytes), 'made-up.docx');
    host.querySelectorAll('.dxr-loader').forEach((e) => e.remove());
    ribbon.editor.setPaginated(true);
  }, { bytes: Array.from(docx(body)), options: tracked ? { showRevisions: true, trackedChanges: 1, revisionAuthor: 'Me' } : {}, id: HOST.slice(1) });
}

const between = (lines: string[]) => lines.slice(1, -1).join('¶').replace(/\u00a0/g, ' ');

/** The lines between the outer two, as the page shows them: each stretch of text in brackets, its look before it. */
const looks = async (page: Page) => between(await page.evaluate((blocks) => Array.from(document.querySelectorAll<HTMLElement>(blocks)).map((block) => {
  let out = '', was: string | null = null;
  const put = (at: Element, text: string) => {
    const c = getComputedStyle(at), [r, g, b] = (c.color.match(/\d+/g) ?? []).map(Number), changed = !!at.closest('ins, del');
    const lined = (e: Element | null): boolean => !!e && e !== block && ((!e.matches('ins') && getComputedStyle(e).textDecorationLine.includes('underline')) || lined(e.parentElement));
    const look = [Number(c.fontWeight) > 500 && 'b', c.fontStyle === 'italic' && 'i', lined(at) && 'u', Math.round(parseFloat(c.fontSize) * 1.5) !== 24 && String(Math.round(parseFloat(c.fontSize) * 1.5)),
      !changed && (r || g || b) && [r, g, b].map((n) => n.toString(16).padStart(2, '0')).join('').toUpperCase()].filter(Boolean).join(' ');
    if (look !== was) out += `${was === null ? '' : ']'}${look}[`;
    was = look; out += text;
  };
  const walk = (node: Node): void => {
    if (node instanceof Text) { const text = node.data.replace(/[\u200e\u200f]/g, ''); if (text) put(node.parentElement!, text); return; }
    const e = node as HTMLElement;
    if (e.matches('[data-list-marker], .rev-para-mark-del')) return;
    if (e.matches('br')) { if (e.nextSibling || e.parentElement!.nextSibling) put(e.parentElement!, '\n'); return; }
    e.childNodes.forEach(walk);
  };
  walk(block);
  return was === null ? '' : `${out}]`;
}), `${HOST} .page-content [data-anchor][contenteditable="true"]`));

/** The same of the document as it is saved now. */
const saved = async (page: Page) => {
  const bytes = Buffer.from(await page.evaluate(() => Array.from((window as any).__ribbon.editor.save() as Uint8Array)));
  return between(await page.evaluate(([text, W]) => Array.from(new DOMParser().parseFromString(text, 'application/xml').getElementsByTagNameNS(W, 'p')).map((p) => {
    let out = '', was: string | null = null;
    for (const r of Array.from(p.getElementsByTagNameNS(W, 'r'))) {
      const props = Array.from(Array.from(r.children).find((c) => c.localName === 'rPr')?.children ?? []);
      const val = (name: string) => { const e = props.find((c) => c.localName === name); return e ? e.getAttributeNS(W, 'val') || 'on' : null; };
      const tracked = !!r.closest('ins');
      const look = [val('b') && 'b', val('i') && 'i', val('u') && 'u', val('sz'), !tracked && val('color')].filter(Boolean).join(' ');
      const held = Array.from(r.children).map((c) => (c.localName === 't' ? c.textContent : c.localName === 'br' ? '\n' : '')).join('');
      if (!held) continue;
      if (look !== was) out += `${was === null ? '' : ']'}${look}[`;
      was = look; out += held;
    }
    return was === null ? '' : `${out}]`;
  }), [readZipEntry(bytes, 'word/document.xml'), W_NS]));
};

const pause = (page: Page) => page.waitForTimeout(1300);
/** The caret in line `n` of the page (the first one is 0), at its end. */
const caretIn = (page: Page, n: number) => page.evaluate(([blocks, n]) => {
  const block = document.querySelectorAll<HTMLElement>(blocks as string)[n as number];
  block.focus(); getSelection()!.selectAllChildren(block); getSelection()!.collapseToEnd();
}, [`${HOST} .page-content [data-anchor][contenteditable="true"]`, n] as const);

/** What is done in the empty paragraph, and its text then, a line for each paragraph. */
const WAYS: Record<string, { act: (page: Page) => Promise<unknown>; text: string }> = {
  'a word': { act: (p) => p.keyboard.type('now'), text: 'now' },
  'spaces first': { act: (p) => p.keyboard.type('  now'), text: '  now' },
  'a space, a pause, a word': { act: async (p) => { await p.keyboard.type(' '); await pause(p); await p.keyboard.type('now'); }, text: ' now' },
  'a word, a pause, more': { act: async (p) => { await p.keyboard.type(' now'); await pause(p); await p.keyboard.type(' and'); }, text: ' now and' },
  'only spaces': { act: (p) => p.keyboard.type('   '), text: '   ' },
  'a space at the end': { act: (p) => p.keyboard.type('now '), text: 'now ' },
  'a line break': { act: async (p) => { await p.keyboard.type(' now'); await p.keyboard.press('Shift+Enter'); await p.keyboard.type(' then'); }, text: ' now\n then' },
  'Enter in the text': { act: async (p) => { await p.keyboard.type(' now'); await p.keyboard.press('ArrowLeft'); await p.keyboard.press('Enter'); await p.keyboard.type(' x'); }, text: ' no¶ xw' },
  'Enter, then spaces': { act: async (p) => { await p.keyboard.type('now'); await p.keyboard.press('Enter'); await p.keyboard.type('  x'); }, text: 'now¶  x' },
  'taken away and typed again': { act: async (p) => { await p.keyboard.type(' ab'); await pause(p); for (let i = 0; i < 3; i++) await p.keyboard.press('Backspace'); await pause(p); await p.keyboard.type(' cd'); }, text: ' cd' },
  'taken away at once and typed again': { act: async (p) => { await p.keyboard.type(' ab'); for (let i = 0; i < 3; i++) await p.keyboard.press('Backspace'); await p.keyboard.type(' cd'); }, text: ' cd' },
};

for (const tracked of [false, true]) test.describe(tracked ? 'with changes tracked' : 'plain', () => {
  for (const [name, mark] of Object.entries(MARKS)) for (const [way, { act, text }] of Object.entries(WAYS)) {
    test(`${name}: ${way}`, async ({ page }) => {
      await open(page, paragraph(mark), tracked);
      await caretIn(page, 1);
      await act(page);
      const has = mark.has.split(' ').filter((x) => !tracked || !/^[0-9A-F]{6}$/.test(x)).join(' ');    // (added text shows its author's color)
      const want = text.split('¶').map((line) => `${has}[${line}]`).join('¶');
      // (added text is underlined; the browser can do that itself until the text is stored)
      const shown = (look: string) => (tracked ? look.replace(/\bu ?(?=[^\[]*\[)/g, '').replace(/ \[/g, '[') : look);
      expect(shown(await looks(page)), 'the page').toBe(shown(want));
      expect(await saved(page), 'the document').toBe(want);
      await pause(page);
      expect(await looks(page), 'the page once stored').toBe(want);
      expect(await page.evaluate(() => (window as any).__refused)).toEqual([]);
      await page.keyboard.type('!');    // the caret is where it was
      expect(await saved(page)).toBe(way === 'Enter in the text' ? want.replace('xw]', 'x!w]') : want.replace(/\]$/, '!]'));
    });
  }
});

test('Ctrl+Z takes text typed in a bold empty paragraph away, Ctrl+Y brings it back', async ({ page }) => {
  await open(page, paragraph(MARKS['bold and larger']), false);
  await caretIn(page, 1);
  await page.keyboard.type('  now');
  await pause(page);
  await page.keyboard.press('Control+z');
  await page.keyboard.press('Control+z');
  expect(await saved(page)).toBe('');
  for (let i = 0; i < 3; i++) await page.keyboard.press('Control+y');
  expect(await saved(page)).toBe('b 36[  now]');
  expect(await looks(page)).toBe('b 36[  now]');
});

test('Bold on a selection of text just typed after spaces in a larger empty paragraph takes the selected text', async ({ page }) => {
  await open(page, paragraph(MARKS['larger, colored and underlined']), false);
  await caretIn(page, 1);
  await page.keyboard.type('  now');
  for (let i = 0; i < 2; i++) await page.keyboard.press('Shift+ArrowLeft');
  await page.keyboard.press('Control+b');
  expect(await saved(page)).toBe('u 36 C00000[  n]b u 36 C00000[ow]');
});

// Backspace and Delete beside spaces that are all a line holds, or that end it: one space at a time goes, and the lines are
// joined only where none is left, as in Word. Before, spaces counted as nothing there: Backspace after the only space of a line
// joined it to the one before, and Delete before a line's last spaces joined the next one to it.
const KEYS: Record<string, { text: string; left: number; key: string; plain: string; tracked: string }> = {
  'only spaces, Backspace after them': { text: '  ', left: 0, key: 'Backspace', plain: 'before.¶ ¶The', tracked: 'before.¶ {~ ~}¶The' },
  'one space, Backspace after it': { text: ' ', left: 0, key: 'Backspace', plain: 'before.¶¶The', tracked: 'before.¶{~ ~}¶The' },
  'only spaces, Backspace before them': { text: '  ', left: 2, key: 'Backspace', plain: 'before.  ¶The', tracked: 'before.{~¶~}  ¶The' },
  'only spaces, Delete before them': { text: '  ', left: 2, key: 'Delete', plain: 'before.¶ ¶The', tracked: 'before.¶{~ ~} ¶The' },
  'spaces at the end, Delete before them': { text: 'one  ', left: 2, key: 'Delete', plain: 'before.¶one ¶The', tracked: 'before.¶one{~ ~} ¶The' },
  'spaces at the end, Delete after them': { text: 'one  ', left: 0, key: 'Delete', plain: 'before.¶one  The', tracked: 'before.¶one  {~¶~}The' },
};
/** All lines as saved: struck text and struck paragraph marks between {~ and ~}. */
const written = async (page: Page) => {
  const bytes = Buffer.from(await page.evaluate(() => Array.from((window as any).__ribbon.editor.save() as Uint8Array)));
  return page.evaluate(([text, W]) => Array.from(new DOMParser().parseFromString(text, 'application/xml').getElementsByTagNameNS(W, 'p')).map((p) => {
    const inner = Array.from(p.getElementsByTagNameNS(W, '*')).filter((e) => e.localName === 't' || e.localName === 'delText').map((e) => (e.localName === 't' ? e.textContent : `{~${e.textContent}~}`)).join('');
    const mark = Array.from(p.children).find((c) => c.localName === 'pPr')?.getElementsByTagNameNS(W, 'del').length;
    return inner + (mark ? '{~¶~}' : '¶');
  }).join('').replace(/¶$/, ''), [readZipEntry(bytes, 'word/document.xml'), W_NS]);
};
for (const tracked of [false, true]) for (const from of ['of the document', 'just typed', 'typed and stored']) for (const [name, c] of Object.entries(KEYS)) {
  // (text typed with changes tracked is the author's own, and goes when deleted)
  if (tracked && from !== 'of the document') continue;
  test(`spaces ${from}${tracked ? ', changes tracked' : ''}: ${name}`, async ({ page }) => {
    const typed = from !== 'of the document';
    await open(page, paragraph(MARKS.plain, typed ? '' : T(c.text)), tracked);
    await caretIn(page, 1);
    if (typed) await page.keyboard.type(c.text);
    if (from === 'typed and stored') await pause(page);
    for (let i = 0; i < c.left; i++) await page.keyboard.press('ArrowLeft');
    await page.keyboard.press(c.key);
    expect(await written(page)).toContain(tracked ? c.tracked : c.plain);
    await pause(page);
    expect(await page.evaluate(() => (window as any).__refused)).toEqual([]);
    await page.keyboard.type('XY');
    expect((await written(page)).match(/XY/g)).toHaveLength(1);
  });
}

test('text typed after Shift+Enter at the end of bold text is bold at once, as stored', async ({ page }) => {
  await open(page, `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Bold text</w:t></w:r></w:p>`, false);
  await caretIn(page, 1);
  await page.keyboard.press('Shift+Enter');
  await page.keyboard.type(' more');
  expect(await looks(page)).toBe('b[Bold text\n more]');
  expect(await saved(page)).toBe('b[Bold text\n more]');
  await pause(page);
  expect(await looks(page)).toBe('b[Bold text\n more]');
});

// An empty paragraph that is itself deleted with changes tracked: its struck mark is drawn after the caret's place.
for (const name of ['plain', 'bold and larger', 'a bold list item']) for (const how of ['clicked', 'reached with the arrow keys']) {
  test(`${name}, itself deleted, ${how}: spaces first`, async ({ page }) => {
    const struck = '<w:del w:id="9" w:author="Me" w:date="2026-01-01T00:00:00Z"/>', { mark, item, has } = MARKS[name];
    await open(page, `<w:p><w:pPr>${item ? ITEM : ''}<w:rPr>${struck}${mark}</w:rPr></w:pPr></w:p>`, true);
    const at = await page.evaluate((blocks) => { const r = document.querySelectorAll<HTMLElement>(blocks)[1].getBoundingClientRect(); return { x: r.right - 200, y: r.top + r.height / 2, h: r.height }; }, `${HOST} .page-content [data-anchor][contenteditable="true"]`);
    expect(at.h).toBeGreaterThan(14);
    if (how === 'clicked') await page.mouse.click(at.x, at.y);
    else { await caretIn(page, 2); await page.keyboard.press('Home'); await page.keyboard.press('ArrowUp'); }
    await page.keyboard.type('  now');
    expect(await saved(page)).toBe(`${has}[  now]`);
    await pause(page);
    await page.keyboard.type(' on');
    expect(await saved(page)).toBe(`${has}[  now on]`);
    expect(await page.evaluate(() => (window as any).__refused)).toEqual([]);
  });
}

// Beside struck text that is all a paragraph shows, on either side of it, reached with a key that sets the caret there.
for (const [side, key] of [['before', 'Home'], ['after', 'End']] as const) for (const back of [false, true]) {
  test(`spaces first ${side} struck text${back ? ', the caret on its other side first' : ''}`, async ({ page }) => {
    await open(page, `<w:p><w:del w:id="9" w:author="Me" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>`, true);
    await caretIn(page, 1);
    if (back) await page.keyboard.press(key === 'Home' ? 'End' : 'Home');
    await page.keyboard.press(key);
    await page.keyboard.type(' ');
    await page.keyboard.type('now');
    expect(await written(page)).toContain(side === 'before' ? '¶ now{~gone~}¶' : '¶{~gone~} now¶');
    await pause(page);
    await page.keyboard.type(' on');
    expect(await written(page)).toContain(side === 'before' ? '¶ now on{~gone~}¶' : '¶{~gone~} now on¶');
  });
}
