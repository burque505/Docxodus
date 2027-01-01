import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * (dAHKxodus fork) A selection made right after typing, before the typing is stored, is the selection the same keys, click
 * or drag make a while later: it starts where the caret was, it stays while the typing is stored, on a save and when the
 * window or the document loses the focus, and it goes on from there. Storing the typing draws the paragraph afresh, and
 * the start of the selection went with it: Shift+Down twice right after a word selected nothing, and Shift+Down, Shift+Up
 * and Shift+End went on from the wrong paragraph.
 */

test.describe.configure({ mode: 'parallel' });

const T = (text: string, pr = '') => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const P = (content: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${content}</w:p>`;
const CONTROL = '<w:sdt><w:sdtPr><w:alias w:val="Name"/><w:id w:val="41"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Alder Creek</w:t></w:r></w:sdtContent></w:sdt>';
const cell = (content: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
/** The paragraph typed in; the caret goes to its end. */
const KINDS: Record<string, string> = {
  'a plain paragraph': P(T('Rent is due.')),
  'a paragraph in two looks': P(T('Rent ', '<w:b/>') + T('is due.')),
  'a paragraph with a tab': P(T('Rent') + '<w:r><w:tab/></w:r>' + T('due.')),
  'an empty paragraph': P(''),
  'an empty bold paragraph': P('', '<w:rPr><w:b/></w:rPr>'),
  'a list item': P(T('Rent is due.'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
  'a paragraph with a content control': P(T('Rent of ') + CONTROL + T(' is due.')),
};

function docx(typedIn: string, inCell: boolean): Uint8Array {
  const main = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const over = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="${main}${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const rels = (x: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${x}</Relationships>`;
  const lines = ['Above one of the sheet.', 'Above two of the sheet.'].map((t) => P(T(t))).join('') + typedIn
    + ['Below one of the sheet.', 'Below two of the sheet.', 'Below three of the sheet.'].map((t) => P(T(t))).join('');
  const body = inCell ? `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(lines)}${cell(P(T('Beside')))}</w:tr></w:tbl>${P(T('After the table.'))}` : lines;
  return storedZip(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${over('document', 'document.main')}${over('styles', 'styles')}${over('numbering', 'numbering')}</Types>`,
    '_rels/.rels': rels(rel('d', 'officeDocument', 'word/document.xml')),
    'word/_rels/document.xml.rels': rels(rel('s', 'styles', 'styles.xml') + rel('n', 'numbering', 'numbering.xml')),
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  }).map(([name, value]) => ({ name, data: xml(value) })));
}

const LINES = '#host [data-anchor][contenteditable="true"]';

async function open(page: Page, typedIn: string, { paged = true, tracked = false, inCell = false } = {}) {
  await page.setViewportSize({ width: 1400, height: 1000 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(({ bytes, paged, tracked }) => {
    const w = window as any, host = document.createElement('div');
    host.id = 'host'; host.style.height = '960px'; document.body.prepend(host);
    w.failures = [];
    const ribbon = w.ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', showRevisions: true, revisionAuthor: 'Me', ...(tracked ? { trackedChanges: 1 } : {}),
      onSave: () => {}, onSaveAsRequest: () => { ribbon.save(); }, onEditFailed: (f: unknown) => w.failures.push(f) });
    ribbon.setExports(w.Docxodus); ribbon.open(new Uint8Array(bytes), 'a.docx');
    host.querySelectorAll('.dxr-loader').forEach((e) => e.remove());
    if (paged) ribbon.editor.setPaginated(true);
  }, { bytes: Array.from(docx(typedIn, inCell)), paged, tracked });
  await page.waitForTimeout(400);
}

/** The selection, from where it was begun to where it went: `line:characters into it`, the lines counted from the one typed
 *  in, which is found by its place: two lines come before it. */
const selection = (page: Page) => page.evaluate((LINES) => {
  const w = window as any, lines = Array.from(document.querySelectorAll<HTMLElement>(LINES));
  const ends = w.ribbon.editor.selectionEnds() as { anchor: { node: Node; offset: number }; focus: { node: Node; offset: number } } | null;
  if (!ends || getSelection()!.isCollapsed) return 'nothing selected';
  const range = getSelection()!.getRangeAt(0), edges = [[range.startContainer, range.startOffset], [range.endContainer, range.endOffset]] as const;
  if (![ends.anchor, ends.focus].every((p) => edges.some(([node, offset]) => p.node === node && p.offset === offset))) return 'not what is shown selected';
  const at = ({ node, offset }: { node: Node; offset: number }) => {
    const line = lines.findIndex((l) => l.contains(node));
    if (line < 0) return 'nowhere';
    const r = document.createRange(); r.selectNodeContents(lines[line]); r.setEnd(node, offset);
    const number = lines[line].querySelector('[data-list-marker]')?.textContent ?? '';
    return `${line - 2}:${r.toString().replace(/[\u200e\u200f\ufeff]/g, '').slice(number.replace(/[\u200e\u200f\ufeff]/g, '').length).length}`;
  };
  return `${at(ends.anchor)} to ${at(ends.focus)}`;
}, LINES);
const texts = (page: Page) => page.evaluate((LINES) => Array.from(document.querySelectorAll<HTMLElement>(LINES)).map((l) => l.textContent!.replace(/[\u200e\u200f\ufeff]/g, '')), LINES);

async function toLineEnd(page: Page) {
  const line = page.locator(LINES).nth(2), box = (await line.boundingBox())!;
  await page.mouse.click(box.x + Math.min(box.width - 4, 300), box.y + box.height - 8);    // (its last line, where it wraps in a cell)
  await page.keyboard.press('End');
}
const press = (...keys: string[]) => async (page: Page) => { for (const key of keys) await page.keyboard.press(key); };
/** Where letter `at` of line `line` stands (its left edge). */
const place = (page: Page, line: number, at: number) => page.evaluate(([LINES, line, at]) => {
  const el = document.querySelectorAll<HTMLElement>(LINES as string)[line as number], texts = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  let left = at as number;
  for (let t = texts.nextNode() as Text; t; t = texts.nextNode() as Text) {
    if (/^[\u200e\u200f]*$/.test(t.data) || t.parentElement!.closest('[data-list-marker]')) continue;
    if (left < t.data.length) { const r = document.createRange(); r.setStart(t, left); r.setEnd(t, left + 1); const b = r.getBoundingClientRect(); return { x: b.left + 1, y: b.top + b.height / 2 }; }
    left -= t.data.length;
  }
  throw new Error('no such letter');
}, [LINES, line, at] as const);
const drag = (line: number, at: number, rest = 0) => async (page: Page) => {
  const end = await page.evaluate(() => { const r = getSelection()!.getRangeAt(0).cloneRange(); const b = r.getClientRects()[0] ?? (r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement!).getBoundingClientRect(); return { x: b.left, y: b.top + b.height / 2 }; });
  const to = await place(page, line, at);
  await page.mouse.move(end.x, end.y); await page.mouse.down();
  if (rest) { await page.mouse.move(end.x - 6, end.y); await page.waitForTimeout(rest); }
  for (let i = 1; i <= 5; i++) await page.mouse.move(end.x + (to.x - end.x) * i / 5, end.y + (to.y - end.y) * i / 5);
  await page.waitForTimeout(60); await page.mouse.up();
};
const WAYS: Record<string, (page: Page) => Promise<void>> = {
  'Shift+Down': press('Shift+ArrowDown'),
  'Shift+Down twice': press('Shift+ArrowDown', 'Shift+ArrowDown'),
  'Shift+Down held to the end': press(...Array(8).fill('Shift+ArrowDown')),
  'Shift+Down, then Shift+End': press('Shift+ArrowDown', 'Shift+End'),
  'Shift+Down, then Shift+Home': press('Shift+ArrowDown', 'Shift+Home'),
  'Shift+Down and back up': press('Shift+ArrowDown', 'Shift+ArrowDown', 'Shift+ArrowUp'),
  'Shift+Right three times': press('Shift+ArrowRight', 'Shift+ArrowRight', 'Shift+ArrowRight'),
  'Shift+Up twice': press('Shift+ArrowUp', 'Shift+ArrowUp'),
  'Shift+Up, then Shift+Home': press('Shift+ArrowUp', 'Shift+Home'),
  'Shift+Up, then down past where it began': press('Shift+ArrowUp', 'Shift+ArrowDown', 'Shift+ArrowDown'),
  'Ctrl+Shift+Left twice': press('Control+Shift+ArrowLeft', 'Control+Shift+ArrowLeft'),
  'Ctrl+Shift+Down twice': press('Control+Shift+ArrowDown', 'Control+Shift+ArrowDown'),
  'Ctrl+Shift+Home': press('Control+Shift+Home'),
  'Ctrl+Shift+End': press('Control+Shift+End'),
  'Shift+click below': async (page) => { const to = await place(page, 4, 9); await page.keyboard.down('Shift'); await page.mouse.click(to.x, to.y); await page.keyboard.up('Shift'); },
  'Shift+click above, then Shift+Up': async (page) => { const to = await place(page, 1, 9); await page.keyboard.down('Shift'); await page.mouse.click(to.x, to.y); await page.keyboard.press('ArrowUp'); await page.keyboard.up('Shift'); },
  'a drag down': drag(4, 9),
  'a drag up': drag(0, 9),
  'a drag down that rests on the way': drag(4, 9, 1200),
  'a drag up that rests on the way': drag(0, 9, 1200),
  'a drag down the left margin': async (page) => {
    // (left of the text column: beside an indented item in flow view stands the handle that moves the paragraph)
    const from = await page.evaluate((LINES) => { const lines = document.querySelectorAll(LINES); return { x: lines[0].getBoundingClientRect().left - 40, y: lines[2].getBoundingClientRect().bottom - 8 }; }, LINES), to = await place(page, 4, 3);
    await page.mouse.move(from.x, from.y); await page.mouse.down(); await page.mouse.move(from.x, (from.y + to.y) / 2, { steps: 3 }); await page.mouse.move(from.x, to.y, { steps: 3 }); await page.waitForTimeout(60); await page.mouse.up();
  },
};

const PLACES: Array<[string, { paged?: boolean; tracked?: boolean; inCell?: boolean }]> = [
  ['page view', {}], ['flow view', { paged: false }], ['page view, changes tracked', { tracked: true }], ['a table cell', { inCell: true }], ['a table cell, changes tracked', { inCell: true, tracked: true }],
];

for (const [where, options] of PLACES) test.describe(where, () => {
  for (const [kind, body] of Object.entries(KINDS)) test(`${kind}: a selection made right after typing is the one made later, and stays`, async ({ page }) => {
    test.setTimeout(120_000);
    await open(page, body, options);
    const wrong: string[] = [];
    for (const [way, select] of Object.entries(WAYS)) {
      const note = (what: string, got: string, want: string) => { if (got !== want) wrong.push(`${way}, ${what}: ${got}, not ${want}`); };
      await toLineEnd(page);
      await page.keyboard.type('ab');
      await select(page);
      const made = await selection(page), text = await texts(page);
      await page.waitForTimeout(1250);    // (a word in the making is stored after a second)
      note('after the pause', await selection(page), made);
      await page.evaluate(() => (window as any).ribbon.save());
      note('after a save', await selection(page), made);
      expect(await texts(page), way).toEqual(text);
      const on = /Up/.test(way) || /^a drag up/.test(way) ? 'Shift+ArrowLeft' : 'Shift+ArrowRight';
      await page.keyboard.press(on);
      const further = await selection(page);
      // the same with nothing waiting to be stored
      await toLineEnd(page);
      await select(page);
      note('at once', made, await selection(page));
      await page.keyboard.press(on);
      note('and one character on', further, await selection(page));
    }
    expect(wrong).toEqual([]);
    expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
  });
});

test.describe('leaving the text for a moment', () => {
  const FROM: Record<string, (page: Page) => Promise<void>> = {
    'File > Save As': async (page) => { await page.locator('[data-dxr=filebutton]').click(); await page.locator('[data-file=saveas]').click(); },
    'File > Save': async (page) => { await page.locator('[data-dxr=filebutton]').click(); await page.locator('[data-file=save]').click(); },
    'File > Save As with the keyboard': async (page) => { await page.keyboard.press('Alt+f'); await page.locator('[data-file=saveas]').focus(); await page.keyboard.press('Enter'); },
    'another window': async (page) => {
      // (what Chromium does when the window loses the focus: the text gets a blur, and stays the active element)
      await page.evaluate(() => { document.hasFocus = () => false; document.activeElement!.dispatchEvent(new FocusEvent('blur')); });
      await page.waitForTimeout(100);
      await page.evaluate(() => { delete (document as any).hasFocus; document.activeElement!.dispatchEvent(new FocusEvent('focus')); });
    },
  };
  for (const [from, leave] of Object.entries(FROM)) for (const tracked of [false, true]) for (const kind of ['a plain paragraph', 'a paragraph with a tab', 'an empty paragraph', 'a list item', 'a paragraph with a content control'])
    test(`${from}, ${tracked ? 'changes tracked, ' : ''}${kind}: the selection and the caret made right after typing are there on coming back`, async ({ page }) => {
      await open(page, KINDS[kind], { tracked });
      const wrong: string[] = [];
      for (const [way, keys, rest] of [['selected across', ['Shift+ArrowDown', 'Shift+ArrowDown'], 0], ['selected in the line', ['Control+Shift+ArrowLeft'], 0], ['the caret alone', ['ArrowLeft'], 0], ['selected across, a while later', ['Shift+ArrowUp', 'Shift+ArrowUp'], 1200], ['the caret alone, a while later', ['ArrowLeft'], 1200]] as Array<[string, string[], number]>) {
        await toLineEnd(page);
        await page.keyboard.type(' ab');
        for (const key of keys) await page.keyboard.press(key);
        await page.waitForTimeout(rest);
        const place = () => page.evaluate((LINES) => { const s = getSelection()!, l = Array.from(document.querySelectorAll(LINES)).findIndex((b) => b.contains(s.focusNode)); const r = document.createRange(); r.selectNodeContents(document.querySelectorAll(LINES)[l] ?? document.body); r.setEnd(s.focusNode!, s.focusOffset); return `${l - 2}:${r.toString().replace(/[\u200e\u200f\ufeff]/g, '').length}`; }, LINES);
        const made = [await selection(page), await place()].join(' ');
        await leave(page); await page.waitForTimeout(150);
        const back = [await selection(page), await place()].join(' ');
        if (back !== made) wrong.push(`${way}: ${back}, not ${made}`);
        if (!await page.evaluate((LINES) => document.activeElement!.matches(LINES), LINES)) wrong.push(`${way}: the text has not the focus, but ${await page.evaluate(() => document.activeElement!.tagName)}`);
        // (and what is typed next goes there)
        const before = (await texts(page)).join('|');
        if (way.startsWith('the caret')) {
          await page.keyboard.type('q');
          const now = (await texts(page)).join('|');
          if (!/aqb/.test(now)) wrong.push(`${way}: q typed gives ${now}, before ${before}`);
          await page.keyboard.press('Backspace');
        }
        await page.waitForTimeout(1100);
      }
      expect(wrong).toEqual([]);
      expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
    });
});
