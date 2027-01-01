import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * Ordinary typing and deleting with Track Changes on and shown, against Word (measured with real keys, Word 16): typed text
 * is marked from its first letter; a Backspace or Delete strikes its character through at once, the caret before what
 * Backspace struck and after what Delete struck, each key an undo step; a selection typed over is struck whole, the new text
 * after it; one's own new text goes when deleted. With `typingUndo: 'word'` the words were stored one by one and the
 * paragraph never drawn again: what was typed had no mark, and what was deleted just went, until the document was reopened.
 */

test.describe.configure({ mode: 'parallel' });

const HOST = '#track-host';
const REV = 'w:id="7" w:author="Someone Else" w:date="2026-01-01T00:00:00Z"';
const T = (text: string, pr = '') => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const LINE = 'Interest accrues daily.';
/** The paragraph edited, in the kinds the editor draws in ways of their own. `{~x~}` is struck, `{+x+}` added. */
const LAYOUTS: Record<string, { xml: string; start: string }> = {
  'a plain paragraph': { xml: `<w:p>${T(LINE)}</w:p>`, start: LINE },
  'a Body Text paragraph in two runs': { xml: `<w:p><w:pPr><w:pStyle w:val="BodyText"/></w:pPr>${T('Interest ', '<w:b/>')}${T('accrues daily.')}</w:p>`, start: LINE },
  'a list item': { xml: `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${T(LINE)}</w:p>`, start: LINE },
  'a table cell': { xml: `<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr><w:p>${T(LINE)}</w:p></w:tc></w:tr></w:tbl>`, start: LINE },
  'a paragraph with a tab before': { xml: `<w:p>${T('A')}<w:r><w:tab/></w:r>${T(LINE)}</w:p>`, start: `A\t${LINE}` },
  "a paragraph with someone else's changes": { xml: `<w:p><w:ins ${REV}>${T('New: ')}</w:ins>${T(LINE)}<w:del ${REV.replace('7', '8')}><w:r><w:delText xml:space="preserve"> Old.</w:delText></w:r></w:del></w:p>`, start: `{+New: +}${LINE}{~ Old.~}` },
};

function docx(body: string, footer = ''): Uint8Array {
  const main = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const over = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="${main}${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const rels = (x: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${x}</Relationships>`;
  return storedZip(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${over('document', 'document.main')}${over('styles', 'styles')}${over('numbering', 'numbering')}${footer ? over('footer1', 'footer') : ''}</Types>`,
    '_rels/.rels': rels(rel('d', 'officeDocument', 'word/document.xml')),
    'word/_rels/document.xml.rels': rels(rel('s', 'styles', 'styles.xml') + rel('n', 'numbering', 'numbering.xml') + (footer ? rel('f', 'footer', 'footer1.xml') : '')),
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body><w:p>${T('The paragraph before.')}</w:p>${body}<w:p>${T('The paragraph after.')}</w:p><w:sectPr>${footer ? '<w:footerReference w:type="default" r:id="f"/>' : ''}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="120"/></w:pPr></w:style></w:styles>`,
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
    ...(footer ? { 'word/footer1.xml': `<w:ftr xmlns:w="${W_NS}">${footer}</w:ftr>` } : {}),
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

async function open(page: Page, bytes: Uint8Array, options: Record<string, unknown> = {}) {
  await page.setViewportSize({ width: 1500, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(({ bytes, options, id }) => {
    const w = window as any, host = document.createElement('div');
    host.id = id; host.style.height = '860px'; document.body.prepend(host);
    const ribbon = w.__ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', showRevisions: true, trackedChanges: 1, revisionAuthor: 'Me', ...options });
    ribbon.setExports(w.Docxodus); ribbon.open(new Uint8Array(bytes), 'a.docx');
    host.querySelectorAll('.dxr-loader').forEach((e) => e.remove());
    ribbon.editor.setPaginated(true);
  }, { bytes: Array.from(bytes), options, id: HOST.slice(1) });
}

/** The paragraph that holds the line, as the page shows it and as the document would be saved, in the same notation, with
 *  `|` where the caret is on the page. */
async function state(page: Page) {
  return page.evaluate((host) => {
    const w = window as any, W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const tidy = (s: string) => s.replace(/\u00a0/g, ' ').replace(/[\u200e\u200f]/g, '').replace(/\+\}(\|?)\{\+/g, '$1').replace(/~\}\{~/g, '');
    const wrap = (kind: string, s: string) => (!s ? '' : kind === 'ins' ? `{+${s}+}` : kind === 'del' ? `{~${s}~}` : s);
    const kindOf = (e: Element | null) => (e?.closest('del') ? 'del' : e?.closest('ins') ? 'ins' : '');
    const line = Array.from(document.querySelectorAll<HTMLElement>(`${host} .page-content [data-anchor][contenteditable="true"]`))
      .filter((e) => !/paragraph (before|after)\./.test(e.textContent!));
    const at = getSelection()!;
    const shown = line.map((block) => {
      let out = '';
      const walk = (node: Node) => {
        const caret = (k: number) => { if (at.isCollapsed && at.focusNode === node && at.focusOffset === k) out += '|'; };
        if (node instanceof Text) {
          const text = node.data, kind = kindOf(node.parentElement);
          if (at.isCollapsed && at.focusNode === node) out += wrap(kind, text.slice(0, at.focusOffset)) + '|' + wrap(kind, text.slice(at.focusOffset)); else out += wrap(kind, text);
          return;
        }
        const e = node as HTMLElement;
        if (e.matches('[data-list-marker], sup')) return;
        if (e.matches('[data-docx-tab]')) { out += '\t'; return; }
        e.childNodes.forEach((child, k) => { caret(k); walk(child); });
        caret(e.childNodes.length);
      };
      walk(block);
      return tidy(out);
    });
    const s = w.Docxodus.openTypedSession(w.__ribbon.editor.save());
    try {
      const saved = Object.keys(s.project().anchorIndex).filter((i: string) => /^(p|li|h):body:/.test(i)).map((i: string) => {
        const x = new DOMParser().parseFromString(s.raw.getXml(i), 'application/xml');
        return tidy(Array.from(x.getElementsByTagNameNS(W, '*')).map((e) => {
          const t = e.localName === 't' || e.localName === 'delText' ? e.textContent! : e.localName === 'tab' && e.parentElement!.localName === 'r' ? '\t' : '';
          return wrap(kindOf(e), t);
        }).join(''));
      }).filter((t: string) => !/paragraph (before|after)\./.test(t));
      return { shown: shown.join('¶'), saved: saved.join('¶') };
    } finally { s.close(); }
  }, HOST);
}

/** Click just before character `at` of `text` in the line. */
async function clickAt(page: Page, text: string, at: number) {
  const point = await page.evaluate(({ host, text, at }) => {
    const walker = document.createTreeWalker(document.querySelector(host)!, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode() as Text | null; n; n = walker.nextNode() as Text | null) {
      const k = n.data.indexOf(text);
      if (k < 0 || !n.parentElement!.closest('.page-content')) continue;
      n.parentElement!.scrollIntoView({ block: 'center' });
      const r = document.createRange(); r.setStart(n, k + Math.min(at, text.length - 1)); r.setEnd(n, k + Math.min(at, text.length - 1) + 1);
      const b = r.getBoundingClientRect();
      return { x: at < text.length ? b.left + 1 : b.right - 1, y: b.top + b.height / 2 };
    }
    throw new Error(`no ${text}`);
  }, { host: HOST, text, at });
  await page.mouse.click(point.x, point.y);
}
const press = async (page: Page, key: string, times = 1) => { for (let i = 0; i < times; i++) await page.keyboard.press(key); };
const type = (page: Page, text: string) => page.keyboard.type(text, { delay: 15 });

interface Edit { act: (page: Page) => Promise<void>; line: string }
/** Each edit, from the program just opened, and the line after it as Word leaves it, the caret included. */
const EDITS: Record<string, Edit> = {
  'one letter': { act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'x'); }, line: 'Interest {+x+}|accrues daily.' },
  'part of a word': { act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'now'); }, line: 'Interest {+now+}|accrues daily.' },
  'three words': { act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'on the loan '); }, line: 'Interest {+on the loan +}|accrues daily.' },
  'inside a word': { act: async (p) => { await clickAt(p, 'accrues', 3); await type(p, 'xy'); }, line: 'Interest acc{+xy+}|rues daily.' },
  'Backspace three times': { act: async (p) => { await clickAt(p, 'daily.', 3); await press(p, 'Backspace', 3); }, line: 'Interest accrues |{~dai~}ly.' },
  'Delete three times': { act: async (p) => { await clickAt(p, 'daily.', 0); await press(p, 'Delete', 3); }, line: 'Interest accrues {~dai~}|ly.' },
  'Backspace, then type': { act: async (p) => { await clickAt(p, 'daily.', 3); await press(p, 'Backspace', 2); await type(p, 'xy'); }, line: 'Interest accrues d{+xy+}|{~ai~}ly.' },
  'Delete, then type': { act: async (p) => { await clickAt(p, 'daily.', 0); await press(p, 'Delete', 2); await type(p, 'xy'); }, line: 'Interest accrues {~da~}{+xy+}|ily.' },
  'type, then Backspace over it': { act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'abc'); await press(p, 'Backspace', 2); }, line: 'Interest {+a+}|accrues daily.' },
  'type a word, Backspace over it and one more': { act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'ab '); await press(p, 'Backspace', 4); }, line: 'Interest|{~ ~}accrues daily.' },
  'type over a word': { act: async (p) => { await clickAt(p, 'accrues', 0); await press(p, 'Shift+ArrowRight', 7); await type(p, 'fees'); }, line: 'Interest {~accrues~}{+fees+}| daily.' },
  'type over a word with one of its own letters': { act: async (p) => { await clickAt(p, 'accrues', 0); await press(p, 'Shift+ArrowRight', 7); await type(p, 'adds'); }, line: 'Interest {~accrues~}{+adds+}| daily.' },
  'Backspace on a selected word': { act: async (p) => { await clickAt(p, 'accrues', 0); await press(p, 'Shift+ArrowRight', 7); await press(p, 'Backspace'); }, line: 'Interest |{~accrues~} daily.' },
  'Delete on a selected word, then type': { act: async (p) => { await clickAt(p, 'accrues', 0); await press(p, 'Shift+ArrowRight', 7); await press(p, 'Delete'); await type(p, 'is'); }, line: 'Interest {~accrues~}{+is+}| daily.' },
  'Ctrl+Backspace': { act: async (p) => { await clickAt(p, 'daily.', 0); await press(p, 'Control+Backspace'); }, line: 'Interest |{~accrues ~}daily.' },
  'cut a word': { act: async (p) => { await clickAt(p, 'accrues', 0); await press(p, 'Shift+ArrowRight', 7); await press(p, 'Control+x'); }, line: 'Interest |{~accrues~} daily.' },
  'Backspace three times, undo twice': { act: async (p) => { await clickAt(p, 'daily.', 3); await press(p, 'Backspace', 3); await press(p, 'Control+z', 2); }, line: 'Interest accrues da|{~i~}ly.' },
  'type a letter, then Delete the same one after it': { act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'a'); await press(p, 'Delete'); }, line: 'Interest {+a+}{~a~}|ccrues daily.' },
  'type in two places, one after the other': { act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'now'); await press(p, 'ArrowRight', 7); await type(p, 'xy'); }, line: 'Interest {+now+}accrues{+xy+}| daily.' },
  'type, then Ctrl+Backspace': { act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'now'); await press(p, 'Control+Backspace'); }, line: 'Interest |accrues daily.' },
  'the whole line typed over': { act: async (p) => { await clickAt(p, 'Interest', 0); await press(p, 'Shift+ArrowRight', LINE.length); await type(p, 'New text'); }, line: '{~Interest accrues daily.~}{+New text+}|' },
  'the whole line deleted, a pause, new text': { act: async (p) => { await clickAt(p, 'Interest', 0); await press(p, 'Shift+ArrowRight', LINE.length); await press(p, 'Delete'); await p.waitForTimeout(1200); await type(p, 'New text'); }, line: '{~Interest accrues daily.~}{+New text+}|' },
  'type two words, undo one': { act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'one two '); await press(p, 'Control+z'); }, line: 'Interest {+one +}|accrues daily.' },
};
const expected = (layout: string, line: string) => LAYOUTS[layout].start.replace(LINE, () => line);
const bare = (line: string) => line.replace('|', '');

for (const layout of Object.keys(LAYOUTS)) {
  for (const [name, edit] of Object.entries(EDITS)) {
    // (between a deletion of one's own and one of someone else's there is no place to type yet: the text goes before both)
    if (name === 'the whole line deleted, a pause, new text' && /someone else/.test(layout)) continue;
    test(`${name}, in ${layout}: marked at once, and the same after a pause and in the file`, async ({ page }) => {
      await open(page, docx(LAYOUTS[layout].xml));
      await edit.act(page);
      const want = expected(layout, edit.line);
      expect((await shownOnly(page)), 'as typed').toBe(want);
      await page.waitForTimeout(1200);
      const rested = await state(page);
      expect(rested.shown, 'after a pause').toBe(want);
      expect(rested.saved, 'in the file').toBe(bare(want));
      await clickAt(page, 'The paragraph after.', 5);
      expect((await shownOnly(page)), 'once left').toBe(bare(want));
    });
  }
}

/** The page's side of `state`, read without a save, which would store what was typed. */
async function shownOnly(page: Page): Promise<string> {
  return page.evaluate((host) => {
    const tidy = (s: string) => s.replace(/\u00a0/g, ' ').replace(/[\u200e\u200f]/g, '').replace(/\+\}(\|?)\{\+/g, '$1').replace(/~\}\{~/g, '');
    const at = getSelection()!;
    return tidy(Array.from(document.querySelectorAll<HTMLElement>(`${host} .page-content [data-anchor][contenteditable="true"]`))
      .filter((e) => !/paragraph (before|after)\./.test(e.textContent!)).map((block) => {
        let out = '';
        const wrap = (e: Element | null, s: string) => (!s ? '' : e?.closest('del') ? `{~${s}~}` : e?.closest('ins') ? `{+${s}+}` : s);
        const walk = (node: Node) => {
          if (node instanceof Text) {
            const here = at.isCollapsed && at.focusNode === node;
            out += here ? wrap(node.parentElement, node.data.slice(0, at.focusOffset)) + '|' + wrap(node.parentElement, node.data.slice(at.focusOffset)) : wrap(node.parentElement, node.data);
            return;
          }
          const e = node as HTMLElement;
          if (e.matches('[data-list-marker], sup')) return;
          if (e.matches('[data-docx-tab]')) { out += '\t'; return; }
          for (let k = 0; k <= e.childNodes.length; k++) {
            if (at.isCollapsed && at.focusNode === e && at.focusOffset === k) out += '|';
            if (k < e.childNodes.length) walk(e.childNodes[k]);
          }
        };
        walk(block);
        return out;
      }).join('¶'));
  }, HOST);
}

const FILLER = `<w:p>${T('The paragraph before.')}</w:p>`;
const FIELD = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF Term \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${T('Loan')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const LONG = 'The Borrower shall pay the Lender on the dates of this made-up agreement. '.repeat(14);
/** Places of their own: what the paragraph holds, the edit, and the line after it. */
const PLACES: Record<string, { body: string; act: Edit['act']; line: string; left?: string }> = {
  'text typed at the end of the paragraph, a space last': { body: `<w:p>${T(LINE)}</w:p>`, act: async (p) => { await clickAt(p, LINE, LINE.length); await type(p, ' Fees too '); }, line: `${LINE}{+ Fees too +}|` },
  'text typed in an empty paragraph': { body: '<w:p/>', act: async (p) => { await clickAt(p, 'The paragraph before.', 3); await press(p, 'ArrowDown'); await type(p, 'Fees too'); }, line: '{+Fees too+}|' },
  'Backspace at the end of the paragraph': { body: `<w:p>${T(LINE)}</w:p>`, act: async (p) => { await clickAt(p, LINE, LINE.length); await press(p, 'Backspace', 3); }, line: 'Interest accrues dai|{~ly.~}' },
  'all of the text struck a key at a time': { body: `<w:p>${T('Fee')}</w:p>`, act: async (p) => { await clickAt(p, 'Fee', 3); await press(p, 'Backspace', 3); }, line: '|{~Fee~}' },
  'all of the text struck, then typed again': { body: `<w:p>${T('Fee')}</w:p>`, act: async (p) => { await clickAt(p, 'Fee', 3); await press(p, 'Backspace', 3); await type(p, 'Cost'); }, line: '{+Cost+}|{~Fee~}' },
  'Ctrl+Delete': { body: `<w:p>${T(LINE)}</w:p>`, act: async (p) => { await clickAt(p, 'accrues', 0); await press(p, 'Control+Delete'); }, line: 'Interest {~accrues ~}|daily.' },
  'a word typed, then Enter': { body: `<w:p>${T(LINE)}</w:p>`, act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'now'); await press(p, 'Enter'); }, line: 'Interest {+now+}¶|accrues daily.' },
  'three struck, then Enter': { body: `<w:p>${T(LINE)}</w:p>`, act: async (p) => { await clickAt(p, 'daily.', 3); await press(p, 'Backspace', 3); await press(p, 'Enter'); await type(p, 'x'); }, line: 'Interest accrues ¶{+x+}|{~dai~}ly.' },
  'text beside a field': { body: `<w:p>${T('Interest on the ')}${FIELD}${T(' accrues daily.')}</w:p>`, act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'now '); await press(p, 'Delete', 2); }, line: 'Interest on the Loan {+now +}{~ac~}|crues daily.' },
  'text before a field': { body: `<w:p>${T('Interest on the ')}${FIELD}${T(' accrues daily.')}</w:p>`, act: async (p) => { await clickAt(p, 'on the ', 0); await type(p, 'now '); await press(p, 'Delete', 2); }, line: 'Interest {+now +}{~on~}| the Loan accrues daily.' },
  'the first part of a paragraph with a page break in it': { body: `<w:p>${T('Interest accrues daily.')}<w:r><w:br w:type="page"/></w:r>${T('Fees come after.')}</w:p>`, act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'now '); await press(p, 'Delete', 2); }, line: 'Interest {+now +}{~ac~}|crues daily.' },
  'the first part of a paragraph with a tab and a page break in it': { body: `<w:p>${T('A')}<w:r><w:tab/></w:r>${T('Interest accrues daily.')}<w:r><w:br w:type="page"/></w:r>${T('Fees come after.')}</w:p>`, act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'now '); await press(p, 'Delete', 2); }, line: 'A\tInterest {+now +}{~ac~}|crues daily.' },
  'the start of a paragraph over two pages': { body: FILLER.repeat(42) + `<w:p>${T(`Interest accrues daily. ${LONG}It ends here.`)}</w:p>`, act: async (p) => { await clickAt(p, 'accrues', 0); await type(p, 'now '); await press(p, 'Delete', 2); }, line: `Interest {+now +}{~ac~}|crues daily. ${LONG}It ends here.` },
  'the end of a paragraph over two pages': { body: FILLER.repeat(42) + `<w:p>${T(`Interest accrues daily. ${LONG}It ends here.`)}</w:p>`, act: async (p) => { await clickAt(p, 'ends here', 0); await type(p, 'now '); await press(p, 'Delete', 2); }, line: `Interest accrues daily. ${LONG}It {+now +}{~en~}|ds here.` },
};
for (const [name, { body, act, line }] of Object.entries(PLACES)) {
  test(`${name}: marked at once, and the same after a pause and in the file`, async ({ page }) => {
    await open(page, docx(body));
    await act(page);
    expect(await shownOnly(page), 'as typed').toBe(line);
    await page.waitForTimeout(1200);
    const rested = await state(page);
    expect(rested.shown, 'after a pause').toBe(line);
    expect(rested.saved.replace('Fees come after.', ''), 'in the file').toBe(bare(line));
    await clickAt(page, 'The paragraph after.', 5);
    expect(await shownOnly(page), 'once left').toBe(bare(line));
  });
}

/** The footer as every page shows it, in the same notation. */
const footers = (page: Page) => page.evaluate((host) => Array.from(document.querySelectorAll(`${host} .page-footer`)).map((foot) => {
  const copy = foot.cloneNode(true) as HTMLElement;
  copy.querySelectorAll('[data-docx-tab]').forEach((tab) => { tab.textContent = '\t'; });
  copy.querySelectorAll('del').forEach((e) => { e.textContent = `{~${e.textContent}~}`; });
  copy.querySelectorAll('ins').forEach((e) => { e.textContent = `{+${e.textContent}+}`; });
  return copy.textContent!.replace(/\u00a0/g, ' ').replace(/[\u200e\u200f]/g, '').replace(/\+\}\{\+|~\}\{~/g, '');
}), HOST);
const FOOTER = `<w:p>${T('Cedar Holdings LLC')}<w:r><w:tab/></w:r><w:r><w:tab/></w:r>${T('Maple Harbor LLC')}</w:p>`;
const IN_FOOTER: Record<string, { act: Edit['act']; line: string }> = {
  'two words typed': { act: async (p) => { await type(p, 'Old Oak '); }, line: 'Cedar Holdings LLC\t\t{+Old Oak +}Maple Harbor LLC' },
  'three struck': { act: async (p) => { await press(p, 'Delete', 3); }, line: 'Cedar Holdings LLC\t\t{~Map~}le Harbor LLC' },
  'a word typed over': { act: async (p) => { await press(p, 'Shift+ArrowRight', 5); await type(p, 'Oak'); }, line: 'Cedar Holdings LLC\t\t{~Maple~}{+Oak+} Harbor LLC' },
  'a tab struck': { act: async (p) => { await press(p, 'Backspace'); }, line: 'Cedar Holdings LLC\t{~\t~}Maple Harbor LLC' },
  'three struck, one put back': { act: async (p) => { await press(p, 'Delete', 3); await press(p, 'Control+z'); }, line: 'Cedar Holdings LLC\t\t{~Ma~}ple Harbor LLC' },
};
for (const [name, { act, line }] of Object.entries(IN_FOOTER)) {
  test(`in a footer, ${name}: marked at once, and on every page once the typing rests`, async ({ page }) => {
    await open(page, docx(FILLER.repeat(120), FOOTER));
    await page.evaluate(() => (window as any).__ribbon.exec('goToHeaderFooter', { which: 'footer', page: 2 }));
    await page.waitForTimeout(100);
    const point = await page.evaluate((host) => {
      const foot = document.querySelectorAll(`${host} .page-footer`)[1];
      foot.scrollIntoView({ block: 'center' });
      const walker = document.createTreeWalker(foot, NodeFilter.SHOW_TEXT);
      for (let n = walker.nextNode() as Text | null; n; n = walker.nextNode() as Text | null) if (n.data.includes('Maple')) {
        const r = document.createRange(); r.setStart(n, n.data.indexOf('Maple')); r.setEnd(n, n.data.indexOf('Maple') + 1);
        const b = r.getBoundingClientRect();
        return { x: b.left + 1, y: b.top + b.height / 2 };
      }
      throw new Error('no footer');
    }, HOST);
    await page.mouse.click(point.x, point.y);
    await act(page);
    expect((await footers(page))[1], 'as typed').toBe(line);
    const total = (await footers(page)).length;
    expect(total).toBeGreaterThan(2);
    await expect.poll(() => footers(page), { message: 'on every page' }).toEqual(Array(total).fill(line));
    await page.keyboard.press('Escape');
    await expect(page.locator('[data-hf-active]')).toHaveCount(0);
    expect(await footers(page), 'closed').toEqual(Array(total).fill(line));
  });
}

test('with the markup hidden, typing shows no mark, a deletion goes, and the file holds both', async ({ page }) => {
  await open(page, docx(`<w:p>${T(LINE)}</w:p>`), { showRevisions: false });
  await clickAt(page, 'accrues', 0);
  await type(page, 'now ');
  await press(page, 'Delete', 2);
  await page.waitForTimeout(1200);
  const now = await state(page);
  expect(now.shown).toBe('Interest now |crues daily.');
  expect(now.saved).toBe('Interest {+now +}{~ac~}crues daily.');
});

test('text typed beside a deletion looks as it will be stored', async ({ page }) => {
  await open(page, docx(`<w:p>${T('Interest ')}${T('accrues', '<w:b/><w:i/>')}${T(' daily.')}</w:p>`));
  await clickAt(page, 'accrues', 0);
  await press(page, 'Shift+ArrowRight', 7);
  await press(page, 'Delete');
  await type(page, 'is');
  const look = () => page.evaluate(() => { const c = getComputedStyle(getSelection()!.focusNode!.parentElement!); return [c.fontWeight, c.fontStyle, c.fontSize, c.fontFamily].join(); });
  const typed = await look();
  await page.waitForTimeout(1200);
  expect((await state(page)).shown).toBe('Interest {~accrues~}{+is+}| daily.');
  expect(await look()).toBe(typed);
});

for (const layout of ['a plain paragraph', 'a list item']) test(`two spaces typed before struck text, in ${layout}, are two spaces in the file`, async ({ page }) => {
  await open(page, docx(LAYOUTS[layout].xml));
  await clickAt(page, 'Interest', 0);
  await press(page, 'Control+Delete');
  await press(page, 'Home');
  await type(page, '  ');
  await page.waitForTimeout(1200);
  expect((await state(page)).saved).toBe('{+  +}{~Interest ~}accrues daily.');
  // (the browser writes one of the two as a no-break space, which in the file would be one)
  expect(await page.evaluate(() => {
    const w = window as any, s = w.Docxodus.openTypedSession(w.__ribbon.editor.save());
    try { return Object.keys(s.project().anchorIndex).map((id) => s.raw.getXml(id)).join('').includes('\u00a0'); } finally { s.close(); }
  })).toBe(false);
});

// The browser steps to before the item's struck number, which is no text of the item.
for (const key of ['ArrowDown', 'ArrowUp']) test(`an empty list item that is deleted, reached with ${key}: typing with a pause`, async ({ page }) => {
  await open(page, docx(`<w:p>${T('One above')}</w:p><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr><w:del ${REV}/></w:rPr></w:pPr></w:p><w:p>${T('One below')}</w:p>`));
  await clickAt(page, key === 'ArrowDown' ? 'above' : 'below', 0);
  await press(page, key);
  await type(page, 'q');
  await page.waitForTimeout(1200);
  await type(page, 'rs');
  expect((await state(page)).saved).toBe('One above¶{+qrs+}¶One below');
});

test('tracked words before a tab leave the text after it at its stop', async ({ page }) => {
  const line = (inner: string) => `<w:p><w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs></w:pPr>${inner}<w:r><w:tab/></w:r><w:r><w:tab/></w:r>${T('Maple')}</w:p>`;
  await open(page, docx(line(T('Interest accrues'))));
  const right = () => page.evaluate((host) => {
    const p = Array.from(document.querySelectorAll(`${host} .page-content [data-anchor]`)).find((e) => e.textContent!.includes('Maple'))!;
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode() as Text | null; n; n = walker.nextNode() as Text | null) if (n.data.includes('Maple')) { const r = document.createRange(); r.selectNode(n); return r.getBoundingClientRect().right; }
    return 0;
  }, HOST);
  const before = await right();
  await clickAt(page, 'accrues', 0);
  await type(page, 'on the loan ');
  await press(page, 'Delete', 2);
  await page.waitForTimeout(1200);
  expect(Math.abs(await right() - before)).toBeLessThan(2);
});

for (const back of [false, true]) {
  test(`text selected ${back ? 'backward ' : ''}just after typing stays selected when the typing is stored`, async ({ page }) => {
    await open(page, docx(`<w:p>${T(LINE)}</w:p>`));
    await clickAt(page, 'accrues', 0);
    await type(page, 'now');
    if (back) await press(page, 'ArrowRight', 7);
    await press(page, back ? 'Shift+ArrowLeft' : 'Shift+ArrowRight', 3);
    await page.waitForTimeout(1200);
    expect(await page.evaluate(() => getSelection()!.toString())).toBe(back ? 'ues' : 'acc');
    await press(page, back ? 'Shift+ArrowLeft' : 'Shift+ArrowRight');
    expect(await page.evaluate(() => getSelection()!.toString())).toBe(back ? 'rues' : 'accr');
    await press(page, 'Delete');
    expect((await state(page)).saved).toBe(back ? 'Interest {+now+}acc{~rues~} daily.' : 'Interest {+now+}{~accr~}ues daily.');
  });
}

// Saved, or stored after a pause, with a selection on from the typing into the next paragraph: it stays as it was. Before, it
// went back to the start of the paragraph typed in, and the next Delete took all of that too.
for (const how of ['a pause', 'saving']) test(`a selection from what was typed into the next paragraph stays after ${how}`, async ({ page }) => {
  await open(page, docx(`<w:p>${T(LINE)}</w:p><w:p>${T('The second line.')}</w:p>`));
  await clickAt(page, 'accrues', 0);
  await type(page, 'now');
  await press(page, 'Shift+ArrowDown');
  /** The text before each end of the selection, in its paragraph. */
  const selected = () => page.evaluate(() => {
    const s = getSelection()!;
    return ([[s.anchorNode!, s.anchorOffset], [s.focusNode!, s.focusOffset]] as [Node, number][]).map(([node, offset]) => {
      const range = document.createRange();
      range.setStart((node instanceof Element ? node : node.parentElement!).closest('[data-anchor]')!, 0);
      range.setEnd(node, offset);
      return range.toString().replace(/[\u200e\u200f]/g, '').replace(/\u00a0/g, ' ');
    });
  });
  const before = await selected();
  expect(before[0]).toBe('Interest now');
  expect(before[1]).toMatch(/^The /);
  if (how === 'saving') await page.evaluate(() => { (window as any).__ribbon.editor.save(); });
  else await page.waitForTimeout(1300);
  expect(await selected()).toEqual(before);
  await press(page, 'Delete');
  expect((await state(page)).saved).toMatch(/^Interest \{\+now\+\}\{~accrues daily\.~\}/);
});

// Whole paragraphs deleted, then Delete again: the key steps on over what is struck. Before, the second one took the space
// that held the place, the engine refused the third, the caret was gone, and what was typed next went nowhere.
for (const [name, second] of Object.entries({ 'another': T('Middle'), 'an empty one': '' })) for (const more of [1, 2, 3]) {
  test(`a paragraph and ${name} deleted, Delete ${more} more, typing`, async ({ page }) => {
    const warned: string[] = [];
    page.on('console', (m) => { if (m.type() === 'warning') warned.push(m.text()); });
    await open(page, docx(`<w:p>${T(LINE)}</w:p><w:p>${second}</w:p><w:p>${T('Next one')}</w:p>`));
    await page.evaluate((host) => {
      const [, from, , to] = Array.from(document.querySelectorAll<HTMLElement>(`${host} .page-content [data-anchor][contenteditable="true"]`));
      from.focus();
      getSelection()!.setBaseAndExtent(from, 0, to.querySelector('span')!.firstChild!, 0);
    }, HOST);
    await press(page, 'Delete', 1 + more);
    await type(page, 'XY');
    const { shown, saved } = await state(page);
    expect(saved).toContain('XY');
    expect(shown.replace(/[|\n]/g, '').replace(/ ?¶¶?/g, '¶')).toBe(saved);    // (the page shows a deleted paragraph mark too)
    expect(saved).toContain(`{~${LINE}~}`);
    expect(warned).toEqual([]);
  });
}

// The number of changes on the Review tab follows the edits made while it is open. Before, it said "No tracked changes" until
// the tab was opened again.
test('the Review tab counts the changes as they are made, undone and accepted', async ({ page }) => {
  await open(page, docx(`<w:p>${T(LINE)}</w:p><w:p>${T('Next one')}</w:p>`));
  const count = page.locator(`${HOST} [data-dxr="revcount"]`);
  await page.locator(`${HOST} .dxr-tab[data-tab="review"]`).click();
  await expect(count).toHaveText('No tracked changes');
  await clickAt(page, LINE, 9);
  await type(page, 'now ');
  await expect(count).toHaveText('1 change');
  await clickAt(page, 'Next one', 8);
  await press(page, 'Backspace', 3);
  await expect(count).toHaveText('2 changes');
  await page.waitForTimeout(1300);
  await press(page, 'Control+z', 3);    // (a letter each)
  await expect(count).toHaveText('1 change');
  await page.locator(`${HOST} .dxr-tab[data-tab="home"]`).click();
  await clickAt(page, 'Next one', 8);
  await type(page, 's');
  await page.locator(`${HOST} .dxr-tab[data-tab="review"]`).click();
  await expect(count).toHaveText('2 changes');
  await page.locator(`${HOST} [data-rev="acceptall"]`).click();
  await expect(count).toHaveText('No tracked changes');
});

// All changes accepted or rejected just after typing: the word typed last is one of them. Before, it was stored after the
// others were resolved, and stayed marked.
for (const [how, line] of [['accept', 'Interest now accrues daily.'], ['reject', LINE]] as const) {
  test(`${how} all just after typing takes the last word too`, async ({ page }) => {
    await open(page, docx(`<w:p>${T(LINE)}</w:p>`));
    await page.locator(`${HOST} .dxr-tab[data-tab="review"]`).click();
    await clickAt(page, LINE, 9);
    await type(page, 'now ');
    await clickAt(page, 'accrues', 0);
    await page.keyboard.type('it ');
    await press(page, 'Backspace', 3);
    await page.keyboard.type('x');
    await press(page, 'Backspace');
    await clickAt(page, 'daily.', 6);
    await page.keyboard.type(' So');
    await page.locator(`${HOST} [data-rev="${how}all"]`).click();
    expect((await state(page)).saved).toBe(how === 'accept' ? `${line} So` : line);
    await page.waitForTimeout(1300);
    expect((await state(page)).saved).toBe(how === 'accept' ? `${line} So` : line);
    await expect(page.locator(`${HOST} [data-dxr="revcount"]`)).toHaveText('No tracked changes');
  });
}
