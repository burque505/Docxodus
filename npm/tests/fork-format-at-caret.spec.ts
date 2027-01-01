import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * (dAHKxodus fork) `formatAtCaret: 'typing'`: Ctrl+B, a size or a font with nothing selected is for what is typed next, as in
 * Word (measured with real keys, Word 16), and changes no text already there. It formatted the whole paragraph.
 */

test.describe.configure({ mode: 'parallel' });

const T = (text: string, pr = '') => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const LINE = 'Rent is due.', P = (content: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${content}</w:p>`;
const LAYOUTS: Record<string, string> = {
  'a paragraph': P(T(LINE)),
  'a paragraph in runs': P(T('Re') + T('nt') + T(' is ') + T('due.')),
  'a list item': P(T(LINE), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
  'a table cell': `<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${P(T(LINE))}</w:tc></w:tr></w:tbl>`,
  'a content control': P(`<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${T(LINE)}</w:sdtContent></w:sdt>`),
};

/** Where the caret is, the keys, and what they give: `{b}` bold from here, `{u13}` underlined and 13 points, `{}` plain,
 *  `¶` a paragraph's mark. W waits for the typing to be stored, AWAY goes to another paragraph. */
type Case = [at: number, keys: string, gives: string, tracked?: string];    // (with changes tracked, where that differs)
const CASES: Case[] = [
  [2, '^b', 'Rent is due.¶'],
  [2, '^b x y', 'Re{b}xy{}nt is due.¶'],
  [2, '^b ^b x', 'Rexnt is due.¶'],
  [4, '^b x y SP z', 'Rent{b}xy z{} is due.¶'],
  [4, '^b SP x', 'Rent{b} x{} is due.¶'],
  [5, '^b x y', 'Rent {b}xy{}is due.¶'],
  [5, '^b i', 'Rent {b}i{}is due.¶'],
  [4, '^b t', 'Rent{b}t{} is due.¶'],
  [0, '^b x y', '{b}xy{}Rent is due.¶'],
  [12, '^b x y', 'Rent is due.{b}xy¶'],
  [12, '^b x y ENTER z', 'Rent is due.{b}xy¶ / {b}z¶'],
  [11, '^b x y', 'Rent is due{b}xy{}.¶'],
  [12, '^b x y ^b z q', 'Rent is due.{b}xy{}zq¶'],
  [4, '^b x y ^b z q', 'Rent{b}xy{}zq is due.¶'],
  [12, '^b ^b x', 'Rent is due.x¶'],
  [12, '^b LEFT RIGHT x', 'Rent is due.x{b}¶'],
  [4, '^b LEFT RIGHT x', 'Rentx is due.¶'],
  [12, '^b x LEFT RIGHT y', 'Rent is due.{b}xy¶'],
  [4, '^b x LEFT RIGHT y', 'Rent{b}xy{} is due.¶'],
  [12, '^b ^i x', 'Rent is due.{bi}x¶'],
  [4, '^b x ^i y', 'Rent{b}x{bi}y{} is due.¶'],
  [12, '^b BS x', 'Rent is duex{b}¶'],
  [4, '^b BS x y', 'Renxy is due.¶'],
  [4, '^b DEL x y', 'Rentxyis due.¶'],
  [12, '^b ENTER x', 'Rent is due.{b}¶ / {b}x¶'],
  [4, '^b ENTER x', 'Rent{b}¶ / {b}x{} is due.¶'],
  [4, '^b x y ENTER z', 'Rent{b}xy¶ / {b}z{} is due.¶'],
  [12, 'q ^b ^z x', 'Rent is due.qx¶'],
  [4, 'q ^b ^z x', 'Rentx is due.¶'],
  [4, '^b x y ^z', 'Rent is due.¶'],
  [4, '^b x y ^z ^y', 'Rent{b}xy{} is due.¶'],
  [4, '^b ENTER ^z', 'Rent is due.¶'],
  [4, '^b x y BS BS z', 'Rent{b}z{} is due.¶'],
  [4, '^b x y W BS BS z', 'Rent{b}z{} is due.¶'],
  [4, '^b x W y W z', 'Rent{b}xyz{} is due.¶'],
  [4, '^b W x', 'Rent{b}x{} is due.¶'],
  [4, '^b x HOME q', 'qRent{b}x{} is due.¶'],
  [4, '^b x AWAY', 'Rent{b}x{} is due.¶'],
  [4, '^b AWAY', 'Rent is due.¶'],
  [4, '^u ^] x y', 'Rent{u13}xy{} is due.¶'],
  [4, '^] ^] x', 'Rent{14}x{} is due.¶'],
  [4, '^b BREAK x', 'Rent{b}\nx{} is due.¶'],
  [12, '^b BREAK x', 'Rent is due.{b}\nx¶'],
];
const TABS: Case[] = [
  [4, '^b TAB x', 'Rent{b}\tx{} is due.¶'],
  [4, '^b x TAB y', 'Rent{b}x\ty{} is due.¶'],
  [12, '^u TAB x', 'Rent is due.{u}\tx¶'],
  [12, '^u TAB', 'Rent is due.{u}\t¶'],
];
const times = (n: number, key: string) => Array(n).fill(key).join(' ');
const OTHERS: Record<string, [body: string, cases: Case[]]> = {
  'a bold word': [P(T('Rent', '<w:b/>') + T(' is due.')), [
    [4, '^b x y', '{b}Rent{}xy is due.¶'], [2, '^b x y', '{b}Re{}xy{b}nt{} is due.¶'], [0, 'x', '{b}xRent{} is due.¶'], [0, '^b x', 'x{b}Rent{} is due.¶'],
    [4, '^i x', '{b}Rent{bi}x{} is due.¶']]],
  'an empty paragraph': [P(''), [[0, '^b x y', '{b}xy¶'], [0, '^b ^b x', 'x¶'], [0, '^b x ^b y', '{b}x{}y¶'], [0, '^b ^i x', '{bi}x¶'], [0, '^b ENTER x', '{b}¶ / {b}x¶']]],
  'a space at the end': [P(T('Rent ')), [[5, '^b x', 'Rent {b}x¶'], [5, '^b x SP y', 'Rent {b}x y¶'], [4, '^b x', 'Rent{b}x{} ¶']]],
  'a heading': [P(T(LINE), '<w:pStyle w:val="Large"/>'), [[4, '^b x', '{20}Rent{b20}x{20} is due.¶'], [12, '^b x ^b y', '{20}Rent is due.{b20}x{20}y¶']]],
  // (before, a letter typed beside the same letter in another look took that look, and Delete could take the other one)
  'the same letters beside it': [P(T('saa ') + T('aab', '<w:b/>') + T('b b')), [
    [4, 'a', 'saa a{b}aab{}b b¶'], [4, 'a a', 'saa aa{b}aab{}b b¶'], [4, 'BS', 'saa{b}aab{}b b¶'], [4, 'BS BS', 'sa{b}aab{}b b¶'], [4, 'DEL', 'saa {b}ab{}b b¶'], [4, 'DEL DEL', 'saa {b}b{}b b¶'],
    [7, 'DEL', 'saa {b}aab{} b¶'], [7, 'BS', 'saa {b}aa{}b b¶'], [7, 'b', 'saa {b}aabb{}b b¶'], [3, 'SP', 'saa  {b}aab{}b b¶'], [4, '^i a', 'saa {i}a{b}aab{}b b¶'], [4, 'a AWAY', 'saa a{b}aab{}b b¶']]],
  // (before, what was typed at once after a deletion took the look of the text deleted, and what was typed over a selection
  // showed the look of the text before it)
  'a bold word before it': [P(T('Rent', '<w:b/>') + T(' is due.')), [
    [4, 'DEL DEL DEL x', '{b}Rentx{} due.¶', '{b}Rent{}x due.¶'], [4, 'x DEL DEL DEL y', '{b}Rentxy{} due.¶', '{b}Rentx{}y due.¶'], [4, 'DEL BS x', '{b}Renx{}is due.¶'], [6, 'BS BS x', '{b}Rent{}xs due.¶'],
    [4, 'S-RIGHT S-RIGHT S-RIGHT x y', '{b}Rent{}xy due.¶'], [7, 'S-LEFT S-LEFT S-LEFT x y', '{b}Rent{}xy due.¶'], [4, 'S-END x y', '{b}Rent{}xy¶'], [0, 'S-RIGHT S-RIGHT S-RIGHT S-RIGHT x y', '{b}xy{} is due.¶'],
    [2, 'S-RIGHT S-RIGHT S-RIGHT x y', '{b}Rexy{}is due.¶'], [4, 'x y S-END z', '{b}Rentxy{}z¶'], [7, '^i x y S-END z', '{b}Rent{} is{i}xy{}z¶']]],
  // (after Backspace typing goes on in the look of the letter deleted last, as in one chosen there; it was shown so, and
  // stored in that of the text before)
  'a word deleted by Backspace': [P(T('Interest ') + T('accrues', '<w:b/><w:i/>') + T(' daily.')), [
    [16, `${times(7, 'BS')} i s`, 'Interest {bi}is{} daily.¶'], [16, `${times(3, 'BS')} i s`, 'Interest {bi}accris{} daily.¶'], [16, `${times(8, 'BS')} i s`, 'Interestis daily.¶'],
    [16, `${times(7, 'BS')} W i s`, 'Interest {bi}is{} daily.¶'], [16, `${times(7, 'BS')} i W s`, 'Interest {bi}is{} daily.¶'], [16, `${times(7, 'BS')} LEFT RIGHT i s`, 'Interest is daily.¶'],
    [16, `${times(7, 'BS')} i BS s`, 'Interest {bi}s{} daily.¶'], [16, `${times(7, 'BS')} ^b i s`, 'Interest {i}is{} daily.¶'], [16, `${times(7, 'BS')} SP i s`, 'Interest {bi} is{} daily.¶'],
    [16, `${times(7, 'BS')} ENTER i s`, 'Interest {bi}¶ / {bi}is{} daily.¶'], [16, `${times(7, 'S-LEFT')} BS i s`, 'Interest {bi}is{} daily.¶', 'Interest is daily.¶'],
    [16, `${times(7, 'S-LEFT')} DEL i s`, 'Interest is daily.¶', 'Interest {bi}is{} daily.¶'], [12, `${times(3, 'S-LEFT')} DEL i s`, 'Interest is{bi}rues{} daily.¶', 'Interest {bi}isrues{} daily.¶'],
    [12, `${times(3, 'S-LEFT')} BS i s`, 'Interest {bi}isrues{} daily.¶', 'Interest is{bi}rues{} daily.¶'], [12, `${times(5, 'S-RIGHT')} DEL i s`, 'Interest {bi}accis{}daily.¶', 'Interest {bi}acc{}isdaily.¶'], [17, 'BS i s', 'Interest {bi}accrues{}isdaily.¶'], [16, `${times(7, 'BS')} i s ^z`, 'Interest  daily.¶'],
    [16, `${times(7, 'BS')} AWAY`, 'Interest  daily.¶'], [16, 'C-BS i s', 'Interest {bi}is{} daily.¶'], [9, 'C-DEL i s', 'Interest isdaily.¶'], [16, 'C-BS i s ^z ^z', 'Interest {bi}accrues{} daily.¶']]],
  'a first word deleted by Backspace': [P(T('Rent', '<w:b/>') + T(' is due.')), [[4, 'BS BS BS BS x y', '{b}xy{} is due.¶'], [4, 'BS BS BS BS W x y', '{b}xy{} is due.¶']]],
  'all of it deleted by Backspace': [P(T('abc', '<w:b/>')), [[3, 'BS BS BS x y', '{b}xy{}¶'], [3, 'BS BS BS W x y', '{b}xy{}¶']]],
  'a large word deleted by Backspace': [P(T('Interest ') + T('accrues', '<w:u w:val="single"/><w:sz w:val="36"/>') + T(' daily.')), [
    [16, `${times(7, 'BS')} i s`, 'Interest {u18}is{} daily.¶'], [17, 'BS i s', 'Interest {u18}accrues{}isdaily.¶']]],
  'a link': [P(T('See ') + `<w:hyperlink w:anchor="x">${T('Rent is')}</w:hyperlink>` + T(' due.')), [[6, '^b x y', 'See Re{b}xy{}nt is due.¶']]],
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
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${P(T('The paragraph before.'))}${body}${P(T('The paragraph after.'))}<w:sectPr>${footer ? '<w:footerReference w:type="default" r:id="f"/>' : ''}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Large"><w:name w:val="Large"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="40"/></w:rPr></w:style></w:styles>`,
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
    ...(footer ? { 'word/footer1.xml': `<w:ftr xmlns:w="${W_NS}">${footer}</w:ftr>` } : {}),
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

async function start(page: Page) {
  await page.setViewportSize({ width: 1500, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
}

async function open(page: Page, bytes: Uint8Array, options: Record<string, unknown> = {}) {
  await page.evaluate(({ bytes, options }) => {
    const w = window as any;
    w.ribbon?.close?.(); document.getElementById('host')?.remove();
    const host = document.createElement('div');
    host.id = 'host'; host.style.height = '860px'; document.body.prepend(host);
    w.failures = [];
    const ribbon = w.ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', formatAtCaret: 'typing', revisionAuthor: 'Me', onEditFailed: (f: any) => w.failures.push(f.message), ...options });
    ribbon.setExports(w.Docxodus); ribbon.open(new Uint8Array(bytes), 'a.docx');
    host.querySelectorAll('.dxr-loader').forEach((e) => e.remove());
    ribbon.editor.setPaginated(true);
  }, { bytes: Array.from(bytes), options });
}

const EDITED = '#host .page-content [data-anchor][contenteditable="true"]';

/** The paragraphs edited, as the page shows them and as the document is saved. */
const state = (page: Page, region = EDITED) => page.evaluate((region) => {
  const w = window as any, W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const mine = (text: string) => !/paragraph (before|after)\./.test(text);
  const written = (runs: [string, string][], page = false) => {
    let now = '', out = '';
    const parts = runs.flatMap(([look, raw]) => raw.split(/(\n)/).filter(Boolean).map((text) => [look, text] as const));
    for (const [k, [own, raw]] of parts.entries()) {
      // (a line break shows no look on the page)
      const look = page && raw === '\n' ? parts[k + 1]?.[0] ?? now : own, text = raw.replace(/[\u200e\u200f]/g, '');
      if (!text) continue;
      if (look !== now) { out += `{${look}}`; now = look; }
      out += text;
    }
    return out;
  };
  const shown = Array.from(document.querySelectorAll<HTMLElement>(region)).filter((e) => mine(e.textContent!)).map((block) => {
    const runs: [string, string][] = [];
    const lookOf = (e: HTMLElement) => {
      const s = getComputedStyle(e), size = Math.round(parseFloat(s.fontSize) * 0.75 * 2) / 2;
      let under = false;
      for (let at: HTMLElement | null = e; at && at !== block.parentElement; at = at.parentElement) under ||= getComputedStyle(at).textDecorationLine.includes('underline') && at.tagName !== 'INS' && at.tagName !== 'A';
      return `${Number(s.fontWeight) >= 600 ? 'b' : ''}${s.fontStyle === 'italic' ? 'i' : ''}${under ? 'u' : ''}${size === 12 ? '' : size}`;
    };
    const walk = (node: Node) => {
      if (node instanceof Text) { runs.push([lookOf(node.parentElement!), node.data.replace(/\u00a0/g, ' ')]); return; }
      const e = node as HTMLElement;
      if (e.matches('[data-list-marker], del')) return;
      if (e.matches('[data-docx-tab]')) { runs.push([lookOf(e), '\t']); return; }
      if (e.tagName === 'BR') { if (e.nextSibling || e.parentElement!.nextSibling || e.hasAttribute('data-docx-break')) runs.push([lookOf(e.parentElement!), '\n']); return; }
      e.childNodes.forEach(walk);
    };
    walk(block);
    return written(runs, true);
  });
  const s = w.Docxodus.openTypedSession(w.ribbon.editor.save());
  try {
    const saved = Object.keys(s.project().anchorIndex).filter((i: string) => (region.includes('page-content') ? /^(p|li|h):body:/ : /^(p|li|h):ftr/).test(i)).map((i: string) => {
      const x = new DOMParser().parseFromString(s.raw.getXml(i), 'application/xml');
      const child = (e: Element | null | undefined, name: string) => Array.from(e?.children ?? []).find((c) => c.localName === name && c.namespaceURI === W);
      const lookOf = (rPr: Element | undefined, base = '') => {
        const on = (name: string) => { const e = child(rPr, name); return !!e && !/^(0|false|none)$/.test(e.getAttributeNS(W, 'val') ?? ''); };
        const size = child(rPr, 'sz'), points = size ? String(Number(size.getAttributeNS(W, 'val')) / 2) : base;
        return `${on('b') ? 'b' : ''}${on('i') ? 'i' : ''}${on('u') ? 'u' : ''}${points === '12' ? '' : points}`;
      };
      const pPr = child(x.documentElement, 'pPr'), base = child(pPr, 'pStyle') ? '20' : '';
      const runs: [string, string][] = [];
      for (const e of Array.from(x.getElementsByTagNameNS(W, '*'))) {
        if (!/^(t|tab|br)$/.test(e.localName) || e.parentElement!.localName !== 'r') continue;
        runs.push([lookOf(child(e.parentElement, 'rPr'), base), e.localName === 't' ? e.textContent! : e.localName === 'tab' ? '\t' : '\n']);
      }
      const text = runs.map(([, t]) => t).join('');
      // (a mark of the style's size is a plain mark)
      const mark = lookOf(child(pPr, 'rPr'), '');
      return mine(text) ? written([...runs, [mark || base, '¶']]).replace(/\{20\}¶$/, '¶') : null;
    }).filter((t: string | null): t is string => t !== null);
    return { shown: shown.join(' / '), saved: saved.join(' / '), failures: w.failures.join('; ') };
  } finally { s.close(); }
}, region);

/** The caret `at` characters into the first paragraph edited. */
const caret = (page: Page, at: number, region = EDITED) => page.evaluate(({ region, at }) => {
  const block = Array.from(document.querySelectorAll<HTMLElement>(region)).find((e) => !/paragraph (before|after)\./.test(e.textContent!))!;
  block.focus();
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
  for (let n = walker.nextNode() as Text | null, left = at; n; n = walker.nextNode() as Text | null) {
    if (n.parentElement!.closest('[data-list-marker]')) continue;
    const text = n.data.replace(/[\u200e\u200f]/g, '');
    if (left <= text.length) { getSelection()!.collapse(n, left); return; }
    left -= text.length;
  }
}, { region, at });

const KEYS: Record<string, string> = { SP: 'Space', BS: 'Backspace', DEL: 'Delete', ENTER: 'Enter', BREAK: 'Shift+Enter', TAB: 'Tab', LEFT: 'ArrowLeft', RIGHT: 'ArrowRight', HOME: 'Home', 'S-RIGHT': 'Shift+ArrowRight', 'S-LEFT': 'Shift+ArrowLeft', 'S-END': 'Shift+End', 'C-BS': 'Control+Backspace', 'C-DEL': 'Control+Delete' };
async function press(page: Page, keys: string) {
  for (const key of keys.split(' ')) {
    if (key === 'W') await page.waitForTimeout(1250);
    else if (key === 'AWAY') await page.locator('#host .page-content [data-anchor]', { hasText: 'paragraph after' }).first().click();
    else await page.keyboard.press(KEYS[key] ?? (key.startsWith('^') ? `Control+${key.slice(1)}` : key));
  }
  await page.waitForTimeout(30);
}

/** Each case in a document of its own; those that give something else, as typed and once stored. (Enter does nothing in a
 *  content control within a paragraph.) */
async function wrong(page: Page, body: string, cases: Case[], options: Record<string, unknown> = {}, footer = false) {
  const out: string[] = [], region = footer ? '#host .page-footer [data-anchor][contenteditable="true"]' : EDITED;
  for (const [at, keys, plain, tracked] of cases) {
    const gives = options.trackedChanges ? tracked ?? plain : plain;
    await open(page, footer ? docx('', body) : docx(body), options);
    if (footer) await page.locator('#host .page-footer').first().dblclick();
    await caret(page, at, region);
    await press(page, keys);
    const text = gives.replace(/(\{[^}]*\})?¶/g, '').replace(/ \/ $/, ' / ');
    const typed = await state(page, region);
    await page.evaluate(() => (window as any).ribbon.editor.commitTyping());
    const stored = await state(page, region);
    const said = [typed.shown !== text && `shown as typed ${JSON.stringify(typed.shown)}`, stored.shown !== text && `shown once stored ${JSON.stringify(stored.shown)}`,
      typed.saved !== gives && `saved ${JSON.stringify(typed.saved)}`, stored.saved !== gives && stored.saved !== typed.saved && `saved once stored ${JSON.stringify(stored.saved)}`,
      stored.failures && `refused ${stored.failures}`].filter(Boolean);
    if (said.length) out.push(`${at} ${keys}: ${JSON.stringify(gives)} but ${said.join(', ')}`);
  }
  return out;
}

const parts = (cases: Case[]) => [0, 1, 2].map((part) => cases.filter((_, k) => k % 3 === part));
const TRACKED = { trackedChanges: 1, showRevisions: true };

for (const [mode, options] of [['', {}], [', tracked', TRACKED], [', with the marks shown', { showFormattingMarks: true }]] as const) {
  for (const [name, body] of Object.entries(LAYOUTS)) {
    const own = name === 'a table cell' || name === 'a list item' ? CASES : [...CASES, ...TABS];
    parts(name === 'a content control' ? own.filter(([, keys]) => !/ENTER/.test(keys)) : own).forEach((cases, part) => {
      test(`typed next in ${name}${mode} (${part + 1})`, async ({ page }) => {
        test.setTimeout(240_000);
        await start(page);
        expect(await wrong(page, body, cases, options)).toEqual([]);
      });
    });
  }
  test(`typed next in other places${mode}`, async ({ page }) => {
    test.setTimeout(240_000);
    await start(page);
    const out: string[] = [];
    for (const [name, [body, cases]] of Object.entries(OTHERS)) out.push(...(await wrong(page, body, cases, options)).map((x) => `${name}, ${x}`));
    expect(out).toEqual([]);
  });
}

test('typed next in a footer', async ({ page }) => {
  test.setTimeout(120_000);
  await start(page);
  expect(await wrong(page, P(T(LINE)), CASES.filter(([, keys]) => !/AWAY/.test(keys)).slice(0, 26), {}, true)).toEqual([]);
});

test('the ribbon shows what is chosen, and its boxes choose it too', async ({ page }) => {
  await start(page);
  await open(page, docx(LAYOUTS['a paragraph']));
  const pressed = () => page.locator('#host button[data-cmd="bold"]').first().evaluate((e) => String(e.classList.contains('dxr-on')));
  const box = (name: string) => page.locator(`#host [data-dxr="${name}"]`).first().evaluate((e) => (e as HTMLInputElement).value);
  await caret(page, 4);
  await press(page, '^b');
  await expect.poll(pressed).toBe('true');
  await press(page, 'x');
  await expect.poll(pressed).toBe('true');
  await press(page, 'LEFT LEFT');
  await expect.poll(pressed).toBe('false');
  await caret(page, 0);
  await page.locator('#host button[data-cmd="bold"]').first().click();
  await expect.poll(pressed).toBe('true');
  await page.keyboard.type('One ');
  expect((await state(page)).saved).toBe('{b}One {}Rent{b}x{} is due.¶');
  // (scripts choose the same way)
  await caret(page, 0);
  await page.evaluate(async () => {
    const ribbon = (window as any).ribbon;
    await ribbon.exec('italic'); await ribbon.exec('fontSize', { pts: 15 }); await ribbon.exec('fontFamily', { name: 'Arial' });
  });
  await expect.poll(async () => [await box('fontsize'), await box('fontfamily')]).toEqual(['15', 'Arial']);
  await page.evaluate(() => (window as any).ribbon.exec('insertText', { text: 'Two ' }));
  const { saved, failures } = await state(page);
  expect(failures).toBe('');
  expect(saved).toMatch(/^\{b?i15\}Two \{b\}One /);
});

test('a deletion and what is typed after it are two steps back', async ({ page }) => {
  await start(page);
  await open(page, docx(P(T('Rent', '<w:b/>') + T(' is due.'))));
  await caret(page, 4);
  await press(page, 'DEL DEL DEL x y');
  expect((await state(page)).saved).toBe('{b}Rentxy{} due.¶');
  await press(page, '^z');
  expect((await state(page)).saved).toBe('{b}Rent{} due.¶');
  await press(page, '^z');
  expect((await state(page)).saved).toBe('{b}Rent{} is due.¶');
  expect((await state(page)).failures).toBe('');
});

test('every look shows as it will once stored', async ({ page }) => {
  await start(page);
  const wrong: string[] = [];
  for (const [name, ...args] of [['format', 'superscript'], ['format', 'subscript'], ['format', 'strike'], ['format', 'underline'], ['setFontColor', '#C00000'], ['setHighlight', 'yellow'], ['setHighlight', 'darkCyan'],
    ['setAllCaps', true], ['setSmallCaps', true], ['setFontFamily', 'Arial'], ['setFontSize', 16.5], ['setFontSize', 8]] as [string, ...unknown[]][]) {
    // (underlined, raised, lowered, plain)
    await open(page, docx(P(T('Rent', '<w:u w:val="single"/>') + T('up', '<w:vertAlign w:val="superscript"/>') + T('down', '<w:vertAlign w:val="subscript"/>') + T(' is due.'))));
    for (const at of [2, 5, 6, 8, 10, 14]) {
      await caret(page, at);
      await page.evaluate(({ name, args }) => (window as any).ribbon.editor[name](...args), { name, args });
      await page.keyboard.press('x');
      const look = () => page.evaluate((EDITED) => {
        const w = document.createTreeWalker(document.querySelectorAll(EDITED)[1], NodeFilter.SHOW_TEXT);
        for (let n = w.nextNode() as Text | null; n; n = w.nextNode() as Text | null) if (n.data.includes('x')) {
          const s = getComputedStyle(n.parentElement!), lines = new Set<string>();
          let back = 'rgba(0, 0, 0, 0)';
          for (let e: HTMLElement | null = n.parentElement; e && !e.dataset.anchor; e = e.parentElement) { const c = getComputedStyle(e); c.textDecorationLine.split(' ').forEach((l) => lines.add(l)); if (back === 'rgba(0, 0, 0, 0)') back = c.backgroundColor; }
          lines.delete('none');
          const r = document.createRange(), i = n.data.indexOf('x'); r.setStart(n, i); r.setEnd(n, i + 1); const box = r.getBoundingClientRect();
          return [s.fontWeight, s.fontSize, s.color, back, s.textTransform, s.fontVariantCaps, s.fontFamily.replace(/["']/g, '').split(',')[0], [...lines].sort().join(' '), Math.round(box.top), Math.round(box.height)].join(', ');
        }
        return 'no x';
      }, EDITED);
      const typed = await look();
      await page.evaluate(() => (window as any).ribbon.editor.commitTyping());
      const stored = await look();
      // (a larger size makes the line of raised text a little taller once stored)
      const same = (of: string) => name === 'setFontSize' && at > 4 && at <= 10 ? of.replace(/\d+, \d+$/, '') : of;
      if (same(typed) !== same(stored)) wrong.push(`${name} ${args} at ${at}: ${typed} then ${stored}`);
      await page.evaluate(() => (window as any).ribbon.editor.undo());
    }
  }
  expect(wrong).toEqual([]);
});
