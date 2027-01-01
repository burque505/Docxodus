import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';
import { readZipEntry } from './zip.js';

/**
 * Ordinary editing in and beside content controls, as Word 16 has it (measured with real keys and clicks on documents like
 * these): text goes into the control or beside it by where the caret is, though both places look the same on the page; a
 * placeholder is one thing, that the next letter replaces, and a control emptied shows it again; what a control holds is
 * stored in the value it is bound to, and shown by every other control bound to that value; what a lock or a kind forbids is
 * refused. Before, typing at a control's end went outside it, text typed in a placeholder stood in its middle, a locked
 * control could be typed in, and Word showed the old value of a bound control.
 */

test.describe.configure({ mode: 'parallel' });

const HOST = '#control-host';
const STORE = '{5D3C0A6E-0000-4000-8000-00000000000B}';
const PROMPT = 'Enter name';
const B = '<w:b/>', I = '<w:i/>';

const R = (text: string, pr = '') => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const P = (inner: string, pr = '') => `<w:p>${pr ? `<w:pPr>${pr}</w:pPr>` : ''}${inner}</w:p>`;
const HINT = R(PROMPT, '<w:rStyle w:val="PlaceholderText"/>');
const NAMES = '<w:placeholder><w:docPart w:val="NamePrompt"/></w:placeholder>';
const SHOWS = `${NAMES}<w:showingPlcHdr/>`;
const LOCK = (token: string) => `<w:lock w:val="${token}"/>`;
const BIND = (value: string) => `<w:dataBinding w:prefixMappings="xmlns:d='urn:made-up:deal'" w:xpath="/d:deal[1]/d:${value}[1]" w:storeItemID="${STORE}"/>`;
const TEXT = '<w:text/>', RICH = '', LINES = '<w:text w:multiLine="1"/>', GROUP = '<w:group/>';
const ITEMS = '<w:listItem w:displayText="Texas" w:value="TX"/><w:listItem w:displayText="Utah" w:value="UT"/>';
const LIST = `<w:dropDownList>${ITEMS}</w:dropDownList>`, COMBO = `<w:comboBox>${ITEMS}</w:comboBox>`;
const DATE = '<w:date><w:dateFormat w:val="MMMM d, yyyy"/><w:lid w:val="en-US"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>';
const BOX = '<w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>';
/** A content control. Its own text is bold, whatever the text it holds looks like. */
const C = (id: number, content: string, kind = TEXT, flags = NAMES) =>
  `<w:sdt><w:sdtPr><w:rPr>${B}</w:rPr><w:id w:val="${id}"/>${flags}${kind}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const H = (id: number, kind = TEXT, binding = '') => C(id, HINT, kind, SHOWS + binding);
const CELL = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const TABLE = (...cells: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="4680"/>'.repeat(cells.length)}</w:tblGrid><w:tr>${cells.map(CELL).join('')}</w:tr></w:tbl>`;
const ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';

function docx(body: string, footer = ''): Uint8Array {
  const main = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const over = (part: string, type: string) => `<Override PartName="/${part}" ContentType="${type}"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const rels = (x: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${x}</Relationships>`;
  const NS = `xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"`;
  const styles = `<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="character" w:styleId="PlaceholderText"><w:name w:val="Placeholder Text"/><w:rPr><w:color w:val="808080"/></w:rPr></w:style></w:styles>`;
  return storedZip(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${over('word/document.xml', `${main}document.main+xml`)}${over('word/styles.xml', `${main}styles+xml`)}${over('word/numbering.xml', `${main}numbering+xml`)}${over('word/glossary/document.xml', `${main}document.glossary+xml`)}${over('word/glossary/styles.xml', `${main}styles+xml`)}${over('customXml/itemProps1.xml', 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml')}${footer ? over('word/footer1.xml', `${main}footer+xml`) : ''}</Types>`,
    '_rels/.rels': rels(rel('d', 'officeDocument', 'word/document.xml')),
    'word/_rels/document.xml.rels': rels(rel('s', 'styles', 'styles.xml') + rel('n', 'numbering', 'numbering.xml') + rel('g', 'glossaryDocument', 'glossary/document.xml') + rel('c', 'customXml', '../customXml/item1.xml') + (footer ? rel('f', 'footer', 'footer1.xml') : '')),
    'word/document.xml': `<w:document ${NS}><w:body>${P(R('The paragraph before.'))}${body}${P(R('The paragraph after.'))}<w:sectPr>${footer ? '<w:footerReference w:type="default" r:id="f"/>' : ''}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': styles,
    'word/numbering.xml': `<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
    'word/glossary/document.xml': `<w:glossaryDocument ${NS}><w:docParts><w:docPart><w:docPartPr><w:name w:val="NamePrompt"/><w:category><w:name w:val="General"/><w:gallery w:val="placeholder"/></w:category><w:types><w:type w:val="bbPlcHdr"/></w:types><w:behaviors><w:behavior w:val="content"/></w:behaviors></w:docPartPr><w:docPartBody>${P(HINT)}</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`,
    'word/glossary/_rels/document.xml.rels': rels(rel('s', 'styles', 'styles.xml')),
    'word/glossary/styles.xml': styles,
    'customXml/item1.xml': '<deal xmlns="urn:made-up:deal"><name/><day/><note/></deal>',
    'customXml/itemProps1.xml': `<ds:datastoreItem ds:itemID="${STORE}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`,
    'customXml/_rels/item1.xml.rels': rels(rel('p', 'customXmlProps', 'itemProps1.xml')),
    ...(footer ? { 'word/footer1.xml': `<w:ftr ${NS}>${footer}</w:ftr>` } : {}),
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

async function open(page: Page, bytes: Uint8Array, options: Record<string, unknown> = {}) {
  await page.setViewportSize({ width: 1500, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(({ bytes, options, id }) => {
    const w = window as any, host = document.createElement('div');
    host.id = id; host.style.height = '860px'; document.body.prepend(host);
    const ribbon = w.__ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', ...options });
    ribbon.setExports(w.Docxodus); ribbon.open(new Uint8Array(bytes), 'made-up.docx');
    host.querySelectorAll('.dxr-loader').forEach((e) => e.remove());
    ribbon.editor.setPaginated(true);
  }, { bytes: Array.from(bytes), options, id: HOST.slice(1) });
}

/** The paragraphs edited, as the page shows them: ‹…› is a content control, ‹?…› one that shows its placeholder, {+…+} and
 *  {~…~} tracked text, ¶ stands between two paragraphs. */
const shown = (page: Page, blocks = `${HOST} .page-content [data-anchor][contenteditable="true"]`) => page.evaluate((blocks) =>
  Array.from(document.querySelectorAll<HTMLElement>(blocks)).map((block) => {
    let out = '';
    const open: string[] = [];
    const put = (at: Element, text: string) => {
      const plain = text.replace(/[\u200e\u200f]/g, '').replace(/\u00a0/g, ' ');
      if (!plain) return;
      const mark = at.closest('[data-sdt]'), ids = mark?.getAttribute('data-sdt')!.split(' ') ?? [], kinds = mark?.getAttribute('data-sdt-kind')!.split(' ') ?? [];
      let same = 0;
      while (same < open.length && open[same] === ids[same]) same++;
      while (open.length > same) { open.pop(); out += '›'; }
      for (let i = same; i < ids.length; i++) { open.push(ids[i]); out += kinds[i].split('.').includes('hint') ? '‹?' : '‹'; }
      out += at.closest('del') ? `{~${plain}~}` : at.closest('ins') ? `{+${plain}+}` : plain;
    };
    const walk = (node: Node): void => {
      if (node instanceof Text) return put(node.parentElement!, node.data);
      const e = node as HTMLElement;
      if (e.matches('[data-list-marker], .rev-para-mark-del')) return;    // (the ¶ of a deleted paragraph mark)
      if (e.matches('[data-docx-tab]')) return put(e, '\t');
      if (e.matches('br')) return put(e, '\n');
      e.childNodes.forEach(walk);
    };
    walk(block);
    out += '›'.repeat(open.length);
    return out === ' ' || out === '\n' ? '' : out.replace(/\+\}\{\+/g, '').replace(/~\}\{~/g, '');
  }).filter((text) => !/paragraph (before|after)\./.test(text)).join('¶'), blocks);

const save = async (page: Page) => Buffer.from(await page.evaluate(() => Array.from((window as any).__ribbon.editor.save() as Uint8Array)));

/** The same of the document saved now, or of its footer. */
async function saved(page: Page, part = 'word/document.xml'): Promise<string> {
  return page.evaluate((text) => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const child = (e: Element, name: string) => Array.from(e.children).find((c) => c.namespaceURI === W && c.localName === name);
    const besideStruck = (held: string) => held.includes('{~') && !!held.replace(/\{~[^~]*~\}/g, '');   // (text typed there since)
    const control = (sdt: Element, held: string) => (held ? `${child(child(sdt, 'sdtPr')!, 'showingPlcHdr') && !besideStruck(held) ? '‹?' : '‹'}${held}›` : '');
    const inline = (e: Element, marks = ['', '']): string => Array.from(e.children).map((c) => {
      const text = (held: string) => (held ? marks[0] + held + marks[1] : '');
      switch (c.namespaceURI === W ? c.localName : '') {
        case 'sdt': {
          const held = inline(child(c, 'sdtContent')!, marks);
          return marks[0] === '{~' ? held : control(c, held);   // (one struck as a whole is no control on the page)
        }
        case 't': case 'delText': return text(c.textContent!);
        case 'tab': return e.localName === 'r' ? text('\t') : '';
        case 'br': return text('\n');
        case 'ins': return inline(c, marks[0] ? marks : ['{+', '+}']);
        case 'del': return inline(c, ['{~', '~}']);
        case 'r': case 'hyperlink': return inline(c, marks);
        default: return '';
      }
    }).join('');
    const xml = new DOMParser().parseFromString(text, 'application/xml');
    return Array.from(xml.getElementsByTagNameNS(W, 'p')).map((p) => {
      let out = inline(p);
      for (let up = p.parentElement; up; up = up.parentElement) if (up.localName === 'sdt') out = control(up, out);
      return out.replace(/\+\}\{\+/g, '').replace(/~\}\{~/g, '');
    }).filter((t) => !/paragraph (before|after)\./.test(t)).join('¶');
  }, readZipEntry(await save(page), part));
}

/** What the document saved now stores under `value`. */
const stored = async (page: Page, value: string) =>
  new RegExp(`<${value}(?:/>|>([^<]*)</${value}>)`).exec(readZipEntry(await save(page), 'customXml/item1.xml'))?.[1] ?? '';

/** Where, on the screen, character `at` of `text` begins, or with its length where it ends: a pixel to that side of the
 *  edge. */
const place = (page: Page, text: string, at: number, area = '.page-content') => page.evaluate(({ host, text, at, area }) => {
  const walker = document.createTreeWalker(document.querySelector(host)!, NodeFilter.SHOW_TEXT);
  for (let n = walker.nextNode() as Text | null; n; n = walker.nextNode() as Text | null) {
    const k = n.data.replace(/\u00a0/g, ' ').indexOf(text);
    if (k < 0 || !n.parentElement!.closest(area)) continue;
    n.parentElement!.scrollIntoView({ block: 'nearest' });
    const r = document.createRange(), i = k + Math.min(at, text.length - 1);
    r.setStart(n, i); r.setEnd(n, i + 1);
    const b = r.getBoundingClientRect();
    return { x: at < text.length ? b.left + 1 : b.right - 1, y: b.top + b.height / 2 };
  }
  throw new Error(`no ${text}`);
}, { host: HOST, text, at, area });
const clickAt = async (page: Page, text: string, at: number) => { const p = await place(page, text, at); await page.mouse.click(p.x, p.y); };
const doubleClickAt = async (page: Page, text: string, at: number) => { const p = await place(page, text, at); await page.mouse.dblclick(p.x + 3, p.y); };
const drag = async (page: Page, from: [string, number], to: [string, number]) => {
  const a = await place(page, ...from), b = await place(page, ...to);
  await page.mouse.move(a.x, a.y);
  await page.mouse.down();
  await page.mouse.move((a.x + b.x) / 2, b.y, { steps: 4 });
  await page.mouse.move(b.x, b.y, { steps: 4 });
  await page.mouse.up();
};
const press = async (page: Page, key: string, times = 1) => { for (let i = 0; i < times; i++) await page.keyboard.press(key); };
const type = (page: Page, text: string) => page.keyboard.type(text, { delay: 12 });
/** Longer than the pause after which what was typed is stored, and the paragraph drawn again. */
const pause = (page: Page) => page.waitForTimeout(1300);
const selected = (page: Page) => page.evaluate(() => getSelection()!.toString().replace(/[\u200e\u200f]/g, ''));
const paste = (page: Page, text: string, html = `<p>${text}</p>`) =>
  page.evaluate(({ text, html }) => (window as any).__ribbon.editor.pasteContent({ text, html }), { text, html });

interface Case { of: string; body: string; edits: Record<string, [act: (page: Page) => Promise<unknown>, want: string]>; footer?: string }

const NAME = 'Ada Lovelace', ENDS = NAME.length;
const atEnd = (p: Page) => clickAt(p, 'Lovelace', 8), atStart = (p: Page) => clickAt(p, 'Ada', 0);
const CASES: Case[] = [
  {
    of: 'a control in a line', body: P(R('Sold to ') + C(1, R(NAME, I)) + R(' of Paris.')), edits: {
      'typing in it': [async (p) => { await clickAt(p, 'Lovelace', 4); await type(p, 'XY'); }, 'Sold to ‹Ada LoveXYlace› of Paris.'],
      'a click at its end, typing': [async (p) => { await atEnd(p); await type(p, 'XY'); }, 'Sold to ‹Ada LovelaceXY› of Paris.'],
      'a click just past its end, typing': [async (p) => { await clickAt(p, ' of Paris', 0); await type(p, 'XY'); }, 'Sold to ‹Ada LovelaceXY› of Paris.'],
      'a click at its start, typing': [async (p) => { await atStart(p); await type(p, 'XY'); }, 'Sold to ‹XYAda Lovelace› of Paris.'],
      'a click just before its start, typing': [async (p) => { await clickAt(p, 'Sold to ', 8); await type(p, 'XY'); }, 'Sold to ‹XYAda Lovelace› of Paris.'],
      'Right at its end, typing': [async (p) => { await atEnd(p); await press(p, 'ArrowRight'); await type(p, 'XY'); }, 'Sold to ‹Ada Lovelace›XY of Paris.'],
      'Left at its start, typing': [async (p) => { await atStart(p); await press(p, 'ArrowLeft'); await type(p, 'XY'); }, 'Sold to XY‹Ada Lovelace› of Paris.'],
      'Left to its end from the text after it, typing': [async (p) => { await clickAt(p, ' of Paris', 2); await press(p, 'ArrowLeft', 2); await type(p, 'XY'); }, 'Sold to ‹Ada Lovelace›XY of Paris.'],
      'Left once more, typing': [async (p) => { await clickAt(p, ' of Paris', 2); await press(p, 'ArrowLeft', 3); await type(p, 'XY'); }, 'Sold to ‹Ada LovelaceXY› of Paris.'],
      'Right to its start from the text before it, typing': [async (p) => { await clickAt(p, 'Sold to ', 6); await press(p, 'ArrowRight', 2); await type(p, 'XY'); }, 'Sold to XY‹Ada Lovelace› of Paris.'],
      'Right once more, typing': [async (p) => { await clickAt(p, 'Sold to ', 6); await press(p, 'ArrowRight', 3); await type(p, 'XY'); }, 'Sold to ‹XYAda Lovelace› of Paris.'],
      'words typed at its end, with a pause': [async (p) => { await atEnd(p); await type(p, ' King'); await pause(p); await type(p, ' of Kent'); }, 'Sold to ‹Ada Lovelace King of Kent› of Paris.'],
      'words typed right after it, with a pause': [async (p) => { await atEnd(p); await press(p, 'ArrowRight'); await type(p, ' and'); await pause(p); await type(p, ' Bob'); }, 'Sold to ‹Ada Lovelace› and Bob of Paris.'],
      'Backspace over the end of it, typing': [async (p) => { await atEnd(p); await press(p, 'Backspace', 4); await type(p, 'XY'); }, 'Sold to ‹Ada LoveXY› of Paris.'],
      'Backspace at its start does nothing': [async (p) => { await atStart(p); await press(p, 'Backspace', 2); }, 'Sold to ‹Ada Lovelace› of Paris.'],
      'Delete at its end does nothing': [async (p) => { await atEnd(p); await press(p, 'Delete', 2); }, 'Sold to ‹Ada Lovelace› of Paris.'],
      'Backspace right after it, twice, empties it': [async (p) => { await atEnd(p); await press(p, 'ArrowRight'); await press(p, 'Backspace', 2); }, `Sold to ‹?${PROMPT}› of Paris.`],
      'Backspace once more deletes it': [async (p) => { await atEnd(p); await press(p, 'ArrowRight'); await press(p, 'Backspace', 3); }, 'Sold to  of Paris.'],
      'Delete right before it, three times, empties it': [async (p) => { await atStart(p); await press(p, 'ArrowLeft'); await press(p, 'Delete', 3); }, `Sold to ‹?${PROMPT}› of Paris.`],
      'all of it taken by Backspace': [async (p) => { await atEnd(p); await press(p, 'Backspace', ENDS); }, `Sold to ‹?${PROMPT}› of Paris.`],
      'all of it taken by Backspace, typing': [async (p) => { await atEnd(p); await press(p, 'Backspace', ENDS); await type(p, 'Bob'); }, 'Sold to ‹Bob› of Paris.'],
      'all of it taken by Backspace, a pause, typing, a pause, more': [async (p) => { await atEnd(p); await press(p, 'Backspace', ENDS); await pause(p); await type(p, 'Bob'); await pause(p); await type(p, ' Ray'); }, 'Sold to ‹Bob Ray› of Paris.'],
      'all of it taken by Delete, typing': [async (p) => { await atStart(p); await press(p, 'Delete', ENDS); await type(p, 'Bob'); }, 'Sold to ‹Bob› of Paris.'],
      'Ctrl+Backspace stops at its start': [async (p) => { await clickAt(p, 'Ada', 2); await press(p, 'Control+Backspace', 2); }, 'Sold to ‹a Lovelace› of Paris.'],
      'Ctrl+Delete stops at its end': [async (p) => { await clickAt(p, 'Lovelace', 4); await press(p, 'Control+Delete', 2); }, 'Sold to ‹Ada Love› of Paris.'],
      'its last word double-clicked, typing': [async (p) => { await doubleClickAt(p, 'Lovelace', 3); await type(p, 'XY'); }, 'Sold to ‹Ada XY› of Paris.'],
      'its last word double-clicked, Delete, typing': [async (p) => { await doubleClickAt(p, 'Lovelace', 3); await press(p, 'Delete'); await type(p, 'XY'); }, 'Sold to ‹Ada XY› of Paris.'],
      'all of it selected, typing': [async (p) => { await atStart(p); await press(p, 'Shift+ArrowRight', ENDS); await type(p, 'Bob'); }, 'Sold to ‹Bob› of Paris.'],
      'all of it selected, Delete': [async (p) => { await atStart(p); await press(p, 'Shift+ArrowRight', ENDS); await press(p, 'Delete'); }, `Sold to ‹?${PROMPT}› of Paris.`],
      'all of it selected, Delete, typing': [async (p) => { await atEnd(p); await press(p, 'Shift+ArrowLeft', ENDS); await press(p, 'Delete'); await type(p, 'Bob'); }, 'Sold to ‹Bob› of Paris.'],
      'text on both sides of it selected too, typing': [async (p) => { await drag(p, ['Sold to ', 5], [' of Paris.', 3]); await type(p, 'XY'); }, 'Sold XY Paris.'],
      'text on both sides of it selected too, Delete': [async (p) => { await drag(p, ['Sold to ', 5], [' of Paris.', 3]); await press(p, 'Delete'); }, 'Sold  Paris.'],
      'from the text before it into it, typing': [async (p) => { await drag(p, ['Sold to ', 5], ['Lovelace', 4]); await type(p, 'XY'); }, 'Sold XY‹lace› of Paris.'],
      'from the text before it to its end, typing': [async (p) => { await drag(p, ['Sold to ', 5], ['Lovelace', 8]); await type(p, 'XY'); await pause(p); }, `Sold XY‹?${PROMPT}› of Paris.`],
      'from in it into the text after it, typing': [async (p) => { await drag(p, ['Lovelace', 4], [' of Paris.', 3]); await type(p, 'XY'); }, 'Sold to ‹Ada Love›XY Paris.'],
      'from its start into the text after it, typing': [async (p) => { await drag(p, ['Ada', 0], [' of Paris.', 3]); await type(p, 'XY'); }, 'Sold to ‹XY› Paris.'],
      'from in it into the text after it, Delete': [async (p) => { await drag(p, ['Lovelace', 4], [' of Paris.', 3]); await press(p, 'Delete'); }, 'Sold to ‹Ada Love› Paris.'],
      'typing before it, then over text from there into it': [async (p) => { await clickAt(p, 'Sold to ', 4); await p.keyboard.type('Q'); await press(p, 'Shift+ArrowRight', 7); await p.keyboard.type('XY'); }, 'SoldQXY‹ Lovelace› of Paris.'],
      'typing in it, then from there past it, Delete': [async (p) => { await clickAt(p, 'Lovelace', 4); await p.keyboard.type('Q'); await press(p, 'Shift+ArrowRight', 7); await press(p, 'Delete'); await p.keyboard.type('XY'); }, 'Sold to ‹Ada LoveQ›XY Paris.'],
      'Enter in it does nothing': [async (p) => { await clickAt(p, 'Lovelace', 4); await press(p, 'Enter'); await press(p, 'Shift+Enter'); }, 'Sold to ‹Ada Lovelace› of Paris.'],
      'Enter right after it': [async (p) => { await atEnd(p); await press(p, 'ArrowRight'); await press(p, 'Enter'); }, 'Sold to ‹Ada Lovelace›¶ of Paris.'],
      'Enter right before it, typing': [async (p) => { await atStart(p); await press(p, 'ArrowLeft'); await press(p, 'Enter'); await type(p, 'XY'); }, 'Sold to ¶XY‹Ada Lovelace› of Paris.'],
      'Tab in the only one selects it, typing': [async (p) => { await clickAt(p, 'Lovelace', 4); await press(p, 'Tab'); await type(p, 'Bob'); }, 'Sold to ‹Bob› of Paris.'],
      'a word cut out of it and pasted back': [async (p) => { await clickAt(p, 'Lovelace', 0); await press(p, 'Shift+ArrowRight', 4); await press(p, 'Control+x'); await p.waitForTimeout(150); await press(p, 'Control+v'); await p.waitForTimeout(150); }, 'Sold to ‹Ada Lovelace› of Paris.'],
      'all of it cut out': [async (p) => { await atStart(p); await press(p, 'Shift+ArrowRight', ENDS); await press(p, 'Control+x'); await p.waitForTimeout(150); }, `Sold to ‹?${PROMPT}› of Paris.`],
      'a word pasted at its end': [async (p) => { await atEnd(p); await paste(p, ' King'); }, 'Sold to ‹Ada Lovelace King› of Paris.'],
      'two lines pasted in it': [async (p) => { await clickAt(p, 'Lovelace', 0); await paste(p, 'one\r\ntwo ', '<p>one</p><p>two </p>'); }, 'Sold to ‹Ada one two Lovelace› of Paris.'],
      'a word pasted right after it': [async (p) => { await atEnd(p); await press(p, 'ArrowRight'); await paste(p, ' King'); }, 'Sold to ‹Ada Lovelace› King of Paris.'],
      'text a host puts at its end': [async (p) => { await atEnd(p); await p.evaluate(() => (window as any).__ribbon.editor.insertText(' King')); }, 'Sold to ‹Ada Lovelace King› of Paris.'],
      'a word in it made bold, typing': [async (p) => { await doubleClickAt(p, 'Lovelace', 3); await press(p, 'Control+b'); await press(p, 'ArrowRight'); await type(p, 'XY'); }, 'Sold to ‹Ada LovelaceXY› of Paris.'],
      'typing in it, Undo, typing again': [async (p) => { await atEnd(p); await type(p, 'XY'); await press(p, 'Control+z'); await type(p, 'Z'); }, 'Sold to ‹Ada LovelaceZ› of Paris.'],
    },
  },
  {
    of: 'a placeholder', body: P(R('Buyer: ') + H(1) + R(' of Rome.')), edits: {
      'a click in it, typing': [async (p) => { await clickAt(p, 'Enter', 3); expect(await selected(p)).toBe(PROMPT); await type(p, 'Ada'); }, 'Buyer: ‹Ada› of Rome.'],
      'a click just past its end, typing': [async (p) => { await clickAt(p, ' of Rome', 0); await type(p, 'Ada'); }, 'Buyer: ‹Ada› of Rome.'],
      'a double-click in it, typing': [async (p) => { await doubleClickAt(p, 'Enter', 2); expect(await selected(p)).toBe(PROMPT); await type(p, 'Ada'); }, 'Buyer: ‹Ada› of Rome.'],
      'part of it dragged over, typing': [async (p) => { await drag(p, ['Enter', 1], ['Enter', 4]); await type(p, 'Ada'); }, 'Buyer: ‹Ada› of Rome.'],
      'typing, a pause, more': [async (p) => { await clickAt(p, 'Enter', 3); await type(p, 'Ada'); await pause(p); await type(p, ' King'); }, 'Buyer: ‹Ada King› of Rome.'],
      'a space typed in it': [async (p) => { await clickAt(p, 'Enter', 3); await type(p, ' '); }, 'Buyer: ‹ › of Rome.'],
      'Delete, typing': [async (p) => { await clickAt(p, 'Enter', 3); await press(p, 'Delete', 2); await type(p, 'Ada'); }, 'Buyer: ‹Ada› of Rome.'],
      'Backspace leaves it': [async (p) => { await clickAt(p, 'Enter', 3); await press(p, 'Backspace'); }, `Buyer: ‹?${PROMPT}› of Rome.`],
      'Backspace again deletes it, typing': [async (p) => { await clickAt(p, 'Enter', 3); await press(p, 'Backspace', 2); await type(p, 'XY'); }, 'Buyer: XY of Rome.'],
      'Enter does nothing': [async (p) => { await clickAt(p, 'Enter', 3); await press(p, 'Enter'); }, `Buyer: ‹?${PROMPT}› of Rome.`],
      'typing, all of it taken by Backspace': [async (p) => { await clickAt(p, 'Enter', 3); await type(p, 'Ada'); await press(p, 'Backspace', 3); expect(await selected(p)).toBe(PROMPT); }, `Buyer: ‹?${PROMPT}› of Rome.`],
      'Right to it, typing': [async (p) => { await clickAt(p, 'Buyer: ', 6); await press(p, 'ArrowRight'); await type(p, 'XY'); }, `Buyer: XY‹?${PROMPT}› of Rome.`],
      'Right again selects it, typing': [async (p) => { await clickAt(p, 'Buyer: ', 6); await press(p, 'ArrowRight', 2); expect(await selected(p)).toBe(PROMPT); await type(p, 'XY'); }, 'Buyer: ‹XY› of Rome.'],
      'Right past it, typing': [async (p) => { await clickAt(p, 'Buyer: ', 6); await press(p, 'ArrowRight', 3); await type(p, 'XY'); }, `Buyer: ‹?${PROMPT}›XY of Rome.`],
      'Left to it, typing': [async (p) => { await clickAt(p, ' of Rome', 1); await press(p, 'ArrowLeft'); await type(p, 'XY'); }, `Buyer: ‹?${PROMPT}›XY of Rome.`],
      'Left past it, typing': [async (p) => { await clickAt(p, ' of Rome', 1); await press(p, 'ArrowLeft', 3); await type(p, 'XY'); }, `Buyer: XY‹?${PROMPT}› of Rome.`],
      'from the text before it into it, typing': [async (p) => { await drag(p, ['Buyer: ', 3], ['Enter', 2]); await type(p, 'XY'); await pause(p); }, `BuyXY‹?${PROMPT}› of Rome.`],
      'a word pasted in it': [async (p) => { await clickAt(p, 'Enter', 3); await paste(p, 'Ada'); }, 'Buyer: ‹Ada› of Rome.'],
      'text a host puts in it': [async (p) => { await clickAt(p, 'Enter', 3); await p.evaluate(() => (window as any).__ribbon.editor.insertText('Ada')); }, 'Buyer: ‹Ada› of Rome.'],
      'typing beside it': [async (p) => { await clickAt(p, ' of Rome', 3); await type(p, ' XY'); }, `Buyer: ‹?${PROMPT}› of XY Rome.`],
    },
  },
  {
    of: 'a placeholder at both ends of a line', body: P(H(1) + R(' and ') + H(2)), edits: {
      'Home, typing': [async (p) => { await clickAt(p, ' and ', 3); await press(p, 'Home'); await type(p, 'Ada'); }, `‹Ada› and ‹?${PROMPT}›`],
      'End, typing': [async (p) => { await clickAt(p, ' and ', 3); await press(p, 'End'); await type(p, 'Ada'); }, `‹?${PROMPT}› and ‹Ada›`],
      'both filled in, with Tab between them': [async (p) => { await clickAt(p, 'Enter', 3); await type(p, 'Ada'); await press(p, 'Tab'); expect(await selected(p)).toBe(PROMPT); await type(p, 'Bob'); }, '‹Ada› and ‹Bob›'],
      'Tab after the last goes to the first': [async (p) => { await clickAt(p, ' and ', 3); await press(p, 'End'); await type(p, 'Bob'); await press(p, 'Tab'); await type(p, 'Ada'); }, '‹Ada› and ‹Bob›'],
      'Shift+Tab goes back': [async (p) => { await clickAt(p, 'Enter', 3); await press(p, 'Tab'); await press(p, 'Shift+Tab'); await type(p, 'Ada'); }, `‹Ada› and ‹?${PROMPT}›`],
      'Right from the paragraph before, typing': [async (p) => { await clickAt(p, 'before.', 7); await press(p, 'ArrowRight'); await type(p, 'XY'); }, `XY‹?${PROMPT}› and ‹?${PROMPT}›`],
      'Left from the paragraph after, typing': [async (p) => { await clickAt(p, 'The paragraph after', 0); await press(p, 'ArrowLeft'); await type(p, 'XY'); }, `‹?${PROMPT}› and ‹?${PROMPT}›XY`],
    },
  },
  {
    of: 'two side by side', body: P(R('Side ') + C(1, R('ab')) + C(2, R('cd')) + R(' side.')), edits: {
      'a click at the end of the first, typing': [async (p) => { await clickAt(p, 'ab', 2); await type(p, 'XY'); }, 'Side ‹abXY›‹cd› side.'],
      'a click at the start of the second, typing': [async (p) => { await clickAt(p, 'cd', 0); await type(p, 'XY'); }, 'Side ‹ab›‹XYcd› side.'],
      'Right between them, typing': [async (p) => { await clickAt(p, 'ab', 2); await press(p, 'ArrowRight'); await type(p, 'XY'); }, 'Side ‹ab›XY‹cd› side.'],
    },
  },
  {
    of: 'one in another', body: P(R('Say ') + C(1, R('in ') + C(2, R('two')) + R(' out'), RICH) + R(' now.')), edits: {
      'typing at the end of the inner one': [async (p) => { await clickAt(p, 'two', 3); await type(p, 'XY'); }, 'Say ‹in ‹twoXY› out› now.'],
      'Right at its end, typing': [async (p) => { await clickAt(p, 'two', 3); await press(p, 'ArrowRight'); await type(p, 'XY'); }, 'Say ‹in ‹two›XY out› now.'],
      'the inner one emptied, typing': [async (p) => { await clickAt(p, 'two', 3); await press(p, 'Backspace', 3); await type(p, 'XY'); }, 'Say ‹in ‹XY› out› now.'],
      'Shift+Enter in the outer one': [async (p) => { await clickAt(p, ' out', 1); await press(p, 'Shift+Enter'); }, 'Say ‹in ‹two› \nout› now.'],
      'a tab in the outer one': [async (p) => { await clickAt(p, ' out', 1); await press(p, 'Tab'); }, 'Say ‹in ‹two› \tout› now.'],
    },
  },
  {
    of: 'one of several lines', body: P(R('Note: ') + C(1, R('one line'), LINES) + R(' end.')), edits: {
      'Enter in it, typing': [async (p) => { await clickAt(p, 'one line', 3); await press(p, 'Enter'); await type(p, 'XY'); }, 'Note: ‹one\nXY line› end.'],
      'Enter at its end, typing': [async (p) => { await clickAt(p, 'one line', 8); await press(p, 'Enter'); await type(p, 'XY'); }, 'Note: ‹one line\nXY› end.'],
      'Enter, Backspace': [async (p) => { await clickAt(p, 'one line', 3); await press(p, 'Enter'); await press(p, 'Backspace'); }, 'Note: ‹one line› end.'],
      'two lines pasted in it': [async (p) => { await clickAt(p, 'one line', 0); await paste(p, 'a\r\nb ', '<p>a</p><p>b </p>'); }, 'Note: ‹a\nb one line› end.'],
    },
  },
  {
    of: 'one whose text is locked', body: P(R('Fixed ') + C(1, R('locked text'), TEXT, NAMES + LOCK('contentLocked')) + R(' end.')), edits: {
      'typing in it is refused': [async (p) => { await clickAt(p, 'locked', 3); await type(p, 'XY'); }, 'Fixed ‹locked text› end.'],
      'deleting in it is refused': [async (p) => { await clickAt(p, 'locked', 3); await press(p, 'Backspace'); await press(p, 'Delete'); await press(p, 'Shift+ArrowRight', 2); await press(p, 'Delete'); await press(p, 'Control+x'); }, 'Fixed ‹locked text› end.'],
      'a word pasted in it is refused': [async (p) => { await clickAt(p, 'locked', 3); await paste(p, 'XY'); }, 'Fixed ‹locked text› end.'],
      'typing beside it': [async (p) => { await clickAt(p, 'text', 4); await press(p, 'ArrowRight'); await type(p, 'XY'); }, 'Fixed ‹locked text›XY end.'],
      'with the text around it it can be deleted': [async (p) => { await drag(p, ['Fixed ', 5], [' end.', 1]); await press(p, 'Delete'); }, 'Fixedend.'],
    },
  },
  {
    of: 'one that cannot be deleted', body: P(R('Kept ') + C(1, R('here'), TEXT, NAMES + LOCK('sdtLocked')) + R(' end.')), edits: {
      'typing over its text': [async (p) => { await clickAt(p, 'here', 0); await press(p, 'Shift+ArrowRight', 4); await type(p, 'XY'); }, 'Kept ‹XY› end.'],
      'with the text around it is refused': [async (p) => { await drag(p, ['Kept ', 4], [' end.', 1]); await press(p, 'Delete'); }, 'Kept ‹here› end.'],
      'emptied it stays': [async (p) => { await clickAt(p, 'here', 4); await press(p, 'Backspace', 6); }, `Kept ‹?${PROMPT}› end.`],
    },
  },
  {
    of: 'a list, a combo box and a check box', body: P(R('Law of ') + C(1, R('Texas'), LIST) + R(' or ') + C(2, R('Utah'), COMBO) + R(', yes ') + C(3, R('☐'), BOX, '') + R('.')), edits: {
      'typing in the list is refused': [async (p) => { await clickAt(p, 'Texas', 3); await type(p, 'XY'); await press(p, 'Backspace'); }, 'Law of ‹Texas› or ‹Utah›, yes ‹☐›.'],
      'typing in the combo box': [async (p) => { await clickAt(p, 'Utah', 4); await type(p, ' or so'); }, 'Law of ‹Texas› or ‹Utah or so›, yes ‹☐›.'],
      'typing in the check box is refused': [async (p) => { await clickAt(p, '☐', 0); await type(p, 'XY'); await press(p, 'Delete'); }, 'Law of ‹Texas› or ‹Utah›, yes ‹☐›.'],
      'typing beside the check box': [async (p) => { await clickAt(p, ', yes ', 5); await press(p, 'ArrowRight'); await type(p, 'XY'); }, 'Law of ‹Texas› or ‹Utah›, yes XY‹☐›.'],
    },
  },
  {
    of: 'a group', body: P(C(1, R('fixed ') + C(2, R('open')) + R(' words'), GROUP, '')), edits: {
      'typing in its own words is refused': [async (p) => { await clickAt(p, 'fixed', 2); await type(p, 'XY'); await press(p, 'Backspace'); }, '‹fixed ‹open› words›'],
      'typing in the control in it': [async (p) => { await clickAt(p, 'open', 4); await type(p, 'XY'); }, '‹fixed ‹openXY› words›'],
      'the control in it emptied stays': [async (p) => { await clickAt(p, 'open', 4); await press(p, 'Backspace', 6); }, `‹fixed ‹?${PROMPT}› words›`],
      'Enter in it is refused': [async (p) => { await clickAt(p, 'words', 2); await press(p, 'Enter'); }, '‹fixed ‹open› words›'],
    },
  },
  {
    of: 'plain text around a paragraph', body: C(1, P(HINT), TEXT, SHOWS), edits: {
      'typing in its placeholder': [async (p) => { await clickAt(p, 'Enter', 3); expect(await selected(p)).toBe(PROMPT); await type(p, 'Ada King'); }, '‹Ada King›'],
      'typing, Enter does nothing': [async (p) => { await clickAt(p, 'Enter', 3); await type(p, 'Ada'); await press(p, 'Enter'); }, '‹Ada›'],
      'typing, all of it taken by Backspace, typing': [async (p) => { await clickAt(p, 'Enter', 3); await type(p, 'Ada'); await press(p, 'Backspace', 3); expect(await selected(p)).toBe(PROMPT); await type(p, 'Bob'); }, '‹Bob›'],
      'Backspace twice deletes it and leaves the paragraph, typing': [async (p) => { await clickAt(p, 'Enter', 3); await press(p, 'Backspace', 2); await type(p, 'XY'); }, 'XY'],
      'a word pasted in it': [async (p) => { await clickAt(p, 'Enter', 3); await paste(p, 'Ada'); }, '‹Ada›'],
    },
  },
  {
    of: 'formatted text around paragraphs', body: C(1, P(R('First part')) + P(R('Second part')), RICH), edits: {
      'Enter in it': [async (p) => { await clickAt(p, 'First', 5); await press(p, 'Enter'); await type(p, 'XY'); }, '‹First›¶‹XY part›¶‹Second part›'],
      'Backspace at the start of its first paragraph does nothing': [async (p) => { await clickAt(p, 'First', 0); await press(p, 'Backspace'); }, '‹First part›¶‹Second part›'],
      'Backspace at the start of its second one joins them': [async (p) => { await clickAt(p, 'Second', 0); await press(p, 'Backspace'); }, '‹First part Second part›'],
      'typing at its end': [async (p) => { await clickAt(p, 'Second part', 11); await type(p, 'XY'); }, '‹First part›¶‹Second partXY›'],
      'from one paragraph into the other, typing': [async (p) => { await drag(p, ['First', 3], ['Second', 3]); await type(p, 'XY'); }, '‹FirXYond part›'],
    },
  },
  {
    of: 'controls in two paragraphs', body: P(R('One: ') + C(1, R('alpha beta')) + R(' end')) + P(R('Two: ') + C(2, R('gamma delta')) + R(' end')), edits: {
      'from in the first into the second, Delete': [async (p) => { await drag(p, ['alpha', 5], ['gamma', 5]); await press(p, 'Delete'); }, 'One: ‹alpha›‹ delta› end'],
      'from before the first past the second, typing': [async (p) => { await drag(p, ['One: ', 3], [' end', 1]); await press(p, 'ArrowLeft'); await drag(p, ['One: ', 3], ['Two: ', 3]); await type(p, 'XY'); }, 'OneXY: ‹gamma delta› end'],
      'from the start of the first into the second, Delete, typing': [async (p) => { await drag(p, ['alpha', 0], ['Two: ', 3]); await press(p, 'Delete'); expect(await selected(p)).toBe(PROMPT); await type(p, 'XY'); }, 'One: ‹XY›: ‹gamma delta› end'],
      'Backspace joins their paragraphs': [async (p) => { await clickAt(p, 'Two: ', 0); await press(p, 'Backspace'); }, 'One: ‹alpha beta› end Two: ‹gamma delta› end'],
    },
  },
  {
    of: 'a list item', body: P(R('Item ') + H(1), ITEM) + P(R('Next item'), ITEM), edits: {
      'typing in its placeholder, on to the next item': [async (p) => { await clickAt(p, 'Enter', 3); await type(p, 'Ada'); await clickAt(p, 'Next', 2); }, 'Item ‹Ada›¶Next item'],
      'typing, all of it taken by Backspace, on to the next item': [async (p) => { await clickAt(p, 'Enter', 3); await type(p, 'Ada'); await press(p, 'Backspace', 3); await clickAt(p, 'Next', 2); }, `Item ‹?${PROMPT}›¶Next item`],
      'Enter after it, typing': [async (p) => { await clickAt(p, 'Enter', 3); await type(p, 'Ada'); await press(p, 'ArrowRight'); await press(p, 'Enter'); await type(p, 'XY'); }, 'Item ‹Ada›¶XY¶Next item'],
    },
  },
  {
    of: 'a table', body: TABLE(P(H(1)), P(R('and ') + H(2))) + P(''), edits: {
      'Tab goes from one control to the next': [async (p) => { await clickAt(p, 'Enter', 3); await type(p, 'Ada'); await press(p, 'Tab'); await type(p, 'Bob'); }, '‹Ada›¶and ‹Bob›¶'],
      'all of one taken by Backspace': [async (p) => { await clickAt(p, 'Enter', 3); await type(p, 'Ada'); await press(p, 'Backspace', 3); await type(p, 'Bob'); }, `‹Bob›¶and ‹?${PROMPT}›¶`],
    },
  },
];

for (const { of, body, edits } of CASES) for (const [name, [act, want]] of Object.entries(edits)) {
  test(`${of}: ${name}`, async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await open(page, docx(body));
    const start = await saved(page);
    expect(await shown(page), 'to start with').toBe(start);
    await act(page);
    expect(await shown(page), 'on the page').toBe(want);
    expect(await saved(page), 'in the document').toBe(want);
    await expect.poll(() => shown(page), { message: 'drawn again' }).toBe(want);
    for (let i = 0; i < 12 && await saved(page) !== start; i++) await press(page, 'Control+z');
    expect(await saved(page), 'undone').toBe(start);
    await expect.poll(() => shown(page), { message: 'undone, on the page' }).toBe(start);
  });
}

// ─── Values shown in more places than one ─────────────────────────────────

const NAMED = BIND('name');
const COPIES = P(R('Buyer: ') + H(1, TEXT, NAMED) + R('.')) + P(R('Again ') + H(2, TEXT, NAMED) + R(' and ') + H(3, RICH) + R(' and ') + H(4, TEXT, NAMED) + R('.'));
const copies = (first: string, second = first, own = `?${PROMPT}`) => `Buyer: ‹${first}›.¶Again ‹${second}› and ‹${own}› and ‹${second}›.`;

test('what is typed in one control shows in the others with its value, and is stored; one Undo takes it all back', async ({ page }) => {
  await open(page, docx(COPIES));
  await clickAt(page, 'Enter', 3);
  await type(page, 'Ada');
  await expect.poll(() => shown(page), { timeout: 4000 }).toBe(copies('Ada'));
  expect(await saved(page)).toBe(copies('Ada'));
  expect(await stored(page, 'name')).toBe('Ada');
  await type(page, ' King');
  await expect.poll(() => shown(page), { timeout: 4000 }).toBe(copies('Ada King'));
  await press(page, 'Backspace', 8);
  await expect.poll(() => shown(page), { timeout: 4000 }).toBe(copies(`?${PROMPT}`));
  expect(await selected(page)).toBe(PROMPT);
  expect(await stored(page, 'name')).toBe('');
  await type(page, 'Bob');
  await expect.poll(() => shown(page), { timeout: 4000 }).toBe(copies('Bob'));
  await press(page, 'Control+z');
  expect(await saved(page)).toBe(copies(`?${PROMPT}`));
  await expect.poll(() => shown(page), { timeout: 4000 }).toBe(copies(`?${PROMPT}`));
});

test('typing in the last control of a paragraph goes on there while the first one shows it too', async ({ page }) => {
  await open(page, docx(COPIES));
  await clickAt(page, ' and ', 2);
  await press(page, 'End');
  await press(page, 'ArrowLeft', 2);
  expect(await selected(page)).toBe(PROMPT);
  await type(page, 'Ada');
  await expect.poll(() => shown(page), { timeout: 4000 }).toBe(copies('Ada'));
  await type(page, ' King');
  await pause(page);
  await type(page, ' of Kent');
  expect(await saved(page)).toBe(copies('Ada King of Kent'));
  await expect.poll(() => shown(page)).toBe(copies('Ada King of Kent'));
  // In the same paragraph, and what stands between them stays where it is.
  await clickAt(page, ' and ', 2);
  await type(page, 'XY');
  expect(await saved(page)).toBe(copies('Ada King of Kent').replace(' and ', ' aXYnd '));
});

test('keys that come fast act on the value just typed, not on what a control showed before', async ({ page }) => {
  await open(page, docx(COPIES));
  await clickAt(page, 'Enter', 3);
  await page.keyboard.type('Ada Lovelace King');
  // Before any timer of the page.
  const tabs = (times: number) => page.evaluate((times) => Array.from({ length: times }, () => {
    document.activeElement!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Tab', code: 'Tab', bubbles: true, cancelable: true }));
    return getSelection()!.toString();
  }), times);
  expect(await tabs(2)).toEqual(['Ada Lovelace King', PROMPT]);
  await clickAt(page, 'Again', 3);
  await press(page, 'End');
  await press(page, 'ArrowLeft', 2);
  await type(page, 'X');
  expect(await tabs(1)).toEqual(['Ada Lovelace KingX']);
  await type(page, 'Bob');
  await expect.poll(() => shown(page), { timeout: 4000 }).toBe(copies('Bob'));
  expect(await saved(page)).toBe(copies('Bob'));
});

test('text pasted in, cut out of and selected past the second control of a value leaves the caret where it was put', async ({ page }) => {
  const filled = (id: number) => C(id, R('Ada and Ada'), TEXT, NAMES + NAMED);
  await open(page, docx(P(R('First ') + filled(1) + R(', then ') + filled(2) + R(' and more.'))));
  const want = (name: string, more = ' and more.') => `First ‹${name}›, then ‹${name}›${more}`;
  await clickAt(page, ' and more', 0);
  await paste(page, ' King');
  await type(page, 'X');
  expect(await saved(page)).toBe(want('Ada and Ada KingX'));
  await press(page, 'Backspace');
  await clickAt(page, ' and more', 0);
  await press(page, 'ArrowLeft', 5);
  await press(page, 'Shift+ArrowRight', 10);
  await type(page, 'YZ');
  expect(await saved(page)).toBe(want('Ada and Ada', 'YZmore.'));
  await expect.poll(() => shown(page)).toBe(want('Ada and Ada', 'YZmore.'));
});

test('Replace All changes a value once, wherever it shows, and leaves placeholders and locked text', async ({ page }) => {
  const filled = (id: number) => C(id, R('Ada and Ada'), TEXT, NAMES + NAMED);
  await open(page, docx(P(R('Ada: ') + filled(1) + R(', Ada.')) + P(filled(2) + R(' Ada ') + filled(3) + R(' Ada ') + C(4, R('Ada'), TEXT, LOCK('contentLocked')) + R(' ') + H(5))));
  const replace = (from: string, to: string) => page.evaluate(([from, to]) => (window as any).__ribbon.editor.replaceAll(from, to) as number, [from, to]);
  await replace('Ada', 'Augusta');
  const want = 'Augusta: ‹Augusta and Augusta›, Augusta.¶‹Augusta and Augusta› Augusta ‹Augusta and Augusta› Augusta ‹Ada› ' + `‹?${PROMPT}›`;
  expect(await saved(page)).toBe(want);
  await expect.poll(() => shown(page)).toBe(want);
  expect(await stored(page, 'name')).toBe('Augusta and Augusta');
  expect(await replace('Enter', 'XY')).toBe(0);
  // A letter that the new text holds too: replaced once, not again in what another control shows by then.
  await replace('Augusta', 'AAugusta');
  expect(await saved(page)).toBe(want.replace(/Augusta/g, 'AAugusta'));
  await page.evaluate(() => { const { editor } = (window as any).__ribbon; editor.undo(); editor.undo(); });
  expect(await stored(page, 'name')).toBe('');
});

test('a day typed in a date control is shown in its format once the caret leaves it', async ({ page }) => {
  await open(page, docx(P(R('Due ') + H(1, DATE, BIND('day')) + R(', that is ') + H(2, DATE, BIND('day')) + R('.')) + P(R('Paid ') + H(3) + R('.'))));
  await clickAt(page, 'Enter', 3);
  await type(page, '1/15/2027');
  await expect.poll(() => shown(page), { timeout: 4000 }).toBe(`Due ‹1/15/2027›, that is ‹January 15, 2027›.¶Paid ‹?${PROMPT}›.`);
  await press(page, 'Tab', 2);
  expect(await selected(page)).toBe(PROMPT);
  await type(page, 'soon');
  const want = 'Due ‹January 15, 2027›, that is ‹January 15, 2027›.¶Paid ‹soon›.';
  await expect.poll(() => shown(page), { timeout: 4000 }).toBe(want);
  expect(await saved(page)).toBe(want);
  expect(await stored(page, 'day')).toBe('2027-01-15T00:00:00');
  // Words stay as they are typed.
  await clickAt(page, 'January', 0);
  await press(page, 'Shift+ArrowRight', 16);
  await type(page, 'next spring');
  await clickAt(page, 'Paid', 2);
  await expect.poll(() => shown(page), { timeout: 4000 }).toBe(want.replace(/January 15, 2027/g, 'next spring'));
  expect(await stored(page, 'day')).toBe('next spring');
});

test('a footer shows the value typed in the text, on every page, open or not, and the other way around', async ({ page }) => {
  const clauses = Array.from({ length: 60 }, (_, i) => P(R(`The paragraph before. Clause ${i + 1} of a made-up agreement.`))).join('');
  await open(page, docx(P(R('Buyer: ') + H(1, TEXT, NAMED) + R('.')) + clauses, TABLE(P(R('For ') + H(9, TEXT, NAMED)), P(R('Page')))));
  const footers = () => shown(page, `${HOST} .page-footer p`);
  const all = (name: string, pages: number) => Array(pages).fill(`For ‹${name}›¶Page`).join('¶');
  await expect.poll(footers).toContain(`For ‹?${PROMPT}›`);
  const pages = (await footers()).split('For ').length - 1;
  expect(pages).toBeGreaterThan(1);
  await clickAt(page, 'Enter', 3);
  await type(page, 'Ada');
  await expect.poll(footers, { timeout: 4000 }).toBe(all('Ada', pages));
  expect(await saved(page, 'word/footer1.xml')).toBe('For ‹Ada›¶Page');
  // In the footer itself.
  const at = await place(page, 'For ', 2, '.page-footer');
  await page.mouse.dblclick(at.x, at.y);
  const name = await place(page, 'Ada', 3, '.page-footer');
  await page.mouse.click(name.x, name.y);
  await type(page, ' King');
  await expect.poll(async () => (await shown(page)).split('¶')[0], { timeout: 4000 }).toBe('Buyer: ‹Ada King›.');
  await expect.poll(footers, { timeout: 4000 }).toBe(all('Ada King', pages));
  await press(page, 'Escape');
  await expect.poll(footers, { timeout: 4000 }).toBe(all('Ada King', pages));
  expect(await page.locator(`${HOST} .page-footer [data-sdt-here]`).count(), 'shaded still').toBe(0);
  expect(await saved(page, 'word/footer1.xml')).toBe('For ‹Ada King›¶Page');
});

// ─── How it looks ─────────────────────────────────────────────────────────

test('text in place of a placeholder has the control\'s own formatting, and the control the caret is in is shaded', async ({ page }) => {
  await open(page, docx(P(R('Buyer: ') + H(1) + R(' of Rome.'))));
  const at = () => page.evaluate(() => {
    const el = getSelection()!.focusNode!.parentElement!, style = getComputedStyle(el);
    return { weight: style.fontWeight, gray: style.color === 'rgb(128, 128, 128)', shaded: !!el.closest('[data-sdt-here]') };
  });
  await clickAt(page, 'Enter', 3);
  await type(page, 'Ada');
  expect((await at()).gray, 'as typed').toBe(false);
  await pause(page);
  expect(await at()).toEqual({ weight: '700', gray: false, shaded: true });
  await press(page, 'ArrowRight');
  expect(await page.locator(`${HOST} [data-sdt-here]`).count()).toBe(0);
  // The marks of a control stay on the page.
  await page.evaluate(() => { const r = document.createRange(), p = getSelection()!.focusNode!.parentElement!.closest('[data-anchor]')!; r.selectNodeContents(p); getSelection()!.removeAllRanges(); getSelection()!.addRange(r); });
  const html = await page.evaluate(() => {
    const data = new DataTransfer(), ev = new ClipboardEvent('copy', { clipboardData: data, bubbles: true, cancelable: true });
    getSelection()!.focusNode!.parentElement!.dispatchEvent(ev);
    return data.getData('text/html');
  });
  expect(html).toContain('Ada');
  expect(html).not.toContain('data-sdt');
});

test('an input method composes text in the control, over a placeholder too', async ({ page }) => {
  await open(page, docx(P(R('Sold to ') + C(1, R('Ada')) + R(' or ') + H(2) + R(', ') + C(3, R('fixed'), TEXT, NAMES + LOCK('contentLocked')) + R('.'))));
  const cdp = await page.context().newCDPSession(page);
  const compose = async (text: string) => {
    await cdp.send('Input.imeSetComposition', { text: text.slice(0, 1), selectionStart: 1, selectionEnd: 1 });
    await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
    await cdp.send('Input.insertText', { text });
  };
  await clickAt(page, 'Ada', 3);
  await compose('かな');
  expect(await saved(page)).toBe(`Sold to ‹Adaかな› or ‹?${PROMPT}›, ‹fixed›.`);
  await press(page, 'ArrowRight');
  await compose('カ');
  expect(await saved(page)).toBe(`Sold to ‹Adaかな›カ or ‹?${PROMPT}›, ‹fixed›.`);
  await clickAt(page, 'Enter', 3);
  await compose('はな');
  await type(page, 'X');
  await clickAt(page, 'fixed', 3);
  await compose('カ');
  // Refused, and the caret stays where it was.
  await pause(page);
  await press(page, 'ArrowRight', 3);
  await type(page, 'Y');
  await clickAt(page, 'Sold', 2);
  const want = 'Sold to ‹Adaかな›カ or ‹はなX›, ‹fixed›Y.';
  expect(await saved(page)).toBe(want);
  await expect.poll(() => shown(page)).toBe(want);
});

// ─── With changes tracked ─────────────────────────────────────────────────

const TRACKED: Record<string, [act: (page: Page) => Promise<unknown>, want: string]> = {
  'typing in a placeholder': [async (p) => { await clickAt(p, 'Enter', 3); await type(p, 'Bob'); }, 'Sold to ‹Ada› or ‹{+Bob+}›.'],
  'typing at a control\'s end': [async (p) => { await clickAt(p, 'Ada', 3); await type(p, 'XY'); }, `Sold to ‹Ada{+XY+}› or ‹?${PROMPT}›.`],
  'typing right after it': [async (p) => { await clickAt(p, 'Ada', 3); await press(p, 'ArrowRight'); await type(p, 'XY'); }, `Sold to ‹Ada›{+XY+} or ‹?${PROMPT}›.`],
  'all of it taken by Backspace': [async (p) => { await clickAt(p, 'Ada', 3); await press(p, 'Backspace', 3); }, `Sold to ‹{~Ada~}› or ‹?${PROMPT}›.`],
  'all of it selected, typing': [async (p) => { await clickAt(p, 'Ada', 0); await press(p, 'Shift+ArrowRight', 3); await type(p, 'Bob'); }, `Sold to ‹{~Ada~}{+Bob+}› or ‹?${PROMPT}›.`],
  // The struck text stays: what is typed over a selection goes where that ends, as after Delete; after Backspace where it starts.
  'from in it into the text after it, typing': [async (p) => { await drag(p, ['Ada', 1], [' or ', 3]); await type(p, 'XY'); }, `Sold to ‹A{~da~}›{~ or~}{+XY+} ‹?${PROMPT}›.`],
  'from in it into the text after it, Delete, typing': [async (p) => { await drag(p, ['Ada', 1], [' or ', 3]); await press(p, 'Delete'); await type(p, 'XY'); }, `Sold to ‹A{~da~}›{~ or~}{+XY+} ‹?${PROMPT}›.`],
  'from in it into the text after it, Backspace, typing': [async (p) => { await drag(p, ['Ada', 1], [' or ', 3]); await press(p, 'Backspace'); await type(p, 'XY'); }, `Sold to ‹A{+XY+}{~da~}›{~ or~} ‹?${PROMPT}›.`],
  'from its start into the text after it, typing': [async (p) => { await drag(p, ['Ada', 0], [' or ', 3]); await type(p, 'XY'); }, `Sold to ‹{~Ada~}›{~ or~}{+XY+} ‹?${PROMPT}›.`],
  'from the text before it into it, typing': [async (p) => { await drag(p, ['Sold to ', 5], ['Ada', 1]); await type(p, 'XY'); }, `Sold {~to ~}‹{~A~}{+XY+}da› or ‹?${PROMPT}›.`],
  'from the text before it into it, Backspace, typing': [async (p) => { await drag(p, ['Sold to ', 5], ['Ada', 1]); await press(p, 'Backspace'); await type(p, 'XY'); }, `Sold {+XY+}{~to ~}‹{~A~}da› or ‹?${PROMPT}›.`],
  'from the text before it to its end, typing': [async (p) => { await drag(p, ['Sold to ', 5], ['Ada', 3]); await type(p, 'XY'); }, `Sold {~to ~}‹{~Ada~}{+XY+}› or ‹?${PROMPT}›.`],
  'text on both sides of it selected too, typing': [async (p) => { await drag(p, ['Sold to ', 5], [' or ', 3]); await type(p, 'XY'); }, `Sold {~to ~}‹{~Ada~}›{~ or~}{+XY+} ‹?${PROMPT}›.`],
  'text on both sides of it selected too, Backspace, typing': [async (p) => { await drag(p, ['Sold to ', 5], [' or ', 3]); await press(p, 'Backspace'); await type(p, 'XY'); }, `Sold {+XY+}{~to ~}‹{~Ada~}›{~ or~} ‹?${PROMPT}›.`],
};
for (const [name, [act, want]] of Object.entries(TRACKED)) test(`with changes tracked: ${name}`, async ({ page }) => {
  await open(page, docx(P(R('Sold to ') + C(1, R('Ada')) + R(' or ') + H(2) + R('.'))), { showRevisions: true, trackedChanges: 1, revisionAuthor: 'Me' });
  const start = await saved(page);
  await act(page);
  expect(await saved(page), 'in the document').toBe(want);
  await expect.poll(() => shown(page), { message: 'on the page' }).toBe(want);
  for (let i = 0; i < 12 && await saved(page) !== start; i++) await press(page, 'Control+z');
  expect(await saved(page), 'undone').toBe(start);
});

// A paragraph struck with its mark takes its controls along: what is typed there next stands beside them, not in them.
for (const [name, body] of Object.entries({
  'a control': P(C(1, R('Ada'))), 'a placeholder': P(H(1)),
  'text and a control': P(R('Buyer: ') + C(1, R('Ada'))), 'a control and text': P(C(1, R('Ada')) + R(' buys.')),
})) for (const side of ['Delete', 'Backspace']) test(`with changes tracked: a paragraph with only ${name} deleted with ${side}, typing`, async ({ page }) => {
  await open(page, docx(body + P(R('Next one'))), { showRevisions: true, trackedChanges: 1, revisionAuthor: 'Me' });
  // (from the next line up: from a placeholder, selected as a whole, Shift+Down goes on from its end)
  await clickAt(page, 'Next one', 0);
  await press(page, 'Shift+ArrowUp');
  await press(page, side);
  const struck = (await saved(page)).split('¶')[0];
  await type(page, 'XY');
  await pause(page);
  await type(page, 'Z');
  const [now, next] = (await saved(page)).split('¶');
  expect([struck + '{+XYZ+}', '{+XYZ+}' + struck]).toContain(now);
  expect(next).toBe('Next one');
  await expect.poll(() => shown(page)).toBe(`${now}¶${next}`);
  const accepted = await page.evaluate(() => {
    const w = window as any, session = w.Docxodus.openTypedSession(w.__ribbon.editor.save());
    try { session.acceptAllRevisions(); return Object.keys(session.project().anchorIndex).map((id) => session.raw.getXml(id).replace(/<[^>]*>|\n */g, '')).join(''); } finally { session.close(); }
  });
  expect(accepted).toContain('XYZ');
  expect(accepted).not.toContain('Ada');
});

// Deleted with changes tracked, a control around its paragraph stays there, struck: what is typed next is no placeholder.
for (const wait of [false, true]) test(`with changes tracked: a placeholder around its paragraph deleted, typing${wait ? ' with a pause' : ''}`, async ({ page }) => {
  await open(page, docx(H(1).replace('<w:sdtContent>', '<w:sdtContent><w:p>').replace('</w:sdtContent>', '</w:p></w:sdtContent>') + P(R('Next one'))), { showRevisions: true, trackedChanges: 1, revisionAuthor: 'Me' });
  await clickAt(page, 'Enter', 3);
  await press(page, 'Backspace', 2);
  expect(await saved(page)).toBe(`‹?{~${PROMPT}~}›¶Next one`);
  await type(page, 'q');
  if (wait) await pause(page); else await saved(page);
  await type(page, 'rs');
  expect(await saved(page)).toBe(`‹{~${PROMPT}~}{+qrs+}›¶Next one`);
  await expect.poll(() => shown(page)).toBe(`‹{~${PROMPT}~}{+qrs+}›¶Next one`);
});

for (const tracked of [false, true]) test(`one value at both ends of a selection, typed over${tracked ? ', with changes tracked' : ''}`, async ({ page }) => {
  // What goes from the first shortens the second before its own part goes. (Word too types outside a bound control here.)
  const N = BIND('name'), body = P(R('Buyer: ') + C(1, R(NAME), TEXT, NAMES + N) + R(' here')) + P(R('Between')) + P(R('Again ') + C(2, R(NAME), TEXT, NAMES + N) + R(' there'));
  await open(page, docx(body), tracked ? { showRevisions: true, trackedChanges: 1, revisionAuthor: 'Me' } : {});
  await drag(page, ['Lovelace', 4], [' there', 3]);
  await type(page, 'X');
  const left = (text: string) => text.replace(/~\} ¶/g, '~}¶').replace(/\{~[^~]*~\}/g, '').replace(/\{\+|\+\}/g, '').replace(/‹›/g, '');
  await expect.poll(async () => left(await saved(page)).replace(/¶/g, '')).toBe('Buyer: ‹Ada Love›Xere');
  await expect.poll(async () => left(await shown(page)).replace(/¶/g, '')).toBe('Buyer: ‹Ada Love›Xere');
  await type(page, 'YZ');
  expect(left(await saved(page)).replace(/¶/g, '')).toBe('Buyer: ‹Ada Love›XYZere');
  expect(await stored(page, 'name')).toBe('Ada Love');
});

for (const [what, first] of Object.entries({ 'in a line': P(C(1, R(NAME), TEXT, NAMES + BIND('name'))), 'around the paragraph': C(1, P(R(NAME)), TEXT, NAMES + BIND('name')) })) {
  for (const typed of ['', 'X']) test(`one value in two cells, the first a control ${what}: both selected, ${typed ? 'typed over' : 'Delete'}`, async ({ page }) => {
    await open(page, docx(TABLE(first, P(R('and ') + C(2, R(NAME), TEXT, NAMES + BIND('name')) + R(' too'))) + P('')));
    const start = await saved(page), want = `${typed ? `‹${typed}›` : `‹?${PROMPT}›`}¶¶`;
    await drag(page, ['Ada', 1], [' too', 2]);
    if (typed) await type(page, typed); else await press(page, 'Delete');
    expect(await saved(page)).toBe(want);
    await expect.poll(() => shown(page)).toBe(want);
    expect(await stored(page, 'name')).toBe(typed);
    await press(page, 'Control+z');
    expect(await saved(page), 'undone').toBe(start);
  });
}

// ─── Typing in two places before what was typed is stored ─────────────────

const TRACK = { showRevisions: true, trackedChanges: 1, revisionAuthor: 'Me' };

test('typing in one control, then in another with its value, keeps the caret after what was typed there', async ({ page }) => {
  const N = NAMES + BIND('name');
  await open(page, docx(P(R('Sold to ') + C(1, R('Ada'), TEXT, N) + R(' and ') + C(2, R('Ada'), TEXT, N) + R(' too.'))));
  const last = await place(page, ' too.', 0);
  await clickAt(page, 'Ada', 1);
  await page.keyboard.type('bc');
  await page.mouse.click(last.x + 14, last.y);    // (the line is longer now)
  await press(page, 'End');
  await press(page, 'ArrowLeft', 6);
  await page.keyboard.type('q');
  await pause(page);
  await page.keyboard.type('r');
  expect(await saved(page)).toBe('Sold to ‹Abcdaqr› and ‹Abcdaqr› too.');
  await expect.poll(() => shown(page)).toBe('Sold to ‹Abcdaqr› and ‹Abcdaqr› too.');
  expect(await stored(page, 'name')).toBe('Abcdaqr');
});

const SAME = P(R('One ') + C(1, R('Ada'), TEXT, NAMES + BIND('name')) + R(' and ') + C(2, R('Ada'), TEXT, NAMES + BIND('name')) + R(' here')) + P(R('Two there'));
/** Type in the second control, and from right after it select into the next paragraph. */
async function typeThenSelect(page: Page) {
  await clickAt(page, ' here', 0);
  await page.keyboard.type('XY');
  await press(page, 'ArrowRight');
  await press(page, 'Shift+ArrowDown');
}

test('typing in a control, then at once over a selection into the next paragraph', async ({ page }) => {
  const warned: string[] = [];
  page.on('console', (m) => { if (m.type() === 'warning') warned.push(m.text()); });
  await open(page, docx(SAME));
  await typeThenSelect(page);
  await page.keyboard.type('Q');
  const now = await saved(page);
  expect(now).toMatch(/^One ‹AdaXY› and ‹AdaXY›Q[^¶]*$/);
  await expect.poll(() => shown(page)).toBe(now);
  expect(warned).toEqual([]);
});

test('typing over a selection from the end of the second control of a value: the caret stays after it', async ({ page }) => {
  await open(page, docx(SAME));
  await clickAt(page, ' here', 0);
  await press(page, 'Shift+ArrowDown');
  await page.keyboard.type('q');
  const now = await saved(page);
  await page.keyboard.type('r');
  expect(await saved(page)).toBe(now.replace(/q/g, 'qr'));
  await expect.poll(() => shown(page)).toBe(now.replace(/q/g, 'qr'));
});

for (const tracked of [false, true]) test(`a selection into the next paragraph stays when what was typed before is stored${tracked ? ', with changes tracked' : ''}`, async ({ page }) => {
  await open(page, docx(SAME), tracked ? TRACK : {});
  await typeThenSelect(page);
  const before = await selected(page);
  expect(before).toContain('here');
  await pause(page);
  expect(await selected(page)).toBe(before);
});

for (const kind of [TEXT, DATE]) for (const [first, then] of [[false, false], [false, true], [true, false], [true, true]]) test(`a selection from a ${kind === DATE ? 'date' : 'text'} just typed over its placeholder into the next paragraph${first ? ', made after a pause' : ''}${then ? ', typed over after one' : ''}`, async ({ page }) => {
  await open(page, docx(P(R('Day ') + H(1, DATE) + R(' or ') + H(2, kind)) + P(R('The paragraph after.'))));
  await clickAt(page, 'Day ', 4);
  await press(page, 'Tab');
  await page.keyboard.type('bc');
  if (first) await pause(page);
  await press(page, 'Shift+ArrowDown');
  if (then) await pause(page);
  const ends = await page.evaluate(() => { const s = getSelection()!; return [s.anchorNode!.textContent, s.anchorOffset, s.focusNode!.textContent]; });
  expect(ends).toEqual(['bc', 2, 'The paragraph after.']);
  await page.keyboard.type('q');
  const now = await saved(page);
  expect(now).toMatch(/^Day ‹\?Enter name› or ‹bcq›[^¶]*$/);
  await page.keyboard.type('r');
  expect(await saved(page)).toBe(now.replace('q', 'qr'));
});

for (const [name, inner, keys, left] of [
  ['words and tabs', R('bc ') + '<w:r><w:tab/></w:r><w:r><w:tab/></w:r>' + R('one'), 5, ' one'],
  ['a letter', R('bc one'), 1, ' c one'],
  ['a run', R('bc') + R('one', '<w:b/>'), 2, ' one'],
  ['a tab', '<w:r><w:tab/></w:r>' + R('one'), 1, ' one'],
] as [string, string, number, string][]) test(`a space typed over ${name} at the start of a paragraph is a plain space`, async ({ page }) => {
  await open(page, docx(P(inner)));
  await clickAt(page, 'one', 1);
  await press(page, 'Home');
  await press(page, 'Shift+ArrowRight', keys);
  await page.keyboard.type(' ');
  expect(await saved(page)).toBe(left);
  await expect.poll(() => shown(page)).toBe(left);
});

test('with changes tracked: typing in a control and at once beside it', async ({ page }) => {
  await open(page, docx(P(R('Sold to ') + C(1, R('Ada')) + R(' today.'))), TRACK);
  await clickAt(page, 'Ada', 3);
  await page.keyboard.type('XY');
  await press(page, 'ArrowRight');
  await page.keyboard.type('Z');
  expect(await saved(page)).toBe('Sold to ‹Ada{+XY+}›{+Z+} today.');
  await expect.poll(() => shown(page)).toBe('Sold to ‹Ada{+XY+}›{+Z+} today.');
});

test('with changes tracked: a letter typed over the same letter is struck and added', async ({ page }) => {
  await open(page, docx(P(R('Sold today.'))), TRACK);
  await clickAt(page, 'Sold', 0);
  await press(page, 'Shift+ArrowRight');
  await page.keyboard.type('S');
  expect(await saved(page)).toBe('{~S~}{+S+}old today.');
  await expect.poll(() => shown(page)).toBe('{~S~}{+S+}old today.');
  await press(page, 'Control+z');
  expect(await saved(page)).toBe('Sold today.');
});

test('with changes tracked: words typed over struck text go after it, their spaces plain', async ({ page }) => {
  await open(page, docx(P(R('Sold today to Ada.'))), TRACK);
  await clickAt(page, 'today', 0);
  await press(page, 'Shift+ArrowRight', 5);
  await press(page, 'Delete');
  await page.evaluate(() => { const struck = document.querySelector('#control-host .page-content del')!; getSelection()!.setBaseAndExtent(struck.parentNode!, Array.from(struck.parentNode!.childNodes).indexOf(struck), struck.parentNode!, Array.from(struck.parentNode!.childNodes).indexOf(struck) + 1); });
  await page.keyboard.type('d e f');
  expect(await saved(page)).toBe('Sold {~today~}{+d e f+} to Ada.');
  await expect.poll(() => shown(page)).toBe('Sold {~today~}{+d e f+} to Ada.');
});

for (const key of ['Delete', 'Backspace', 'Control+Delete']) for (const controls of [false, true]) test(`with changes tracked: ${key} with only struck text selected leaves it${controls ? ', beside a control' : ''}`, async ({ page }) => {
  await open(page, docx(P(R('Sold today to ') + (controls ? C(1, R('Ada')) : R('Ada')) + R('.'))), TRACK);
  await clickAt(page, 'today', 0);
  await press(page, 'Shift+ArrowRight', 5);
  await press(page, 'Delete');
  const held = await saved(page);
  expect(held).toContain('Sold {~today~} to ');
  await page.evaluate(() => { const struck = document.querySelector('#control-host .page-content del')!, at = Array.from(struck.parentNode!.childNodes).indexOf(struck); getSelection()!.setBaseAndExtent(struck.parentNode!, at, struck.parentNode!, at + 1); });
  await press(page, key);
  expect(await shown(page)).toBe(held);
  expect(await saved(page)).toBe(held);
  await page.keyboard.type('X');
  expect(await saved(page)).toBe(held.replace('{~today~}', key === 'Backspace' ? '{+X+}{~today~}' : '{~today~}{+X+}'));
});

test('with changes tracked: words typed at the end of a paragraph struck with its placeholder', async ({ page }) => {
  const warned: string[] = [];
  page.on('console', (m) => { if (m.type() === 'warning') warned.push(m.text()); });
  const gone = 'w:author="Me" w:date="2026-01-02T03:04:05Z"';
  const struck = `<w:del w:id="901" ${gone}><w:r><w:delText>Ada</w:delText></w:r></w:del>`;
  await open(page, docx(P(C(1, struck), `<w:rPr><w:del w:id="902" ${gone}/></w:rPr>`) + P(R('Next one'))), TRACK);
  await clickAt(page, 'Next', 0);
  await press(page, 'ArrowLeft');
  await page.keyboard.type('d e');
  await pause(page);
  expect((await saved(page)).split('¶')[0]).toContain('{+d e+}');
  expect(warned).toEqual([]);
});

// ─── Any edits in any order ───────────────────────────────────────────────

for (let seed = 1; seed <= 4; seed++) test(`keys and clicks at random leave the page as the document is (${seed})`, async ({ page }) => {
  await open(page, docx(COPIES + P(C(5, R('ab')) + C(6, R('in ') + C(7, R('two')) + R(' out'), RICH) + R(' end')) + C(8, P(R('In a block')) + P(H(9)), RICH) + P(R('Item ') + H(10, LINES, BIND('note')), ITEM)));
  let state = seed * 7919;
  const random = (n: number) => { state = (state * 48271) % 2147483647; return state % n; };
  const keys = ['ArrowLeft', 'ArrowRight', 'ArrowRight', 'Backspace', 'Backspace', 'Backspace', 'Delete', 'Shift+ArrowLeft', 'Shift+ArrowRight', 'Control+Backspace', 'Tab', 'Enter', 'Home', 'End', 'Control+z', 'Control+y'];
  const log: string[] = [];
  for (let step = 0; step < 60; step++) {
    const what = random(10);
    if (what < 2) {
      const at = await page.evaluate(({ host, n }) => {
        const spans = Array.from(document.querySelectorAll<HTMLElement>(`${host} .page-content [data-anchor][contenteditable="true"] span`)).filter((s) => s.textContent && !/paragraph (before|after)/.test(s.textContent));
        const box = spans[n % spans.length].getBoundingClientRect();
        return { x: box.left + (box.width * (n % 11)) / 10, y: box.top + box.height / 2 };
      }, { host: HOST, n: random(100000) });
      log.push(`click ${Math.round(at.x)},${Math.round(at.y)}`);
      await page.mouse.click(at.x, at.y);
    } else if (what < 6) {
      const key = keys[random(keys.length)], times = 1 + random(3);
      log.push(`${key} x${times}`);
      await press(page, key, times);
    } else {
      const text = ['a', 'bc', 'd e', ' '][random(4)];
      log.push(`type ${JSON.stringify(text)}`);
      await page.keyboard.type(text);
    }
    if (step % 6 !== 5) continue;
    const want = await saved(page);
    await expect.poll(() => shown(page), { message: log.join('; '), timeout: 4000 }).toBe(want);
    const held = (/^Buyer: ‹(\?)?([^›]*)›/.exec(want) ?? []), name = await stored(page, 'name');
    if (held[2] !== undefined) expect(held[1] ? '' : held[2], `stored: ${log.join('; ')}`).toBe(name);
  }
});

// A selection over the end of a line, as Word 16 has it: a control it covers goes with it, whichever line it is in; one it
// starts in or ends in stays, and shows its placeholder when nothing is left in it. Before, one at the end of the first line
// or at the start of the last stayed, and the letter after the first one typed went into it.
const ADA = C(1, R('Ada')), SOLD = P(R('Sold to ') + ADA) + P(R('Next one'));
const ACROSS: Record<string, [body: string, from: [text: string, at: number], to: [text: string, at: number], typed: string, deleted: string]> = {
  'from before a control at the end of the line': [SOLD, ['Sold to ', 5], ['Next one', 4], 'Sold qr one', 'Sold  one'],
  'from right before a control at the end of the line': [SOLD, ['Sold to ', 8], ['Next one', 4], 'Sold to qr one', 'Sold to  one'],
  'from before a control at the end of the line to the start of the next': [SOLD, ['Sold to ', 5], ['Next one', 0], 'Sold qrNext one', 'Sold Next one'],
  'from before a placeholder at the end of the line': [P(R('Sold to ') + H(1)) + P(R('Next one')), ['Sold to ', 5], ['Next one', 4], 'Sold qr one', 'Sold  one'],
  'from in a control at the end of the line': [SOLD, ['Ada', 1], ['Next one', 4], 'Sold to ‹Aqr› one', 'Sold to ‹A› one'],
  'from in one control over another at the end of the line': [P(R('Sold to ') + ADA + R(' or ') + C(2, R('Bob'))) + P(R('Next one')), ['Ada', 1], ['Next one', 4], 'Sold to ‹Aqr› one', 'Sold to ‹A› one'],
  'to right after a control at the start of the next line': [P(R('First line')) + P(ADA + R(' here')), ['First line', 6], [' here', 0], 'First qr here', 'First  here'],
  'to past a control at the start of the next line': [P(R('First line')) + P(ADA + R(' here')), ['First line', 6], [' here', 3], 'First qrre', 'First re'],
  'to a placeholder at the start of the next line': [P(R('First line')) + P(H(1) + R(' here')), ['First line', 6], [PROMPT, 0], `First qr‹?${PROMPT}› here`, `First ‹?${PROMPT}› here`],
  'over one control to in another in the next line': [P(R('First line')) + P(ADA + R(' or ') + C(2, R('Bob')) + R(' here')), ['First line', 6], ['Bob', 1], 'First qr‹ob› here', 'First ‹ob› here'],
  'over a control at the end of each line': [P(R('Sold to ') + ADA) + P(C(2, R('Bob')) + R(' here')), ['Sold to ', 5], [' here', 0], 'Sold qr here', 'Sold  here'],
};
for (const [of, [body, from, to, typed, deleted]] of Object.entries(ACROSS)) for (const how of ['typing', 'Delete']) test(`${how} over a selection ${of}`, async ({ page }) => {
  await open(page, docx(body));
  const start = await saved(page);
  await page.evaluate(({ host, from, to }) => {
    const find = ([text, at]: [string, number]): [Node, number] => {
      const walker = document.createTreeWalker(document.querySelector(`${host} .page-content`)!, NodeFilter.SHOW_TEXT);
      for (let n = walker.nextNode() as Text | null; n; n = walker.nextNode() as Text | null) if (n.data.replace(/\u00a0/g, ' ') === text) return [n, at];
      throw new Error(`no ${text}`);
    };
    const [a, b] = [find(from), find(to)];
    (a[0].parentElement!.closest('[contenteditable="true"]') as HTMLElement).focus();
    getSelection()!.setBaseAndExtent(a[0], a[1], b[0], b[1]);
  }, { host: HOST, from, to });
  if (how === 'Delete') await press(page, 'Delete');
  else { await page.keyboard.type('q'); await saved(page); await page.keyboard.type('r'); }
  expect(await saved(page)).toBe(how === 'Delete' ? deleted : typed);
  await expect.poll(() => shown(page)).toBe(how === 'Delete' ? deleted : typed);
  for (let i = 0; i < 4 && await saved(page) !== start; i++) await press(page, 'Control+z');
  expect(await saved(page), 'undone').toBe(start);
});

// ─── Among struck text and struck controls ────────────────────────────────
//
// A control all of whose text is struck takes no room: before it, in it and after it are one offset, and so is each side of
// the struck text next to it. What is typed goes where the caret is all the same, and typing goes on there. Before, text typed
// after such a control was stored before it, or the other way round, and the caret was left on the other side. (What is pasted
// can go after all the struck text, as in a line with no control; typing goes on after it.)

const BY = 'w:author="Me" w:date="2026-12-31T10:00:00Z"';
let marks = 500;
const GONE = (text: string) => `<w:del w:id="${++marks}" ${BY}><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
/** A control whose text is struck; `deleted`: it is itself, too, as when more than its text was deleted. */
const STRUCK = (id: number, text: string, deleted: boolean) => {
  if (!deleted) return C(id, GONE(text));
  const [from, to] = [++marks, ++marks];
  return `<w:customXmlDelRangeStart w:id="${from}" ${BY}/>${C(id, `<w:customXmlDelRangeEnd w:id="${from}"/>${GONE(text)}<w:customXmlDelRangeStart w:id="${to}" ${BY}/>`)}<w:customXmlDelRangeEnd w:id="${to}"/>`;
};
const AMONG = (deleted: boolean): Record<string, string> => ({
  'first in the line': STRUCK(1, 'Ada', deleted) + R('two'),
  'last in the line': R('Sold ') + STRUCK(1, 'Ada', deleted),
  'alone': STRUCK(1, 'Ada', deleted),
  'with struck text on both sides': GONE('yer: ') + STRUCK(1, 'Ada', deleted) + GONE('.') + R('two'),
  'after text, with struck text on both sides': R('Sold ') + GONE('yer: ') + STRUCK(1, 'Ada', deleted) + GONE('.') + R('two'),
  'and another, struck text between them': R('Sold ') + STRUCK(1, 'Ada', deleted) + GONE(' and ') + STRUCK(2, 'Bob', deleted) + R('two'),
});
const PLACES: [string, string][] = [false, true].flatMap((deleted) =>
  Object.entries(AMONG(deleted)).map(([of, body]): [string, string] => [`a ${deleted ? 'deleted' : 'struck'} control ${of}`, body]));
PLACES.push(['a control after struck text', GONE('yer: ') + C(1, R('Ada')) + R('two')], ['a control before struck text', R('Sold ') + C(1, R('Ada')) + GONE('yer: ')]);

for (const [of, body] of PLACES) for (const how of ['typing', 'pasting']) test(`${how} at every place in the line of ${of}`, async ({ page }) => {
  test.setTimeout(90000);
  const flat = async () => (await shown(page)).replace(/\n/g, '');    // (the break of a paragraph with no live text)
  for (let at = 0, last = 0; at <= last; at++) {
    if (at) await page.evaluate((host) => document.querySelector(host)!.remove(), HOST);
    await open(page, docx(P(body)), TRACK);
    const before = await page.evaluate(({ host, at }) => {
      const line = document.querySelectorAll<HTMLElement>(`${host} .page-content [data-anchor][contenteditable="true"]`)[1];
      line.focus();
      getSelection()!.collapse(line, at);
      return { places: line.childNodes.length, struck: Array.from(line.childNodes).slice(0, at).filter((n) => (n as Element).matches('del')).length };
    }, { host: HOST, at });
    last = before.places;
    const was = await flat(), place = `place ${at} of ${last}`;
    if (how === 'typing') await page.keyboard.type('q'); else await paste(page, 'q');
    const typed = await flat();
    expect(typed.replace('{+q+}', ''), place).toBe(was);
    if (how === 'typing') expect(typed.slice(0, typed.indexOf('q')).split('{~').length - 1, `${place}: ${typed}`).toBe(before.struck);
    expect(await saved(page), place).toBe(typed);
    await page.keyboard.type('r');
    expect(await saved(page), place).toBe(typed.replace('q', 'qr'));
    expect(await flat(), place).toBe(typed.replace('q', 'qr'));
  }
});
