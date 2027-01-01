import type { Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';
import { readZipEntry } from './zip.js';

/** What the specs of content controls share: documents with controls, and what the page and the document saved hold of them. */

export const HOST = '#control-host';
export const STORE = '{5D3C0A6E-0000-4000-8000-00000000000B}';
export const PROMPT = 'Enter name';
export const B = '<w:b/>', I = '<w:i/>';

export const R = (text: string, pr = '') => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
export const P = (inner: string, pr = '') => `<w:p>${pr ? `<w:pPr>${pr}</w:pPr>` : ''}${inner}</w:p>`;
export const HINT = R(PROMPT, '<w:rStyle w:val="PlaceholderText"/>');
export const NAMES = '<w:placeholder><w:docPart w:val="NamePrompt"/></w:placeholder>';
export const SHOWS = `${NAMES}<w:showingPlcHdr/>`;
export const LOCK = (token: string) => `<w:lock w:val="${token}"/>`;
export const BIND = (value: string) => `<w:dataBinding w:prefixMappings="xmlns:d='urn:made-up:deal'" w:xpath="/d:deal[1]/d:${value}[1]" w:storeItemID="${STORE}"/>`;
export const TEXT = '<w:text/>', RICH = '', LINES = '<w:text w:multiLine="1"/>', GROUP = '<w:group/>';
export const ITEMS = '<w:listItem w:displayText="Texas" w:value="TX"/><w:listItem w:displayText="Utah" w:value="UT"/>';
export const LIST = `<w:dropDownList>${ITEMS}</w:dropDownList>`, COMBO = `<w:comboBox>${ITEMS}</w:comboBox>`;
export const DATE = '<w:date><w:dateFormat w:val="MMMM d, yyyy"/><w:lid w:val="en-US"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>';
export const BOX = '<w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>';
/** A content control. Its own text is bold, whatever the text it holds looks like. */
export const C = (id: number, content: string, kind = TEXT, flags = NAMES) =>
  `<w:sdt><w:sdtPr><w:rPr>${B}</w:rPr><w:id w:val="${id}"/>${flags}${kind}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
export const H = (id: number, kind = TEXT, binding = '') => C(id, HINT, kind, SHOWS + binding);
export const CELL = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
export const TABLE = (...cells: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="4680"/>'.repeat(cells.length)}</w:tblGrid><w:tr>${cells.map(CELL).join('')}</w:tr></w:tbl>`;
export const ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';

export function docx(body: string, footer = ''): Uint8Array {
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

export async function open(page: Page, bytes: Uint8Array, options: Record<string, unknown> = {}) {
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
export const shown = (page: Page, blocks = `${HOST} .page-content [data-anchor][contenteditable="true"]`) => page.evaluate((blocks) =>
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

export const save = async (page: Page) => Buffer.from(await page.evaluate(() => Array.from((window as any).__ribbon.editor.save() as Uint8Array)));

/** The same of the document saved now, or of its footer. */
export async function saved(page: Page, part = 'word/document.xml'): Promise<string> {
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
export const stored = async (page: Page, value: string) =>
  new RegExp(`<${value}(?:/>|>([^<]*)</${value}>)`).exec(readZipEntry(await save(page), 'customXml/item1.xml'))?.[1] ?? '';

/** Where, on the screen, character `at` of `text` begins, or with its length where it ends: a pixel to that side of the
 *  edge. */
export const place = (page: Page, text: string, at: number, area = '.page-content') => page.evaluate(({ host, text, at, area }) => {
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
export const clickAt = async (page: Page, text: string, at: number) => { const p = await place(page, text, at); await page.mouse.click(p.x, p.y); };
export const doubleClickAt = async (page: Page, text: string, at: number) => { const p = await place(page, text, at); await page.mouse.dblclick(p.x + 3, p.y); };
export const drag = async (page: Page, from: [string, number], to: [string, number]) => {
  const a = await place(page, ...from), b = await place(page, ...to);
  await page.mouse.move(a.x, a.y);
  await page.mouse.down();
  await page.mouse.move((a.x + b.x) / 2, b.y, { steps: 4 });
  await page.mouse.move(b.x, b.y, { steps: 4 });
  await page.mouse.up();
};
export const press = async (page: Page, key: string, times = 1) => { for (let i = 0; i < times; i++) await page.keyboard.press(key); };
export const type = (page: Page, text: string) => page.keyboard.type(text, { delay: 12 });
/** Longer than the pause after which what was typed is stored, and the paragraph drawn again. */
export const pause = (page: Page) => page.waitForTimeout(1300);
export const selected = (page: Page) => page.evaluate(() => getSelection()!.toString().replace(/[\u200e\u200f]/g, ''));
export const paste = (page: Page, text: string, html = `<p>${text}</p>`) =>
  page.evaluate(({ text, html }) => (window as any).__ribbon.editor.pasteContent({ text, html }), { text, html });
