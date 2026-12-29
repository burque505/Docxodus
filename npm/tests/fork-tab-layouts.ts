import type { Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/** Made-up documents and page helpers shared by the dAHKxodus specs on tabs and list numbers. In the texts `→` is a tab
 *  and `⏎` a line break. */

export const T = (text: string, pr = '') => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
export const TAB = '<w:r><w:tab/></w:r>';
export const BR = '<w:r><w:br/></w:r>';
export const P = (runs: string, ppr = '') => `<w:p><w:pPr>${ppr}</w:pPr>${runs}</w:p>`;
export const NUM = (id: number, level = 0) => `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${id}"/></w:numPr>`;
export const CENTER_RIGHT = '<w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs>';
export const RIGHT = '<w:tabs><w:tab w:val="right" w:pos="9360"/></w:tabs>';
export const CELL = (paragraph: string, width = 9360) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${paragraph}</w:tc>`;
export const TABLE = (cells: string[], width = 9360) => `<w:tbl><w:tblPr><w:tblW w:w="${width * cells.length}" w:type="dxa"/></w:tblPr><w:tblGrid>${
  cells.map(() => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid><w:tr>${cells.join('')}</w:tr></w:tbl>`;

/** `body` between two paragraphs, with a numbered (1) and a bulleted (2) list. */
export function docx(body: string): Uint8Array {
  const main = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const over = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="${main}${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const rels = (x: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${x}</Relationships>`;
  const level = (n: number, format: string, text: string) => `<w:lvl w:ilvl="${n}"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (n + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
  return storedZip(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${over('document', 'document.main')}${over('styles', 'styles')}${over('numbering', 'numbering')}</Types>`,
    '_rels/.rels': rels(rel('d', 'officeDocument', 'word/document.xml')),
    'word/_rels/document.xml.rels': rels(rel('s', 'styles', 'styles.xml') + rel('n', 'numbering', 'numbering.xml')),
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>`,
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0">${level(0, 'decimal', '%1.')}${level(1, 'lowerLetter', '(%2)')}</w:abstractNum><w:abstractNum w:abstractNumId="1">${level(0, 'bullet', '•')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`,
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body>${P(T('The paragraph before.'))}${body}${P(T('The paragraph after.'))}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

/** Mount the ribbon editor as the program does. */
export async function mount(page: Page, options: Record<string, unknown> = {}) {
  await page.setViewportSize({ width: 1500, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 60000 });
  await page.evaluate((options) => {
    const w = window as any, host = document.createElement('div');
    host.id = 'h'; host.style.height = '860px'; document.body.prepend(host);
    w.__ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', showRevisions: true, ...options });
    w.__ribbon.setExports(w.Docxodus);
  }, options);
}

/** Open `body` in the mounted editor, in page view or the continuous view. */
export async function show(page: Page, body: string, paginated = true) {
  await page.evaluate(({ bytes, paginated }) => {
    const w = window as any;
    w.__ribbon.open(new Uint8Array(bytes), 'a.docx');
    document.querySelectorAll('#h .dxr-loader').forEach((e) => e.remove());
    w.__ribbon.editor.setPaginated(paginated);
  }, { bytes: Array.from(docx(body)), paginated });
}

/** The caret at the end of the paragraph before `body`, from where the keys go into it. */
export const caretBefore = (page: Page) => page.evaluate(() => {
  const p = Array.from(document.querySelectorAll<HTMLElement>('#h p[contenteditable="true"]')).find((e) => /paragraph before\./.test(e.textContent!))!;
  p.focus();
  const sel = getSelection()!;
  sel.selectAllChildren(p);
  sel.collapseToEnd();
});

export async function press(page: Page, ...keys: string[]) { for (const key of keys) await page.keyboard.press(key); }

/** Click at letter `at` of the first editable text that holds `word`. */
export async function click(page: Page, word: string, at = 0) {
  const spot = await page.evaluate(([word, at]) => {
    const w = document.createTreeWalker(document.querySelector('#h')!, NodeFilter.SHOW_TEXT);
    for (let t = w.nextNode() as Text | null; t; t = w.nextNode() as Text | null) {
      const i = t.data.indexOf(word as string);
      if (i < 0 || !t.parentElement!.closest('[data-anchor][contenteditable="true"]')) continue;
      const r = document.createRange();
      r.setStart(t, i + (at as number)); r.setEnd(t, i + (at as number) + 1);
      const b = r.getBoundingClientRect();
      return { x: b.left + 1, y: b.top + b.height / 2 };
    }
    throw new Error(`no ${word}`);
  }, [word, at] as const);
  await page.mouse.click(spot.x, spot.y);
}

/** The document's paragraphs between the first and the last, as saved: `text` (with `bold`, a `b` for each bold letter),
 *  tracked deletions left out, and `#` before a list item's. */
export const saved = (page: Page) => page.evaluate(() => {
  const w = window as any, W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const s = w.Docxodus.openTypedSession(w.__ribbon.editor.save());
  try {
    const all = Object.keys(s.project().anchorIndex).filter((id: string) => /^(p|li|h):body:/.test(id)).map((id: string) => {
      const x = new DOMParser().parseFromString(s.raw.getXml(id), 'application/xml');
      let text = '', bold = '';
      for (const e of Array.from(x.getElementsByTagNameNS(W, '*'))) {
        if (e.parentElement?.localName !== 'r' || e.closest('del')) continue;
        const piece = e.localName === 't' ? e.textContent! : e.localName === 'tab' ? '→' : e.localName === 'br' ? '⏎' : '';
        const isBold = Array.from(e.parentElement!.children).some((c) => c.localName === 'rPr' && Array.from(c.children).some((d) => d.localName === 'b'));
        text += piece;
        bold += (isBold ? 'b' : '.').repeat(piece.length);
      }
      return { text: (x.getElementsByTagNameNS(W, 'numPr').length ? '#' : '') + text, bold };
    });
    const last = all[all.length - 1]?.text;
    return { paragraphs: all.slice(1, -1), whole: all[0]?.text === 'The paragraph before.' && last === 'The paragraph after.' };
  } finally { s.close(); }
});

/** The page's paragraphs between the first and the last, with their numbers and `|` at the caret. */
export const shown = (page: Page) => page.evaluate(() => {
  const at = getSelection()!;
  return Array.from(document.querySelectorAll<HTMLElement>('#h [data-anchor][contenteditable="true"]'))
    .filter((e) => !/paragraph (before|after)\./.test(e.textContent!)).map((block) => {
      let out = '';
      const walk = (n: Node) => {
        if (n instanceof Text) { out += at.focusNode === n ? `${n.data.slice(0, at.focusOffset)}|${n.data.slice(at.focusOffset)}` : n.data; return; }
        const e = n as HTMLElement;
        if (e.matches('[data-docx-tab]')) { out += '→'; return; }
        if (e.matches('br')) out += '⏎';
        e.childNodes.forEach((c, k) => { if (at.focusNode === n && at.focusOffset === k) out += '|'; walk(c); });
        if (at.focusNode === n && at.focusOffset === e.childNodes.length) out += '|';
      };
      walk(block);
      return out.replace(/[\u200e\u200f]/g, '');
    }).join(' ¶ ');
});
