import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * (dAHKxodus fork) Keys at the edge of the box a tab's piece of the line is laid out in. Where the text before a tab begins in
 * a tracked insertion, that box begins inside the line: there Delete, Backspace and Ctrl+Delete took nothing and put the text
 * outside its insertion, an arrow key stood still once, and what was typed after a tab to a right stop could go before it.
 */

test.describe.configure({ mode: 'parallel' });

const HOST = '#edge-host';
const R = (text: string, bold = false) => `<w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}${text.split(/(\t)/).filter(Boolean).map((t) => (t === '\t' ? '<w:tab/>' : `<w:t xml:space="preserve">${t}</w:t>`)).join('')}</w:r>`;
let id = 90;
const INS = (runs: string) => `<w:ins w:id="${id++}" w:author="Me" w:date="2026-01-01T00:00:00Z">${runs}</w:ins>`;
const LINES: Record<string, string> = {
  'the insertion after another': INS(R('By', true)) + INS(R('/202\t')) + R('ab'),
  'an insertion after plain text': R('By') + INS(R('/202\tcd')) + INS(R('ab')),
  'a second tab': R('A\t') + INS(R('By') + R('/20\t', true)) + R('ab'),
};
const STOPS: Record<string, string> = { 'a default stop': '', 'a right stop': '<w:pPr><w:tabs><w:tab w:val="right" w:pos="6000"/></w:tabs></w:pPr>' };

function docx(line: string): Uint8Array {
  const type = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rels = (id: string, kind: string, target: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/></Relationships>`;
  return storedZip(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type('document', 'document.main')}${type('styles', 'styles')}</Types>`,
    '_rels/.rels': rels('d', 'officeDocument', 'word/document.xml'),
    'word/_rels/document.xml.rels': rels('s', 'styles', 'styles.xml'),
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body>${line}<w:p>${R('The end.')}</w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

async function open(page: Page, line: string, tracked: boolean) {
  await page.setViewportSize({ width: 1400, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(({ bytes, options, id }) => {
    const w = window as any, host = document.createElement('div');
    host.id = id; host.style.height = '860px'; document.body.prepend(host);
    const ribbon = w.__ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', formatAtCaret: 'typing', showRevisions: true, revisionAuthor: 'Me', ...options });
    ribbon.setExports(w.Docxodus); ribbon.open(new Uint8Array(bytes), 'made-up.docx');
    host.querySelectorAll('.dxr-loader').forEach((e) => e.remove());
    ribbon.editor.setPaginated(true);
    // The first paragraph, found anew each time: on the page, and in the document saved. {+…+} is inserted text; what is
    // struck is left out.
    const write = (parts: [string, boolean][]) => parts.map(([t, ins]) => (ins ? `{+${t}+}` : t)).join('').replace(/\+\}\{\+/g, '');
    w.__line = () => {
      const parts: [string, boolean][] = [], block = host.querySelector('[data-anchor][contenteditable="true"]')!;
      const walk = (n: Node): void => {
        const e = (n instanceof Text ? n.parentElement : n) as HTMLElement, text = n instanceof Text ? n.data.replace(/[\u200e\u200f]/g, '').replace(/\u00a0/g, ' ') : '\t';
        if (!(n instanceof Text) && !e.matches('[data-docx-tab]')) { if (!e.matches('del')) n.childNodes.forEach(walk); } else if (text) parts.push([text, !!e.closest('ins')]);
      };
      walk(block);
      return write(parts);
    };
    w.__saved = () => {
      const s = w.Docxodus.openTypedSession(ribbon.editor.save());
      try {
        const p = new DOMParser().parseFromString(s.raw.getXml(Object.keys(s.project().anchorIndex).find((i) => i.startsWith('p:body:'))!), 'application/xml');
        return write(Array.from(p.getElementsByTagName('w:r')).filter((r) => r.parentElement!.localName !== 'del').flatMap((r) => Array.from(r.children).filter((c) => /^w:(t|tab)$/.test(c.nodeName))
          .map((c) => [c.nodeName === 'w:t' ? c.textContent! : '\t', !!r.closest('ins') || r.parentElement!.localName === 'ins'] as [string, boolean])));
      } finally { s.close(); }
    };
  }, { bytes: Array.from(docx(line)), options: tracked ? { trackedChanges: 1 } : {}, id: HOST.slice(1) });
}

const line = (page: Page): Promise<string> => page.evaluate(() => (window as any).__line());
const plain = (text: string) => text.replace(/\{\+|\+\}/g, '');

for (const [name, runs] of Object.entries(LINES)) for (const [stop, pPr] of Object.entries(STOPS)) for (const tracked of [false, true]) {
  test(`${name}, ${stop}${tracked ? ', tracked' : ''}: each key takes what is beside the caret, and what is typed goes there`, async ({ page }) => {
    test.setTimeout(90000);
    await open(page, `<w:p>${pPr}${runs}</w:p>`, tracked);
    const text = plain(await line(page)), wrong: string[] = [];
    for (const key of ['Delete', 'Backspace', 'Control+Delete', 'Control+Backspace']) {
      const back = key.endsWith('Backspace'), word = key.startsWith('Control');
      for (let at = back ? 1 : 0; at < text.length + (back ? 1 : 0); at++) {
        await page.locator(`${HOST} [data-anchor][contenteditable="true"]`).first().click();
        await page.keyboard.press('Home');
        for (let i = 0; i < at; i++) await page.keyboard.press('ArrowRight');
        await page.keyboard.press(key);
        const left = plain(await line(page)), start = back ? at - (text.length - left.length) : at;
        const taken = text.length - left.length, right = (word ? taken >= 1 : taken === 1) && left === text.slice(0, start) + text.slice(start + taken);
        await page.keyboard.type('Q');
        const typed = plain(await line(page));
        const saved = await page.evaluate(() => (window as any).__saved()), shown = await line(page);
        if (!right || typed !== `${left.slice(0, start)}Q${left.slice(start)}` || saved !== shown) wrong.push(`${key} at ${at}: ${JSON.stringify(left)}, then ${JSON.stringify(shown)}, saved ${JSON.stringify(saved)}`);
        for (let i = 0; i < 6 && plain(await line(page)) !== text; i++) await page.keyboard.press('Control+z');
        expect(plain(await line(page)), `undone, ${key} at ${at}`).toBe(text);
      }
    }
    expect(wrong).toEqual([]);
  });
}
