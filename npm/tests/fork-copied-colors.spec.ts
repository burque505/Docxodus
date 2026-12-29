import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS } from './docx-zip.js';

/**
 * (dAHKxodus fork) What the editor paints behind the text for the eye alone, the pale green of the paragraph under the mouse
 * pointer and the gray of fields, is not the text's: a copy or cut leaves it out, and Keep Source Formatting pastes the
 * document's own colors only. It was a background color, which a browser takes along with a copy, and the paste made it
 * shading: the pasted words were green in the document, in Word too.
 */

test.describe.configure({ mode: 'parallel' });
test.use({ permissions: ['clipboard-read', 'clipboard-write'] });

const HOST = '#copy-host';
const T = (text: string, pr = '') => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const FIELD = (code: string, shown: string) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${T(shown)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const SHD = (fill: string) => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
const PARAGRAPHS = [
  `<w:p>${T('Plain words stand here.')}</w:p>`,
  `<w:p>${T('More plain words.')}</w:p>`,
  `<w:p>${T('Some ')}${T('marked', '<w:highlight w:val="yellow"/>')}${T(' words and ')}${T('red', '<w:color w:val="FF0000"/>')}${T(' and ')}${T('shaded', SHD('D9EAD3'))}${T(' ones.')}</w:p>`,
  `<w:p>${T('Dear ')}${FIELD('MERGEFIELD Name', '«Name»')}${T(', hello.')}</w:p>`,
  `<w:p><w:bookmarkStart w:id="1" w:name="Term"/>${T('The Loan')}<w:bookmarkEnd w:id="1"/>${T(' is made.')}</w:p>`,
  `<w:p>${T('See ')}${FIELD('REF Term \\h', 'The Loan')}${T(' above.')}</w:p>`,
  `<w:p>${T('Target: ')}</w:p>`,
];
const DOCX = storedZip(Object.entries({
  '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  '_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body>${PARAGRAPHS.join('')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
}).map(([name, v]) => ({ name, data: xml(v) })));

async function open(page: Page) {
  await page.setViewportSize({ width: 1500, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(({ bytes, id }) => {
    const w = window as any, host = document.createElement('div');
    host.id = id; host.style.height = '860px'; document.body.prepend(host);
    const ribbon = w.__ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', showRevisions: true });
    ribbon.setExports(w.Docxodus); ribbon.open(new Uint8Array(bytes), 'a.docx');
    host.querySelectorAll('.dxr-loader').forEach((e) => e.remove());
    ribbon.editor.setPaginated(true);
    ribbon.editor.setHighlightMergeFields(true);
  }, { bytes: Array.from(DOCX), id: HOST.slice(1) });
}

const LINES = `${HOST} .page-content [data-anchor][contenteditable="true"]`;
/** Select paragraphs `from` to `to` whole, the pointer over the last of them, and copy or cut with the keyboard. */
async function take(page: Page, from: number, to: number, key: 'c' | 'x') {
  const over = async (n: number) => (await page.locator(LINES).nth(n).boundingBox())!;
  const first = await over(from);
  await page.mouse.click(first.x + 3, first.y + first.height / 2);
  await page.evaluate(({ sel, from, to }) => {
    const lines = document.querySelectorAll(sel), range = document.createRange();
    range.setStart(lines[from], 0); range.setEnd(lines[to], lines[to].childNodes.length);
    const s = getSelection()!; s.removeAllRanges(); s.addRange(range);
  }, { sel: LINES, from, to });
  const last = await over(to);
  await page.mouse.move(last.x + 60, last.y + last.height / 2);
  // (the pointer's paragraph is painted, so the test sees what a person copies)
  expect(await page.locator(LINES).nth(to).evaluate((e) => getComputedStyle(e).backgroundImage)).toContain('gradient');
  await page.keyboard.press(`Control+${key}`);
  await page.waitForTimeout(150);
  return page.evaluate(async () => {
    for (const item of await navigator.clipboard.read()) if (item.types.includes('text/html')) return (await item.getType('text/html')).text();
    return '';
  });
}
/** Paste `html` with Keep Source Formatting at the end of the last paragraph; the colors the document then has there, but for black text. */
const pasted = (page: Page, html: string) => page.evaluate(async ({ html, sel }) => {
  const w = window as any, editor = w.__ribbon.editor;
  const lines = document.querySelectorAll<HTMLElement>(sel), target = lines[lines.length - 1];
  target.focus();
  const s = getSelection()!; s.selectAllChildren(target); s.collapseToEnd();
  await editor.pasteContent({ html, text: 'x' }, 'keep');
  const saved = w.Docxodus.openTypedSession(editor.save());
  try {
    const parts = Object.keys(saved.project().anchorIndex).filter((i) => /^p:body:/.test(i)).map((i) => saved.raw.getXml(i) as string);
    const colors: string[] = [];
    for (const part of parts.slice(parts.findIndex((x) => x.includes('Target'))))
      for (const m of part.matchAll(/<w:(shd|color|highlight)\b[^>]*?w:(?:fill|val)="([0-9A-Fa-f]{6}|[a-z]+)"[^>]*>/g)) {
        const fill = /w:fill="([^"]+)"/.exec(m[0]);
        const value = `${m[1]} ${fill ? fill[1] : m[2]}`.toLowerCase();
        if (!colors.includes(value) && !/^color (auto|000000)$/.test(value)) colors.push(value);
      }
    return colors;
  } finally { saved.close(); }
}, { html, sel: LINES });

/** The document's own, a highlight as the shading a paste makes of it. */
const OWN = ['color ff0000', 'shd d9ead3', 'shd ffff00'];
/** Only the words, as a drag over part of a line copies them: the browser writes this copy, the page's white with it. */
test('some words, the pointer elsewhere: the page\'s white is not pasted, on a shaded paragraph either', async ({ page }) => {
  await open(page);
  const line = (await page.locator(LINES).nth(0).boundingBox())!;
  await page.mouse.click(line.x + 3, line.y + line.height / 2);
  for (let i = 0; i < 5; i++) await page.keyboard.press('Shift+ArrowRight');
  await page.mouse.move(5, 5);
  await page.keyboard.press('Control+c');
  await page.waitForTimeout(150);
  const html = await page.evaluate(async () => (await (await navigator.clipboard.read())[0].getType('text/html')).text());
  expect(html).toContain('Plain');
  expect(await pasted(page, html)).toEqual([]);
});

test('white behind text that stands on another color is pasted, and so is a white cell', async ({ page }) => {
  await open(page);
  expect(await pasted(page, '<span style="background-color: rgb(0, 0, 128)">dark <span style="background-color: rgb(255, 255, 255)">light</span></span>')).toEqual(['shd 000080', 'shd ffffff']);
});

const CASES: Record<string, { from: number; to: number; keeps: string[] }> = {
  'one paragraph': { from: 0, to: 0, keeps: [] },
  'two paragraphs, the pointer over the second': { from: 0, to: 1, keeps: [] },
  'words with a highlight, a color and shading of their own': { from: 2, to: 2, keeps: OWN },
  'a merge field shown gray': { from: 3, to: 3, keeps: [] },
  'a cross-reference': { from: 5, to: 5, keeps: [] },
  'everything above': { from: 0, to: 5, keeps: OWN },
};
for (const [name, { from, to, keeps }] of Object.entries(CASES)) for (const key of ['c', 'x'] as const) {
  test(`${name}, ${key === 'c' ? 'copied' : 'cut'}: Keep Source Formatting pastes the document's own colors only`, async ({ page }) => {
    await open(page);
    const html = await take(page, from, to, key);
    expect(html).not.toBe('');
    expect(html, 'on the clipboard').not.toMatch(/gradient|#d9d9d9|rgb\(217, 217, 217\)|#f0fdfa|rgb\(240, 253, 250\)/i);
    expect((await pasted(page, html)).sort(), 'in the document').toEqual([...keeps].sort());
  });
}
