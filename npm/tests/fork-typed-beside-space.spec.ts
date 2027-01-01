import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/** (dAHKxodus fork) A run of nothing but spaces is drawn without a height (upstream #1565). Letters typed in it, or right behind a
 *  space typed first, stand on the line at once, not above it until the paragraph is drawn again. */

const r = (text: string, look = '') => `<w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const added = (text: string) => `<w:ins w:id="1" w:author="Made Up" w:date="2026-01-01T00:00:00Z">${r(text)}</w:ins>`;
const PARAGRAPHS: Record<string, string> = {
  'behind added words': r('Made-up words') + added(' and more'),
  'in the space between two looks': r('Bold', '<w:b/>') + r(' ') + r('italic', '<w:i/>'),
  'in a larger space': r('Small') + r(' ', '<w:sz w:val="40"/>') + r('words'),
};

function docx(paragraph: string, spaced = false): number[] {
  const main = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const rels = (x: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${x}</Relationships>`;
  return Array.from(storedZip(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${main}document.main+xml"/></Types>`,
    '_rels/.rels': rels(`<Relationship Id="d" Type="${R_NS}/officeDocument" Target="word/document.xml"/>`),
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body><w:p>${spaced ? '<w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>' : ''}${paragraph}</w:p><w:p>${r('The next one.')}</w:p><w:sectPr/></w:body></w:document>`,
  }).map(([name, v]) => ({ name, data: xml(v) }))));
}

async function mount(page: Page, bytes: number[], view: string, tracked: boolean) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(({ bytes, view, tracked }) => {
    const w = window as any, host = document.createElement('div');
    host.id = 'host'; host.style.height = '700px'; document.body.prepend(host);
    w.__ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', showRevisions: true });
    w.__ribbon.setExports(w.Docxodus);
    w.__ribbon.open(new Uint8Array(bytes), 'made-up.docx');
    host.querySelectorAll('.dxr-loader').forEach((e) => e.remove());
    if (view === 'page') w.__ribbon.editor.setPaginated(true);
    if (tracked) w.__ribbon.exec('trackChanges', { on: true });
  }, { bytes, view, tracked });
}

/** How far above the line (its first word's baseline) the letters of each piece of the first paragraph stand, in pixels. */
const above = (page: Page) => page.evaluate(() => {
  const block = document.querySelector('#host [data-anchor][contenteditable="true"]')!, found: Array<[string, number]> = [];
  const texts: Text[] = [], walk = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
  for (let t = walk.nextNode(); t; t = walk.nextNode()) if (/[^\s\u200b\u200e\u200f]/.test(t.nodeValue!)) texts.push(t as Text);
  // (a letter's box goes from the font's ascent to its descent: the baseline is the font's share of it down)
  const line = (t: Text) => { const range = document.createRange(); range.selectNodeContents(t); const box = range.getBoundingClientRect(), c = getComputedStyle(t.parentElement!), m = document.createElement('canvas').getContext('2d')!; m.font = `${c.fontStyle} ${c.fontWeight} ${c.fontSize} ${c.fontFamily}`; const f = m.measureText('x'); return box.top + box.height * f.fontBoundingBoxAscent / (f.fontBoundingBoxAscent + f.fontBoundingBoxDescent); };
  const first = line(texts[0]);
  for (const t of texts) found.push([t.nodeValue!, Math.round(first - line(t))]);
  return found.filter(([, up]) => Math.abs(up) > 1);
});

/** Where the words of the first paragraph are drawn, in the paragraph. */
const boxes = (page: Page) => page.evaluate(() => {
  const block = document.querySelector('#host [data-anchor][contenteditable="true"]')!, at = block.getBoundingClientRect(), found: string[] = [];
  const walk = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
  for (let t = walk.nextNode(); t; t = walk.nextNode()) for (const word of t.nodeValue!.matchAll(/[\w-]+/g)) {
    const range = document.createRange(); range.setStart(t, word.index!); range.setEnd(t, word.index! + word[0].length);
    const box = range.getBoundingClientRect(); found.push(`${word[0]} ${Math.round(box.left - at.left)} ${Math.round(box.top - at.top)}`);
  }
  return [Math.round(at.height), ...found];
});

async function caretAt(page: Page, name: string) {
  const block = page.locator('#host [data-anchor][contenteditable="true"]').first();
  await block.click();
  await page.keyboard.press(name === 'behind added words' ? 'End' : 'Home');
  if (name !== 'behind added words') for (let i = 0; i < 'Small'.length + (name.includes('larger') ? 1 : 0); i++) await page.keyboard.press('ArrowRight');
}

for (const [name, paragraph] of Object.entries(PARAGRAPHS)) for (const view of ['continuous', 'page']) for (const spaced of [false, true]) for (const tracked of [false, true]) {
  test(`letters typed ${name} stand on the line (${view} view${spaced ? ', one and a half lines' : ''}${tracked ? ', tracked' : ''})`, async ({ page }) => {
    await mount(page, docx(paragraph, spaced), view, tracked);
    await caretAt(page, name);
    for (const letter of ' as typed') {
      await page.keyboard.type(letter);
      expect(await above(page), `after "${letter}"`).toEqual([]);
    }
    await page.waitForTimeout(1500);
    expect(await above(page)).toEqual([]);
    const typed = await boxes(page);
    await page.evaluate(() => (window as any).__ribbon.editor.remount());
    // (larger text makes its line a little taller once the paragraph is drawn again, wherever it is typed)
    if (!name.includes('larger')) expect(await boxes(page), 'as the paragraph is drawn again').toEqual(typed);
    expect(await above(page)).toEqual([]);
    await caretAt(page, name);
    await page.keyboard.type(' x');
    expect(await above(page)).toEqual([]);
    await expect(page.locator('#host [data-anchor][contenteditable="true"]').first()).toContainText(/as\styped/);
  });
}

for (const look of ['bold', 'italic']) test(`a space typed after ${look} is pressed, a pause, then letters`, async ({ page }) => {
  await mount(page, docx(r('Made-up words')), 'page', false);
  await caretAt(page, 'behind added words');
  await page.keyboard.press(look === 'bold' ? 'Control+b' : 'Control+i');
  await page.keyboard.type(' ');
  await page.waitForTimeout(1500);
  await page.keyboard.type('more', { delay: 30 });
  expect(await above(page)).toEqual([]);
});
