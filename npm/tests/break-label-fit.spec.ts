import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * Show ¶'s section- and page-break labels against Word's (measured in Word 365, print layout): the
 * label fills the rest of its line to the right margin with its name centred; where the name does
 * not fit, dots alone; where the line already reaches the margin (an index entry's right tab), only
 * a short stub past it. The label used to keep its full width and run off the page there.
 */

const HOST = '#bl-host';
const SECT = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const TAB = '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9360"/></w:tabs>';

function fixture(): Uint8Array {
  const continuous = `<w:sectPr><w:type w:val="continuous"/>${SECT}</w:sectPr>`;
  const body =
    `<w:p><w:pPr>${TAB}${continuous}</w:pPr><w:r><w:t>Index entry</w:t></w:r><w:r><w:tab/><w:t>2</w:t></w:r></w:p>`
    + `<w:p><w:pPr>${continuous}</w:pPr><w:r><w:t>Short line.</w:t></w:r></w:p>`
    + '<w:p><w:r><w:t xml:space="preserve">Text that runs on toward the right margin and stops short of it by a little room</w:t></w:r></w:p>'
    + `<w:p><w:pPr>${continuous}</w:pPr></w:p>`
    + `<w:p><w:pPr>${TAB}</w:pPr><w:r><w:t>Page entry</w:t></w:r><w:r><w:tab/><w:t>7</w:t><w:br w:type="page"/></w:r></w:p>`
    + '<w:p><w:r><w:t>Short before a page break.</w:t><w:br w:type="page"/></w:r></w:p>'
    + '<w:p><w:r><w:t>Last.</w:t></w:r></w:p>'
    + `<w:sectPr><w:type w:val="continuous"/>${SECT}</w:sectPr>`;
  const rel = `<Relationship Id="rId1" Type="${R_NS}/officeDocument" Target="word/document.xml"/>`;
  return storedZip([
    { name: '[Content_Types].xml', data: xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>') },
    { name: '_rels/.rels', data: xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel}</Relationships>`) },
    { name: 'word/document.xml', data: xml(`<w:document xmlns:w="${W_NS}"><w:body>${body}</w:body></w:document>`) },
  ]);
}

async function mount(page: Page) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes }) => {
    const host = document.createElement('div');
    host.id = 'bl-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const r = (window as any).DocxodusEditor.mountRibbon(host, {});
    r.setExports((window as any).Docxodus);
    r.open(new Uint8Array(bytes), 'labels.docx');
    r.loader.done();
    (window as any).__ribbon = r;
    r.editor.setPaginated(true);
    r.editor.setShowFormattingMarks(true);
  }, { bytes: Array.from(fixture()) });
  await expect(page.locator(`${HOST} .page-box [data-docx-mark-fit]`).first()).toBeAttached();
}

interface Label { text: string; start: number; end: number; right: number }

/** The label drawn after the paragraph (or page-break fragment) whose text starts with `lead`:
 *  its text, and where it starts and ends against the paragraph's right content edge (px). */
const labelOf = (page: Page, lead: string) => page.evaluate(([host, lead]): Label => {
  const el = Array.from(document.querySelectorAll<HTMLElement>(`${host} .page-box [data-docx-mark-fit]`))
    .find((e) => (e.textContent ?? '').trim().startsWith(lead))!;
  const after = getComputedStyle(el, '::after');
  const text = JSON.parse(after.content) as string;
  const probe = document.createElement('span');
  probe.style.cssText = `position:absolute;white-space:nowrap;font:${after.font};padding-left:${after.paddingLeft}`;
  probe.textContent = text;
  document.body.appendChild(probe);
  const natural = probe.getBoundingClientRect().width;
  probe.remove();
  const max = after.maxWidth === 'none' ? Infinity : parseFloat(after.maxWidth) + parseFloat(after.paddingLeft);
  const range = document.createRange();
  range.selectNodeContents(el);
  const rects = Array.from(range.getClientRects()).filter((r) => r.height > 0);
  const box = el.getBoundingClientRect();
  const start = rects.length ? rects[rects.length - 1].right : box.left + parseFloat(getComputedStyle(el).paddingLeft);
  return { text, start, end: start + Math.min(natural, max), right: box.right - parseFloat(getComputedStyle(el).paddingRight) };
}, [HOST, lead] as const);

test('a section break after a short line fills the rest of the line with its name centred', async ({ page }) => {
  await mount(page);
  const label = await labelOf(page, 'Short line.');
  expect(label.text).toContain('Section break (Continuous)');
  expect(label.text).toMatch(/^:+ Section break \(Continuous\) :+$/);
  expect(label.end).toBeLessThanOrEqual(label.right + 0.5);
  expect(label.end).toBeGreaterThan(label.right - 8);
});

test('a section break after a right-tab line that reaches the margin is a short stub, not the name', async ({ page }) => {
  await mount(page);
  const label = await labelOf(page, 'Index entry');
  expect(label.text).toMatch(/^:+$/);
  // Word's stub: about 21pt (28px) past the margin.
  expect(label.end - label.right).toBeGreaterThan(20);
  expect(label.end - label.right).toBeLessThan(40);
});

test('a moved section-break label keeps its ¶ and stops at the margin', async ({ page }) => {
  await mount(page);
  const label = await labelOf(page, 'Text that runs on');
  expect(label.text.startsWith('¶ ')).toBe(true);
  expect(label.end).toBeLessThanOrEqual(label.right + 0.5);
});

test('a page break label fills its line, and is a stub after a line that reaches the margin', async ({ page }) => {
  await mount(page);
  const short = await labelOf(page, 'Short before a page break.');
  expect(short.text).toMatch(/^·+ Page Break ·+( ¶)?$/);
  expect(short.end).toBeLessThanOrEqual(short.right + 0.5);
  expect(short.end).toBeGreaterThan(short.right - 8);
  const entry = await labelOf(page, 'Page entry');
  expect(entry.text).not.toContain('Page Break');
  expect(entry.end).toBeGreaterThan(entry.right);
  expect(entry.end - entry.right).toBeLessThan(40);
});

test('a host\'s translated label is measured, and the fit follows Show ¶ and edits', async ({ page }) => {
  await mount(page);
  await page.evaluate((host) => {
    document.querySelector<HTMLElement>(host)!.style.setProperty('--docx-section-break-continuous', '"Salto de sección (Continua)"');
    const editor = (window as any).__ribbon.editor;
    editor.setShowFormattingMarks(false);
    editor.setShowFormattingMarks(true);
  }, HOST);
  const translated = await labelOf(page, 'Short line.');
  expect(translated.text).toContain('Salto de sección (Continua)');
  expect(translated.end).toBeLessThanOrEqual(translated.right + 0.5);
  // Typing lengthens the line: the label is measured again once the typing pauses.
  const before = translated.text.length;
  const block = page.locator(`${HOST} .page-box [data-anchor][contenteditable="true"]`, { hasText: 'Short line.' });
  await block.click();
  await page.keyboard.press('End');
  await page.keyboard.type(' More words typed onto the line.');
  await expect.poll(async () => (await labelOf(page, 'Short line.')).text.length).toBeLessThan(before);
  const after = await labelOf(page, 'Short line.');
  expect(after.end).toBeLessThanOrEqual(after.right + 0.5);
});
