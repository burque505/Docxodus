import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * The page view against Word's own layout of a document Word wrote (dAHKxodus's "00 DOC" check):
 * an empty paragraph that only carries a section break adds no space of its own; with Show ¶ a tab's
 * arrow sits on its line; a drop cap shows no ¶ and takes no line numbers (the text beside it does).
 */

const HOST = '#wl-host';
const SECT = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:lnNumType w:countBy="1" w:restart="continuous"/>';

function fixture(): Uint8Array {
  const body =
    '<w:p><w:pPr><w:spacing w:after="160"/></w:pPr><w:r><w:t>Before the break.</w:t></w:r></w:p>'
    + `<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>${SECT}</w:sectPr></w:pPr></w:p>`
    + '<w:p><w:pPr><w:spacing w:after="160"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs></w:pPr>'
    + '<w:r><w:t>Entry</w:t></w:r><w:r><w:tab/><w:t>3</w:t></w:r></w:p>'
    + '<w:p><w:pPr><w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>'
    + '<w:spacing w:after="0" w:line="959" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="125"/></w:rPr><w:t>P</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>aragraph beside the initial, long enough to run onto a second line beside the big letter, and then a third line too.</w:t></w:r></w:p>'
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
    host.id = 'wl-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const r = (window as any).DocxodusEditor.mountRibbon(host, {});
    r.setExports((window as any).Docxodus);
    r.open(new Uint8Array(bytes), 'parity.docx');
    r.loader.done();
    (window as any).__ribbon = r;
    r.editor.setPaginated(true);
    r.editor.setShowFormattingMarks(true);
  }, { bytes: Array.from(fixture()) });
  await expect(page.locator(`${HOST} .page-box [data-anchor][contenteditable="true"]`).first()).toBeVisible();
}

const rectOf = (page: Page, text: string) => page.evaluate(([host, t]) => {
  const b = Array.from(document.querySelectorAll<HTMLElement>(`${host} .page-box [data-anchor][contenteditable="true"]`))
    .find((e) => (e.textContent ?? '').trim().startsWith(t))!;
  const r = b.getBoundingClientRect();
  return { top: r.top, bottom: r.bottom };
}, [HOST, text] as const);

test('the paragraph after an empty section-break paragraph is spaced once, by the spacing before the break', async ({ page }) => {
  await mount(page);
  const before = await rectOf(page, 'Before the break.');
  const entry = await rectOf(page, 'Entry');
  // 8pt of spacing after (10.67px); the margin used to collapse through the empty paragraph and count twice.
  expect(entry.top - before.bottom).toBeGreaterThan(10);
  expect(entry.top - before.bottom).toBeLessThan(11.5);
});

test('with Show ¶ a tab\'s arrow is drawn on its own line, not below it', async ({ page }) => {
  await mount(page);
  const placed = await page.evaluate((host) => {
    const tab = document.querySelector<HTMLElement>(`${host} .page-box [data-docx-tab]`)!;
    const paragraph = tab.closest<HTMLElement>('[data-anchor]')!;
    const arrow = getComputedStyle(tab, '::after');
    const tabBox = tab.getBoundingClientRect();
    // The arrow box is absolutely placed against the (heightless) tab box: its bottom is `bottom` below
    // the tab's, its height the line height.
    const bottom = tabBox.bottom - parseFloat(arrow.bottom);
    const top = bottom - parseFloat(arrow.lineHeight);
    const line = paragraph.getBoundingClientRect();
    return { content: arrow.content, set: arrow.bottom !== 'auto', top, bottom, lineTop: line.top, lineBottom: line.bottom };
  }, HOST);
  expect(placed.content).toBe('"→"');
  expect(placed.set).toBe(true);
  expect(placed.top).toBeGreaterThanOrEqual(placed.lineTop - 1);
  expect(placed.bottom).toBeLessThanOrEqual(placed.lineBottom + 1);
});

test('a drop cap shows no ¶ and takes no line numbers; the lines beside it are numbered', async ({ page }) => {
  await mount(page);
  const cap = page.locator(`${HOST} .page-box [data-docx-drop-cap]`);
  await expect(cap).toHaveCount(1);
  expect(await cap.evaluate((e) => getComputedStyle(e, '::after').content)).toBe('none');
  expect(await cap.evaluate((e) => getComputedStyle(e).float)).toBe('left');
  // Numbered: Before (1), Entry (1), and each line of the paragraph beside the cap; the cap and the
  // empty break paragraph are not.
  const expected = await page.evaluate((host) => {
    const text = Array.from(document.querySelectorAll<HTMLElement>(`${host} .page-box [data-anchor][contenteditable="true"]`))
      .find((e) => (e.textContent ?? '').startsWith('aragraph'))!;
    const range = document.createRange();
    range.selectNodeContents(text);
    return 2 + new Set(Array.from(range.getClientRects()).filter((r) => r.height > 0).map((r) => Math.round(r.top))).size;
  }, HOST);
  await expect.poll(() => page.evaluate((host) =>
    document.querySelectorAll(`${host} .docx-line-numbers span`).length, HOST)).toBe(expected);
});
