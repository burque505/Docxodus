import { test, expect, type Page } from '@playwright/test';

/**
 * Insert > Page Number by position through the ribbon, in page view, as a user does it: the number at the bottom
 * right, then made smaller (Shift+End from the start of the line, then Ctrl+[), and the Header & Footer tab's own page
 * number menu.
 */

/** A document of a few pages, in a ribbon in page view. */
async function mount(page: Page) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(() => {
    const D = (window as any).Docxodus;
    const B = D.DocxSessionBridge;
    const h = B.OpenSession(B.CreateBlankDocx(), '{}');
    let anchor = Object.keys(JSON.parse(B.Project(h)).anchorIndex).find((k: string) => k.startsWith('p:body:'))!;
    B.ReplaceText(h, anchor, 'Paragraph one.');
    for (let i = 0; i < 70; i++) {
      anchor = Object.keys(JSON.parse(B.Project(h)).anchorIndex).filter((k: string) => k.startsWith('p:body:')).pop()!;
      B.InsertParagraph(h, anchor, 'after', `Filler paragraph number ${i + 2} with enough words to take up a line or two of the page.`);
    }
    const bytes: Uint8Array = B.Save(h);
    B.CloseSession(h);
    const host = document.createElement('div');
    host.id = 'pn-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const ribbon = (window as any).DocxodusEditor.mountRibbon(host, {});
    ribbon.setExports(D);
    ribbon.open(bytes, 'pages.docx');
    ribbon.loader.done();
    (window as any).__ribbon = ribbon;
  });
  await page.locator('#pn-host [data-tab="view"]').click();
  await page.locator('#pn-host [data-dxr="viewpage"]').click();
  await expect.poll(() => page.locator('#pn-host .page-box').count(), { timeout: 20000 }).toBeGreaterThan(1);
  await page.locator('#pn-host .page-content [data-anchor][contenteditable="true"]').first().click();
}

/** Each page's number in its `where` area: the number shown, its font size in points, where it ends (a share of its
 *  line's width) and whether it is on its line's first row. */
const numbers = (page: Page, where: 'header' | 'footer') => page.evaluate((where) =>
  Array.from(document.querySelectorAll<HTMLElement>(`#pn-host .page-box .page-${where} [data-field="PAGE"]`)).map((field) => {
    const walker = document.createTreeWalker(field, NodeFilter.SHOW_TEXT);
    let text: Text | null = null;
    for (let node = walker.nextNode(); node; node = walker.nextNode()) if ((node as Text).data) { text = node as Text; break; }
    const p = field.closest('p') as HTMLElement;
    const line = p.getBoundingClientRect();
    const box = field.getBoundingClientRect();
    return {
      shown: text?.data ?? '',
      pt: Math.round(parseFloat(getComputedStyle(text?.parentElement ?? field).fontSize) * 0.75 * 2) / 2,
      at: (box.right - line.left) / line.width,
      firstRow: box.top - line.top < box.height / 2,
    };
  }), where);

test('Bottom of page, right, then Shift+End and Ctrl+[ twice: every page shows its number smaller, still at the right margin on one line', async ({ page }) => {
  await mount(page);
  await page.locator('#pn-host [data-tab="insert"]').click();
  await page.locator('#pn-host [data-dxr="pagenummenu"]').selectOption('bottom-right');
  await expect.poll(async () => (await numbers(page, 'footer')).length).toBeGreaterThan(1);
  // the caret waits at the start of the footer line: Shift+End takes the line, the number with it
  await page.keyboard.press('Shift+End');
  expect(await page.evaluate(() => getSelection()!.toString().replace(/[\t\u200e\u200f]/g, ''))).toBe('1');
  await page.keyboard.press('Control+BracketLeft');
  await page.keyboard.press('Control+BracketLeft');
  // the footer left: every page shows the footer again from the story
  await page.locator('#pn-host .page-content [data-anchor][contenteditable="true"]').first().click();
  await expect.poll(async () => (await numbers(page, 'footer')).every((n) => n.pt === 9)).toBe(true);
  const shown = await numbers(page, 'footer');
  expect(shown.map((n) => n.shown).slice(0, 2)).toEqual(['1', '2']);
  for (const n of shown) {
    expect(n.firstRow).toBe(true);
    expect(n.at).toBeGreaterThan(0.97);
  }
  // the saved number is 9 pt (sz 18), the code's run too, which Word formats an updated result from
  const xml = await page.evaluate(() => {
    const w = window as any;
    const B = w.Docxodus.DocxSessionBridge;
    const out = B.OpenSession(w.__ribbon.live.save(), '{}');
    const id = Object.keys(JSON.parse(B.Project(out)).anchorIndex).find((k: string) => k.includes(':ftr'))!;
    const text = B.RawGetXml(out, id) as string;
    B.CloseSession(out);
    return text;
  });
  const runs = xml.match(/<w:r[ >][\s\S]*?<\/w:r>/g) ?? [];
  const instr = runs.find((r) => r.includes('instrText'))!;
  const result = runs.find((r) => /<w:t[ >][^<]*1<\/w:t>/.test(r))!;
  expect(instr).toMatch(/<w:sz w:val="18"/);
  expect(result).toMatch(/<w:sz w:val="18"/);
});

test('the Header & Footer tab has the page number menu, positions too: Top of page, center puts the number in the header', async ({ page }) => {
  await mount(page);
  await page.locator('#pn-host [data-tab="insert"]').click();
  await page.locator('#pn-host [data-dxr="gotofooter"]').click();
  const tab = page.locator('#pn-host .dxr-tab[data-tab="headerfooter"]');
  await expect(tab).toBeVisible();
  await tab.click();
  await page.locator('#pn-host [data-dxr="hfpagenummenu"]').selectOption('top-center');
  await expect.poll(async () => (await numbers(page, 'header')).length).toBeGreaterThan(1);
  const shown = await numbers(page, 'header');
  expect(shown[0].at).toBeGreaterThan(0.48);
  expect(shown[0].at).toBeLessThan(0.56);
});
