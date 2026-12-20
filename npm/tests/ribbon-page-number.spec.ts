import { test, expect, type Page } from '@playwright/test';
import * as fs from 'fs';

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

test('a double click on a page number after a tab selects the number alone, and Ctrl+[ twice makes it two points smaller, the tab untouched', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  const bytes = Array.from(fs.readFileSync('../TestFiles/NVCA-Model-COI.docx'));
  await page.evaluate((bytes) => {
    const host = document.createElement('div');
    host.id = 'pn-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const ribbon = (window as any).DocxodusEditor.mountRibbon(host, {});
    ribbon.setExports((window as any).Docxodus);
    ribbon.open(new Uint8Array(bytes), 'coi.docx');
    ribbon.loader.done();
    (window as any).__ribbon = ribbon;
  }, bytes);
  await page.locator('#pn-host [data-tab="view"]').click();
  await page.locator('#pn-host [data-dxr="viewpage"]').click();
  await expect.poll(() => page.locator('#pn-host .page-box').count(), { timeout: 60000 }).toBeGreaterThan(0);
  const shown = page.locator('#pn-host .page-box .page-footer [data-field="PAGE"]').first();
  await shown.scrollIntoViewIfNeeded();
  await shown.click();
  // the footer opened for editing: the browser's word selection began in the tab before the number
  await page.locator('#pn-host .page-footer [data-field="PAGE"]').first().dblclick();
  const selected = () => page.evaluate(() => getSelection()!.toString().replace(/[\u200e\u200f]/g, ''));
  expect(await selected()).toBe('i');
  await page.keyboard.press('Control+BracketLeft');
  expect(await selected()).toBe('i');
  await page.keyboard.press('Control+BracketLeft');
  await page.locator('#pn-host .page-content [data-anchor][contenteditable="true"]').first().click();
  const xml = await page.evaluate(() => {
    const w = window as any;
    const B = w.Docxodus.DocxSessionBridge;
    const out = B.OpenSession(w.__ribbon.live.save(), '{}');
    const texts = Object.keys(JSON.parse(B.Project(out)).anchorIndex).filter((k: string) => k.includes(':ftr'))
      .map((id) => B.RawGetXml(out, id) as string);
    B.CloseSession(out);
    return texts.find((t) => t.includes('w:val="18"')) ?? texts.join('\n');
  });
  const runs = xml.match(/<w:r[ >][\s\S]*?<\/w:r>/g) ?? [];
  // 11 pt before (the paragraph's): 9 pt (sz 18) after two steps, on the number's result; the tab keeps its 10 pt
  const result = runs[runs.findIndex((r) => r.includes('w:fldCharType="separate"')) + 1];
  expect(result).toMatch(/<w:sz w:val="18"/);
  for (const tab of runs.filter((r) => r.includes('<w:tab'))) expect(tab).toMatch(/<w:sz w:val="20"/);
});

test('a page number in a frame at the margin, which the page draws outside its footer: a click opens the footer at the number, shown once, where it stood; Ctrl+[ sizes the field', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  const bytes = Array.from(fs.readFileSync('../TestFiles/WC/WC-BodyBookmarks-Before.docx'));
  await page.evaluate((bytes) => {
    const host = document.createElement('div');
    host.id = 'pn-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const ribbon = (window as any).DocxodusEditor.mountRibbon(host, {});
    ribbon.setExports((window as any).Docxodus);
    ribbon.open(new Uint8Array(bytes), 'framed.docx');
    ribbon.loader.done();
    (window as any).__ribbon = ribbon;
  }, bytes);
  await page.locator('#pn-host [data-tab="view"]').click();
  await page.locator('#pn-host [data-dxr="viewpage"]').click();
  await expect.poll(() => page.locator('#pn-host .page-box').count(), { timeout: 60000 }).toBeGreaterThan(1);
  // the paginator lifted the framed number out of the footer onto the page
  const lifted = page.locator('#pn-host .page-box').first().locator(':scope > [data-docx-running-story-content] [data-field="PAGE"]');
  await expect(lifted).toHaveCount(1);
  await lifted.scrollIntoViewIfNeeded();
  const paper = page.locator('#pn-host .page-box').first();
  const before = await lifted.boundingBox();
  const paperBefore = (await paper.boundingBox())!;
  await lifted.click();
  const live = page.locator('#pn-host .page-box').first().locator('.page-footer [data-hf-focused="true"] [data-field="PAGE"]');
  await expect(live).toHaveCount(1);
  await expect(lifted).toBeHidden();
  // where the frame stood, at the right margin
  const after = (await live.boundingBox())!;
  const paperAfter = (await paper.boundingBox())!;
  expect(Math.abs((after.x - paperAfter.x) - (before!.x - paperBefore.x))).toBeLessThan(3);
  expect(Math.abs((after.y - paperAfter.y) - (before!.y - paperBefore.y))).toBeLessThan(3);
  await live.dblclick();
  expect(await page.evaluate(() => getSelection()!.toString().replace(/[\u200e\u200f]/g, ''))).toBe('1');
  await page.keyboard.press('Control+BracketLeft');
  await page.locator('#pn-host .page-content [data-anchor][contenteditable="true"]').first().click();
  const xml = await page.evaluate(() => {
    const w = window as any;
    const B = w.Docxodus.DocxSessionBridge;
    const out = B.OpenSession(w.__ribbon.live.save(), '{}');
    const texts = Object.keys(JSON.parse(B.Project(out)).anchorIndex).filter((k: string) => k.startsWith('p:ftr'))
      .map((id) => B.RawGetXml(out, id) as string);
    B.CloseSession(out);
    return texts.find((t) => t.includes('w:framePr') && t.includes('<w:sz ')) ?? '';
  });
  // the field sized whole: its code's run too, which Word formats an updated number from
  const runs = xml.match(/<w:r[ >][\s\S]*?<\/w:r>/g) ?? [];
  expect(runs.find((r) => r.includes('instrText'))).toMatch(/<w:sz w:val=/);
});

/** The saved first footer's paragraphs: each one's alignment and its runs' content, in order (TAB, PAGE for a field's
 *  code, its text). */
const savedFooter = (page: Page) => page.evaluate(() => {
  const w = window as any;
  const B = w.Docxodus.DocxSessionBridge;
  const out = B.OpenSession(w.__ribbon.live.save(), '{}');
  const ids = Object.keys(JSON.parse(B.Project(out)).anchorIndex).filter((k: string) => k.startsWith('p:ftr'));
  const paragraphs = ids.map((id) => {
    const xml = B.RawGetXml(out, id) as string;
    const jc = /<w:jc w:val="(\w+)"/.exec(xml)?.[1] ?? '';
    const runs = (xml.match(/<w:r[ >][\s\S]*?<\/w:r>/g) ?? []).map((r) =>
      r.includes('<w:tab') ? 'TAB' : r.includes('instrText') ? (/PAGE/.test(r) ? 'PAGE' : 'CODE')
        : /<w:t[ >]/.test(r) ? (/<w:t[^>]*>([^<]*)</.exec(r)?.[1] ?? '') : '').filter(Boolean);
    return `${jc}|${runs.join(' ')}`;
  });
  B.CloseSession(out);
  return paragraphs;
});

/** The footer opened (Insert > Footer) and `text` typed in it. */
async function typeInFooter(page: Page, text: string) {
  await page.locator('#pn-host [data-tab="insert"]').click();
  await page.locator('#pn-host [data-dxr="gotofooter"]').click();
  await expect(page.locator('#pn-host .page-footer [data-hf-focused="true"]')).toHaveCount(1);
  await page.keyboard.type(text);
}

test('Bottom of page, right, in a footer with text: the footer becomes the number alone at the right, as Word replaces it; one Undo brings the text back', async ({ page }) => {
  await mount(page);
  await typeInFooter(page, 'My typing.');
  await page.locator('#pn-host [data-tab="insert"]').click();
  await page.locator('#pn-host [data-dxr="pagenummenu"]').selectOption('bottom-right');
  await expect.poll(async () => (await numbers(page, 'footer')).length).toBeGreaterThan(1);
  await page.locator('#pn-host .page-content [data-anchor][contenteditable="true"]').first().click();
  expect(await savedFooter(page)).toEqual(['right|PAGE 1']);
  expect(await page.locator('#pn-host .page-box').first().locator('.page-footer').innerText()).not.toContain('My typing');
  await page.keyboard.press('Control+z');
  await expect.poll(async () => (await savedFooter(page)).join()).toContain('My typing.');
  expect((await savedFooter(page)).join()).not.toContain('PAGE');
});

test('Current position, twice, as Word: text, the number at the caret, two tabs and the number again, all on the line, the text kept', async ({ page }) => {
  await mount(page);
  await typeInFooter(page, 'My typing.');
  await page.locator('#pn-host [data-tab="insert"]').click();
  await page.locator('#pn-host [data-dxr="pagenummenu"]').selectOption('current');
  await expect(page.locator('#pn-host .page-footer [data-hf-focused="true"] [data-field="PAGE"]')).toHaveCount(1);
  await page.keyboard.press('Tab');
  await page.keyboard.press('Tab');
  await page.locator('#pn-host [data-dxr="pagenummenu"]').selectOption('current');
  await expect(page.locator('#pn-host .page-footer [data-hf-focused="true"] [data-field="PAGE"]')).toHaveCount(2);
  await page.locator('#pn-host .page-content [data-anchor][contenteditable="true"]').first().click();
  expect(await savedFooter(page)).toEqual(['|My typing. PAGE 1 TAB TAB PAGE 1']);
  // every page shows its own number, both times
  await expect.poll(async () => (await numbers(page, 'footer')).slice(0, 4).map((n) => n.shown)).toEqual(['1', '1', '2', '2']);
});

test('Current position in the body: the number at the caret, the paragraph kept', async ({ page }) => {
  await mount(page);
  const first = page.locator('#pn-host .page-content [data-anchor][contenteditable="true"]').first();
  await first.click();
  await page.keyboard.press('End');
  await page.locator('#pn-host [data-tab="insert"]').click();
  await page.locator('#pn-host [data-dxr="pagenummenu"]').selectOption('current');
  await expect(page.locator('#pn-host .page-content [data-field="PAGE"]')).toHaveCount(1);
  const xml = await page.evaluate(() => {
    const w = window as any;
    const B = w.Docxodus.DocxSessionBridge;
    const out = B.OpenSession(w.__ribbon.live.save(), '{}');
    const id = Object.keys(JSON.parse(B.Project(out)).anchorIndex).find((k: string) => k.startsWith('p:body:'))!;
    const text = B.RawGetXml(out, id) as string;
    B.CloseSession(out);
    return text;
  });
  expect(xml).toContain('Paragraph one.');
  expect(xml).toMatch(/PAGE\s+\\\* MERGEFORMAT/);
});

test('Home and End in a footer of text, a tab to the right and a page number go to the line\'s start and end: typed text lands there', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  const bytes = Array.from(fs.readFileSync('../TestFiles/NVCA-Model-COI.docx'));
  await page.evaluate((bytes) => {
    const host = document.createElement('div');
    host.id = 'pn-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const ribbon = (window as any).DocxodusEditor.mountRibbon(host, {});
    ribbon.setExports((window as any).Docxodus);
    ribbon.open(new Uint8Array(bytes), 'coi.docx');
    ribbon.loader.done();
    (window as any).__ribbon = ribbon;
  }, bytes);
  await page.locator('#pn-host [data-tab="view"]').click();
  await page.locator('#pn-host [data-dxr="viewpage"]').click();
  await expect.poll(() => page.locator('#pn-host .page-box').count(), { timeout: 60000 }).toBeGreaterThan(0);
  const shown = page.locator('#pn-host .page-box .page-footer [data-field="PAGE"]').first();
  await shown.scrollIntoViewIfNeeded();
  await shown.click();
  // "Last Updated October 2025", a tab, the number: Home went to the tab, and typing landed after "2025"
  await page.locator('#pn-host .page-footer [data-field="PAGE"]').first().click();
  await page.keyboard.press('Home');
  await page.keyboard.type('Aa ');
  await page.keyboard.press('End');
  await page.keyboard.type(' Zz');
  await page.locator('#pn-host .page-content [data-anchor][contenteditable="true"]').first().click();
  const text = await page.evaluate(() => {
    const w = window as any;
    const B = w.Docxodus.DocxSessionBridge;
    const out = B.OpenSession(w.__ribbon.live.save(), '{}');
    const xml = Object.keys(JSON.parse(B.Project(out)).anchorIndex).filter((k: string) => k.startsWith('p:ftr'))
      .map((id) => B.RawGetXml(out, id) as string).find((t) => t.includes('Aa ')) ?? '';
    B.CloseSession(out);
    // (the runs' text, tabs and field code; not the paragraph's tab stops)
    const runs = xml.slice(xml.indexOf('</w:pPr>') + 1).match(/<w:t[ >][^<]*<\/w:t>|<w:tab\b|<w:instrText/g) ?? [];
    return runs.map((m) => m.startsWith('<w:tab') ? 'TAB' : m.startsWith('<w:instrText') ? 'PAGE' : m.replace(/<[^>]+>/g, '')).join('|');
  });
  expect(text).toBe('Aa Last Updated |October| 2025|TAB|PAGE|1| Zz');
});

test('a page number after two tabs stays on its line when this browser draws it wider than the engine measured it: on opening and in the footer being edited', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  // (a browser that rounds wider: the number 6 px wider than the engine's measure)
  await page.addStyleTag({ content: '[data-field="PAGE"] span { letter-spacing: 6px; }' });
  await page.evaluate(() => {
    const D = (window as any).Docxodus;
    const B = D.DocxSessionBridge;
    const h = B.OpenSession(B.CreateBlankDocx(), '{}');
    const body = Object.keys(JSON.parse(B.Project(h)).anchorIndex).find((k: string) => k.startsWith('p:body:'))!;
    B.ReplaceText(h, body, 'Paragraph one.');
    // "Name, tab, tab, PAGE", as a footer made in Word has it (the Footer style's centre and right stops)
    const footer = JSON.parse(B.SetFooterText(h, body, 'default', 'Laite v. Silva et al. NDA')).created[0].id;
    B.ReplaceTextAtSpan(h, footer, 'Laite v. Silva et al. NDA'.length, 0, '\t\t', '');
    // (its result saved as "1", as Word saves it: page 1 shows the same, so nothing refits it for a changed number)
    B.InsertField(h, footer, 'Laite v. Silva et al. NDA'.length + 2, 'PAGE \\* MERGEFORMAT', '1');
    const bytes: Uint8Array = B.Save(h);
    B.CloseSession(h);
    const host = document.createElement('div');
    host.id = 'pn-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const ribbon = (window as any).DocxodusEditor.mountRibbon(host, {});
    ribbon.setExports(D);
    ribbon.open(bytes, 'footer.docx');
    ribbon.loader.done();
    (window as any).__ribbon = ribbon;
  });
  await page.locator('#pn-host [data-tab="view"]').click();
  await page.locator('#pn-host [data-dxr="viewpage"]').click();
  await expect.poll(() => page.locator('#pn-host .page-box').count(), { timeout: 20000 }).toBeGreaterThan(0);
  const onItsLine = () => page.evaluate(() => {
    const field = document.querySelector<HTMLElement>('#pn-host .page-box .page-footer [data-field="PAGE"]')!;
    const p = field.closest('p')!;
    const name = Array.from(p.querySelectorAll('span')).find((s) => s.childElementCount === 0 && s.textContent!.includes('Laite'))!;
    const box = field.getBoundingClientRect();
    const line = name.getBoundingClientRect();
    const edge = p.getBoundingClientRect().right;
    return { sameLine: Math.abs(box.top - line.top) < line.height / 2, atMargin: box.right <= edge + 0.5 && box.right > edge - 4 };
  });
  await expect.poll(onItsLine).toEqual({ sameLine: true, atMargin: true });
  // the footer being edited, drawn by the header and footer editor
  await page.locator('#pn-host .page-box .page-footer [data-field="PAGE"]').first().click();
  await expect(page.locator('#pn-host .page-footer [data-hf-focused="true"]')).toHaveCount(1);
  await expect.poll(onItsLine).toEqual({ sameLine: true, atMargin: true });
});

test('a page number put at the end of the footer\'s name (Current position) leaves the old number after the tabs on its line, drawn wider than measured', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  // (a browser that rounds wider: each number 3 px wider than the engine's measure)
  await page.addStyleTag({ content: '[data-field="PAGE"] span { letter-spacing: 3px; }' });
  await page.evaluate(() => {
    const D = (window as any).Docxodus;
    const B = D.DocxSessionBridge;
    const h = B.OpenSession(B.CreateBlankDocx(), '{}');
    const body = Object.keys(JSON.parse(B.Project(h)).anchorIndex).find((k: string) => k.startsWith('p:body:'))!;
    B.ReplaceText(h, body, 'Paragraph one.');
    const footer = JSON.parse(B.SetFooterText(h, body, 'default', 'Laite v. Silva et al. NDA')).created[0].id;
    B.ReplaceTextAtSpan(h, footer, 'Laite v. Silva et al. NDA'.length, 0, '\t\t', '');
    B.InsertField(h, footer, 'Laite v. Silva et al. NDA'.length + 2, 'PAGE \\* MERGEFORMAT', '1');
    const bytes: Uint8Array = B.Save(h);
    B.CloseSession(h);
    const host = document.createElement('div');
    host.id = 'pn-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const ribbon = (window as any).DocxodusEditor.mountRibbon(host, {});
    ribbon.setExports(D);
    ribbon.open(bytes, 'footer.docx');
    ribbon.loader.done();
    (window as any).__ribbon = ribbon;
  });
  await page.locator('#pn-host [data-tab="view"]').click();
  await page.locator('#pn-host [data-dxr="viewpage"]').click();
  await expect.poll(() => page.locator('#pn-host .page-box').count(), { timeout: 20000 }).toBeGreaterThan(0);
  // the caret at the end of the name, then Insert > Page Number > Current position
  const b = await page.evaluate(() => {
    const leaf = Array.from(document.querySelectorAll<HTMLElement>('#pn-host .page-box .page-footer span'))
      .find((s) => s.childElementCount === 0 && s.textContent === 'Laite v. Silva et al. NDA')!;
    leaf.scrollIntoView({ block: 'center' });
    const r = leaf.getBoundingClientRect();
    return { x: r.x, y: r.y, width: r.width, height: r.height };
  });
  await page.mouse.click(b.x + b.width - 1, b.y + b.height / 2);
  await expect(page.locator('#pn-host .page-footer [data-hf-focused="true"]')).toHaveCount(1);
  await page.locator('#pn-host [data-tab="insert"]').click();
  await page.locator('#pn-host [data-dxr="pagenummenu"]').selectOption('current');
  await expect(page.locator('#pn-host .page-footer [data-hf-focused="true"] [data-field="PAGE"]')).toHaveCount(2);
  // the old number (the last one): on the name's line, at the right margin
  const lastOnItsLine = () => page.evaluate(() => {
    const fields = document.querySelectorAll<HTMLElement>('#pn-host .page-box:first-child .page-footer [data-field="PAGE"]');
    const field = fields[fields.length - 1];
    if (fields.length !== 2 || !field) return { count: fields.length };
    const p = field.closest('p')!;
    const name = Array.from(p.querySelectorAll('span')).find((s) => s.childElementCount === 0 && s.textContent!.includes('Laite'))!;
    const box = field.getBoundingClientRect();
    const line = name.getBoundingClientRect();
    const edge = p.getBoundingClientRect().right;
    return { count: 2, sameLine: Math.abs(box.top - line.top) < line.height / 2, atMargin: box.right <= edge + 0.5 && box.right > edge - 4 };
  });
  await expect.poll(lastOnItsLine).toEqual({ count: 2, sameLine: true, atMargin: true });
  // and on the page, once the footer is closed
  await page.evaluate(() => (window as any).__ribbon.live.closeHeaderFooter());
  await expect.poll(() => page.evaluate(() => (window as any).__ribbon.live.activeStoryKind)).toBeNull();
  await expect.poll(lastOnItsLine).toEqual({ count: 2, sameLine: true, atMargin: true });
});
