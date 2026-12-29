import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * Headers and footers by mouse and keyboard, as Word 16 has them (measured on documents like these): a double-click in a
 * page's top or bottom margin opens its header or footer, made if there is none; one click there takes the caret to the
 * page's text; the empty part of an open one takes the caret too; Esc closes it, the caret back in the text; Different
 * First Page stays in the footer; a section can have its own footer or show the previous one's (Same as Previous). And
 * what a host's right-click menu is told (`headerFooterMenu`).
 */

const HOST = '#hm-host';
const T = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const P = (inner: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`;
const TAB = '<w:r><w:tab/></w:r>';
const F = (code: string, shown = '1') => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${T(shown)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const PAGE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const text = (title: string, from: number, to: number) => {
  let out = P(T(title));
  for (let i = from; i <= to; i++) out += P(T(`Clause ${i}. The Lender agrees to make the Loan to the Borrower on the terms of this made-up agreement.`));
  return out;
};
const sect = (refs = '') => `<w:sectPr>${refs}${PAGE}</w:sectPr>`;
const footerRef = (n = 1) => `<w:footerReference w:type="default" r:id="f${n}"/>`;

function docx(body: string, footers: string[] = []): Uint8Array {
  const M = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const type = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="${M}${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const rels = (inner: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${inner}</Relationships>`;
  return storedZip(Object.entries({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + type('document', 'document.main') + type('styles', 'styles') + footers.map((_, i) => type(`footer${i + 1}`, 'footer')).join('') + '</Types>',
    '_rels/.rels': rels(rel('d', 'officeDocument', 'word/document.xml')),
    'word/_rels/document.xml.rels': rels(rel('s', 'styles', 'styles.xml') + footers.map((_, i) => rel(`f${i + 1}`, 'footer', `footer${i + 1}.xml`)).join('')),
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${body}</w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs></w:pPr></w:style></w:styles>`,
    ...Object.fromEntries(footers.map((f, i) => [`word/footer${i + 1}.xml`, `<w:ftr xmlns:w="${W_NS}">${f}</w:ftr>`])),
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

const STYLE = '<w:pStyle w:val="Footer"/>';
const FOOTER = P(T('Loan Agreement') + TAB + TAB + T('Page ') + F('PAGE') + T(' of ') + F('NUMPAGES', '3'), STYLE);
/** Two pages and a few lines, with a footer or none; three sections of a page each, the first one's footer in all. */
const NONE = () => docx(text('LOAN AGREEMENT', 1, 60) + sect());
const ONE = () => docx(text('LOAN AGREEMENT', 1, 60) + sect(footerRef()), [FOOTER]);
const SECTIONS = () => docx(text('LOAN AGREEMENT', 1, 5) + P('', sect(footerRef())) + text('EXHIBIT A', 6, 9) + P('', sect()) + text('EXHIBIT B', 10, 12) + sect(), [FOOTER]);

async function open(page: Page, file: Uint8Array, options: Record<string, unknown> = {}) {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(([bytes, options]) => {
    const w = window as any, host = document.createElement('div');
    host.id = 'hm-host';
    host.style.height = '860px';
    document.body.prepend(host);
    const r = w.DocxodusEditor.mountRibbon(host, { paginated: true, ...(options as object) });
    r.setExports(w.Docxodus);
    r.open(new Uint8Array(bytes as number[]), 'made-up.docx');
    r.loader.done();
    if (!host.querySelector('.page-box')) r.editor.setPaginated(true);
    w.__ribbon = r;
  }, [Array.from(file), options] as const);
  await page.locator(`${HOST} .page-box [data-anchor][contenteditable="true"]`).first().waitFor();
  await expect(page.locator(`${HOST} .dxr-loader`)).toBeHidden();
}

/** A point of page `n`'s bottom margin, `up` points above the paper's edge and `across` of its width, scrolled to. */
const foot = (page: Page, n: number, up = 40, across = 0.5) => page.evaluate(([n, up, across]) => {
  const box = document.querySelectorAll<HTMLElement>('#hm-host .page-box')[n];
  box.scrollIntoView({ block: 'end' });
  const r = box.getBoundingClientRect();
  return { x: r.left + r.width * across, y: r.bottom - up * r.height / 792 };
}, [n, up, across] as const);

/** Where the caret is: the story (or body), the page from 1, its paragraph's text and the letters before it. */
const caret = (page: Page) => page.evaluate(() => {
  const s = getSelection()!, node = s.focusNode, el = node instanceof Element ? node : node?.parentElement;
  const block = el?.closest('[data-anchor][contenteditable="true"]');
  if (!block) return null;
  const range = document.createRange();
  range.setStart(block, 0);
  range.setEnd(node!, s.focusOffset);
  const clean = (t: string) => t.replace(/[\u200e\u200f\u00a0]/g, '');
  return { story: block.closest('[data-hf-band]')?.getAttribute('data-hf-band') ?? 'body',
    page: Array.from(document.querySelectorAll('#hm-host .page-box')).indexOf(block.closest('.page-box')!) + 1,
    text: clean(block.textContent!), at: clean(range.toString()).length };
});
const footers = (page: Page) => page.evaluate(() => Array.from(document.querySelectorAll('#hm-host .page-box')).map((p) =>
  p.querySelector('.page-footer')?.textContent?.replace(/[\u200e\u200f\u00a0]/g, '').trim() ?? null));
const menu = (page: Page, at: { x: number; y: number }) => page.evaluate(({ x, y }) =>
  (window as any).__ribbon.editor.headerFooterMenu({ target: document.elementFromPoint(x, y), clientX: x, clientY: y }), at);
const settle = (page: Page) => page.evaluate(() => new Promise((done) => requestAnimationFrame(() => setTimeout(done, 30))));
const exec = (page: Page, name: string, args: object) => page.evaluate(([name, args]) => (window as any).__ribbon.exec(name, args), [name, args] as const);

test('a page with no footer: no number drawn, one click goes to its text, a double-click adds a footer', async ({ page }) => {
  await open(page, NONE());
  expect(await page.locator(`${HOST} .page-number`).count()).toBe(0);
  const at = await foot(page, 0);
  await page.mouse.move(at.x, at.y);
  await expect(page.locator(`${HOST} .page-box`).first()).toHaveAttribute('data-hf-hint', 'Double-click to add a footer');
  await page.mouse.click(at.x, at.y);
  await settle(page);
  const body = await caret(page);
  expect(body).toMatchObject({ story: 'body', page: 1 });
  expect(new Set(await footers(page))).toEqual(new Set([null]));
  await page.waitForTimeout(600);
  await page.mouse.dblclick(at.x, at.y);
  await settle(page);
  expect(await caret(page)).toMatchObject({ story: 'footer', page: 1, text: '' });
  await page.keyboard.type('Made-up footer');
  await page.keyboard.press('Escape');
  await settle(page);
  // on every page, and the caret back in the first page's text where the click had put it
  expect(new Set(await footers(page))).toEqual(new Set(['Made-up footer']));
  expect(await caret(page)).toEqual(body);
});

test('an open footer takes a click in the empty margin beside and below its line, and what is typed goes in it', async ({ page }) => {
  await open(page, ONE());
  const at = await foot(page, 0, 40);
  await page.mouse.dblclick(at.x, at.y);
  await settle(page);
  expect(await caret(page)).toMatchObject({ story: 'footer', page: 1 });
  // below the line, near the paper's edge, at the left: the start of the line; the far left margin too
  for (const [up, across] of [[6, 0.13], [20, 0.02]]) {
    const low = await foot(page, 0, up, across);
    await page.mouse.click(low.x, low.y);
    await settle(page);
    const here = await caret(page);
    expect(here).toMatchObject({ story: 'footer', page: 1 });
    expect(here!.at).toBeLessThan(4);
  }
  // another page's margin: that page's footer
  const next = await foot(page, 1, 6, 0.13);
  await page.mouse.click(next.x, next.y);
  await settle(page);
  expect(await caret(page)).toMatchObject({ story: 'footer', page: 2 });
  await page.keyboard.press('Home');
  await page.keyboard.type('Draft ');
  await page.keyboard.press('Escape');
  await settle(page);
  expect((await footers(page))[0]).toContain('Draft Loan Agreement');
});

test('Esc and Close bring the caret back to its place in the text, and the view stays while that place is in sight', async ({ page }) => {
  await open(page, ONE());
  await page.evaluate(() => {
    const block = Array.from(document.querySelectorAll('#hm-host .page-box')[1].querySelectorAll<HTMLElement>('.page-content [data-anchor][contenteditable="true"]')).at(-3)!;
    block.scrollIntoView({ block: 'center' });
    block.focus();
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    getSelection()!.collapse(walker.nextNode(), 6);
  });
  await settle(page);
  const before = await caret(page);
  expect(before).toMatchObject({ story: 'body', page: 2, at: 6 });
  for (const close of ['Escape', 'button']) {
    await exec(page, 'goToHeaderFooter', { which: 'footer' });
    await settle(page);
    expect(await caret(page)).toMatchObject({ story: 'footer', page: 2 });
    await expect(page.locator(`${HOST} [data-hf-editing]`).or(page.locator(`${HOST}[data-hf-editing]`))).toHaveCount(1);
    const top = () => page.evaluate(() => document.querySelectorAll('#hm-host .page-box')[1].getBoundingClientRect().top);
    const view = await top();
    if (close === 'Escape') await page.keyboard.press('Escape');
    else await page.locator(`${HOST} [data-hf="close"]`).click();
    await settle(page);
    expect(await caret(page)).toEqual(before);
    expect(Math.abs(await top() - view)).toBeLessThan(2);
    await expect(page.locator('[data-hf-editing]')).toHaveCount(0);
  }
});

for (const marks of [false, true]) {
  test(`below a footer's line, a click in the room of a tab takes the caret to the tab's nearer side, as in Word${marks ? ', formatting marks shown' : ''}`, async ({ page }) => {
    await open(page, ONE());
    if (marks) await page.evaluate(() => document.querySelector('#hm-host .page-box')!.parentElement!.classList.add('docx-show-marks'));
    for (const below of [true, false]) for (const [tab, side, want] of [
      [0, 0.2, 'Loan AgreementX\t\tPage 1 of 4'], [0, 0.8, 'Loan Agreement\tX\tPage 1 of 4'], [1, 0.2, 'Loan Agreement\tX\tPage 1 of 4'], [1, 0.8, 'Loan Agreement\t\tXPage 1 of 4'],
    ] as const) {
      await exec(page, 'goToHeaderFooter', { which: 'footer', page: 1 });
      await settle(page);
      const at = await page.evaluate(([tab, side, below]) => {
        const box = document.querySelector<HTMLElement>('#hm-host .page-box')!;
        box.scrollIntoView({ block: 'end' });
        const r = box.querySelectorAll('.page-footer [data-docx-tab]')[tab as number].getBoundingClientRect(), p = box.querySelector('.page-footer p')!.getBoundingClientRect();
        return { x: r.left + r.width * (side as number), y: below ? box.getBoundingClientRect().bottom - 12 : (p.top + p.bottom) / 2 };
      }, [tab, side, below] as const);
      await page.mouse.click(at.x, at.y);
      await settle(page);
      await page.keyboard.type('X');
      const read = () => page.evaluate(() => {
        const copy = document.querySelector('#hm-host .page-box .page-footer p')!.cloneNode(true) as HTMLElement;
        copy.querySelectorAll('[data-docx-tab]').forEach((t) => { t.textContent = '\t'; });
        return copy.textContent!.replace(/[\u200e\u200f]/g, '');
      });
      expect(await read(), `${below ? 'below' : 'on'} the line, tab ${tab} at ${side}`).toBe(want);
      // (Backspace takes the letter alone, both tabs kept)
      await page.keyboard.press('Backspace');
      expect(await read()).toBe('Loan Agreement\t\tPage 1 of 4');
      await page.keyboard.press('Escape');
      await settle(page);
    }
  });
}

for (const where of ['footer', 'body'] as const) {
  test(`arrow keys over two tabs, typing at each stop, in a ${where}: the text goes where the caret is, the tabs kept`, async ({ page }) => {
    await open(page, where === 'footer' ? docx(text('LOAN AGREEMENT', 1, 5) + sect(footerRef()), [P(T('Ab') + TAB + TAB + T('Cd'), STYLE)])
      : docx(P(T('Ab') + TAB + TAB + T('Cd')) + sect()));
    if (where === 'footer') await exec(page, 'goToHeaderFooter', { which: 'footer', page: 1 });
    else await page.locator(`${HOST} .page-content [data-anchor][contenteditable="true"]`).first().click();
    await settle(page);
    const read = () => page.evaluate(() => {
      const copy = document.activeElement!.cloneNode(true) as HTMLElement;
      copy.querySelectorAll('[data-docx-tab]').forEach((t) => { t.textContent = '\t'; });
      return copy.textContent!.replace(/[\u200e\u200f]/g, '');
    });
    for (const [steps, want] of [[2, 'AbX\t\tCd'], [3, 'Ab\tX\tCd'], [4, 'Ab\t\tXCd'], [5, 'Ab\t\tCXd']] as const) {
      await page.keyboard.press('Home');
      for (let i = 0; i < steps; i++) await page.keyboard.press('ArrowRight');
      await page.keyboard.type('X');
      expect(await read(), `${steps} steps from the start`).toBe(want);
      await page.keyboard.press('Backspace');
      expect(await read()).toBe('Ab\t\tCd');
      await settle(page);
    }
  });
}

test('Esc from a footer far below the line the caret was on: the view goes back to that line', async ({ page }) => {
  await open(page, ONE());
  await page.locator(`${HOST} .page-content [data-anchor][contenteditable="true"]`).first().click();
  const at = await foot(page, 0, 40);
  await page.mouse.dblclick(at.x, at.y);
  await settle(page);
  expect(await caret(page)).toMatchObject({ story: 'footer', page: 1 });
  await exec(page, 'closeHeaderFooter', {});
  await settle(page);
  expect(await caret(page)).toMatchObject({ story: 'body', page: 1 });
  await expect(page.locator(`${HOST} .page-content [data-anchor][contenteditable="true"]`).first()).toBeInViewport();
});

test('a footer opened by a click on another page: closing it stays on that page', async ({ page }) => {
  await open(page, ONE());
  await page.locator(`${HOST} .page-content [data-anchor][contenteditable="true"]`).first().click();
  const line = await page.evaluate(() => {
    const box = document.querySelectorAll<HTMLElement>('#hm-host .page-box')[1];
    box.scrollIntoView({ block: 'end' });
    const r = box.querySelector('.page-footer p')!.getBoundingClientRect();
    return { x: r.left + 20, y: r.top + r.height / 2 };
  });
  await page.mouse.click(line.x, line.y);
  await settle(page);
  expect(await caret(page)).toMatchObject({ story: 'footer', page: 2 });
  await page.keyboard.press('Escape');
  await settle(page);
  expect(await caret(page)).toMatchObject({ story: 'body', page: 2 });
});

test('Different first page, ticked in the first page\'s footer, stays in it: the first-page footer; and back', async ({ page }) => {
  await open(page, ONE());
  await exec(page, 'goToHeaderFooter', { which: 'footer', page: 1 });
  await settle(page);
  await page.keyboard.press('Home');
  await page.keyboard.type('X ');
  await page.locator(`${HOST} [data-dxr="hfFirst"]`).click();
  await settle(page);
  expect(await caret(page)).toMatchObject({ story: 'footer', page: 1, text: '' });
  await expect(page.locator(`${HOST} .page-footer[data-hf-active]`)).toHaveAttribute('data-hf-label', 'First Page Footer');
  await page.keyboard.type('Cover');
  await page.locator(`${HOST} [data-dxr="hfFirst"]`).click();
  await settle(page);
  // what was typed just before the first tick was kept
  expect((await caret(page))!.text).toContain('X Loan Agreement');
  await page.locator(`${HOST} [data-dxr="hfFirst"]`).click();
  await settle(page);
  expect((await caret(page))!.text).toBe('Cover');
});

test('Same as previous section: cleared, the exhibit gets a footer of its own; ticked, the agreement\'s shows again', async ({ page }) => {
  await open(page, SECTIONS());
  await exec(page, 'goToHeaderFooter', { which: 'footer', page: 1 });
  await settle(page);
  const active = page.locator(`${HOST} .page-footer[data-hf-active]`), box = page.locator(`${HOST} [data-dxr="hfSame"]`);
  await expect(active).toHaveAttribute('data-hf-label', 'Footer, Section 1');
  await expect(box).toBeDisabled();
  await exec(page, 'goToHeaderFooter', { which: 'footer', page: 2 });
  await settle(page);
  await expect(active).toHaveAttribute('data-hf-label', 'Footer, Section 2');
  await expect(active).toHaveAttribute('data-hf-same', 'Same as Previous Section');
  await expect(box).toBeChecked();
  await box.click();
  await settle(page);
  expect(await caret(page)).toMatchObject({ story: 'footer', page: 2 });
  await expect(active).not.toHaveAttribute('data-hf-same', /./);
  await page.keyboard.press('Home');
  await page.keyboard.type('Exhibit A, ');
  await page.keyboard.press('Escape');
  await settle(page);
  // the exhibit and the section after it, which follows it; the agreement as it was
  const own = await footers(page);
  expect(own.map((f) => f!.startsWith('Exhibit A, '))).toEqual([false, true, true]);
  await exec(page, 'goToHeaderFooter', { which: 'footer', page: 2 });
  await settle(page);
  await expect(box).not.toBeChecked();
  await box.click();
  await settle(page);
  expect((await footers(page)).every((f) => f!.startsWith('Loan Agreement'))).toBe(true);
  await page.evaluate(() => (window as any).__ribbon.editor.undo());
  await settle(page);
  expect((await footers(page)).map((f) => f!.startsWith('Exhibit A, '))).toEqual([false, true, true]);
});

test('the first footer of a document of several sections is made in the first one: every section shows it', async ({ page }) => {
  await open(page, docx(text('LOAN AGREEMENT', 1, 5) + P('', sect()) + text('EXHIBIT A', 6, 9) + sect()));
  const at = await foot(page, 1);
  await page.mouse.dblclick(at.x, at.y);
  await settle(page);
  expect(await caret(page)).toMatchObject({ story: 'footer', page: 2 });
  await page.keyboard.type('Everywhere');
  await page.keyboard.press('Escape');
  await settle(page);
  expect(await footers(page)).toEqual(['Everywhere', 'Everywhere']);
});

test('the right-click menu: what it is told over a closed, an open and an empty footer, and elsewhere', async ({ page }) => {
  await open(page, SECTIONS());
  const at = await foot(page, 1);
  await page.locator(`${HOST} .page-content [data-anchor][contenteditable="true"]`).first().evaluate((b: HTMLElement) => b.focus({ preventScroll: true }));
  const before = await caret(page);
  // a right click opens nothing by itself, and leaves the caret
  await page.mouse.click(at.x, at.y, { button: 'right' });
  await settle(page);
  expect(await caret(page)).toEqual(before);
  expect(await menu(page, at)).toMatchObject({ which: 'footer', page: 2, open: false, empty: false });
  await exec(page, 'goToHeaderFooter', { which: 'footer', page: 2 });
  await settle(page);
  expect(await menu(page, at)).toEqual({ which: 'footer', page: 2, open: true, empty: false, firstPage: false, oddEven: false,
    sameAsPrevious: true, hasPrevious: true, tracking: false });
  // (its margin under the line too)
  expect(await menu(page, await foot(page, 1, 6))).toMatchObject({ which: 'footer', page: 2, open: true });
  await page.keyboard.press('Escape');
  await settle(page);
  // (opened and closed since: closed to a right click as before)
  const line = await page.evaluate(() => {
    const box = document.querySelectorAll('#hm-host .page-box')[1];
    box.scrollIntoView({ block: 'end' });
    const r = box.querySelector('.page-footer p')!.getBoundingClientRect();
    return { x: r.left + 20, y: r.top + r.height / 2 };
  });
  await page.mouse.click(line.x, line.y, { button: 'right' });
  await settle(page);
  expect(await caret(page)).toMatchObject({ story: 'body' });
  expect(await menu(page, line)).toMatchObject({ which: 'footer', page: 2, open: false });
  const body = await page.evaluate(() => {
    const r = document.querySelectorAll('#hm-host .page-box')[1].querySelector('.page-content [data-anchor]')!.getBoundingClientRect();
    return { x: r.left + 20, y: r.top + r.height / 2 };
  });
  expect(await menu(page, body)).toBeNull();
  const top = await page.evaluate(() => {
    const box = document.querySelectorAll<HTMLElement>('#hm-host .page-box')[1];
    box.querySelector('.page-content [data-anchor]')!.scrollIntoView({ block: 'center' });
    const r = box.getBoundingClientRect();
    return { x: r.left + r.width / 2, y: r.top + 40 };
  });
  expect(await menu(page, top)).toMatchObject({ which: 'header', page: 2, open: false, empty: true });
});

test('Page X of Y and the number of pages go in at the caret, the rest of the footer kept', async ({ page }) => {
  await open(page, docx(text('LOAN AGREEMENT', 1, 60) + sect(footerRef()), [P(T('Draft, end'))]));
  await exec(page, 'goToHeaderFooter', { which: 'footer', page: 1 });
  await settle(page);
  await page.keyboard.press('Home');
  for (let i = 0; i < 7; i++) await page.keyboard.press('ArrowRight');
  await exec(page, 'pageNumber', { position: 'current', field: 'pageOfTotal' });
  await settle(page);
  const pages = (await footers(page)).length;
  expect((await footers(page))[0]).toBe(`Draft, Page 1 of ${pages}end`);
  await page.keyboard.type('; ');
  await exec(page, 'pageNumber', { position: 'current', field: 'totalPages' });
  await settle(page);
  await page.keyboard.press('Escape');
  await settle(page);
  expect((await footers(page))[1]).toBe(`Draft, Page 2 of ${pages}; ${pages}end`);
  await page.evaluate(() => { const e = (window as any).__ribbon.editor; for (let i = 0; i < 3; i++) e.undo(); });
  await settle(page);
  expect((await footers(page))[0]).toBe('Draft, end');
});

for (const [where, above] of [['', ''], [', below a line break', T('Made-up file 12') + '<w:r><w:br/></w:r>']] as const) test(`the text after a footer's right tab stays on its line where this browser draws it wider than the tab allows${where}`, async ({ page }) => {
  const font = (t: string, f: string) => `<w:r><w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}"/></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
  const variants = [T('Page ') + F('PAGE') + T(' of ') + F('NUMPAGES', '4'), F('PAGE'), font('illicit filing list', 'Courier New'), font('WWW MMM', 'Arial Black')];
  const body = variants.map((_, i) => text(`PART ${i + 1}`, 1, 3) + (i + 1 < variants.length ? P('', sect(footerRef(i + 1))) : '')).join('');
  await open(page, docx(body + sect(footerRef(variants.length)), variants.map((v) => P(above + T('Loan Agreement') + TAB + TAB + v, STYLE))));
  const lines = () => page.evaluate(() => Array.from(document.querySelectorAll<HTMLElement>('#hm-host .page-footer p')).map((p) => {
    const box = p.getBoundingClientRect(), scale = box.width / p.offsetWidth, tab = p.querySelectorAll<HTMLElement>('[data-docx-tab]')[1];
    const range = document.createRange();
    range.setStartAfter(tab);
    range.setEndAfter(p.lastChild!);
    const rects = Array.from(range.getClientRects()).filter((r) => r.width > 0);
    return { oneLine: rects.every((r) => r.left >= tab.getBoundingClientRect().right - 1), inside: Math.max(...rects.map((r) => r.right)) <= box.right + 0.1,
      closed: parseFloat(tab.dataset.docxTabWidth!) * 96 - tab.getBoundingClientRect().width / scale > 0.4 };
  }));
  // (the engine of this page has no font files: it takes Calibri for wider than it is, the last two for narrower)
  const kept = [false, false, true, true].map((closed) => ({ oneLine: true, inside: true, closed }));
  expect(await lines()).toEqual(kept);
  for (const n of [3, 4]) {
    await exec(page, 'goToHeaderFooter', { which: 'footer', page: n });
    await settle(page);
    expect(await lines()).toEqual(kept);
  }
});
