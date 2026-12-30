import { test, expect, type Page } from '@playwright/test';
import { T, TAB, P, NUM, CENTER_RIGHT, CELL, TABLE, mount, show, saved, press } from './fork-tab-layouts';

/**
 * (dAHKxodus fork) A click beside the text: in a side margin, in the gray around the paper, between two paragraphs, beside
 * an indented line or a table. The browser took the caret away there, and what was typed next was lost. As measured in Word,
 * right of a line the caret goes to the line's end, just left of it to its start, and farther left the line is selected.
 * What is typed is compared in the saved document, not only on the page.
 */

test.describe.configure({ mode: 'parallel' });
// (headless Chromium hides the scroll bars, one of which is pressed below)
test.use({ launchOptions: { ...(process.env.DOCXODUS_CHROMIUM_PATH ? { executablePath: process.env.DOCXODUS_CHROMIUM_PATH } : {}), ignoreDefaultArgs: ['--hide-scrollbars'] } });

const LONG = 'Wrapped paragraph: the Lender agrees to make the Loan to the Borrower, and the Borrower agrees to repay the Loan with interest at the rate stated in the Note, in the amounts and on the dates set out in the payment schedule attached to this Agreement as Exhibit A, without setoff.';
const BODY = P(T(LONG)) + P(T('Alder Creek LLC') + TAB + TAB + T('Maple Harbor LLC'), CENTER_RIGHT) + P(T('Numbered item.'), NUM(1)) + P('')
  + P(T('Centered title'), '<w:jc w:val="center"/>') + P(T('Indented line.'), '<w:ind w:left="1440" w:right="1440"/>')
  + P(T('Name:') + TAB + TAB) + P(T('Spaced line.'), '<w:spacing w:after="600"/>') + P(T('Under the gap.'));
const TEXTS = [LONG, 'Alder Creek LLC→→Maple Harbor LLC', '#Numbered item.', '', 'Centered title', 'Indented line.', 'Name:→→', 'Spaced line.', 'Under the gap.'];
const VIEWS = [['page view', true], ['continuous view', false]] as const;
/** The lines clicked beside: their paragraph, and which of its lines. */
const LINES: Record<string, [number, number]> = { 'the first line of a wrapped paragraph': [0, 0], 'its second line': [0, 1], 'its last line': [0, 2],
  'a signature line': [1, 0], 'a numbered line': [2, 0], 'an empty paragraph': [3, 0], 'a centered line': [4, 0], 'an indented line': [5, 0],
  'a line that ends in tabs': [6, 0], 'a line with room under it': [7, 0] };

/** Where paragraph `n`'s lines are on screen, with the offsets each begins and ends at, and the page around them. A second
 *  paragraph's place is read without scrolling to it (`stay`), or the first one's would no longer hold. */
const place = (page: Page, n: number, stay = false) => page.evaluate(([n, stay]) => {
  const blocks = Array.from(document.querySelectorAll<HTMLElement>('#h [data-anchor][contenteditable="true"]')).filter((e) => e.getClientRects().length);
  const block = blocks[(n as number) + 1];
  // (its middle in the middle of the view, clear of the header and footer bar)
  if (!stay) block.scrollIntoView({ block: 'center' });
  const first = blocks[0].getBoundingClientRect(), box = block.getBoundingClientRect();
  const lines: Array<{ y: number; from: number; to: number }> = [];
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
  let at = 0;
  for (let t = walker.nextNode() as Text | null; t; t = walker.nextNode() as Text | null) {
    if (t.parentElement!.closest('[data-list-marker], [data-editor-list-separator]')) continue;
    for (let i = 0; i < t.length; i++) {
      if (/[\u200e\u200f]/.test(t.data[i])) continue;
      const r = document.createRange(); r.setStart(t, i); r.setEnd(t, i + 1);
      const rect = r.getBoundingClientRect(), y = (rect.top + rect.bottom) / 2, line = lines[lines.length - 1];
      if (rect.height > 0 && (!line || y > line.y + 6)) lines.push({ y, from: at, to: at + 1 }); else if (line) line.to = at + 1;
      at++;
    }
  }
  const paper = (block.closest('.page-box') ?? block.closest('.docx-body-flow'))!.getBoundingClientRect();
  return { lines: lines.length ? lines : [{ y: (box.top + box.bottom) / 2, from: 0, to: 0 }], left: first.left, right: first.right, box: { left: box.left, right: box.right, top: box.top, bottom: box.bottom }, paper: { left: paper.left, right: paper.right } };
}, [n, stay] as const);
const open = async (page: Page, paginated: boolean, body = BODY, options = {}) => { await mount(page, options); await show(page, body, paginated); await page.locator('#h [data-anchor][contenteditable="true"]').first().waitFor(); };
/** The document as saved: its paragraphs' texts. */
const texts = async (page: Page) => { const { paragraphs, whole } = await saved(page); expect(whole).toBe(true); return paragraphs.map((p: { text: string }) => p.text); };
const withText = (n: number, text: string) => TEXTS.map((t, i) => i === n ? text : t);
/** What is selected, by its range: the selection's own text stops at the paragraph that has the focus. */
const selected = (page: Page) => page.evaluate(() => { const s = getSelection()!; return s.rangeCount ? s.getRangeAt(0).toString().replace(/[\u200e\u200f]/g, '') : ''; });
/** Text offsets count the characters on the page, which a tab has none of. */
const inText = (n: number, offset: number) => { const list = TEXTS[n].startsWith('#') ? 1 : 0; let k = list; for (let seen = 0; seen < offset; k++) if (TEXTS[n][k] !== '→') seen++; return k; };

for (const [view, paginated] of VIEWS) test.describe(view, () => {
  for (const [name, [n, line]] of Object.entries(LINES)) {
    test(`right of ${name}: typed at its end`, async ({ page }) => {
      await mount(page);
      for (const past of ['just past the text column', 'in the margin', 'in the gray beside the paper']) {
        await show(page, BODY, paginated);
        const at = await place(page, n), { y, to } = at.lines[line];
        await page.mouse.click(past.startsWith('just') ? at.right + 3 : past.includes('margin') ? at.right + 40 : at.paper.right + 15, y);
        await page.keyboard.type('xy');
        const end = line === at.lines.length - 1 ? TEXTS[n].length : inText(n, to);
        expect(await texts(page), past).toEqual(withText(n, TEXTS[n].slice(0, end) + 'xy' + TEXTS[n].slice(end)));
      }
    });
    test(`just left of ${name}: typed at its start`, async ({ page }) => {
      await open(page, paginated);
      const at = await place(page, n), { y, from } = at.lines[line];
      await page.mouse.click(at.left - 4, y);
      await page.keyboard.type('xy');
      expect(await texts(page)).toEqual(withText(n, TEXTS[n].slice(0, inText(n, from)) + 'xy' + TEXTS[n].slice(inText(n, from))));
    });
    test(`in the left margin beside ${name}: the line is selected, and typed over`, async ({ page }) => {
      await open(page, paginated);
      const at = await place(page, n), { y, from, to } = at.lines[line];
      await page.mouse.click(at.left - 40, y);
      const start = inText(n, from), end = line === at.lines.length - 1 ? TEXTS[n].length : inText(n, to);
      expect(await selected(page)).toBe(TEXTS[n].slice(start, end).replace(/→/g, ''));
      await page.keyboard.type('xy');
      expect(await texts(page)).toEqual(withText(n, TEXTS[n].slice(0, start) + 'xy' + TEXTS[n].slice(end)));
    });
  }

  test('beside an indented line, inside the text column: its end and its start', async ({ page }) => {
    await open(page, paginated);
    const at = await place(page, 5);
    await page.mouse.click(at.right - 5, at.lines[0].y);
    await page.keyboard.type('xy');
    await page.mouse.click(at.left + 5, at.lines[0].y);
    await page.keyboard.type('ab');
    expect(await texts(page)).toEqual(withText(5, 'abIndented line.xy'));
  });

  test('between two paragraphs: into the nearer one, under the mouse', async ({ page }) => {
    await open(page, paginated);
    const above = await place(page, 7), under = await place(page, 8, true), gap = under.box.top - above.box.bottom;
    expect(gap).toBeGreaterThan(20);
    await page.mouse.click(above.left + 300, above.box.bottom + gap * 0.3);
    await page.keyboard.type('xy');
    await page.mouse.click(above.left + 300, above.box.bottom + gap * 0.7);
    await page.keyboard.type('ab');
    const all = await texts(page);
    expect([all[7], all[8]]).toEqual(['Spaced line.xy', 'Under the gap.ab']);
  });

  test('right of the tabs that end a line, inside the text column: after the last of them', async ({ page }) => {
    await open(page, paginated);
    const at = await place(page, 6);
    await page.mouse.click(at.right - 5, at.lines[0].y);
    await page.keyboard.type('xy');
    expect(await texts(page)).toEqual(withText(6, 'Name:→→xy'));
  });

  test('at a wrapped line the caret shows at that line\'s end, a trembling hand or not', async ({ page }) => {
    await open(page, paginated);
    for (const tremble of [0, 2]) {
      const at = await place(page, 0), { y, from } = at.lines[1];
      await page.mouse.move(at.right + 30, y);
      await page.mouse.down();
      if (tremble) { await page.mouse.move(at.right + 30 + tremble, y + 1); await page.waitForTimeout(40); }
      await page.mouse.up();
      await page.waitForTimeout(40);
      await press(page, 'Home');
      expect(await page.evaluate(() => { const s = getSelection()!, r = document.createRange(); r.selectNodeContents((s.focusNode as Text).parentElement!.closest('[data-anchor]')!); r.setEnd(s.focusNode!, s.focusOffset); return r.toString().replace(/[\u200e\u200f]/g, '').length; })).toBe(from);
    }
  });

  test('a trembling hand beside a line that ends in tabs: still typed after them', async ({ page }) => {
    await open(page, paginated);
    const at = await place(page, 6);
    await page.mouse.move(at.right + 30, at.lines[0].y);
    await page.mouse.down();
    await page.mouse.move(at.right + 32, at.lines[0].y + 1);
    await page.waitForTimeout(40);
    await page.mouse.up();
    await page.keyboard.type('xy');
    expect(await texts(page)).toEqual(withText(6, 'Name:→→xy'));
  });

  test('typed, deleted to nothing, typed again and undone after a click in the margin', async ({ page }) => {
    await open(page, paginated);
    const at = await place(page, 1);
    await page.mouse.click(at.right + 30, at.lines[0].y);
    await page.keyboard.type(' and Cedar');
    for (let i = 0; i < ' and Cedar'.length; i++) await press(page, 'Backspace');
    await page.waitForTimeout(700);
    await page.keyboard.type('; Elm');
    expect(await texts(page)).toEqual(withText(1, TEXTS[1] + '; Elm'));
    await press(page, 'Enter');
    await page.keyboard.type('By:');
    expect(await texts(page)).toEqual([TEXTS[0], TEXTS[1] + '; Elm', 'By:', ...TEXTS.slice(2)]);
    for (let i = 0; i < 12 && (await texts(page)).join('|') !== TEXTS.join('|'); i++) await press(page, 'Control+z');
    expect(await texts(page)).toEqual(TEXTS);
  });

  test('a double-click in the left margin selects the paragraph, a triple-click the document', async ({ page }) => {
    await open(page, paginated);
    const at = await place(page, 0);
    await page.mouse.dblclick(at.left - 40, at.lines[1].y);
    expect(await selected(page)).toBe(LONG);
    await page.waitForTimeout(600);
    await page.mouse.click(at.left - 40, at.lines[1].y, { clickCount: 3 });
    expect(await selected(page)).toMatch(/^The paragraph before\.Wrapped[^]*The paragraph after\.$/);
  });

  test('drags from and into the margins', async ({ page }) => {
    await open(page, paginated);
    const at = await place(page, 0), signature = await place(page, 1, true), title = await place(page, 4, true), [one, two] = at.lines;
    const drag = async (from: [number, number], to: [number, number]) => {
      await page.mouse.click(title.left + 200, title.lines[0].y);
      await page.mouse.move(...from); await page.mouse.down();
      await page.mouse.move((from[0] + to[0]) / 2, (from[1] + to[1]) / 2, { steps: 3 }); await page.mouse.move(...to, { steps: 3 });
      await page.waitForTimeout(40); await page.mouse.up(); await page.waitForTimeout(40);
      return selected(page);
    };
    const line = (l: { from: number; to: number }) => LONG.slice(l.from, l.to);
    expect(await drag([at.left - 40, one.y], [at.left - 40, two.y]), 'down the left margin: both lines').toBe(line(one) + line(two));
    expect(await drag([at.left - 40, two.y], [at.left - 40, one.y]), 'up the left margin').toBe(line(one) + line(two));
    expect(await drag([at.left - 40, at.lines[2].y], [at.left - 40, signature.lines[0].y]), 'into the next paragraph').toBe(LONG.slice(at.lines[2].from) + 'Alder Creek LLCMaple Harbor LLC');
    expect(await drag([at.right + 30, one.y], [at.right + 30, two.y]), 'down the right margin: from one line end to the next').toBe(line(two));
    expect(await drag([title.left + 312, title.lines[0].y], [at.right + 30, at.lines[2].y]), 'from the text up to a line end in the margin').toMatch(/^Alder Creek LLCMaple Harbor LLC[^]*Numbered item\.Cente/);
  });

  test('Shift+click in the margin takes the selection to the line\'s end', async ({ page }) => {
    await open(page, paginated);
    const at = await place(page, 0), signature = await place(page, 1, true);
    await page.mouse.click(at.left - 4, at.lines[2].y);
    await page.keyboard.down('Shift');
    await page.mouse.click(signature.right + 30, signature.lines[0].y);
    await page.keyboard.up('Shift');
    expect(await selected(page)).toBe(LONG.slice(at.lines[2].from) + 'Alder Creek LLCMaple Harbor LLC');
  });

  test('a right click in the margin leaves the caret and a selection where they are', async ({ page }) => {
    await open(page, paginated);
    const at = await place(page, 0), signature = await place(page, 1, true);
    await page.mouse.click(at.right + 30, signature.lines[0].y);
    await page.mouse.click(at.right + 30, at.lines[0].y, { button: 'right' });
    await page.keyboard.type('xy');
    expect(await texts(page)).toEqual(withText(1, TEXTS[1] + 'xy'));
    await page.mouse.click(at.left - 40, at.lines[0].y);
    await page.mouse.click(at.right + 30, signature.lines[0].y, { button: 'right' });
    expect(await selected(page)).toBe(LONG.slice(0, at.lines[0].to));
  });

  test('beside a table narrower than the text: the end of the row\'s last cell, or the row selected', async ({ page }) => {
    const row = (n: number) => [CELL(P(T(`Row ${n} one`)), 2400), CELL(P(T(`Row ${n} two`)), 2400)];
    const rows = TABLE(row(1), 2400).replace('</w:tbl>', `<w:tr>${row(2).join('')}</w:tr></w:tbl>`);
    await open(page, paginated, rows + P(T('Under the table.')));
    const at = await place(page, 2);    // (row 2, its first cell)
    for (const x of [at.right - 5, at.right + 40]) {
      await page.mouse.click(x, at.lines[0].y);
      await page.keyboard.type('x');
    }
    expect(await texts(page)).toEqual(['Row 1 one', 'Row 1 two', 'Row 2 one', 'Row 2 twoxx', 'Under the table.']);
    await page.mouse.click(at.left - 40, at.lines[0].y);
    expect(await page.evaluate(() => (window as any).__ribbon.editor.cellSelection())).toMatchObject({ rows: [1, 1], columns: [0, 1] });
  });

  test('a press on the scroll bar leaves the caret where it is', async ({ page }) => {
    await open(page, paginated, BODY + Array.from({ length: 70 }, (_, i) => P(T(`Clause ${i + 1}.`))).join(''));
    const at = await place(page, 1);
    await page.mouse.click(at.right + 30, at.lines[0].y);
    const bar = await page.evaluate(() => { let e = document.querySelector<HTMLElement>('#h [data-anchor][contenteditable="true"]')!.parentElement!; while (!(e.scrollHeight > e.clientHeight && /auto|scroll/.test(getComputedStyle(e).overflowY))) e = e.parentElement!; const r = e.getBoundingClientRect(); return { x: r.right - 3, y: r.top + r.height / 2, wide: e.offsetWidth - e.clientWidth }; });
    expect(bar.wide).toBeGreaterThan(4);
    await page.mouse.click(bar.x, bar.y);
    expect(await page.evaluate(() => getSelection()!.focusNode?.parentElement?.closest('[data-anchor]')?.textContent ?? '')).toContain('Maple Harbor');
  });
});

test('beside a paragraph that runs over two pages: the line on the page clicked', async ({ page }) => {
  const clause = Array.from({ length: 40 }, (_, i) => `Sentence ${i + 1} of a long clause that the parties agree to in full.`).join(' ');
  await open(page, true, Array.from({ length: 14 }, () => P(T('Filler.'))).join('') + P(T(clause)));
  await page.locator('#h [data-page-split-rest]').waitFor({ state: 'attached', timeout: 8000 });
  const at = await page.evaluate(() => {
    const rest = document.querySelector<HTMLElement>('#h [data-page-split-rest]')!;
    rest.scrollIntoView({ block: 'center' });
    const box = rest.getBoundingClientRect();
    return { right: box.right, left: box.left, top: box.top };
  });
  await page.mouse.click(at.right + 30, at.top + 28);
  await page.keyboard.type('XY');
  await page.mouse.click(at.left - 40, at.top + 28);
  const line = await selected(page);
  const all = await texts(page), whole = all[all.length - 1];
  expect(whole.replace('XY', '')).toBe(clause);
  // (typed at the end of the line, the letters join the word that begins the next one)
  expect(whole).toContain(line + 'XY');
});

test('in two columns: the line in the column nearest the mouse', async ({ page }) => {
  const clause = (name: string) => Array.from({ length: 6 }, (_, i) => `${name} ${i + 1} of a clause that the parties agree to.`).join(' ');
  const size = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
  const columns = `<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>${size}<w:cols w:num="2" w:space="720"/></w:sectPr></w:pPr></w:p>`;
  await open(page, true, P(T(clause('First'))) + P(T('Short one.')) + P(T(clause('Second'))) + P(T('Short two.')) + columns);
  const spots = await page.evaluate(() => ['Short one.', 'Short two.'].map((t) => { const b = Array.from(document.querySelectorAll('#h [data-anchor][contenteditable="true"]')).find((e) => e.textContent!.includes(t))!.getBoundingClientRect(); return { left: b.left, right: b.right, y: (b.top + b.bottom) / 2 }; }));
  expect(spots[1].left).toBeGreaterThan(spots[0].right);
  await page.mouse.click(spots[0].right + 8, spots[0].y);
  await page.keyboard.type('xy');
  await page.mouse.click(spots[1].right + 30, spots[1].y);
  await page.keyboard.type('xy');
  await page.mouse.click(spots[1].left - 8, spots[1].y);
  await page.keyboard.type('ab');
  const all = await texts(page);
  expect([all[1], all[3]]).toEqual(['Short one.xy', 'abShort two.xy']);
});

test('with a footer open, a click beside the page\'s text leaves the caret in the footer', async ({ page }) => {
  await open(page, true);
  await page.evaluate(() => (window as any).__ribbon.exec('goToHeaderFooter', { which: 'footer', page: 1 }));
  await page.waitForTimeout(150);
  await page.keyboard.type('Foot');
  const at = await place(page, 4);
  await page.mouse.click(at.right + 30, at.lines[0].y);
  await page.mouse.click(at.left - 40, at.lines[0].y);
  await page.keyboard.type('er');
  expect(await page.evaluate(() => document.querySelector('#h .page-footer')!.textContent!.replace(/[\u200e\u200f]/g, ''))).toContain('Footer');
  expect(await texts(page)).toEqual(TEXTS);
});
