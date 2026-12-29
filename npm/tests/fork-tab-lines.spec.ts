import { test, expect, type Page } from '@playwright/test';
import { BR, CELL, CENTER_RIGHT, click, mount, P, press, RIGHT, saved, show, T, TAB, TABLE } from './fork-tab-layouts.js';

/**
 * In body text, the text after a right tab ends on its stop and stays on the tab's line, as in Word. The converter sizes a
 * tab from its own measure of the text, and where the browser drew it wider the last word dropped to a line of its own
 * ("Alder Creek LLC, tab, tab, Maple Harbor LLC" in a signature block). Capitals, which the test engine takes for narrower
 * than they are, show it here; the program shows it with a hair's difference.
 */

test.describe.configure({ mode: 'parallel' });

const WIDE = 'WMWM MWMW LLC';
const INS = (runs: string) => `<w:ins w:id="9" w:author="Someone Else" w:date="2026-01-01T00:00:00Z">${runs}</w:ins>`;
const LINES: Record<string, { body: string; lines?: number }> = {
  'a right tab': { body: P(T('Alder Creek LLC') + TAB + T(WIDE), RIGHT) },
  'a center and a right tab': { body: P(T('Alder Creek LLC') + TAB + TAB + T(WIDE), CENTER_RIGHT) },
  'text at the center too': { body: P(T('Alder') + TAB + T('Middle words') + TAB + T(WIDE), CENTER_RIGHT) },
  'text in two runs': { body: P(T('Alder Creek LLC') + TAB + TAB + T('WMWM ', '<w:b/>') + T('MWMW LLC'), CENTER_RIGHT) },
  'a tracked change before the tab': { body: P(T('Alder ') + INS(T('Old ')) + T('Creek LLC') + TAB + T(WIDE), RIGHT) },
  'a second line after Shift+Enter': { body: P(T('First Signer') + TAB + T('Second Signer') + BR + T('Alder Creek LLC') + TAB + T(WIDE), RIGHT), lines: 2 },
  'a heading': { body: P(T('Alder Creek LLC') + TAB + TAB + T(WIDE), `<w:pStyle w:val="Heading1"/>${CENTER_RIGHT}`) },
  'a table cell': { body: TABLE([CELL(P(T('Alder') + TAB + T('mid') + TAB + T(WIDE), '<w:tabs><w:tab w:val="center" w:pos="1000"/><w:tab w:val="right" w:pos="4464"/></w:tabs>'), 4680), CELL(P(T('Other')), 4680)], 4680) },
};

/** How many lines the paragraph with "LLC" takes, and how far its last text ends from the text's right edge. */
const layout = (page: Page) => page.evaluate(() => {
  const p = Array.from(document.querySelectorAll<HTMLElement>('#h [data-anchor][contenteditable="true"]')).find((e) => /LLC/.test(e.textContent!))!;
  const tops: number[] = [], w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  let right = 0;
  for (let t = w.nextNode() as Text | null; t; t = w.nextNode() as Text | null) {
    if (!t.data.replace(/[\u200e\u200f]/g, '').trim()) continue;
    const r = document.createRange();
    r.setStart(t, t.data.length - t.data.trimStart().length); r.setEnd(t, t.data.trimEnd().length);
    for (const q of Array.from(r.getClientRects())) {
      const middle = (q.top + q.bottom) / 2;
      if (q.width > 0 && !tops.some((top) => Math.abs(top - middle) < 5)) tops.push(middle);
      right = q.right;
    }
  }
  return { lines: tops.length, short: Math.round(p.getBoundingClientRect().right - right) };
});

for (const paginated of [true, false]) for (const [line, { body, lines = 1 }] of Object.entries(LINES)) {
  test(`${line}, ${paginated ? 'page view' : 'continuous view'}`, async ({ page }) => {
    await mount(page);
    await show(page, body, paginated);
    expect(await layout(page)).toEqual({ lines, short: expect.any(Number) });
    const { short } = await layout(page);
    expect(short).toBeGreaterThanOrEqual(0);
    expect(short).toBeLessThanOrEqual(1);
  });
}

for (const paginated of [true, false]) test(`stays on its line while typed, ${paginated ? 'page view' : 'continuous view'}`, async ({ page }) => {
  await mount(page);
  await show(page, LINES['a center and a right tab'].body, paginated);
  await click(page, 'WMWM', 1);
  await press(page, 'End');
  for (const key of ['W', 'M', 'W', 'Space', 'W', 'M']) {
    await press(page, key);
    expect((await layout(page)).lines, `after ${key}`).toBe(1);
  }
  await click(page, 'Alder', 5);
  for (const key of ['W', 'M', 'W', 'M']) {
    await press(page, key);
    expect((await layout(page)).lines, `before the tabs, after ${key}`).toBe(1);
  }
  await page.waitForTimeout(1300);
  expect((await layout(page)).lines).toBe(1);
  expect((await saved(page)).paragraphs.map((p) => p.text)).toEqual(['AlderWMWM Creek LLC→→WMWM MWMW LLCWMW WM']);
});

test('text too long for the line wraps, as it did', async ({ page }) => {
  await mount(page);
  await show(page, P(T('Alder') + TAB + TAB + T('WMWM MWMW LLC and more words '.repeat(5)), CENTER_RIGHT));
  expect((await layout(page)).lines).toBeGreaterThan(1);
});
