import { test, expect } from '@playwright/test';
import { CELL, click, mount, NUM, P, press, saved, show, shown, T, TAB, TABLE } from './fork-tab-layouts.js';

/**
 * Home in a numbered or bulleted paragraph goes after its number, as in Word, and so do the other keys that go to a line's
 * start. The browser put the caret before the number: what was typed showed before it, Delete took the number off the page
 * and no letter, and Shift+End selected nothing, so text typed next did not replace the line.
 */

test.describe.configure({ mode: 'parallel' });

const LONG = Array.from({ length: 60 }, (_, i) => `word${i}`).join(' ');
const ITEMS: Record<string, { body: string; before?: string; number: string; rest?: string }> = {
  'a numbered paragraph': { body: P(T('Interest accrues daily.'), NUM(1)), number: '1.→ ' },
  'a bulleted paragraph': { body: P(T('Interest accrues daily.'), NUM(2)), number: '•→ ' },
  'a second level': { body: P(T('First.'), NUM(1)) + P(T('Interest accrues daily.'), NUM(1, 1)), before: '1.→ First. ¶ ', number: '(a)→ ' },
  'a numbered paragraph in a cell': { body: TABLE([CELL(P(T('Interest accrues daily.'), NUM(1)))]), number: '1.→ ' },
  'a numbered paragraph with a tab': { body: P(T('Interest accrues daily.') + TAB + T('end'), NUM(1)), number: '1.→ ', rest: '→end' },
  'a plain paragraph': { body: P(T('Interest accrues daily.')), number: '' },
};
/** The keys, pressed with the caret in "accrues", and the text after them, `|` at the caret. */
const KEYS: Record<string, { keys: string[]; want: string; line?: true }> = {
  Home: { keys: ['Home'], want: '|Interest accrues daily.' },
  'Home, a letter': { keys: ['Home', 'x'], want: 'x|Interest accrues daily.' },
  'Home, Delete': { keys: ['Home', 'Delete'], want: '|nterest accrues daily.' },
  'Home, Right, Left, a letter': { keys: ['Home', 'ArrowRight', 'ArrowLeft', 'x'], want: 'x|Interest accrues daily.' },
  'Home, Shift+Right, a letter': { keys: ['Home', 'Shift+ArrowRight', 'x'], want: 'x|nterest accrues daily.' },
  'Home, Shift+End, a letter': { keys: ['Home', 'Shift+End', 'x'], want: 'x|', line: true },
  'Shift+Home, a letter': { keys: ['Shift+Home', 'x'], want: 'x|rues daily.' },
  'Shift+Home, Delete': { keys: ['Shift+Home', 'Delete'], want: '|rues daily.' },
};
for (const paginated of [true, false]) for (const [item, { body, before = '', number, rest = '' }] of Object.entries(ITEMS)) {
  test(`${item}, ${paginated ? 'page view' : 'continuous view'}`, async ({ page }) => {
    await mount(page);
    const got: Record<string, string> = {}, want: Record<string, string> = {};
    for (const [what, step] of Object.entries(KEYS)) {
      await show(page, body, paginated);
      await click(page, 'accrues', 3);
      await press(page, ...step.keys);
      const text = step.line ? step.want : step.want + rest;
      got[what] = `${await shown(page)} / ${(await saved(page)).paragraphs.map((p) => p.text).join(' ¶ ')}`;
      want[what] = `${before}${number}${text} / ${before ? '#First. ¶ ' : ''}${number ? '#' : ''}${text.replace('|', '')}`;
    }
    expect(got).toEqual(want);
  });
}

test('Home and Shift+End take each line of a long item', async ({ page }) => {
  await mount(page);
  await show(page, P(T(LONG), NUM(1)));
  await click(page, 'word3', 3);
  await press(page, 'Home', 'Shift+End');
  const line = () => page.evaluate(() => getSelection()!.toString().trim());
  const first = await line();
  expect(LONG.startsWith(first) && first.length > 40).toBe(true);
  await click(page, 'word25', 3);
  await press(page, 'Home', 'Shift+End');
  const later = await line();
  expect(later.length).toBeGreaterThan(40);
  expect(later).toContain('word25');
  expect(LONG.indexOf(later)).toBeGreaterThan(first.length);
});

test('Left at the start of an item goes to the paragraph before, and Shift+Left selects into it', async ({ page }) => {
  await mount(page);
  await show(page, P(T('First.'), NUM(1)) + P(T('Interest') + TAB + T('accrues'), NUM(1)));
  await click(page, 'Interest', 3);
  await press(page, 'Home', 'ArrowLeft', 'x');
  expect((await saved(page)).paragraphs.map((p) => p.text)).toEqual(['#First.x', '#Interest→accrues']);
  await click(page, 'Interest', 3);
  await press(page, 'Home', 'Shift+ArrowLeft', 'Shift+ArrowLeft', 'Delete');
  expect((await saved(page)).paragraphs.map((p) => p.text)).toEqual(['#First.Interest→accrues']);
});

test('a click beside the number puts the caret at the start of the text', async ({ page }) => {
  await mount(page);
  await show(page, P(T('Interest accrues daily.'), NUM(1)));
  const spot = await page.evaluate(() => {
    const p = Array.from(document.querySelectorAll<HTMLElement>('#h p[contenteditable="true"]')).find((e) => /Interest/.test(e.textContent!))!;
    const b = p.getBoundingClientRect(), number = p.querySelector('[data-list-marker]')!.getBoundingClientRect();
    return { x: (b.left + number.left) / 2, y: b.top + b.height / 2 };
  });
  await page.mouse.click(spot.x, spot.y);
  await press(page, 'x');
  await expect.poll(() => shown(page)).toBe('1.→ x|Interest accrues daily.');
});
