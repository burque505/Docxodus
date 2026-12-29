import { test, expect, type Page } from '@playwright/test';
import { BR, caretBefore, CENTER_RIGHT, click, mount, NUM, P, press, RIGHT, saved, show, shown, T, TAB } from './fork-tab-layouts.js';

/**
 * Selecting, deleting, cutting and typing over text with tabs, against what the text itself becomes. A tab is an empty box
 * in a layout box that holds the text before it too, and the browser's own keys go wrong there: Shift+Right needed two
 * presses for a tab, a cut left it out of the clipboard, and a deletion put a line break in the place of a tab or of all the
 * text before one, moved the tab to the paragraph's end, or took the line break at the end of the line. All of it was saved.
 */

test.describe.configure({ mode: 'parallel' });
test.use({ permissions: ['clipboard-read', 'clipboard-write'] });

const B = '<w:b/>';
const LINES: Record<string, { body: string; text: string; bold?: string }> = {
  'left tabs': { body: P(T('Ab') + TAB + T('Cd', B) + TAB + T('Ef')), text: 'Ab→Cd→Ef', bold: '...bb...' },
  'bold first': { body: P(T('Ab', B) + TAB + T('Cd') + TAB + T('Ef', B)), text: 'Ab→Cd→Ef', bold: 'bb....bb' },
  'a center and a right tab': { body: P(T('Ab') + TAB + TAB + T('Ef', B), CENTER_RIGHT), text: 'Ab→→Ef', bold: '....bb' },
  'a right tab': { body: P(T('Ab') + TAB + T('Ef'), RIGHT), text: 'Ab→Ef' },
  'a list item': { body: P(T('Ab') + TAB + T('Ef', B), NUM(1)), text: 'Ab→Ef', bold: '...bb' },
  'a line break': { body: P(T('Ab') + TAB + T('Cd') + BR + T('Ef') + TAB + T('Gh')), text: 'Ab→Cd⏎Ef→Gh' },
  'a tab first and last': { body: P(TAB + T('Cd') + TAB), text: '→Cd→' },
};
const TRACKED = { trackedChanges: 1, revisionAuthor: 'Me' };

/** What is wrong with the paragraph, on the page and as saved, when its text should be `want`. */
async function wrong(page: Page, want: string, bold: string | null, tracked: boolean): Promise<string> {
  const onPage = (await shown(page)).replace(/^1\.→ /, '').replace('|', '');
  const { paragraphs, whole } = await saved(page);
  const text = paragraphs[0]?.text.replace(/^#/, '');
  // (a tab has no weight to see; the page ends an empty line with a break of its own)
  const letters = (weights: string) => Array.from(weights).map((c, i) => (want[i] === '→' ? '_' : c)).join('');
  if (paragraphs.length !== 1 || !whole || text !== want) return `saved ${text} (${paragraphs.length})`;
  if (bold !== null && letters(paragraphs[0].bold) !== letters(bold)) return `bold ${paragraphs[0].bold}, not ${bold}`;
  return tracked || onPage === want || onPage === `${want}⏎` ? '' : `on the page ${onPage}`;
}

for (const [line, { body, text, bold }] of Object.entries(LINES)) {
  const KEYS: Record<string, string[]> = { Delete: ['Delete'], Backspace: ['Backspace'], 'a cut': ['Control+x'], typing: ['X', 'Y'], 'Delete, then typing': ['Delete', 'X'] };
  for (const [what, keys] of Object.entries(KEYS)) for (const tracked of [false, true]) {
    test(`every selection with ${line}: ${what}${tracked ? ', tracked' : ''}`, async ({ page }) => {
      test.setTimeout(120000);
      await mount(page, tracked ? TRACKED : {});
      const faults: string[] = [], typed = keys.filter((key) => key.length === 1).join('');
      for (let from = 0; from < text.length; from++) for (let to = from + 1; to <= text.length; to++) {
        const back = (from + to) % 2 === 1;    // (half of them from their end)
        await show(page, body);
        await caretBefore(page);
        await press(page, 'ArrowRight', ...Array(back ? to : from).fill('ArrowRight'), ...Array(to - from).fill(back ? 'Shift+ArrowLeft' : 'Shift+ArrowRight'), ...keys);
        const weights = bold ?? '.'.repeat(text.length);
        const fault = await wrong(page, text.slice(0, from) + typed + text.slice(to),
          what === 'Delete, then typing' ? null : weights.slice(0, from) + weights[from].repeat(typed.length) + weights.slice(to), tracked);
        if (fault) faults.push(`${text.slice(0, from)}[${text.slice(from, to)}]${text.slice(to)}: ${fault}`);
      }
      expect(faults).toEqual([]);
    });
  }
  // The keys at every place, with no selection.
  const PLACES: Record<string, (at: number) => [string[], string] | null> = {
    Backspace: (at) => at < 1 ? null : [['Backspace'], text.slice(0, at - 1) + text.slice(at)],
    'Backspace twice': (at) => at < 2 ? null : [['Backspace', 'Backspace'], text.slice(0, at - 2) + text.slice(at)],
    'Backspace three times, then a letter': (at) => at < 3 ? null : [['Backspace', 'Backspace', 'Backspace', 'X'], `${text.slice(0, at - 3)}X${text.slice(at)}`],
    Delete: (at) => at + 1 > text.length ? null : [['Delete'], text.slice(0, at) + text.slice(at + 1)],
    'Delete twice': (at) => at + 2 > text.length ? null : [['Delete', 'Delete'], text.slice(0, at) + text.slice(at + 2)],
    'Delete three times, then a letter': (at) => at + 3 > text.length ? null : [['Delete', 'Delete', 'Delete', 'X'], `${text.slice(0, at)}X${text.slice(at + 3)}`],
    'a letter': (at) => [['X'], `${text.slice(0, at)}X${text.slice(at)}`],
  };
  for (const tracked of [false, true]) test(`every place with ${line}${tracked ? ', tracked' : ''}`, async ({ page }) => {
    test.setTimeout(120000);
    await mount(page, tracked ? TRACKED : {});
    const faults: string[] = [];
    for (const [what, keysAt] of Object.entries(PLACES)) for (let at = 0; at <= text.length; at++) {
      const step = keysAt(at);
      if (!step) continue;
      await show(page, body);
      await caretBefore(page);
      await press(page, 'ArrowRight', ...Array(at).fill('ArrowRight'), ...step[0]);
      const fault = await wrong(page, step[1], null, tracked);
      if (fault) faults.push(`${what} at ${text.slice(0, at)}|${text.slice(at)}: ${fault}`);
    }
    expect(faults).toEqual([]);
  });
}

// A tab is a word of its own, as in Word. Each place of "Ab→Cd→Ef" with what the keys make of it.
const WORDS: Record<string, { keys: string[]; want: string[] }> = {
  'Ctrl+Right': { keys: ['Control+ArrowRight', 'X'], want: ['AbX→Cd→Ef', 'AbX→Cd→Ef', 'Ab→XCd→Ef', 'Ab→CdX→Ef', 'Ab→CdX→Ef', 'Ab→Cd→XEf', 'Ab→Cd→EfX', 'Ab→Cd→EfX'] },
  'Ctrl+Left': { keys: ['Control+ArrowLeft', 'X'], want: ['', 'XAb→Cd→Ef', 'XAb→Cd→Ef', 'AbX→Cd→Ef', 'Ab→XCd→Ef', 'Ab→XCd→Ef', 'Ab→CdX→Ef', 'Ab→Cd→XEf', 'Ab→Cd→XEf'] },
  'Ctrl+Shift+Right and Delete': { keys: ['Control+Shift+ArrowRight', 'Delete'], want: ['→Cd→Ef', 'A→Cd→Ef', 'AbCd→Ef', 'Ab→→Ef', 'Ab→C→Ef', 'Ab→CdEf', 'Ab→Cd→', 'Ab→Cd→E'] },
  'Ctrl+Shift+Left and Delete': { keys: ['Control+Shift+ArrowLeft', 'Delete'], want: ['', 'b→Cd→Ef', '→Cd→Ef', 'AbCd→Ef', 'Ab→d→Ef', 'Ab→→Ef', 'Ab→CdEf', 'Ab→Cd→f', 'Ab→Cd→'] },
  'Ctrl+Backspace': { keys: ['Control+Backspace'], want: ['', 'b→Cd→Ef', '→Cd→Ef', 'AbCd→Ef', 'Ab→d→Ef', 'Ab→→Ef', 'Ab→CdEf', 'Ab→Cd→f', 'Ab→Cd→'] },
  'Ctrl+Delete': { keys: ['Control+Delete'], want: ['→Cd→Ef', 'A→Cd→Ef', 'AbCd→Ef', 'Ab→→Ef', 'Ab→C→Ef', 'Ab→CdEf', 'Ab→Cd→', 'Ab→Cd→E'] },
};
for (const [what, { keys, want }] of Object.entries(WORDS)) test(`by words among tabs: ${what}`, async ({ page }) => {
  await mount(page);
  const got: string[] = [];
  for (let at = 0; at < want.length; at++) {
    if (!want[at]) { got.push(''); continue; }
    await show(page, LINES['left tabs'].body);
    await caretBefore(page);
    await press(page, 'ArrowRight', ...Array(at).fill('ArrowRight'), ...keys);
    got.push((await saved(page)).paragraphs[0].text);
  }
  expect(got).toEqual(want);
});

test.describe('cut and paste back', () => {
  const CUTS: Record<string, { body: string; from: number; steps: number; clip: string; text: string }> = {
    'text with a tab in it': { body: P(T('Rent:') + TAB + T('due monthly')), from: 0, steps: 9, clip: 'Rent:\tdue', text: 'Rent:→due monthly' },
    'a tab alone': { body: P(T('Rent:') + TAB + T('due monthly')), from: 5, steps: 1, clip: '\t', text: 'Rent:→due monthly' },
    'a center and a right tab': { body: P(T('Alder ') + T('Creek', B) + TAB + TAB + T('Maple'), CENTER_RIGHT), from: 6, steps: 9, clip: 'Creek\t\tMa', text: 'Alder Creek→→Maple' },
    'a list item': { body: P(T('Rent:') + TAB + T('due monthly'), NUM(1)), from: 2, steps: 5, clip: 'nt:\td', text: '#Rent:→due monthly' },
  };
  for (const [what, { body, from, steps, clip, text }] of Object.entries(CUTS)) for (const tracked of [false, true]) {
    test(`${what} comes back whole${tracked ? ', tracked' : ''}`, async ({ page }) => {
      await mount(page, tracked ? TRACKED : {});
      await show(page, body);
      await caretBefore(page);
      await press(page, 'ArrowRight', ...Array(from).fill('ArrowRight'), ...Array(steps).fill('Shift+ArrowRight'), 'Control+x');
      expect(await page.evaluate(() => navigator.clipboard.readText())).toBe(clip);
      const at = from + (text.startsWith('#') ? 1 : 0), left = text.slice(0, at) + text.slice(at + steps);
      expect((await saved(page)).paragraphs.map((p) => p.text)).toEqual([left]);
      await press(page, 'Control+v');
      await expect.poll(async () => (await saved(page)).paragraphs.map((p) => p.text)).toEqual([text]);
      await press(page, 'Control+z');
      await expect.poll(async () => (await saved(page)).paragraphs.map((p) => p.text)).toEqual([left]);
      await press(page, 'Control+z');
      await expect.poll(async () => (await saved(page)).paragraphs.map((p) => p.text)).toEqual([text]);
    });
  }
});

test('two tabs selected with the mouse are deleted, and nothing else', async ({ page }) => {
  await mount(page);
  await show(page, P(T('Rent:') + TAB + TAB + T('due monthly')));
  const spot = await page.evaluate(() => {
    const p = Array.from(document.querySelectorAll<HTMLElement>('#h p[contenteditable="true"]')).find((e) => /Rent/.test(e.textContent!))!;
    const box = (word: string) => {
      const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
      for (let t = w.nextNode() as Text | null; t; t = w.nextNode() as Text | null) {
        const i = t.data.indexOf(word), r = document.createRange();
        if (i >= 0) { r.setStart(t, i); r.setEnd(t, i + word.length); return r.getBoundingClientRect(); }
      }
      throw new Error(word);
    };
    const a = box('Rent:'), b = box('due');
    return { x: a.right, to: b.left + 1, y: a.top + a.height / 2 };
  });
  await page.mouse.move(spot.x, spot.y);
  await page.mouse.down();
  await page.mouse.move((spot.x + spot.to) / 2, spot.y);
  await page.mouse.move(spot.to, spot.y);
  await page.waitForTimeout(100);
  await page.mouse.up();
  await press(page, 'Delete');
  expect((await saved(page)).paragraphs.map((p) => p.text)).toEqual(['Rent:due monthly']);
});

test('the room of a deleted tab closes', async ({ page }) => {
  await mount(page);
  await show(page, P(T('Rent:') + TAB + T('due monthly'), '<w:tabs><w:tab w:val="left" w:pos="5000"/></w:tabs>'));
  await click(page, 'due');
  await press(page, 'Backspace');
  await expect.poll(() => page.evaluate(() => {
    const p = Array.from(document.querySelectorAll<HTMLElement>('#h p[contenteditable="true"]')).find((e) => /Rent/.test(e.textContent!))!;
    const r = document.createRange(), w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let last: Text | null = null;
    for (let t = w.nextNode() as Text | null; t; t = w.nextNode() as Text | null) if (t.data.trim()) last = t;
    r.selectNode(last!);
    return r.getBoundingClientRect().right - p.getBoundingClientRect().left;
  }), { timeout: 5000 }).toBeLessThan(150);
});
