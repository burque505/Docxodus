import { test, expect, type Page } from '@playwright/test';
import {
  B, BIND, BOX, C, DATE, docx, clickAt, doubleClickAt, H, HOST, LOCK, NAMES, open, P, pause, place, press, PROMPT, R, save, saved, selected,
  shown, SHOWS, stored, TABLE, type,
} from './content-control-page.js';
import { readZipEntry } from './zip.js';

/**
 * Choosing what a content control shows, as Word 16 has it (measured with real keys on documents like these): a click on a
 * check box or Space in it turns it; Alt+Down, or the arrow button at the end of a list, a combo box or a date control, opens
 * its items or a calendar; each choice is one step for Undo, and a tracked change while changes are tracked. Before, a check
 * box could not be turned at all, nor an item of a list or a day be picked.
 */

test.describe.configure({ mode: 'parallel' });

const NAMES_OF = ['Texas', 'New Mexico', 'Utah', 'Ohio'];
const ITEMS = [...NAMES_OF.map((name) => [name, name.slice(0, 2).toUpperCase()]), ['Choose one', '']]
  .map(([text, value]) => `<w:listItem w:displayText="${text}" w:value="${value}"/>`).join('');
const LIST = `<w:dropDownList>${ITEMS}</w:dropDownList>`, COMBO = `<w:comboBox>${ITEMS}</w:comboBox>`;
const ON = (day: string) => DATE.replace('<w:date>', `<w:date w:fullDate="${day}T00:00:00Z">`);
const CHECKED = BOX.replace('w14:checked w14:val="0"', 'w14:checked w14:val="1"');
const DAY = 'December 30, 2026';

const button = (page: Page) => page.locator('.docx-control-button');
const popup = (page: Page) => page.locator('.docx-control-popup');
const openIt = async (page: Page) => { await press(page, 'Alt+ArrowDown'); await expect(popup(page)).toBeVisible(); };
/** The item marked in the list, or the day in the calendar. */
const marked = (page: Page) => page.evaluate(() => {
  const at = document.querySelector<HTMLElement>('.docx-control-popup:not([hidden]) [aria-selected="true"]');
  return at ? at.dataset.day ?? at.textContent : null;
});
const pick = async (page: Page, ...keys: string[]) => { await openIt(page); for (const key of keys) await press(page, key); await expect(popup(page)).toBeHidden(); };
const pad = (n: number) => String(n).padStart(2, '0');
const today = () => { const now = new Date(); return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`; };
const inWords = (day: string) => new Date(`${day}T12:00:00Z`).toLocaleDateString('en-US', { month: 'long', day: 'numeric', year: 'numeric', timeZone: 'UTC' });
/** How many steps of Undo lead back to `start`; 0 where there is nothing to undo. */
const undone = async (page: Page, start: string) => {
  const version = () => page.evaluate(() => (window as any).__ribbon.editor.version as number);
  for (let steps = 0; ; steps++) {
    const was = await version();
    await page.evaluate(() => (window as any).__ribbon.editor.undo());
    if (await version() === was || steps > 20) return await saved(page) === start ? steps : -1;
  }
};
/** A click on the mark of a check box, in its left or its right half. */
const clickMark = async (page: Page, mark: string, half: 'left' | 'right' = 'left') => {
  const from = await place(page, mark, 0), to = await place(page, mark, 1);
  await page.mouse.click(from.x + (to.x - from.x) * (half === 'left' ? 0.2 : 0.8), from.y);
};

type Act = (page: Page) => Promise<unknown>;
interface Case { of: string; body: string; edits: Record<string, [act: Act, want: string, steps?: number]> }

const CASES: Case[] = [
  {
    of: 'a check box', body: P(R('Paid ') + C(1, R('☐'), BOX, '') + R(' today.')), edits: {
      'a click on its left half, typing beside it': [async (p) => { await clickMark(p, '☐'); await press(p, 'ArrowLeft'); await type(p, 'XY'); }, 'Paid XY‹☒› today.'],
      'a click on its right half, typing beside it': [async (p) => { await clickMark(p, '☐', 'right'); await press(p, 'ArrowRight'); await type(p, 'XY'); }, 'Paid ‹☒›XY today.'],
      'two clicks': [async (p) => { await clickMark(p, '☐'); await p.waitForTimeout(600); await clickMark(p, '☒'); }, 'Paid ‹☐› today.', 2],
      'a double-click turns it twice': [async (p) => { await doubleClickAt(p, '☐', 0); }, 'Paid ‹☐› today.', 2],
      'a click on the space beside it does not': [async (p) => { await clickAt(p, ' today', 0); }, 'Paid ‹☐› today.', 0],
      'a click far right of the line does not': [async (p) => { const at = await place(p, ' today', 6); await p.mouse.click(at.x + 200, at.y); }, 'Paid ‹☐› today.', 0],
      'Space in it': [async (p) => { await clickAt(p, ' today', 0); await press(p, 'Space'); await press(p, 'ArrowLeft'); await type(p, 'XY'); }, 'Paid XY‹☒› today.'],
      'Space three times': [async (p) => { await clickAt(p, ' today', 0); await press(p, 'Space', 3); }, 'Paid ‹☒› today.', 3],
      'Space with it selected': [async (p) => { await clickAt(p, ' today', 0); await press(p, 'Shift+ArrowLeft'); await press(p, 'Space'); }, 'Paid ‹☒› today.', 1],
      'Space right after it types a space': [async (p) => { await clickAt(p, ' today', 0); await press(p, 'ArrowRight'); await type(p, ' X'); }, 'Paid ‹☐› X today.'],
      'Space right before it types a space': [async (p) => { await clickAt(p, 'Paid', 2); await press(p, 'ArrowRight', 3); await type(p, 'X '); }, 'Paid X ‹☐› today.'],
      'Enter and letters in it do nothing': [async (p) => { await clickAt(p, ' today', 0); await press(p, 'Enter'); await type(p, 'x'); }, 'Paid ‹☐› today.', 0],
      'typing in the line, a click on it at once': [async (p) => { await clickAt(p, ' today', 3); await type(p, 'XY'); await clickMark(p, '☐'); }, 'Paid ‹☒› toXYday.'],
    },
  },
  {
    of: 'a list', body: P(R('State ') + C(1, R('Texas'), LIST) + R(' here.')), edits: {
      'Alt+Down, Down, Enter, typing beside it': [async (p) => { await clickAt(p, 'Texas', 3); await openIt(p); expect(await marked(p)).toBe('Texas'); await press(p, 'ArrowDown'); await press(p, 'Enter'); await press(p, 'ArrowLeft'); await type(p, 'XY'); }, 'State XY‹New Mexico› here.'],
      'the arrow button, an item clicked': [async (p) => { await clickAt(p, 'Texas', 3); await button(p).click(); await popup(p).getByText('Utah').click(); }, 'State ‹Utah› here.', 1],
      'the keys stop at both ends, Home and End': [async (p) => {
        await clickAt(p, 'Texas', 3); await openIt(p);
        await press(p, 'ArrowUp'); expect(await marked(p)).toBe('Texas');
        await press(p, 'End'); expect(await marked(p)).toBe('Choose one');
        await press(p, 'ArrowDown'); expect(await marked(p)).toBe('Choose one');
        await press(p, 'Home'); await press(p, 'ArrowDown', 2); await press(p, 'Tab');
      }, 'State ‹Utah› here.', 1],
      'a letter goes to the item that starts with it': [async (p) => { await clickAt(p, 'Texas', 3); await pick(p, 'o', 'Enter'); }, 'State ‹Ohio› here.', 1],
      'Esc leaves it, and the caret': [async (p) => { await clickAt(p, ' here', 0); await pick(p, 'ArrowDown', 'Escape'); await press(p, 'ArrowRight'); await type(p, 'XY'); }, 'State ‹Texas›XY here.'],
      'Alt+Down again closes it': [async (p) => { await clickAt(p, 'Texas', 3); await pick(p, 'ArrowDown', 'Alt+ArrowDown'); }, 'State ‹Texas› here.', 0],
      'a click elsewhere closes it and puts the caret there': [async (p) => { await clickAt(p, 'Texas', 3); await openIt(p); await press(p, 'End'); await clickAt(p, 'State', 3); await expect(popup(p)).toBeHidden(); await type(p, 'XY'); }, 'StaXYte ‹Texas› here.'],
      'its button again closes it': [async (p) => { await clickAt(p, 'Texas', 3); await button(p).click(); await expect(popup(p)).toBeVisible(); await button(p).click(); await expect(popup(p)).toBeHidden(); }, 'State ‹Texas› here.', 0],
      'the item it shows picked again': [async (p) => { await clickAt(p, 'Texas', 3); await pick(p, 'Enter'); }, 'State ‹Texas› here.', 0],
      'an item without a value brings the placeholder back': [async (p) => { await clickAt(p, 'Texas', 3); await pick(p, 'End', 'Enter'); expect(await selected(p)).toBe(PROMPT); }, `State ‹?${PROMPT}› here.`, 1],
      'two picks, each a step': [async (p) => { await clickAt(p, 'Texas', 3); await pick(p, 'u', 'Enter'); await pick(p, 'ArrowDown', 'Enter'); }, 'State ‹Ohio› here.', 2],
      'closed, keys do nothing': [async (p) => { await clickAt(p, 'Texas', 3); await press(p, 'Space'); await press(p, 'Enter'); await type(p, 'u'); }, 'State ‹Texas› here.', 0],
      'beside it Alt+Down opens nothing': [async (p) => { await clickAt(p, 'State', 2); await press(p, 'Alt+ArrowDown'); await expect(popup(p)).toBeHidden(); }, 'State ‹Texas› here.', 0],
      'typing in the line, a pick at once': [async (p) => { await clickAt(p, 'State', 5); await type(p, 'XY'); await press(p, 'ArrowRight', 3); await pick(p, 'u', 'Enter'); await press(p, 'ArrowLeft'); await type(p, 'Z'); }, 'StateXY Z‹Utah› here.'],
    },
  },
  {
    of: 'a placeholder of a list', body: P(R('State ') + H(1, LIST) + R(' here.')), edits: {
      'the first item picked': [async (p) => { await clickAt(p, 'Enter', 2); await openIt(p); expect(await marked(p)).toBe('Texas'); await press(p, 'Enter'); await press(p, 'ArrowLeft'); await type(p, 'XY'); }, 'State XY‹Texas› here.'],
      'the item without a value picked': [async (p) => { await clickAt(p, 'Enter', 2); await pick(p, 'End', 'Enter'); expect(await selected(p)).toBe(PROMPT); }, `State ‹?${PROMPT}› here.`, 0],
    },
  },
  {
    of: 'a combo box', body: P(R('State ') + C(1, R('Maine'), COMBO) + R(' here.')), edits: {
      'text of its own: the first item is marked': [async (p) => { await clickAt(p, 'Maine', 2); await openIt(p); expect(await marked(p)).toBe('Texas'); await press(p, 'ArrowDown'); await press(p, 'Enter'); }, 'State ‹New Mexico› here.', 1],
      'an item picked, typing in it': [async (p) => { await clickAt(p, 'Maine', 2); await pick(p, 'u', 'Enter'); await type(p, 'XY'); }, 'State ‹XYUtah› here.'],
      'typing in it, a pick at once': [async (p) => { await clickAt(p, 'Maine', 5); await type(p, 'XY'); await pick(p, 'Enter'); }, 'State ‹Texas› here.', 2],
      'an item typed: it is marked': [async (p) => { await clickAt(p, 'Maine', 5); await press(p, 'Backspace', 5); await type(p, 'Ohio'); await openIt(p); expect(await marked(p)).toBe('Ohio'); await press(p, 'Enter'); }, 'State ‹Ohio› here.'],
      'emptied by a pick, typing': [async (p) => { await clickAt(p, 'Maine', 2); await pick(p, 'End', 'Enter'); await type(p, 'Iowa'); }, 'State ‹Iowa› here.'],
    },
  },
  {
    of: 'a date', body: P(R('Due ') + C(1, R(DAY), ON('2026-12-30')) + R(' at noon.')), edits: {
      'the day after, typing in it': [async (p) => { await clickAt(p, 'December', 3); await openIt(p); expect(await marked(p)).toBe('2026-12-30'); await press(p, 'ArrowRight'); await press(p, 'Enter'); }, 'Due ‹December 31, 2026› at noon.', 1],
      'the week before, by the button': [async (p) => { await clickAt(p, 'December', 3); await button(p).click(); await press(p, 'ArrowUp'); await press(p, 'Enter'); }, 'Due ‹December 23, 2026› at noon.', 1],
      'a page on is four weeks, into the next year': [async (p) => { await clickAt(p, 'December', 3); await pick(p, 'PageDown', 'Enter'); await press(p, 'ArrowLeft'); await type(p, 'XY'); }, 'Due XY‹January 27, 2027› at noon.'],
      'the caret stays where the text before it stays': [async (p) => { await clickAt(p, 'December', 3); await pick(p, 'ArrowLeft', 'Enter'); await type(p, 'XY'); await expect.poll(() => shown(p)).toBe('Due ‹DecXYember 29, 2026› at noon.'); await press(p, 'Backspace', 2); }, 'Due ‹December 29, 2026› at noon.'],
      'a day clicked in the next month': [async (p) => { await clickAt(p, 'December', 3); await openIt(p); await popup(p).getByRole('button', { name: 'Next month' }).click(); await popup(p).locator('[data-day="2027-01-15"]').click(); }, 'Due ‹January 15, 2027› at noon.', 1],
      'Esc leaves it': [async (p) => { await clickAt(p, 'December', 3); await pick(p, 'ArrowRight', 'Escape'); }, `Due ‹${DAY}› at noon.`, 0],
      'the day it shows picked again': [async (p) => { await clickAt(p, 'December', 3); await pick(p, 'Enter'); }, `Due ‹${DAY}› at noon.`, 0],
      'Home and End do nothing': [async (p) => { await clickAt(p, 'December', 3); await openIt(p); await press(p, 'Home'); await press(p, 'End'); expect(await marked(p)).toBe('2026-12-30'); await press(p, 'Escape'); }, `Due ‹${DAY}› at noon.`, 0],
      'a day typed, the calendar opened at once': [async (p) => { await clickAt(p, 'December', 0); await press(p, 'Shift+ArrowRight', DAY.length); await type(p, '3/4/2027'); await openIt(p); expect(await marked(p)).toBe('2027-03-04'); await press(p, 'ArrowRight'); await press(p, 'Enter'); }, 'Due ‹March 5, 2027› at noon.'],
    },
  },
  {
    of: 'around a paragraph and a cell', body: C(1, P(R('Ohio')), LIST) + TABLE(P(C(2, R('Ohio'), LIST)), P(R('end'))) + C(3, P(R(DAY)), ON('2026-12-30')) + C(4, P(R('☐')), BOX, ''), edits: {
      'the list around a paragraph': [async (p) => { await clickAt(p, 'Ohio', 2); await pick(p, 't', 'Enter'); }, `‹Texas›¶‹Ohio›¶end¶‹${DAY}›¶‹☐›`, 1],
      'its placeholder, and back': [async (p) => { await clickAt(p, 'Ohio', 2); await pick(p, 'End', 'Enter'); expect(await selected(p)).toBe(PROMPT); await pick(p, 'ArrowDown', 'Enter'); }, `‹New Mexico›¶‹Ohio›¶end¶‹${DAY}›¶‹☐›`, 2],
      'the date around a paragraph': [async (p) => { await clickAt(p, 'December', 2); await pick(p, 'ArrowRight', 'Enter'); }, '‹Ohio›¶‹Ohio›¶end¶‹December 31, 2026›¶‹☐›', 1],
      'the check box around a paragraph': [async (p) => { await clickMark(p, '☐'); await press(p, 'Space', 2); }, `‹Ohio›¶‹Ohio›¶end¶‹${DAY}›¶‹☒›`, 3],
      'a click beside that one': [async (p) => { const at = await place(p, '☐', 1); await p.mouse.click(at.x + 150, at.y); }, `‹Ohio›¶‹Ohio›¶end¶‹${DAY}›¶‹☐›`, 0],
    },
  },
];

for (const { of, body, edits } of CASES) for (const [name, [act, want, steps]] of Object.entries(edits)) {
  test(`${of}: ${name}`, async ({ page }) => {
    await open(page, docx(body));
    const start = await saved(page);
    await act(page);
    expect(await shown(page), 'on the page').toBe(want);
    expect(await saved(page), 'in the document').toBe(want);
    await expect.poll(() => shown(page), { message: 'drawn again' }).toBe(want);
    if (steps !== undefined) expect(await undone(page, start), 'steps for Undo').toBe(steps);
    for (let i = 0; i < 12 && await saved(page) !== start; i++) await press(page, 'Control+z');
    expect(await saved(page), 'undone').toBe(start);
    await expect.poll(() => shown(page), { message: 'undone, on the page' }).toBe(start);
  });
}

test('today is boxed, and its button picks it, by its letter too; an empty date opens there', async ({ page }) => {
  await open(page, docx(P(R('Due ') + H(1, DATE) + R(' or ') + C(2, R(DAY), ON('2026-12-30')) + R('.'))));
  await clickAt(page, 'Enter', 2);
  await openIt(page);
  expect(await marked(page)).toBe(today());
  await expect(popup(page).locator('[aria-current="date"]')).toHaveAttribute('data-day', today());
  await press(page, 'Enter');
  await expect.poll(() => shown(page)).toBe(`Due ‹${inWords(today())}› or ‹${DAY}›.`);
  for (const keys of [['t'], ['Tab', 'Enter'], ['Tab', 'Space']]) {
    await clickAt(page, ' or ', 4);
    await press(page, 'ArrowRight');
    await pick(page, ...keys);
    expect(await saved(page), keys.join()).toBe(`Due ‹${inWords(today())}› or ‹${inWords(today())}›.`);
    await press(page, 'Control+z');
    expect(await saved(page)).toBe(`Due ‹${inWords(today())}› or ‹${DAY}›.`);
  }
});

test('the button shows only with the caret in the control, follows it, and none shows for a locked one', async ({ page }) => {
  const locked = (id: number, text: string, kind: string) => C(id, R(text), kind, NAMES + LOCK('contentLocked'));
  await open(page, docx(P(R('State ') + C(1, R('Texas'), LIST) + R(' or ') + locked(2, 'Iowa', LIST) + R(' on ') + locked(3, 'January 5, 2027', ON('2027-01-05')) + R(' if ') + C(4, R('☐'), BOX, LOCK('contentLocked')) + R('.'))
    + P(R('Name ') + C(5, R('Ada')) + R('.')) + Array.from({ length: 60 }, (_, i) => P(R(`Line ${i}.`))).join('')));
  const start = await saved(page);
  await expect(button(page)).toHaveCount(0);
  await clickAt(page, 'Texas', 3);
  await expect(button(page)).toBeVisible();
  const beside = async () => {
    const box = (await button(page).boundingBox())!, end = await place(page, 'Texas', 5);
    return [Math.round(box.x - end.x) <= 2, Math.abs(box.y + box.height / 2 - end.y) < 3];
  };
  expect(await beside()).toEqual([true, true]);
  await page.evaluate((host) => { const at = document.querySelector(`${host} .dxr-scroll`) ?? document.querySelector(host)!; at.scrollTop += 60; }, HOST);
  await expect.poll(beside).toEqual([true, true]);
  // Scrolled out of sight, it goes.
  await page.evaluate((host) => document.querySelectorAll(`${host} *`).forEach((e) => { if (e.scrollHeight > e.clientHeight + 300) e.scrollTop = 900; }), HOST);
  await expect(button(page)).toBeHidden();
  await clickAt(page, 'Texas', 3);
  await expect(button(page)).toBeVisible();
  for (const [text, at] of [['Iowa', 2], ['January', 3], ['Ada', 1], ['State', 2]] as [string, number][]) {
    await clickAt(page, text, at);
    await expect(button(page), text).toBeHidden();
    await press(page, 'Alt+ArrowDown');
    await expect(popup(page), text).toBeHidden();
  }
  await clickMark(page, '☐');
  await press(page, 'Space');
  expect(await saved(page)).toBe(start);
  expect(await undone(page, start)).toBe(0);
});

test('a choice shows in every control with its value, in the footer too, and is stored at once', async ({ page }) => {
  const own = (id: number, content: string, kind: string, value: string) => C(id, content, kind, (content.includes('PlaceholderText') ? SHOWS : NAMES) + BIND(value));
  const prompt = R(PROMPT, '<w:rStyle w:val="PlaceholderText"/>');
  const body = P(R('In ') + own(1, prompt, LIST, 'name') + R(', yes, ') + own(2, prompt, COMBO, 'name') + R('.'))
    + P(R('On ') + own(3, prompt, DATE, 'day') + R(', that is ') + own(4, prompt, DATE.replace('MMMM d, yyyy', 'M/d/yyyy'), 'day') + R('.'))
    + P(R('Paid ') + own(5, R('☐'), BOX, 'note') + R(', yes, ') + own(6, R('☐'), BOX, 'note') + R('.'));
  await open(page, docx(body, P(R('Foot ') + own(7, prompt, LIST, 'name') + own(8, R('☐'), BOX, 'note'))));
  const prompts = `?${PROMPT}`;
  const want = (name: string, long = prompts, short = prompts, box = '☐') => `In ‹${name}›, yes, ‹${name}›.¶On ‹${long}›, that is ‹${short}›.¶Paid ‹${box}›, yes, ‹${box}›.`;
  const text = (ms = 4000) => expect.poll(() => shown(page), { timeout: ms });
  await clickAt(page, 'Enter', 2);
  await pick(page, 'ArrowDown', 'Enter');
  await text().toBe(want('New Mexico'));
  expect(await stored(page, 'name')).toBe('NE');
  await expect.poll(() => shown(page, `${HOST} .page-footer p`)).toContain('Foot ‹New Mexico›');
  await clickAt(page, 'On ', 3);    // (so near its edge, in the control)
  await pick(page, 'Enter');
  const [year, month, day] = today().split('-').map(Number);
  await text().toBe(want('New Mexico', inWords(today()), `${month}/${day}/${year}`));
  expect(await stored(page, 'day')).toBe(`${today()}T00:00:00`);
  await clickMark(page, '☐');
  await text().toBe(want('New Mexico', inWords(today()), `${month}/${day}/${year}`, '☒'));
  expect(await stored(page, 'note')).toBe('true');
  await expect.poll(() => shown(page, `${HOST} .page-footer p`)).toContain('‹☒›');
  // Emptied from the second one: the caret stays there, its placeholder selected for typing.
  await clickAt(page, ', yes, ', 7);
  await press(page, 'ArrowRight');
  await pick(page, 'End', 'Enter');
  await text().toBe(want(prompts, inWords(today()), `${month}/${day}/${year}`, '☒'));
  expect(await stored(page, 'name')).toBe('');
  await type(page, 'Iowa');
  await text().toBe(want('Iowa', inWords(today()), `${month}/${day}/${year}`, '☒'));
  expect(await saved(page)).toBe(want('Iowa', inWords(today()), `${month}/${day}/${year}`, '☒'));
  for (let i = 0; i < 12 && await saved(page) !== want(prompts); i++) await press(page, 'Control+z');
  await text().toBe(want(prompts));
  expect([await stored(page, 'name'), await stored(page, 'day')]).toEqual(['', '']);
});

test('in a footer: an item, a day and a check box, shown on every page', async ({ page }) => {
  await open(page, docx(Array.from({ length: 50 }, (_, i) => P(R(`Line ${i}.`))).join(''),
    P(C(1, R('Texas'), LIST) + R(' on ') + C(2, R(DAY), ON('2026-12-30')) + R(' if ') + C(3, R('☐'), BOX, ''))));
  const FOOT = `${HOST} .page-footer p`, every = async () => [...new Set((await shown(page, FOOT)).split('¶'))];
  const at = await place(page, 'Texas', 2, '.page-footer');
  await page.mouse.dblclick(at.x, at.y);
  await page.waitForTimeout(300);
  const foot = async (text: string, k: number) => { const p = await place(page, text, k, '.page-footer [contenteditable="true"]'); await page.mouse.click(p.x, p.y); };
  await foot('Texas', 2);
  await pick(page, 'u', 'Enter');
  await foot('December', 2);
  await pick(page, 'ArrowRight', 'Enter');
  await foot('☐', 0);
  const want = '‹Utah› on ‹December 31, 2026› if ‹☒›';
  expect(await saved(page, 'word/footer1.xml')).toBe(want);
  await expect.poll(every).toEqual([want]);
  // Esc with the list open closes the list, not the footer.
  await foot('Utah', 2);
  await pick(page, 'Escape');
  await expect(page.locator(`${HOST} .page-footer [contenteditable="true"]`).first()).toBeVisible();
});

const TRACKED: [string, string, Act, string][] = [
  ['a check box turned', P(R('Paid ') + C(1, R('☐'), BOX, '') + R('.')), async (p) => { await clickMark(p, '☐'); await press(p, 'ArrowLeft'); await type(p, 'XY'); }, 'Paid {+XY+}‹{+☒+}{~☐~}›.'],
  ['a check box turned twice', P(R('Paid ') + C(1, R('☐'), BOX, '') + R('.')), async (p) => { await clickMark(p, '☐'); await press(p, 'Space'); }, 'Paid ‹☐›.'],
  ['an item picked', P(R('State ') + C(1, R('Texas'), LIST) + R('.')), async (p) => { await clickAt(p, 'Texas', 2); await pick(p, 'u', 'Enter'); await press(p, 'ArrowLeft'); await type(p, 'XY'); }, 'State {+XY+}‹{~Texas~}{+Utah+}›.'],
  ['another item picked after it', P(R('State ') + C(1, R('Texas'), LIST) + R('.')), async (p) => { await clickAt(p, 'Texas', 2); await pick(p, 'u', 'Enter'); await openIt(p); expect(await marked(p)).toBe('Texas'); await press(p, 'ArrowDown'); await press(p, 'Enter'); }, 'State ‹{~Texas~}{+New Mexico+}›.'],
  ['the first item picked back', P(R('State ') + C(1, R('Texas'), LIST) + R('.')), async (p) => { await clickAt(p, 'Texas', 2); await pick(p, 'u', 'Enter'); await pick(p, 'Enter'); }, 'State ‹{~Texas~}{+Texas+}›.'],
  ['an item over the placeholder', P(R('State ') + H(1, LIST) + R('.')), async (p) => { await clickAt(p, 'Enter', 2); await pick(p, 'u', 'Enter'); }, 'State ‹{+Utah+}›.'],
  ['a day picked', P(R('Due ') + C(1, R(DAY), ON('2026-12-30')) + R('.')), async (p) => { await clickAt(p, 'December', 3); await pick(p, 'ArrowRight', 'Enter'); }, `Due ‹{~${DAY}~}{+December 31, 2026+}›.`],
  ['a day typed, in its format once the caret leaves', P(R('Due ') + H(1, DATE) + R('.')) + P(R('Then.')), async (p) => { await clickAt(p, 'Enter', 3); await type(p, '1/5/2027'); await clickAt(p, 'Then', 2); await pause(p); }, 'Due ‹{+January 5, 2027+}›.¶Then.'],
];
for (const [name, body, act, want] of TRACKED) test(`with changes tracked: ${name}`, async ({ page }) => {
  await open(page, docx(body), { showRevisions: true, trackedChanges: 1, revisionAuthor: 'Me' });
  const start = await saved(page);
  await act(page);
  await expect.poll(() => shown(page), { timeout: 4000 }).toBe(want);
  expect(await saved(page)).toBe(want);
  for (let i = 0; i < 12 && await saved(page) !== start; i++) await press(page, 'Control+z');
  expect(await saved(page), 'undone').toBe(start);
  await expect.poll(() => shown(page)).toBe(start);
});

test('the texts come from the host, the names of the months and days and the week\'s first day from its language', async ({ page }) => {
  await open(page, docx(P(R('Due ') + C(1, R(DAY), ON('2026-12-30')) + R('.'))), { labels: { Today: 'Hoy', 'Next month': 'Mes siguiente' } });
  await page.evaluate(() => (window as any).__ribbon.setLocale('es-ES'));
  await clickAt(page, 'December', 3);
  await openIt(page);
  await expect(popup(page)).toContainText('diciembre de 2026');
  await expect(popup(page).getByRole('columnheader').first()).toHaveText('lun');
  await expect(popup(page).getByRole('button', { name: 'Hoy' })).toBeVisible();
  await expect(popup(page).getByRole('button', { name: 'Mes siguiente' })).toBeVisible();
  await press(page, 'h');
  expect(await saved(page)).toBe(`Due ‹${inWords(today())}›.`);
});

test('a date control in another language writes the month in that language', async ({ page }) => {
  const spanish = ON('2026-12-30').replace('MMMM d, yyyy', "d 'de' MMMM 'de' yyyy").replace('en-US', 'es-ES');
  await open(page, docx(P(R('Vence el ') + C(1, R('30 de diciembre de 2026'), spanish) + R('.')) + P(R('Fin.'))));
  await clickAt(page, 'diciembre', 3);
  await pick(page, 'PageDown', 'Enter');
  await expect.poll(() => shown(page)).toBe('Vence el ‹27 de enero de 2027›.¶Fin.');
  // One typed there too, once the caret leaves it.
  await clickAt(page, '27 de enero', 0);
  await press(page, 'Shift+ArrowRight', '27 de enero de 2027'.length);
  await type(page, '4/3/2032');
  await clickAt(page, 'Fin', 2);
  await expect.poll(() => shown(page), { timeout: 4000 }).toBe('Vence el ‹4 de marzo de 2032›.¶Fin.');
  expect(await saved(page)).toBe('Vence el ‹4 de marzo de 2032›.¶Fin.');
});

test('a check box that is on is turned off, its state stored in the document', async ({ page }) => {
  await open(page, docx(P(C(1, R('☒'), CHECKED, '') + R(' yes, ') + C(2, R('☐', B), BOX, '') + R(' no.'))));
  await clickMark(page, '☒');
  await clickAt(page, ' no', 0);
  await press(page, 'Space');
  expect(await saved(page)).toBe('‹☐› yes, ‹☒› no.');
  const xml = readZipEntry(await save(page), 'word/document.xml');
  expect([...xml.matchAll(/<w14:checked w14:val="(\d)"/g)].map((m) => m[1])).toEqual(['0', '1']);
});

test('the host is told of each choice, once, and not of one that changes nothing', async ({ page }) => {
  await open(page, docx(P(R('Law of ') + C(1, R('Texas'), LIST) + R(', paid ') + C(2, R('☐'), BOX, '') + R('.'))));
  await page.evaluate(() => { const w = window as any; w.__told = []; w.__ribbon.options.onCommand = (label: string) => w.__told.push(label); });
  await clickAt(page, 'Texas', 2);
  await pick(page, 'Enter');
  await openIt(page);
  await press(page, 'Escape');
  expect(await page.evaluate(() => (window as any).__told)).toEqual([]);
  await pick(page, 'ArrowDown', 'Enter');
  await clickMark(page, '☐');
  expect(await saved(page)).toContain(', paid ‹☒›.');
  expect(await page.evaluate(() => (window as any).__told)).toEqual(Array(2).fill('choose in a content control'));
});
