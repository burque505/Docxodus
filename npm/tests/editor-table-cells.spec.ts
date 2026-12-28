import { test, expect, type Page } from '@playwright/test';

/**
 * The table commands on the cells selected, as Word's Table Layout tab and right-click menu do them
 * (DocxEditor.tableCommand, table-model.ts): each acts on every cell selected (or the caret's cell),
 * is one undo step, and leaves the cells selected; single cells inserted, deleted and split; text
 * direction, Distribute Rows/Columns, AutoFit; what a right-click menu is told (tableMenu).
 *
 * The table: A1 B1 C1 D1 … A4 B4 C4 D4, each column 1.5".
 */

const ROOT = '#tc-editor';

async function open(page: Page, options: Record<string, unknown> = {}, rows = 4, columns = 4) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ options, rows, columns }) => {
    const D = (window as any).Docxodus;
    const container = document.createElement('div');
    container.id = 'tc-editor';
    document.body.prepend(container);
    const ed = D.DocxEditor.openBlank(container, D, options);
    (window as any).__ed = ed;
    container.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!.focus();
    const cellContents = Array.from({ length: rows * columns }, (_, i) => 'ABCDEFGH'[i % columns] + (Math.floor(i / columns) + 1));
    ed.insertTable(rows, columns, { cellContents, columnWidths: Array(columns).fill(2160) });
  }, { options, rows, columns });
  await expect(cell(page, 'A1')).toBeVisible();
}

const cell = (page: Page, text: string) =>
  page.locator(`${ROOT} td`).filter({ hasText: new RegExp(`^\\s*${text}\\s*$`) }).first();

/** Select the cells from one to the other, as a user does (a click and a Shift+click). */
async function select(page: Page, from: string, to: string) {
  await cell(page, from).click();
  await cell(page, to).click({ modifiers: ['Shift'] });
}

const exec = (page: Page, name: string, args: Record<string, unknown> = {}) =>
  page.evaluate(([name, args]) => {
    try { return (window as any).__ed.exec(name, args) ?? true; } catch (e) { return String((e as Error).message); }
  }, [name, args] as const);

/** The table as drawn: a row of strings each, a merged cell as "text (rows×columns)". */
const drawn = (page: Page) => page.evaluate((root) =>
  Array.from(document.querySelectorAll<HTMLTableRowElement>(`${root} table tr`)).map((tr) => Array.from(tr.cells).map((td) => {
    const text = Array.from(td.querySelectorAll('[data-anchor][contenteditable="true"]')).map((p) => (p.textContent ?? '').trim()).filter(Boolean).join('/');
    return td.rowSpan > 1 || td.colSpan > 1 ? `${text} (${td.rowSpan}×${td.colSpan})` : text;
  }).join(' | ')), ROOT);

const selected = (page: Page) => page.evaluate((root) =>
  Array.from(document.querySelectorAll<HTMLElement>(`${root} .docx-cell-selected`)).map((c) => (c.textContent ?? '').trim()), ROOT);

const START = ['A1 | B1 | C1 | D1', 'A2 | B2 | C2 | D2', 'A3 | B3 | C3 | D3', 'A4 | B4 | C4 | D4'];

/** One Undo brings the table back as it was. */
async function undone(page: Page, before = START) {
  await page.evaluate(() => (window as any).__ed.undo());
  expect(await drawn(page)).toEqual(before);
}

test.describe('Table commands on the cells selected', () => {
  test('rows and columns: as many as are selected, the new ones selected', async ({ page }) => {
    await open(page);
    await select(page, 'B2', 'C3');
    await exec(page, 'insertRow', { where: 'below' });
    expect(await drawn(page)).toEqual([...START.slice(0, 3), ' |  |  | ', ' |  |  | ', START[3]]);
    expect(await selected(page)).toEqual(Array(8).fill(''));
    await undone(page);

    await select(page, 'B2', 'C3');
    await exec(page, 'insertRow', { where: 'above' });
    expect(await drawn(page)).toEqual([START[0], ' |  |  | ', ' |  |  | ', ...START.slice(1)]);
    await undone(page);

    await select(page, 'B2', 'C3');
    await exec(page, 'insertColumn', { where: 'left' });
    expect((await drawn(page))[0]).toBe('A1 |  |  | B1 | C1 | D1');
    expect(await selected(page)).toEqual(Array(8).fill(''));
    await undone(page);

    await select(page, 'B2', 'C3');
    await exec(page, 'insertColumn', { where: 'right' });
    expect((await drawn(page))[0]).toBe('A1 | B1 | C1 |  |  | D1');
    await undone(page);

    // At the caret: one.
    await cell(page, 'B2').click();
    await exec(page, 'insertRow', { where: 'below' });
    expect(await drawn(page)).toEqual([START[0], START[1], ' |  |  | ', START[2], START[3]]);
    await undone(page);
  });

  test('rows and columns selected are deleted, a merged cell\'s columns both', async ({ page }) => {
    await open(page);
    await select(page, 'B2', 'C3');
    await exec(page, 'deleteRow');
    expect(await drawn(page)).toEqual([START[0], START[3]]);
    expect(await selected(page)).toEqual([]);
    await undone(page);

    await select(page, 'B2', 'C3');
    await exec(page, 'deleteColumn');
    expect(await drawn(page)).toEqual(['A1 | D1', 'A2 | D2', 'A3 | D3', 'A4 | D4']);
    await undone(page);

    await select(page, 'B2', 'C2');
    await exec(page, 'mergeCells');
    expect((await drawn(page))[1]).toBe('A2 | B2/C2 (1×2) | D2');
    await page.keyboard.press('Escape');
    await page.locator(`${ROOT} td[colspan="2"] [data-anchor]`).first().click();
    await exec(page, 'deleteColumn');
    expect(await drawn(page)).toEqual(['A1 | D1', 'A2 | D2', 'A3 | D3', 'A4 | D4']);
  });

  test('cells inserted and deleted, the rest of the row or column moving', async ({ page }) => {
    await open(page);
    await select(page, 'B2', 'B3');
    await exec(page, 'insertCells', { shift: 'right' });
    expect((await drawn(page)).slice(1, 3)).toEqual(['A2 |  | B2 | C2 | D2', 'A3 |  | B3 | C3 | D3']);
    expect(await selected(page)).toEqual(['', '']);
    await undone(page);

    await select(page, 'B2', 'C2');
    await exec(page, 'insertCells', { shift: 'down' });
    expect(await drawn(page)).toEqual([START[0], 'A2 |  |  | D2', 'A3 | B2 | C2 | D3', 'A4 | B3 | C3 | D4', ' | B4 | C4 | ']);
    await undone(page);

    await select(page, 'B2', 'C2');
    await exec(page, 'deleteCells', { shift: 'left' });
    expect((await drawn(page))[1]).toBe('A2 | D2');
    await undone(page);

    await select(page, 'B2', 'C2');
    await exec(page, 'deleteCells', { shift: 'up' });
    expect(await drawn(page)).toEqual([START[0], 'A2 | B3 | C3 | D2', 'A3 | B4 | C4 | D3', 'A4 |  |  | D4']);
    await undone(page);
  });

  test('cells merged, split into any number, and split each on its own', async ({ page }) => {
    await open(page);
    await select(page, 'B2', 'C3');
    await exec(page, 'mergeCells');
    const merged = await drawn(page);
    expect(merged.slice(1, 3)).toEqual(['A2 | B2/C2/B3/C3 (2×2) | D2', 'A3 | D3']);
    expect(await page.evaluate(() => (window as any).__ed.cellSelection()?.cells)).toBe(1);
    expect(await page.evaluate(() => (window as any).__ed.splitCellsState())).toEqual({ cells: 1, rows: 2, columns: 2, rowSpans: [2] });
    await exec(page, 'unmergeCells');
    expect((await drawn(page))[2]).toBe('A3 |  |  | D3');
    await undone(page, merged);
    await undone(page);

    await cell(page, 'B2').click();
    expect(await page.evaluate(() => (window as any).__ed.splitCellsState())).toEqual({ cells: 1, rows: 1, columns: 2, rowSpans: [1] });
    await exec(page, 'splitCells', { rows: 2, columns: 3 });
    const split = await drawn(page);
    expect(split).toHaveLength(5);
    expect(split[1]).toBe('A2 (2×1) | B2 |  |  | C2 (2×1) | D2 (2×1)');
    expect(split[2]).toBe(' |  | ');
    await undone(page);

    // Several cells: each split, not merged first.
    await select(page, 'B2', 'C2');
    expect(await page.evaluate(() => (window as any).__ed.splitCellsState())).toEqual({ cells: 2, rows: 1, columns: 2, rowSpans: [1, 1] });
    await exec(page, 'splitCells', { rows: 1, columns: 2, merge: false });
    expect((await drawn(page))[1]).toBe('A2 | B2 |  | C2 |  | D2');
    await undone(page);

    // Merged first: two cells made three.
    await select(page, 'B2', 'C2');
    await exec(page, 'splitCells', { rows: 1, columns: 3 });
    expect((await drawn(page))[1].split(' | ')).toHaveLength(5);
    await undone(page);
  });

  test('shading, alignment, direction and header rows go on every cell selected, which stay selected', async ({ page }) => {
    await open(page);
    await select(page, 'B2', 'C3');
    const four = ['B2', 'C2', 'B3', 'C3'];
    const those = (read: string) => page.evaluate(([root, read]) => Array.from(document.querySelectorAll<HTMLElement>(`${root} td`))
      .filter((td) => new Function('td', `return ${read}`)(td)).map((td) => (td.textContent ?? '').trim()), [ROOT, read] as const);
    await exec(page, 'cellShading', { fill: '#FFFF00' });
    expect(await selected(page)).toEqual(four);
    await exec(page, 'cellAlignment', { align: 'center' });
    expect(await those('getComputedStyle(td).verticalAlign === "middle"')).toEqual(four);
    await exec(page, 'textDirection', { direction: 'up' });
    expect(await those('!!td.querySelector("[data-docx-cell-direction=up]")')).toEqual(four);
    expect(await selected(page)).toEqual(four);
    await page.keyboard.press('Escape');
    expect(await those('getComputedStyle(td).backgroundColor === "rgb(255, 255, 0)"')).toEqual(four);
    await select(page, 'B2', 'C3');
    await exec(page, 'textDirection', { direction: 'horizontal' });
    expect(await those('!!td.querySelector("[data-docx-cell-direction]")')).toEqual([]);

    await select(page, 'A1', 'A2');
    expect(await selected(page)).toEqual(['A1', 'A2']);
    await exec(page, 'repeatHeaderRow', { on: true });
    for (const [text, on] of [['B1', true], ['B2', true], ['B3', false]] as const) {
      await cell(page, text).click();
      expect(await page.evaluate(() => (window as any).__ed.tableProperties().repeatHeader)).toBe(on);
    }
  });

  test('borders: on the cells selected, or on the whole table over the cells\' own', async ({ page }) => {
    await open(page);
    const edges = (text: string) => cell(page, text).evaluate((td) => {
      const s = getComputedStyle(td);
      return [s.borderTopStyle, s.borderRightStyle, s.borderBottomStyle, s.borderLeftStyle].map((v) => v === 'none' || v === 'hidden' ? '-' : v[0]).join('');
    });
    expect(await edges('B2')).toBe('ssss');
    await select(page, 'B2', 'C3');
    await exec(page, 'tableBorders', { spec: { scope: 'all', style: 'none' } });
    expect(await edges('B2')).toBe('----');
    expect(await edges('A1')).toBe('ssss');
    // (the neighbors' sides that touch them are gone too)
    expect(await edges('D2')).toBe('sss-');
    await exec(page, 'tableBorders', { spec: { scope: 'outside', style: 'single', size: 4 } });
    expect(await edges('B2')).toBe('s--s');
    expect(await edges('C3')).toBe('-ss-');
    await page.keyboard.press('Escape');
    // No cells selected: the whole table, whatever the cells had.
    await cell(page, 'A1').click();
    await exec(page, 'tableBorders', { spec: { scope: 'all', style: 'single', size: 4 } });
    for (const text of ['A1', 'B2', 'C3', 'D4']) expect(await edges(text)).toBe('ssss');
    await page.evaluate(() => (window as any).__ed.undo());
    expect(await edges('B2')).toBe('s--s');
  });

  test('Distribute Columns and Rows, and AutoFit', async ({ page }) => {
    await open(page);
    const widths = () => page.evaluate(() => (window as any).__ed.tableProperties().columnWidthsTwips as number[]);
    await cell(page, 'A1').click();
    await exec(page, 'columnWidth', { twips: 3000 });
    expect(await widths()).toEqual([3000, 2160, 2160, 2160]);
    await select(page, 'A1', 'B1');
    await exec(page, 'distributeColumns');
    expect(await widths()).toEqual([2580, 2580, 2160, 2160]);
    await page.keyboard.press('Escape');
    await exec(page, 'distributeColumns');
    expect(await widths()).toEqual([2370, 2370, 2370, 2370]);

    await cell(page, 'A2').click();
    await exec(page, 'rowHeight', { twips: 1440 });
    const heights = () => page.evaluate((root) => Array.from(document.querySelectorAll<HTMLElement>(`${root} tr`)).map((tr) => tr.getBoundingClientRect().height), ROOT);
    const was = await heights();
    await exec(page, 'distributeRows');
    const now = await heights();
    const total = (list: number[]) => list.reduce((a, b) => a + b, 0);
    expect(Math.max(...now) - Math.min(...now)).toBeLessThan(1.5);
    expect(Math.abs(total(now) - total(was))).toBeLessThan(4);
    // Again: nothing changes.
    await exec(page, 'distributeRows');
    expect(Math.abs(total(await heights()) - total(now))).toBeLessThan(2);
    // A row with more text than the average: every row as high as it.
    await cell(page, 'C3').click();
    await page.evaluate(() => (window as any).__ed.exec('insertText', { text: ' word'.repeat(120) }));
    await exec(page, 'distributeRows');
    const tall = await heights();
    expect(Math.max(...tall) - Math.min(...tall)).toBeLessThan(1.5);

    const tableWidth = () => page.evaluate((root) => {
      const t = document.querySelector<HTMLElement>(`${root} table`)!;
      return [t.getBoundingClientRect().width, t.parentElement!.getBoundingClientRect().width] as const;
    }, ROOT);
    await cell(page, 'A1').click();
    await exec(page, 'autoFit', { fit: 'contents' });
    const fitted = await widths();
    expect(fitted[0]).toBeLessThan(900);
    expect(fitted[2]).toBeGreaterThan(4000);
    await exec(page, 'autoFit', { fit: 'window' });
    const [t, room] = await tableWidth();
    expect(t / room).toBeGreaterThan(0.9);
    await exec(page, 'autoFit', { fit: 'fixed' });
    expect(await page.evaluate(() => (window as any).__ed.tableProperties().layout)).toBe('fixed');
    // Each was one undo step.
    await page.evaluate(() => { const e = (window as any).__ed; e.undo(); e.undo(); e.undo(); });
    expect((await widths())).toEqual([2370, 2370, 2370, 2370]);
  });

  test('with changes tracked, what cannot be tracked is refused and the table stays as it was', async ({ page }) => {
    await open(page);
    await exec(page, 'trackChanges', { on: true });
    await select(page, 'B2', 'C2');
    for (const [name, args] of [['mergeCells', {}], ['splitCells', { rows: 1, columns: 3 }], ['insertCells', { shift: 'right' }],
      ['deleteCells', { shift: 'up' }]] as const) {
      expect(await exec(page, name, args), name).toContain('no changes tracked');
      expect(await drawn(page)).toEqual(START);
    }
    expect(await selected(page)).toEqual(['B2', 'C2']);
    expect(await page.evaluate((root) => (window as any).__ed.tableMenu(document.querySelector(`${root} .docx-cell-selected`)).tracking, ROOT)).toBe(true);
  });
});

test.describe('The right-click menu\'s cells', () => {
  const menuAt = (page: Page, text: string) => page.evaluate(([root, text]) => {
    const block = Array.from(document.querySelectorAll<HTMLElement>(`${root} [data-anchor][contenteditable="true"]`)).find((b) => (b.textContent ?? '').trim() === text)!;
    return (window as any).__ed.tableMenu(block);
  }, [ROOT, text] as const);

  test('a right click on the cells selected keeps them; elsewhere it ends the selection', async ({ page }) => {
    await open(page);
    await select(page, 'B2', 'C3');
    await cell(page, 'C3').click({ button: 'right' });
    expect(await selected(page)).toEqual(['B2', 'C2', 'B3', 'C3']);
    expect(await menuAt(page, 'C3')).toEqual({
      cells: 4, selected: true, tableRows: 4, tableColumns: 4, align: 'top', direction: 'horizontal', headerRow: false, atTop: false, tracking: false,
    });
    expect(await selected(page)).toEqual(['B2', 'C2', 'B3', 'C3']);
    await cell(page, 'A1').click({ button: 'right' });
    expect(await selected(page)).toEqual([]);
    expect(await menuAt(page, 'A1')).toMatchObject({ cells: 1, selected: false, atTop: true });
  });

  test('the caret goes to a cell clicked elsewhere, and there is none outside a table', async ({ page }) => {
    await open(page);
    await cell(page, 'A1').click();
    expect(await menuAt(page, 'D4')).toMatchObject({ cells: 1, atTop: false });
    await exec(page, 'cellShading', { fill: '#00FF00' });
    expect(await cell(page, 'D4').evaluate((td) => getComputedStyle(td).backgroundColor)).toBe('rgb(0, 255, 0)');
    expect(await page.evaluate((root) => (window as any).__ed.tableMenu(document.querySelector(`${root} > * > [data-anchor], ${root} p`)?.closest('td') ? null
      : Array.from(document.querySelectorAll(`${root} [data-anchor][contenteditable="true"]`)).find((b) => !b.closest('td'))), ROOT)).toBeNull();
    expect(await page.evaluate(() => (window as any).__ed.tableMenu(null))).toBeNull();
  });
});

test('the mouse in the empty part of a tall cell: the caret in its text, a drag from there selects', async ({ page }) => {
  await open(page);
  await select(page, 'A1', 'D4');
  await exec(page, 'rowHeight', { twips: 1440 });
  await page.keyboard.press('Escape');
  /** A point well under the text of a cell. */
  const under = async (text: string) => {
    const box = (await cell(page, text).boundingBox())!;
    return [box.x + box.width / 2, box.y + box.height * 0.75] as const;
  };
  await page.mouse.click(...await under('C3'));
  await page.keyboard.type('x');
  await expect(cell(page, 'C3x')).toBeVisible();
  // Within the cell: text; into the next: whole cells.
  await page.mouse.move(...await under('B2'));
  await page.mouse.down();
  const text = (await cell(page, 'B2').locator('[data-anchor]').boundingBox())!;
  await page.mouse.move(text.x + 1, text.y + 4, { steps: 4 });
  await page.mouse.up();
  expect(await page.evaluate(() => String(getSelection()))).toBe('B2');
  await page.mouse.move(...await under('B2'));
  await page.mouse.down();
  await page.mouse.move(...await under('D3'), { steps: 6 });
  await page.mouse.up();
  expect(await selected(page)).toEqual(['B2', 'C2', 'D2', 'B3', 'C3x', 'D3']);
  await page.mouse.click(...await under('A1'));
  await page.keyboard.down('Shift');
  await page.mouse.click(...await under('A2'));
  await page.keyboard.up('Shift');
  expect(await selected(page)).toEqual(['A1', 'A2']);
});

test('in page view, a table over several pages: a command takes the rows selected, not the page\'s piece of the table', async ({ page }) => {
  await open(page, { paginated: true }, 60, 3);
  await expect.poll(() => page.evaluate((root) => document.querySelectorAll(`${root} table`).length, ROOT)).toBeGreaterThan(1);
  // All the rows the first page shows.
  const onFirst = await page.evaluate((root) => {
    const table = document.querySelector<HTMLTableElement>(`${root} table`)!;
    return Array.from(table.rows).map((tr) => (tr.cells[0].textContent ?? '').trim());
  }, ROOT);
  expect(onFirst.length).toBeGreaterThan(10);
  expect(onFirst.length).toBeLessThan(60);
  await select(page, 'A1', `C${onFirst.length}`);
  await page.keyboard.press('Backspace');
  const left = await drawn(page);
  expect(left).toHaveLength(60 - onFirst.length);
  expect(left[0]).toContain(`A${onFirst.length + 1} | `);
  await page.evaluate(() => (window as any).__ed.undo());
  expect((await drawn(page)).filter(Boolean)).toHaveLength(60);
});

test('the Split Cells dialog: its numbers, Merge cells before split, and a merged cell\'s divisors', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(() => {
    const host = document.createElement('div');
    host.id = 'tc-editor';
    host.style.height = '700px';
    document.body.prepend(host);
    (window as any).__commands = [];
    const r = (window as any).DocxodusEditor.mountRibbon(host, { onCommand: (_l: string, _ms: number, c: any) => { if (c) (window as any).__commands.push(c); } });
    r.setExports((window as any).Docxodus);
    r.openBlank('t.docx');
    r.loader.done();
    (window as any).__ribbon = r;
    (window as any).__ed = r.editor;
  });
  await page.locator(`${ROOT} [data-anchor][contenteditable="true"]`).first().click();
  expect(await page.evaluate(() => (window as any).__ribbon.openSplitCellsDialog())).toBe(false);
  await page.evaluate(() => (window as any).__ribbon.editor.insertTable(3, 3, { cellContents: ['A1', 'B1', 'C1', 'A2', 'B2', 'C2', 'A3', 'B3', 'C3'] }));
  const dialog = page.locator(`${ROOT} dialog[data-dxr="splitcellsdialog"]`);
  const field = (name: string) => dialog.locator(`[data-sc="${name}"]`);

  await cell(page, 'B2').click();
  expect(await page.evaluate(() => (window as any).__ribbon.openSplitCellsDialog())).toBe(true);
  await expect(field('columns')).toHaveValue('2');
  await expect(field('rows')).toHaveValue('1');
  await expect(field('merge')).toBeDisabled();
  await page.keyboard.type('3');
  await page.keyboard.press('Enter');
  await expect(dialog).toBeHidden();
  expect((await drawn(page))[1]).toBe('A2 | B2 |  |  | C2');
  expect(await page.evaluate(() => (window as any).__commands.at(-1))).toEqual({ name: 'splitCells', args: { rows: 1, columns: 3, merge: false } });
  await page.evaluate(() => (window as any).__ed.undo());

  // Three cells down: merged first, into three rows or one only.
  await select(page, 'B1', 'B3');
  await page.evaluate(() => (window as any).__ribbon.openSplitCellsDialog());
  await expect(field('columns')).toHaveValue('1');
  await expect(field('rows')).toHaveValue('3');
  await expect(field('merge')).toBeChecked();
  await field('merge').uncheck();
  await expect(field('columns')).toHaveValue('2');
  await expect(field('rows')).toHaveValue('1');
  await field('merge').check();
  await field('rows').fill('2');
  await dialog.locator('button[value="ok"]').click();
  await expect(dialog.locator('[data-sc-msg="divisor"]')).toBeVisible();
  await expect(dialog.locator('[data-sc-n]')).toHaveText('3');
  await field('rows').fill('1');
  await field('columns').fill('2');
  await dialog.locator('button[value="ok"]').click();
  await expect(dialog).toBeHidden();
  // (the text goes over the new columns from the left, as in Word)
  expect((await drawn(page))[0]).toBe('A1 | B1/B2 (3×1) | B3 (3×1) | C1');
  await page.evaluate(() => (window as any).__ed.undo());

  // The ribbon's Table tab works on the cells selected, and leaves them selected.
  await select(page, 'A1', 'B2');
  await page.locator(`${ROOT} .dxr-tab[data-tab="table"]`).click();
  await page.locator(`${ROOT} button[data-tt="alignBottom"]`).click();
  expect(await selected(page)).toEqual(['A1', 'B1', 'A2', 'B2']);
  for (const [text, align] of [['B1', 'bottom'], ['A2', 'bottom'], ['C1', 'top']] as const)
    expect(await cell(page, text).evaluate((td) => getComputedStyle(td).verticalAlign)).toBe(align);
  await page.locator(`${ROOT} button[data-tt="mergeRight"]`).click();
  expect((await drawn(page))[0]).toBe('A1/B1/A2/B2 (2×2) | C1');
  expect(await page.evaluate(() => (window as any).__commands.at(-1))).toEqual({ name: 'mergeCells', args: {} });
});
