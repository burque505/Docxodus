import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * The arrow keys in and around tables, as Word 16 moves the caret (measured with its own key messages on the table below):
 * Up and Down go on in the cell, then to the cell under the caret's column, and into and out of the table the same way;
 * Left, Right and Ctrl with an arrow go cell by cell. Word also stops on a row's end mark, which the page does not show.
 */

const P = (text: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${text ? `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>` : ''}</w:p>`;
const cell = (content: string, tcPr = '', w = 3000) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc>`;
const row = (cells: string[], trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells.join('')}</w:tr>`;
const table = (rows: string[], columns = 3, w = 3000) => `<w:tbl><w:tblPr><w:tblW w:w="${columns * w}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${w}"/>`.repeat(columns)}</w:tblGrid>${rows.join('')}</w:tbl>`;

function docx(body: string, header = '') {
  const type = (p: string, k: string) => `<Override PartName="/word/${p}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml"/>`;
  const rel = (id: string, k: string, t: string) => `<Relationship Id="${id}" Type="${R_NS}/${k}" Target="${t}"/>`;
  const rels = (inner: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${inner}</Relationships>`;
  return storedZip(Object.entries({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + type('document', 'document.main') + type('styles', 'styles') + (header ? type('header1', 'header') : '') + '</Types>',
    '_rels/.rels': rels(rel('d', 'officeDocument', 'word/document.xml')),
    'word/_rels/document.xml.rels': rels(rel('s', 'styles', 'styles.xml') + (header ? rel('h', 'header', 'header1.xml') : '')),
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${body}<w:sectPr>${header ? '<w:headerReference w:type="default" r:id="h"/>' : ''}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    ...(header ? { 'word/header1.xml': `<w:hdr xmlns:w="${W_NS}">${header}</w:hdr>` } : {}),
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

async function open(page: Page, file: Uint8Array, paginated: boolean) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(([bytes, paginated]) => {
    const w = window as any, host = document.createElement('div');
    document.body.prepend(host);
    w.editor = w.Docxodus.DocxEditor.open(host, new Uint8Array(bytes as number[]), w.Docxodus, { paginated, headerFooter: true });
  }, [Array.from(file), paginated] as const);
  await page.locator('[data-anchor][contenteditable="true"]').first().waitFor();
}

/** Put the caret at character `at` of the block starting with `text` (from its end when negative: -1 is the end). */
const caret = (page: Page, text: string, at: number) => page.evaluate(([text, at]) => {
  const block = Array.from(document.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]')).find((b) => !b.querySelector('[data-anchor]') && b.textContent!.trim().startsWith(text as string))!;
  block.scrollIntoView({ block: 'center' });
  block.focus();
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
  let node = walker.nextNode() as Text;
  while (!node.data.trim()) node = walker.nextNode() as Text;
  getSelection()!.collapse(node, (at as number) < 0 ? node.length + 1 + (at as number) : at as number);
}, [text, at] as const);

/** The caret's block (its first word or two) and the character it is at. */
const where = (page: Page) => page.evaluate(() => {
  const selection = getSelection()!, node = selection.focusNode;
  const block = (node instanceof Element ? node : node?.parentElement)?.closest('[data-anchor][contenteditable="true"]');
  if (!block) return 'nowhere';
  const range = document.createRange();
  range.setStart(block, 0);
  range.setEnd(node!, selection.focusOffset);
  return `${block.textContent!.trim().split(' ')[0]}@${range.toString().length}`;
});

async function walk(page: Page, keys: string, times = 1) {
  const path: string[] = [];
  for (const key of keys.split(' ')) for (let i = 0; i < times; i++) {
    await page.keyboard.press(key);
    await page.evaluate(() => new Promise((done) => requestAnimationFrame(() => done(null))));
    path.push(await where(page));
  }
  return path;
}

// R1: A1 (three paragraphs) B1 C1; R2: A2 over two columns, C2; R3: A3 B3 C3; R4: A4 B4 and C3 merged down.
const WORDS = table([
  row([cell(P('A1a one') + P('A1b two') + P('A1c three')), cell(P('B1 words')), cell(P('C1 words'))]),
  row([cell(P('A2 a wide cell with words over both columns'), '<w:gridSpan w:val="2"/>', 6000), cell(P('C2 words'))]),
  row([cell(P('A3 words')), cell(P('B3 words')), cell(P('C3 tall'), '<w:vMerge w:val="restart"/>')]),
  row([cell(P('A4 words')), cell(P('B4 words')), cell(P(''), '<w:vMerge/>')]),
]);
const LONG = 'one line of text that is over the last column too';
const BODY = P('First') + P(`Before ${LONG}`) + WORDS + P(`After ${LONG}`) + P('Last');
const blocks = (path: string[]) => path.map((p) => p.split('@')[0]);

for (const paginated of [false, true]) test.describe(paginated ? 'page view' : 'flow view', () => {
  for (const [column, at, down, up] of [
    ['first', 3, ['A1a', 'A1b', 'A1c', 'A2', 'A3', 'A4', 'After'], ['A4', 'A3', 'A2', 'A1c', 'A1b', 'A1a', 'Before']],
    ['second', 30, ['B1', 'A2', 'B3', 'B4', 'After'], ['B4', 'B3', 'A2', 'B1', 'Before']],
    ['third', 54, ['C1', 'C2', 'C3', 'After'], ['B4', 'C3', 'C2', 'C1', 'Before']],
  ] as const) test(`Down and Up through a table keep the column: the ${column}`, async ({ page }) => {
    await open(page, docx(BODY), paginated);
    for (const [from, key, path] of [['Before', 'ArrowDown', down], ['After', 'ArrowUp', up]] as const) {
      await caret(page, from, at);
      const taken = await walk(page, key, path.length);
      expect(blocks(taken)).toEqual(path);
      expect(Math.abs(Number(taken[taken.length - 1].split('@')[1]) - at)).toBeLessThanOrEqual(1);
    }
  });

  test('Left and Right go from cell to cell, row to row, and into and out of the table', async ({ page }) => {
    await open(page, docx(BODY), paginated);
    for (const [text, at, key, to] of [
      ['Before', -1, 'ArrowRight', 'A1a@0'], ['A1a', -1, 'ArrowRight', 'A1b@0'], ['A1c', -1, 'ArrowRight', 'B1@0'], ['C1', -1, 'ArrowRight', 'A2@0'],
      ['C3', -1, 'ArrowRight', 'A4@0'], ['B4', -1, 'ArrowRight', 'After@0'], ['After', 0, 'ArrowLeft', 'B4@8'], ['A2', 0, 'ArrowLeft', 'C1@8'],
      ['B1', 0, 'ArrowLeft', 'A1c@9'], ['A1a', 0, 'ArrowLeft', `Before@${`Before ${LONG}`.length}`], ['A1c', -1, 'Control+ArrowRight', 'B1@0'],
      ['C1', -1, 'Control+ArrowRight', 'A2@0'], ['B1', 0, 'Control+ArrowLeft', 'A1c@9'], ['A2', 0, 'Control+ArrowLeft', 'C1@8'],
    ] as const) {
      await caret(page, text, at);
      expect([text, key, ...await walk(page, key)]).toEqual([text, key, to]);
    }
  });

  test('Ctrl+Down and Ctrl+Up go paragraph by paragraph through the cells', async ({ page }) => {
    await open(page, docx(BODY), paginated);
    const order = ['Before', 'A1a', 'A1b', 'A1c', 'B1', 'C1', 'A2', 'C2', 'A3', 'B3', 'C3', 'A4', 'B4', 'After'];
    await caret(page, 'Before', 0);
    expect(await walk(page, 'Control+ArrowDown', order.length - 1)).toEqual(order.slice(1).map((b) => `${b}@0`));
    expect(await walk(page, 'Control+ArrowUp', order.length - 1)).toEqual(order.slice(0, -1).reverse().map((b) => `${b}@0`));
  });

  test('inside a cell of several lines Down and Up go line by line, and typing lands in the cell reached', async ({ page }) => {
    await open(page, docx(table([row([cell(P('Long words that take some lines of this narrow cell')), cell(P('beside'))]), row([cell(P('under')), cell(P(''))])], 2, 2000) + P('End')), paginated);
    await caret(page, 'Long', 2);
    const path = blocks(await walk(page, 'ArrowDown', 6));
    expect(path[0]).toBe('Long');
    expect(path.slice(path.indexOf('under'))).toEqual(['under', 'End', 'End'].slice(0, 6 - path.indexOf('under')));
    await caret(page, 'beside', 3);
    await page.keyboard.press('ArrowDown');
    await page.keyboard.type('typed');
    expect(await where(page)).toBe('typed@5');
    expect(blocks(await walk(page, 'ArrowLeft', 6)).at(-1)).toBe('under');
  });

  test('a nested table is gone through as part of its cell', async ({ page }) => {
    const nested = table([row([cell(P('N1'), '', 1200), cell(P('N2'), '', 1200)]), row([cell(P('N3'), '', 1200), cell(P('N4'), '', 1200)])], 2, 1200);
    await open(page, docx(P('Top') + table([row([cell(P('Over') + nested + P('Beneath')), cell(P('beside'))]), row([cell(P('under')), cell(P('corner'))])], 2) + P('End')), paginated);
    await caret(page, 'Top', 1);
    expect(blocks(await walk(page, 'ArrowDown', 6))).toEqual(['Over', 'N1', 'N3', 'Beneath', 'under', 'End']);
    expect(blocks(await walk(page, 'ArrowUp', 6))).toEqual(['under', 'Beneath', 'N3', 'N1', 'Over', 'Top']);
    await caret(page, 'N4', -1);
    expect(await walk(page, 'ArrowRight')).toEqual(['Beneath@0']);
    expect(await walk(page, 'ArrowLeft')).toEqual(['N4@2']);
  });
});

test.describe('a table over two pages', () => {
  const lines = Array.from({ length: 70 }, (_, i) => `L${String(i + 1).padStart(2, '0')} of the cell`);
  /** The first words of the blocks on the first page. */
  const firstPage = (page: Page) => page.evaluate(() => Array.from(document.querySelector('.page-box')!.querySelectorAll('[data-anchor][contenteditable="true"]')).map((b) => b.textContent!.trim().split(' ')[0]));

  test('a row that runs over the page: Down and Up stay in the cell, and pass its other piece from the cell beside', async ({ page }) => {
    await open(page, docx(table([row([cell(lines.map((l) => P(l)).join('')), cell(P('beside it'))]), row([cell(P('under')), cell(P('corner'))])], 2) + P('End')), true);
    const last = Number((await firstPage(page)).filter((b) => /^L\d/.test(b)).at(-1)!.slice(1));
    expect(last).toBeGreaterThan(10);
    expect(last).toBeLessThan(70);
    const name = (n: number) => lines[n - 1].split(' ')[0];
    await caret(page, name(last), 2);
    expect(await walk(page, 'ArrowDown ArrowUp')).toEqual([`${name(last + 1)}@2`, `${name(last)}@2`]);
    await caret(page, name(last), -1);
    expect(blocks(await walk(page, 'ArrowRight ArrowLeft'))).toEqual([name(last + 1), name(last)]);
    await caret(page, 'beside', 2);
    expect(blocks(await walk(page, 'ArrowDown ArrowUp'))).toEqual(['corner', 'beside']);
    await caret(page, 'L70', -1);
    expect(await walk(page, 'ArrowRight ArrowLeft')).toEqual(['beside@0', 'L70@15']);
    await caret(page, 'beside', -1);
    expect(await walk(page, 'ArrowRight ArrowLeft')).toEqual(['under@0', 'beside@9']);
  });

  test('repeated header rows are passed by', async ({ page }) => {
    const rows = lines.map((l) => row([cell(P(l)), cell(P(`M${l.slice(1)}`))]));
    await open(page, docx(P('Top') + table([row([cell(P('Head')), cell(P('Heading'))], '<w:tblHeader/>'), ...rows], 2) + P('End')), true);
    expect(await page.evaluate(() => document.querySelectorAll('[data-docx-repeated-header-row="true"]').length)).toBeGreaterThan(0);
    const last = Number((await firstPage(page)).filter((b) => /^M\d/.test(b)).at(-1)!.slice(1)), name = (n: number) => lines[n - 1].split(' ')[0].replace('L', 'M');
    await caret(page, name(last), 2);
    expect(await walk(page, 'ArrowDown ArrowUp')).toEqual([`${name(last + 1)}@2`, `${name(last)}@2`]);
    await caret(page, name(last), -1);
    expect(await walk(page, 'ArrowRight ArrowLeft')).toEqual([`${name(last + 1).replace('M', 'L')}@0`, `${name(last)}@15`]);
  });
});

// (a header opened for editing lists its table's paragraphs one below the other)
test('a table in a header: the keys go through it and out', async ({ page }) => {
  await open(page, docx(P('Body'), table([row([cell(P('H1 left')), cell(P('H2 right'))]), row([cell(P('H3 left')), cell(P('H4 right'))])], 2) + P('Hend')), true);
  await page.locator('.page-header').getByText('H2 right').first().dblclick();
  await expect.poll(() => page.evaluate(() => Array.from(document.querySelectorAll('[data-anchor][contenteditable="true"]')).some((b) => b.textContent!.startsWith('H2')))).toBe(true);
  await caret(page, 'H1', 1);
  expect(blocks(await walk(page, 'ArrowDown', 4)).at(-1)).toBe('Hend');
  expect(blocks(await walk(page, 'ArrowUp', 4)).at(-1)).toBe('H1');
  await caret(page, 'H2', -1);
  expect(await walk(page, 'ArrowRight ArrowLeft')).toEqual(['H3@0', 'H2@8']);
});

test('highlights show in Word\'s colors, the ones the ribbon offers', async ({ page }) => {
  const colors: Record<string, string> = {
    yellow: 'ffff00', green: '00ff00', cyan: '00ffff', magenta: 'ff00ff', blue: '0000ff', red: 'ff0000', darkBlue: '000080', darkCyan: '008080',
    darkGreen: '008000', darkMagenta: '800080', darkRed: '800000', darkYellow: '808000', darkGray: '808080', lightGray: 'c0c0c0', black: '000000',
  };
  const runs = Object.keys(colors).map((c) => `<w:r><w:rPr><w:highlight w:val="${c}"/></w:rPr><w:t>in-${c}</w:t></w:r>`).join('');
  await open(page, docx(`<w:p>${runs}</w:p>`), false);
  const shown = await page.evaluate((names) => Object.fromEntries(names.map((name) => {
    const text = Array.from(document.querySelectorAll('[data-anchor][contenteditable="true"] *')).filter((e) => e.textContent === `in-${name}`).pop()!;
    let at: Element | null = text;
    while (at && getComputedStyle(at).backgroundColor === 'rgba(0, 0, 0, 0)') at = at.parentElement;
    return [name, getComputedStyle(at!).backgroundColor.match(/\d+/g)!.map((n) => Number(n).toString(16).padStart(2, '0')).join('')];
  })), Object.keys(colors));
  expect(shown).toEqual(colors);
});
