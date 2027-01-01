import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * (dAHKxodus fork) A selection over several paragraphs, deleted or typed over, as Word 16 does it (measured with key
 * presses). With changes tracked everything selected is struck where it stands, the paragraphs and tables between the
 * ends with it, and the last paragraph takes the first one's formatting; a selection from the first paragraph's start
 * takes that paragraph whole, and the last one keeps its own. Accepting gives what the deletion gives untracked.
 * Paragraphs of one table cell are text like any other: the row stays.
 */

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const P = (text: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${run(text)}</w:p>`;
const jc = (value: string) => `<w:jc w:val="${value}"/>`;
const heading = '<w:pStyle w:val="Heading1"/>';
const cell = (content: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const table = (...rows: string[][]) => '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>'
  + rows.map((row) => `<w:tr>${row.map(cell).join('')}</w:tr>`).join('') + '</w:tbl>';

function docx(body: string) {
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const type = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  return Array.from(storedZip(Object.entries({
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + type('document', 'document.main') + type('styles', 'styles') + '</Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('d', 'officeDocument', 'word/document.xml')}</Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('s', 'styles', 'styles.xml')}</Relationships>`,
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>`,
  }).map(([name, value]) => ({ name, data: xml(value) }))));
}

async function open(page: Page, body: string, options: object) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(([bytes, options]) => {
    const w = window as any;
    w.failures = [];
    const host = document.createElement('div');
    document.body.prepend(host);
    w.editor = w.Docxodus.DocxEditor.open(host, new Uint8Array(bytes as number[]), w.Docxodus,
      { typingUndo: 'word', onEditFailed: (failure: unknown) => w.failures.push(failure), ...(options as object) });
  }, [docx(body), options] as const);
  await page.waitForFunction(() => document.querySelector('[data-anchor][contenteditable="true"]'));
}

/** The document as saved, or as it is once every change in it is accepted or rejected: each paragraph as
 *  "style,alignment: text", struck text as -text-, inserted as +text+, a deleted mark as ¶-; those in cells too. */
const saved = (page: Page, resolve: 'as saved' | 'accepted' | 'rejected' = 'as saved') => page.evaluate((resolve) => {
  const w = window as any, session = w.Docxodus.openTypedSession(w.editor.save());
  try {
    if (resolve !== 'as saved') {
      const result = resolve === 'accepted' ? session.acceptAllRevisions() : session.rejectAllRevisions();
      if (!result.success) return [`refused: ${result.error?.code}`];
    }
    const part = (el: Element | undefined, name: string) => el && Array.from(el.children).find((c) => c.localName === name);
    const show = (id: string) => {
      const p = new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml').documentElement;
      const W = p.namespaceURI, pPr = part(p, 'pPr');
      const look = ['pStyle', 'jc'].map((name) => part(pPr, name)?.getAttributeNS(W, 'val')).filter(Boolean).join(',');
      const text = Array.from(p.getElementsByTagNameNS(W, '*')).map((e) => e.localName === 'delText' ? `-${e.textContent}-`
        : e.localName !== 't' ? '' : e.closest('ins') ? `+${e.textContent}+` : e.textContent).join('');
      return `${look ? `${look}: ` : ''}${text}${part(part(pPr, 'rPr'), 'del') ? '¶-' : ''}`;
    };
    return Object.keys(session.project().anchorIndex).filter((id) => /^(p|li|h):/.test(id)).map(show);
  } finally { session.close(); }
}, resolve);

/** Select from character `from` of the paragraph starting with `a` to character `to` of the one starting with `b`. */
const select = (page: Page, [a, from]: [string, number], [b, to]: [string, number]) => page.evaluate(([a, from, b, to]) => {
  const texts: Text[] = [], walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) if (n.parentElement!.closest('[data-anchor][contenteditable="true"]')) texts.push(n as Text);
  const start = texts.find((n) => n.data.startsWith(a as string))!, end = texts.find((n) => n.data.startsWith(b as string))!;
  start.parentElement!.closest<HTMLElement>('[data-anchor][contenteditable="true"]')!.focus();
  getSelection()!.setBaseAndExtent(start, from as number, end, to as number);
}, [a, from, b, to] as const);

const press = async (page: Page, key: string) => {
  if (key.length === 1) await page.keyboard.type(key); else await page.keyboard.press(key);
};
const failures = (page: Page) => page.evaluate(() => (window as any).failures);

const FIVE = P('First one here') + P('Second one here', jc('center')) + P('Third one here', jc('right')) + P('Fourth one here', jc('both')) + P('Fifth one here');
const REST = ['both: Fourth one here', 'Fifth one here'];
const TABLE = table([P('cell a'), P('cell b')], [P('cell c'), P('cell d')]);
const STRUCK = ['a', 'b', 'c', 'd'].map((name) => `-cell ${name}-¶-`);

const deletions: { name: string; body: string; from: [string, number]; to: [string, number]; tracked: string[]; accepted: string[] }[] = [
  { name: 'two paragraphs', body: FIVE, from: ['First', 6], to: ['Second', 7],
    tracked: ['First -one here-¶-', '-Second -one here', 'right: Third one here', ...REST], accepted: ['First one here', 'right: Third one here', ...REST] },
  { name: 'three paragraphs', body: FIVE, from: ['First', 6], to: ['Third', 6],
    tracked: ['First -one here-¶-', 'center: -Second one here-¶-', '-Third -one here', ...REST], accepted: ['First one here', ...REST] },
  { name: 'five paragraphs', body: FIVE, from: ['First', 6], to: ['Fifth', 6],
    tracked: ['First -one here-¶-', 'center: -Second one here-¶-', 'right: -Third one here-¶-', 'both: -Fourth one here-¶-', '-Fifth -one here'], accepted: ['First one here'] },
  { name: 'three paragraphs with no space at either end', body: FIVE, from: ['First', 3], to: ['Third', 3],
    tracked: ['Fir-st one here-¶-', 'center: -Second one here-¶-', '-Thi-rd one here', ...REST], accepted: ['Firrd one here', ...REST] },
  { name: 'from a paragraph\'s start into the third', body: FIVE, from: ['First', 0], to: ['Third', 6],
    tracked: ['-First one here-¶-', 'center: -Second one here-¶-', 'right: -Third -one here', ...REST], accepted: ['right: one here', ...REST] },
  { name: 'whole paragraphs, to the next one\'s start', body: FIVE, from: ['First', 0], to: ['Third', 0],
    tracked: ['-First one here-¶-', 'center: -Second one here-¶-', 'right: Third one here', ...REST], accepted: ['right: Third one here', ...REST] },
  { name: 'a heading from its start', body: P('Heading', heading) + FIVE, from: ['Heading', 0], to: ['Second', 7],
    tracked: ['Heading1: -Heading-¶-', '-First one here-¶-', 'center: -Second -one here', 'right: Third one here', ...REST], accepted: ['center: one here', 'right: Third one here', ...REST] },
  { name: 'a heading from inside it', body: P('Heading', heading) + FIVE, from: ['Heading', 4], to: ['Second', 6],
    tracked: ['Heading1: Head-ing-¶-', '-First one here-¶-', 'Heading1: -Second- one here', 'right: Third one here', ...REST], accepted: ['Heading1: Head one here', 'right: Third one here', ...REST] },
  { name: 'a table between', body: P('First one here') + TABLE + P('Second one here', jc('center')) + P('Last'), from: ['First', 6], to: ['Second', 7],
    tracked: ['First -one here-¶-', ...STRUCK, '-Second -one here', 'Last'], accepted: ['First one here', 'Last'] },
  { name: 'a table between, from a paragraph\'s start', body: P('First one here', jc('right')) + TABLE + P('Second one here', jc('center')) + P('Last'), from: ['First', 0], to: ['Second', 7],
    tracked: ['right: -First one here-¶-', ...STRUCK, 'center: -Second -one here', 'Last'], accepted: ['center: one here', 'Last'] },
  { name: 'paragraphs and a table between', body: P('First one here') + P('Between') + TABLE + P('Between too') + P('Last one'), from: ['First', 6], to: ['Last', 5],
    tracked: ['First -one here-¶-', '-Between-¶-', ...STRUCK, '-Between too-¶-', '-Last -one'], accepted: ['First one'] },
  { name: 'a bookmark\'s ends between', body: P('First one here') + '<w:bookmarkStart w:id="7" w:name="b"/>' + P('Second one here') + '<w:bookmarkEnd w:id="7"/>' + P('Third one here'), from: ['First', 6], to: ['Third', 6],
    tracked: ['First -one here-¶-', '-Second one here-¶-', '-Third -one here'], accepted: ['First one here'] },
];

for (const paginated of [true, false]) test.describe(paginated ? 'in page view' : 'in flow view', () => {
  for (const { name, body, from, to, tracked, accepted } of deletions) {
    test(`tracked: ${name}, struck where it stands`, async ({ page }) => {
      await open(page, body, { paginated, trackedChanges: 1, revisionAuthor: 'R' });
      const before = await saved(page);
      await select(page, from, to);
      await press(page, 'Backspace');
      await expect.poll(() => saved(page)).toEqual(tracked);
      expect(await saved(page, 'accepted')).toEqual(accepted);
      expect(await saved(page, 'rejected')).toEqual(before);
      await press(page, 'Control+z');
      await expect.poll(() => saved(page)).toEqual(before);
      expect(await failures(page)).toEqual([]);
    });
    test(`untracked: ${name}, gives what accepting gives`, async ({ page }) => {
      await open(page, body, { paginated });
      const before = await saved(page);
      await select(page, from, to);
      await press(page, 'Delete');
      await expect.poll(() => saved(page)).toEqual(accepted);
      await press(page, 'Control+z');
      await expect.poll(() => saved(page)).toEqual(before);
      expect(await failures(page)).toEqual([]);
    });
  }

  test('tracked: typed over from a table into the text after it, then more typed', async ({ page }) => {
    // (the caret went to a paragraph before the text typed: what is struck stays on the page)
    await open(page, P('First one here') + TABLE + P('Between') + P('Third one here'), { paginated, trackedChanges: 1, revisionAuthor: 'R' });
    const before = await saved(page);
    await select(page, ['cell c', 2], ['Third', 6]);
    await press(page, 'X');
    await expect.poll(() => saved(page)).toEqual(['First one here', 'cell a', 'cell b', '-cell c-¶-', '-cell d-¶-', '-Between-¶-', '-Third -+X+one here']);
    await page.keyboard.type('yz ');
    expect(await saved(page, 'accepted')).toEqual(['First one here', 'cell a', 'cell b', 'Xyz one here']);
    expect(await saved(page, 'rejected')).toEqual(before);
    expect(await failures(page)).toEqual([]);
  });
  test('Backspace joins two paragraphs that hold the same word, and the word deleted is the one at the caret', async ({ page }) => {
    await open(page, P('ab') + P('last'), { paginated });
    await select(page, ['ab', 2], ['ab', 2]);
    await page.keyboard.type('one');
    await press(page, 'Home');
    await press(page, 'Delete');
    await press(page, 'Delete');
    await press(page, 'Enter');
    await press(page, 'ArrowUp');
    await page.keyboard.type('one');
    await press(page, 'ArrowDown');
    await press(page, 'Home');
    await press(page, 'Backspace');
    await expect.poll(() => saved(page)).toEqual(['one one', 'last']);
    await press(page, 'Control+Backspace');
    await page.keyboard.type('two');
    await expect.poll(() => saved(page)).toEqual(['two one', 'last']);
    expect(await failures(page)).toEqual([]);
  });

  for (const [between, middle, struck] of [['paragraph', P('Second one here'), ['-Second one here-¶-']], ['table', TABLE, STRUCK]] as const) {
    const body = P('First one here') + middle + P('Third one here');
    test(`tracked: typed over with a ${between} between, then more typed`, async ({ page }) => {
      await open(page, body, { paginated, trackedChanges: 1, revisionAuthor: 'R' });
      const before = await saved(page);
      await select(page, ['First', 6], ['Third', 6]);
      await press(page, 'X');
      await expect.poll(() => saved(page)).toEqual(['First -one here-+X+¶-', ...struck, '-Third -one here']);
      await page.keyboard.type('yz ');
      expect(await saved(page, 'accepted')).toEqual(['First Xyz one here']);
      expect(await saved(page, 'rejected')).toEqual(before);
      expect(await failures(page)).toEqual([]);
    });
    test(`tracked: Enter over a selection with a ${between} between leaves two paragraphs`, async ({ page }) => {
      await open(page, body, { paginated, trackedChanges: 1, revisionAuthor: 'R' });
      await select(page, ['First', 6], ['Third', 6]);
      await press(page, 'Enter');
      await expect.poll(() => saved(page, 'accepted')).toEqual(['First ', 'one here']);
      expect(await failures(page)).toEqual([]);
    });
  }
});

test.describe('paragraphs of one table cell', () => {
  const body = table([FIVE, P('beside')], [P('below'), P('corner')]) + P('after');
  const others = ['beside', 'below', 'corner', 'after'];
  /** The middle of character `at` of the paragraph starting with `text`, on the screen. */
  const spot = (page: Page, text: string, at: number) => page.evaluate(([text, at]) => {
    const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    let n = walker.nextNode() as Text;
    while (!n.data.startsWith(text as string) || !n.parentElement!.closest('[data-anchor][contenteditable="true"]')) n = walker.nextNode() as Text;
    const range = document.createRange();
    range.setStart(n, at as number);
    range.setEnd(n, (at as number) + 1);
    const box = range.getBoundingClientRect();
    return { x: box.left + 1, y: box.top + box.height / 2 };
  }, [text, at] as const);
  const ways: Record<string, (page: Page) => Promise<void>> = {
    'dragged over': async (page) => {
      const from = await spot(page, 'First', 6), to = await spot(page, 'Third', 6);
      await page.mouse.move(from.x, from.y);
      await page.mouse.down();
      await page.mouse.move(to.x, to.y, { steps: 8 });
      await page.mouse.up();
    },
    'taken with Shift+click': async (page) => {
      const from = await spot(page, 'First', 6), to = await spot(page, 'Third', 6);
      await page.mouse.click(from.x, from.y);
      await page.keyboard.down('Shift');
      await page.mouse.click(to.x, to.y);
      await page.keyboard.up('Shift');
    },
  };
  for (const [way, take] of Object.entries(ways)) for (const tracked of [false, true]) {
    test(`${way}, ${tracked ? 'tracked' : 'untracked'}: their text goes, the row stays`, async ({ page }) => {
      await open(page, body, { paginated: true, ...(tracked ? { trackedChanges: 1, revisionAuthor: 'R' } : {}) });
      const before = await saved(page);
      await take(page);
      expect(await page.locator('td.docx-cell-selected').count()).toBe(0);
      await press(page, 'Backspace');
      const joined = ['First one here', ...REST, ...others];
      await expect.poll(() => saved(page)).toEqual(tracked
        ? ['First -one here-¶-', 'center: -Second one here-¶-', '-Third -one here', ...REST, ...others] : joined);
      if (tracked) expect(await saved(page, 'accepted')).toEqual(joined);
      await press(page, 'Control+z');
      await expect.poll(() => saved(page)).toEqual(before);
      expect(await failures(page)).toEqual([]);
    });
  }

  test('typed over', async ({ page }) => {
    await open(page, body, { paginated: true });
    await select(page, ['First', 6], ['Third', 6]);
    await press(page, 'X');
    await expect.poll(() => saved(page)).toEqual(['First Xone here', ...REST, ...others]);
  });

  const lines = Array.from({ length: 70 }, (_, i) => `Line ${String(i + 1).padStart(2, '0')} of the cell`);
  const long = table([lines.map((line) => P(line)).join(''), P('beside')], [P('below'), P('corner')]) + P('after');

  test('a cell that runs over two pages: still its text, not the row', async ({ page }) => {
    await open(page, long, { paginated: true });
    await select(page, ['Line 03', 5], ['Line 68', 5]);
    await press(page, 'Backspace');
    await expect.poll(() => saved(page)).toEqual(['Line 01 of the cell', 'Line 02 of the cell', 'Line 68 of the cell', 'Line 69 of the cell', 'Line 70 of the cell', ...others]);
    expect(await failures(page)).toEqual([]);
  });

  // The page draws the cell once on each page, the cell beside it on the first between the two.
  const overThePage = async (page: Page) => {
    await open(page, long, { paginated: true });
    const last = await page.evaluate(() => Array.from(document.querySelector('.page-box td')!.querySelectorAll('[data-anchor][contenteditable="true"]')).length);
    expect(last).toBeGreaterThan(10);
    expect(last).toBeLessThan(65);
    return last;    // (the number of the page's last line)
  };
  const ends = (page: Page) => page.evaluate(() => {
    const line = (n: Node | null) => (n instanceof Element ? n : n?.parentElement)?.closest('[data-anchor][contenteditable="true"]')?.textContent;
    const range = getSelection()!.getRangeAt(0);
    return [line(range.startContainer), line(range.endContainer), document.querySelectorAll('td.docx-cell-selected').length];
  });
  const caret = (page: Page, line: string, at: number) => select(page, [line, at], [line, at]);

  for (const [key, from, times, first, last] of [
    ['Shift+ArrowDown', -1, 4, -1, 3], ['Shift+ArrowUp', 3, 4, -1, 3], ['Shift+ArrowRight', 0, 1, 0, 1], ['Shift+ArrowLeft', 1, 1, 0, 1],
    ['Control+Shift+ArrowDown', -1, 4, -1, 2], ['Control+Shift+ArrowUp', 2, 4, -1, 2],
  ] as const) test(`${key} goes on past the page's end in a cell that runs over two pages`, async ({ page }) => {
    const n = await overThePage(page);
    const line = (i: number) => lines[n - 1 + i];
    await caret(page, line(from), key === 'Shift+ArrowRight' ? line(from).length : key === 'Shift+ArrowLeft' || key === 'Control+Shift+ArrowDown' ? 0
      : key === 'Control+Shift+ArrowUp' ? line(from).length : 5);
    for (let i = 0; i < times; i++) await press(page, key);
    expect(await ends(page)).toEqual([line(first), line(last), 0]);
    const before = await saved(page);
    await press(page, 'Delete');
    await expect.poll(async () => (await saved(page)).length).toBe(before.length - (last - first));
    expect((await saved(page)).slice(-5)).toEqual([lines[69], ...others]);
    await press(page, 'Control+z');
    await expect.poll(() => saved(page)).toEqual(before);
    expect(await failures(page)).toEqual([]);
  });

  for (const key of ['Backspace', 'Delete']) test(`${key} joins the lines on the two sides of the page's end in such a cell`, async ({ page }) => {
    const n = await overThePage(page);
    if (key === 'Delete') await caret(page, lines[n - 1], lines[n - 1].length); else await caret(page, lines[n], 0);
    await press(page, key);
    await expect.poll(() => saved(page)).toEqual([...lines.slice(0, n - 1), `${lines[n - 1]} ${lines[n]}`, ...lines.slice(n + 1), ...others]);
    await press(page, 'X');
    await expect.poll(async () => (await saved(page))[n - 1]).toBe(`${lines[n - 1]}X ${lines[n]}`);
    expect(await failures(page)).toEqual([]);
  });

  test('a selection from the text before the table still takes the row whole', async ({ page }) => {
    await open(page, P('Before it') + body, { paginated: true });
    await select(page, ['Before', 7], ['Third', 6]);
    await press(page, 'Backspace');
    await expect.poll(() => saved(page)).toEqual(['Before ', 'below', 'corner', 'after']);
  });
});

test('Go To selects a bookmark whose end stands between two paragraphs, as Word writes one that takes a paragraph\'s mark in', async ({ page }) => {
  await open(page, P('Before') + '<w:p><w:bookmarkStart w:id="7" w:name="Clause"/>' + run('The clause') + '</w:p>' + P('its end') + '<w:bookmarkEnd w:id="7"/>' + P('After'), {});
  expect(await page.evaluate(() => (window as any).editor.goToBookmark('Clause'))).toBe(true);
  expect(await page.evaluate(() => { const r = getSelection()!.getRangeAt(0); return [r.startContainer.textContent, r.startOffset, r.endContainer.textContent, r.endOffset]; }))
    .toEqual(['The clause', 0, 'its end', 7]);
  expect(await page.evaluate(() => (window as any).editor.bookmarkPositions().map((b: any) => b.name))).toEqual(['Clause']);
});
