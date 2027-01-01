import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * (dAHKxodus fork) Accept, Reject, Accept all and Reject all leave the caret, or the selection, at its place in the text, as
 * Word does (measured, Word 16). They put it at the start of its paragraph, so what was typed next went there. And the count
 * on the Review tab follows the typing, not only its pauses.
 */

test.describe.configure({ mode: 'parallel' });

const ME = 'w:author="Me" w:date="2026-01-01T00:00:00Z"', OTHER = 'w:author="Someone Else" w:date="2026-01-01T00:00:00Z"';
let id = 1;
const R = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const I = (t: string, who = ME) => `<w:ins w:id="${id++}" ${who}>${R(t)}</w:ins>`;
const D = (t: string, who = ME) => `<w:del w:id="${id++}" ${who}><w:r><w:delText xml:space="preserve">${t}</w:delText></w:r></w:del>`;
const P = (content: string, mark = '') => `<w:p><w:pPr><w:rPr>${mark && `<w:${mark} w:id="${id++}" ${ME}/>`}</w:rPr></w:pPr>${content}</w:p>`;

function docx(body: string, footer = ''): Uint8Array {
  const rels = (...list: [string, string, string][]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([i, kind, target]) => `<Relationship Id="${i}" Type="${R_NS}/${kind}" Target="${target}"/>`).join('')}</Relationships>`;
  const type = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  return storedZip(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type('document', 'document.main')}${footer && type('footer1', 'footer')}</Types>`,
    '_rels/.rels': rels(['d', 'officeDocument', 'word/document.xml']),
    ...(footer ? { 'word/_rels/document.xml.rels': rels(['f', 'footer', 'footer1.xml']), 'word/footer1.xml': `<w:ftr xmlns:w="${W_NS}">${footer}</w:ftr>` } : {}),
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${body}<w:sectPr>${footer && '<w:footerReference w:type="default" r:id="f"/>'}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
  }).map(([name, v]) => ({ name, data: xml(v) })));
}

async function open(page: Page, body: string, paginated = true, footer = '') {
  await page.setViewportSize({ width: 1500, height: 900 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(([bytes, paginated]) => {
    const w = window as any, host = document.createElement('div');
    host.id = 'host'; host.style.height = '860px'; document.body.prepend(host);
    const ribbon = w.ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', formatAtCaret: 'typing', showRevisions: true, trackedChanges: 1, revisionAuthor: 'Me' });
    ribbon.setExports(w.Docxodus); ribbon.open(new Uint8Array(bytes as number[]), 'a.docx');
    host.querySelectorAll('.dxr-loader').forEach((e) => e.remove());
    ribbon.editor.setPaginated(paginated);
    host.querySelector<HTMLElement>('[data-tab="review"]')!.click();
  }, [Array.from(docx(body, footer)), paginated] as const);
}

const BLOCKS = '#host [data-anchor][contenteditable="true"]';
/** Put the caret before `|` of the text shown (struck text included), or select from `[` to `]`. */
async function at(page: Page, marked: string) {
  await page.evaluate(([marked, sel]) => {
    const clean = (s: string) => s.replace(/[\u200e\u200f]/g, '').replace(/\u00a0/g, ' ');
    const blocks = [...document.querySelectorAll<HTMLElement>(sel)].filter((b) => !b.closest('#pagination-staging'));
    const point = (sign: string) => {
      const line = marked.split('/').find((l) => l.includes(sign))!, text = line.replace(/[|[\]]/g, ''), want = line.replace(new RegExp(`[|[\\]](?<!\\${sign})`, 'g'), '').indexOf(sign);
      const block = blocks.find((b) => clean(b.textContent!).trimEnd() === text.trimEnd());
      if (!block) throw new Error(`no line "${text}" among ${blocks.map((b) => clean(b.textContent!)).join(' / ')}`);
      const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT); let left = want, last: Text | null = null;
      for (let n = walker.nextNode() as Text | null; n; n = walker.nextNode() as Text | null) {
        last = n;
        for (let i = 0; i <= n.data.length; i++) { if (left === 0 && (i > 0 || want === 0)) return { block, node: n as Node, offset: i }; if (i < n.data.length && !/[\u200e\u200f]/.test(n.data[i])) left--; }
      }
      return { block, node: (last ?? block) as Node, offset: last?.data.length ?? 0 };
    };
    if (marked.includes('|')) { const p = point('|'); p.block.focus(); getSelection()!.collapse(p.node, p.offset); return; }
    const a = point('['), b = point(']'); a.block.focus(); getSelection()!.setBaseAndExtent(a.node, a.offset, b.node, b.offset);
  }, [marked, BLOCKS] as const);
  await page.waitForTimeout(60);
}
const press = (page: Page, op: string) => page.locator(`#host [data-rev="${op}"]`).first().evaluate((e) => (e as HTMLElement).click());
/** The lines as the document has them, struck text left out. */
const lines = (page: Page) => page.evaluate((sel) => [...document.querySelectorAll(sel)].filter((b) => !b.closest('#pagination-staging')).map((b) => {
  const copy = b.cloneNode(true) as HTMLElement; copy.querySelectorAll('del').forEach((d) => d.remove()); return copy.textContent!.replace(/[\u200e\u200f¶]/g, '').replace(/\u00a0/g, ' ').trimEnd(); }).join('/'), BLOCKS);
const selected = (page: Page) => page.evaluate(() => getSelection()!.toString().replace(/[\u200e\u200f]/g, '').replace(/\s*\n+\s*/g, '/'));
const count = (page: Page) => page.locator('#host [data-dxr="revcount"]').first().evaluate((e) => Number(/\d+/.exec(e.textContent ?? '')?.[0] ?? 0));

// The line as it shows, the caret at `|`; then, for accept and for reject, the document once Z is typed.
const CARETS: [name: string, line: string, shown: string, accepted: string, rejected: string][] = [
  ['after text added', R('Rent') + I('abcd') + R(' is due.'), 'Rentabcd| is due.', 'RentabcdZ is due.', 'RentZ is due.'],
  ['inside text added', R('Rent') + I('abcd') + R(' is due.'), 'Rentab|cd is due.', 'RentabZcd is due.', 'RentZ is due.'],
  ['farther on than text added', R('Rent') + I('abcd') + R(' is due.'), 'Rentabcd is |due.', 'Rentabcd is Zdue.', 'Rent is Zdue.'],
  ['before text added', R('Rent') + I('abcd') + R(' is due.'), 'Re|ntabcd is due.', 'ReZntabcd is due.', 'ReZnt is due.'],
  ['farther on than struck text', D('Rent ') + R('is due.'), 'Rent is |due.', 'is Zdue.', 'Rent is Zdue.'],
  ['before struck text', R('Rent is ') + D('over') + R('due.'), 'Re|nt is overdue.', 'ReZnt is due.', 'ReZnt is overdue.'],
  ['at the end of the line', R('Rent is') + I(' now') + R(' due.'), 'Rent is now due.|', 'Rent is now due.Z', 'Rent is due.Z'],
  ['after struck and added text', R('Rent ') + D('is') + I('was') + R(' due.'), 'Rent iswas d|ue.', 'Rent was dZue.', 'Rent is dZue.'],
  ['in a line that is all added', I('Rent is due.'), 'Rent i|s due.', 'Rent iZs due.', 'Z'],
];
for (const paginated of [true, false]) for (const [name, line, shown, accepted, rejected] of CARETS) for (const all of [false, true]) for (const reject of [false, true]) {
  test(`${reject ? 'Reject' : 'Accept'}${all ? ' all' : ''}, the caret ${name}, ${paginated ? 'page view' : 'continuous'}`, async ({ page }) => {
    await open(page, P(R('One line.')) + P(line) + P(R('The end.')), paginated);
    await at(page, shown);
    // One change at a time: the button takes the one at the caret, or else the first; a line with two needs it twice.
    for (let n = all ? 1 : await count(page); n > 0; n--) { await press(page, (reject ? 'reject' : 'accept') + (all ? 'all' : '')); await page.waitForTimeout(150); }
    expect(await count(page)).toBe(0);
    await page.keyboard.type('Z');
    expect(await lines(page)).toBe(`One line./${reject ? rejected : accepted}/The end.`);
  });
}

// An Enter added or struck: two paragraphs, or one.
for (const all of ['', 'all']) {
  test(`an added Enter rejected, the caret in the second line ${all}`, async ({ page }) => {
    await open(page, P(R('One ') + I('ab'), 'ins') + P(I('cd') + R('line.')) + P(R('The end.')));
    await at(page, 'cdli|ne.');
    await press(page, 'reject' + all); await page.waitForTimeout(200);
    await page.keyboard.type('Z');
    expect(await lines(page)).toBe('One liZne./The end.');
  });
}

test('a struck Enter accepted, the caret in the second line', async ({ page }) => {
  await open(page, P(R('One '), 'del') + P(R('line.')) + P(R('The end.')));
  await at(page, 'li|ne.');
  await press(page, 'acceptall'); await page.waitForTimeout(200);
  await page.keyboard.type('Z');
  expect(await lines(page)).toBe('One liZne./The end.');
});

test('a selection stays, and one that goes away leaves the caret there', async ({ page }) => {
  const line = P(R('Rent') + I('abcd') + R(' is due.')) + P(R('The end.'));
  await open(page, line);
  await at(page, 'Rent[abcd] is due.');
  await press(page, 'accept'); await page.waitForTimeout(150);
  expect(await selected(page)).toBe('abcd');
  await page.evaluate(() => (window as any).ribbon.editor.undo()); await page.waitForTimeout(150);
  await at(page, 'Rent[abcd] is due.');
  await press(page, 'reject'); await page.waitForTimeout(150);
  expect(await selected(page)).toBe('');
  await page.keyboard.type('Z');
  expect(await lines(page)).toBe('RentZ is due./The end.');
});

test('a selection over two lines stays', async ({ page }) => {
  await open(page, P(R('One ') + I('new ') + R('line.')) + P(R('Rent is due.')) + P(R('The end.')));
  await at(page, 'One new li|ne.');
  await page.keyboard.press('Shift+ArrowDown');
  // (the browser's own text of a selection stops at the paragraph with the focus: its two ends instead)
  const ends = () => page.evaluate(() => { const r = getSelection()!.getRangeAt(0); return [[r.startContainer, r.startOffset], [r.endContainer, r.endOffset]].map(([n, o]) => {
    const block = (n as Node).parentElement!.closest('[data-anchor]') ?? n as Element, to = document.createRange(); to.selectNodeContents(block); to.setEnd(n as Node, o as number);
    return `${block.textContent!.slice(-4)} ${block.textContent!.length - to.toString().length} from its end`; }); });
  const was = await ends();
  expect(was[0]).not.toBe(was[1]); expect(was[1]).toContain('due.');
  await press(page, 'rejectall'); await page.waitForTimeout(200);
  expect(await ends()).toEqual(was);
  expect(await lines(page)).toBe('One line./Rent is due./The end.');
});

test('only the change taken moves the caret: another one before it stays', async ({ page }) => {
  await open(page, P(I('New. ', OTHER) + R('Rent') + I('abcd') + R(' is due.')));
  await at(page, 'New. Rentabcd| is due.');
  await press(page, 'reject'); await page.waitForTimeout(150);
  await page.keyboard.type('Z');
  expect(await lines(page)).toBe('New. RentZ is due.');
});

test('in a table cell', async ({ page }) => {
  const cell = (c: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${P(c)}</w:tc>`;
  await open(page, `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(R('One'))}${cell(R('Rent') + I('abcd') + R(' due'))}</w:tr></w:tbl>` + P(R('The end.')));
  for (const [op, text, want] of [['reject', 'Rentabcd d|ue', 'Rent dZue'], ['acceptall', 'Rent dZ|ue', 'Rent dZYue']]) {
    await at(page, text); await press(page, op); await page.waitForTimeout(200);
    await page.keyboard.type(op === 'reject' ? 'Z' : 'Y'); await page.waitForTimeout(1200);
    expect(await lines(page)).toBe(`One/${want}/The end.`);
  }
});

test('typed, accepted, typed on: in one place', async ({ page }) => {
  await open(page, P(R('Rent is due.')) + P(R('The end.')));
  await at(page, 'Rent| is due.');
  await page.keyboard.type(' now', { delay: 30 });
  await press(page, 'accept'); await page.waitForTimeout(100);
  await page.keyboard.type(' and', { delay: 30 });
  await press(page, 'acceptall'); await page.waitForTimeout(100);
  await page.keyboard.type(' ever', { delay: 30 });
  await press(page, 'reject'); await page.waitForTimeout(100);
  await page.keyboard.type('!');
  expect(await lines(page)).toBe('Rent now and! is due./The end.');
});

test('the count follows the typing, before it pauses', async ({ page }) => {
  await open(page, P(R('Rent is due.')) + P(R('Middle.')) + P(R('Another.')) + P(R('The end.')));
  const typing = async (text: string, most: number, ...seen: number[]) => {
    const counts = new Set<number>();
    for (const key of text) { await page.keyboard.type(key); await page.waitForTimeout(400); counts.add(await count(page)); }
    expect([...counts]).toEqual(seen); await page.waitForTimeout(1300); expect(await count(page)).toBe(most);
  };
  await at(page, 'Rent| is due.'); await typing('abcd', 1, 1);
  await typing('ef', 1, 1);    // (the same change goes on)
  await at(page, 'Ano|ther.'); await typing('xyz', 2, 2);
  await page.keyboard.press('Backspace'); await page.waitForTimeout(400); expect(await count(page)).toBe(2);
  await press(page, 'acceptall'); await page.waitForTimeout(100); expect(await count(page)).toBe(0);
  await typing('q', 1, 1);
});

test('with Track Changes off, typing counts as nothing', async ({ page }) => {
  await open(page, P(R('Rent is due.')));
  await page.locator('#host [data-dxr="trackchanges"]').evaluate((e) => (e as HTMLElement).click());
  await at(page, 'Rent| is due.');
  await page.keyboard.type('abc', { delay: 200 }); await page.waitForTimeout(300);
  expect(await count(page)).toBe(0);
});

for (const [op, want] of [['accept', 'Draft abZcd of it'], ['reject', 'Draft Z of it'], ['acceptall', 'Draft abZcd of it'], ['rejectall', 'Draft Z of it']]) {
  test(`in an open footer: ${op}`, async ({ page }) => {
    await open(page, P(R('The text.')), true, P(R('Draft ') + I('abcd') + R(' of it')));
    await page.evaluate(() => (window as any).ribbon.editor.goToHeaderFooter('footer', 1));
    await at(page, 'Draft ab|cd of it');
    await press(page, op); await page.waitForTimeout(300);
    await page.keyboard.type('Z'); await page.waitForTimeout(1300);
    expect((await lines(page)).split('/')).toContain(want);
  });
}

test('Accept all from the page text shows on a closed footer too', async ({ page }) => {
  await open(page, P(R('Rent') + I('abcd') + R(' is due.')), true, P(R('Draft ') + I('abcd') + D('old') + R(' of it')));
  await at(page, 'Rentabcd| is due.');
  const footer = () => page.locator('#host .page-footer').first().evaluate((e) => [e.textContent!.replace(/[\u200e\u200f]/g, '').trim(), e.querySelectorAll('ins, del').length]);
  expect(await footer()).toEqual(['Draft abcdold of it', 2]);
  await press(page, 'acceptall'); await page.waitForTimeout(200);
  expect(await count(page)).toBe(0);
  expect(await footer()).toEqual(['Draft abcd of it', 0]);
  await page.evaluate(() => (window as any).ribbon.editor.undo()); await page.waitForTimeout(200);
  expect(await footer()).toEqual(['Draft abcdold of it', 2]);
  await page.evaluate(() => (window as any).ribbon.editor.redo()); await page.waitForTimeout(200);
  expect(await footer()).toEqual(['Draft abcd of it', 0]);
  await page.keyboard.type('Z');
  expect(await lines(page)).toBe('RentabcdZ is due.');
});
