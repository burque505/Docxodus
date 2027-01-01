import { test, expect, type Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

/**
 * (dAHKxodus fork) Show/Hide ¶ moves nothing. A paragraph whose last line is empty (an empty paragraph, in a cell too, or
 * one that ends in a line break) was a line taller with the marks shown, and its ¶ stood on that line: an empty cell could
 * not be kept as high as its row. The mark stands where the caret does.
 */

test.describe.configure({ mode: 'parallel' });

const T = (text: string, pr = '') => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const REV = 'w:id="7" w:author="Someone Else" w:date="2026-01-01T00:00:00Z"', BR = '<w:r><w:br/></w:r>';
const FIELD = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${T('1')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const P = (pPr = '', content = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${content}</w:p>`;
const NUMBER = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
const KINDS: Record<string, string> = {
  'text': P('', T('Words')), 'empty': P(), 'empty, bold': P('<w:rPr><w:b/></w:rPr>'), 'empty, large': P('<w:rPr><w:b/><w:sz w:val="36"/></w:rPr>'),
  'empty, added': P(`<w:rPr><w:ins ${REV}/></w:rPr>`), 'empty, deleted': P(`<w:rPr><w:del ${REV}/></w:rPr>`), 'empty list item': P(NUMBER),
  'empty, spaced': P('<w:spacing w:before="120" w:after="120" w:line="360" w:lineRule="auto"/>'), 'empty, exact lines': P('<w:spacing w:line="300" w:lineRule="exact"/>'),
  'empty, centered': P('<w:jc w:val="center"/>'), 'empty, right': P('<w:jc w:val="right"/>'), 'empty, indented': P('<w:ind w:left="720" w:firstLine="720"/>'),
  'ends in a line break': P('', T('Two') + BR), 'ends in two line breaks': P('', T('Three') + BR + BR), 'a line break in the run': P('', '<w:r><w:rPr><w:b/></w:rPr><w:t>Two</w:t><w:br/></w:r>'),
  'only a line break': P('', BR), 'a centered line break': P('<w:jc w:val="center"/>', T('Two') + BR), 'a list item with a line break': P(NUMBER, T('Two') + BR),
  'only a field': P('', FIELD), 'only a tab': P('', '<w:r><w:tab/></w:r>'), 'ends in a tab': P('', T('Two') + '<w:r><w:tab/></w:r>'),
};

function docx(): Uint8Array {
  const main = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const over = (part: string, kind: string) => `<Override PartName="/word/${part}.xml" ContentType="${main}${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const rels = (x: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${x}</Relationships>`;
  const cell = (x: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${x}</w:tc>`, row = (x: string, pr = '') => `<w:tr>${pr}${cell(x)}${cell(P('', T('Beside')))}</w:tr>`;
  const all = Object.values(KINDS);
  const body = `${all.join('')}<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${all.map((x) => row(x)).join('')}${row(P(), `<w:trPr><w:ins ${REV}/></w:trPr>`)}</w:tbl>${P('', T('End'))}`;
  return storedZip(Object.entries({
    '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${over('document', 'document.main')}${over('styles', 'styles')}${over('numbering', 'numbering')}</Types>`,
    '_rels/.rels': rels(rel('d', 'officeDocument', 'word/document.xml')),
    'word/_rels/document.xml.rels': rels(rel('s', 'styles', 'styles.xml') + rel('n', 'numbering', 'numbering.xml')),
    'word/document.xml': `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    'word/numbering.xml': `<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  }).map(([name, value]) => ({ name, data: xml(value) })));
}

const LINES = '#host [data-anchor][contenteditable="true"]';

async function open(page: Page, { paged = true, tracked = false, marks = true } = {}) {
  await page.setViewportSize({ width: 1400, height: 1000 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 30000 });
  await page.evaluate(({ bytes, paged, tracked, marks }) => {
    const w = window as any, host = document.createElement('div');
    host.id = 'host'; host.style.height = '960px'; document.body.prepend(host);
    w.failures = [];
    const ribbon = w.ribbon = w.DocxodusEditor.mountRibbon(host, { typingUndo: 'word', showRevisions: true, revisionAuthor: 'Me', showFormattingMarks: marks, ...(tracked ? { trackedChanges: 1 } : {}), onEditFailed: (f: unknown) => w.failures.push(f) });
    ribbon.setExports(w.Docxodus); ribbon.open(new Uint8Array(bytes), 'a.docx');
    host.querySelectorAll('.dxr-loader').forEach((e) => e.remove());
    if (paged) ribbon.editor.setPaginated(true);
  }, { bytes: Array.from(docx()), paged, tracked, marks });
  await page.waitForTimeout(600);
}

/** Every paragraph's place, height and text. */
const layout = (page: Page) => page.evaluate((LINES) => {
  const lines = Array.from(document.querySelectorAll<HTMLElement>(LINES)), top = lines[0].getBoundingClientRect().top;
  // (a line break is a `<br>` or a newline in the text, as the browser has it)
  const textOf = (node: Node): string => node.nodeName === 'BR' ? '\n' : node.nodeType === 3 ? node.textContent! : Array.from(node.childNodes).map(textOf).join('');
  return lines.map((l) => { const r = l.getBoundingClientRect(); return `${Math.round(r.top - top)} ${r.height.toFixed(1)} ${JSON.stringify(textOf(l).replace(/[\u200e\u200f]/g, ''))}`; });
}, LINES);

/** The ¶ of paragraph `line` as drawn: how far its left edge and its middle are from the caret's place there. */
async function markBesideCaret(page: Page, line: number): Promise<{ x: number; y: number } | null> {
  const at = await page.evaluate(async ([LINES, line]) => {
    const el = document.querySelectorAll<HTMLElement>(LINES as string)[line as number];
    el.scrollIntoView({ block: 'center' });
    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    // (what the paragraph ends with: the `<br>` that holds the caret, or a text, of a direction mark alone too)
    let last: Node = el;
    while (last.lastChild) last = last.lastChild;
    const box = el.getBoundingClientRect(), r = document.createRange();
    if (last.nodeType === 3) { r.selectNodeContents(last); r.collapse(false); } else r.selectNode(last);
    const at = r.getBoundingClientRect();
    return { x: at.left, y: at.top + at.height / 2, box: { x: box.left - 60, y: box.top - 3, width: box.width + 120, height: box.height + 6 } };
  }, [LINES, line] as const);
  const png = (await page.screenshot({ clip: at.box })).toString('base64');
  const drawn = await page.evaluate(async (png) => {
    const image = new Image(); image.src = `data:image/png;base64,${png}`; await image.decode();
    const canvas = document.createElement('canvas'); canvas.width = image.width; canvas.height = image.height;
    const context = canvas.getContext('2d')!; context.drawImage(image, 0, 0);
    const { data } = context.getImageData(0, 0, image.width, image.height);
    let x0 = Infinity, y0 = Infinity, y1 = -1;
    for (let i = 0; i < data.length; i += 4) {
      const [r, g, b] = [data[i], data[i + 1], data[i + 2]];
      if (Math.abs(r - 0x4a) + Math.abs(g - 0x7f) + Math.abs(b - 0xc1) > 24) continue;
      const x = (i / 4) % image.width, y = Math.floor(i / 4 / image.width);
      x0 = Math.min(x0, x); y0 = Math.min(y0, y); y1 = Math.max(y1, y);
    }
    return y1 < 0 ? null : { x: x0, y: (y0 + y1) / 2 };
  }, png);
  return drawn && { x: at.box.x + drawn.x - at.x, y: at.box.y + drawn.y - at.y };
}

for (const paged of [true, false]) {
  test(`the marks move nothing, and stand where the caret does, in ${paged ? 'page' : 'flow'} view`, async ({ page }) => {
    test.setTimeout(120_000);
    await open(page, { paged, marks: false });
    const without = await layout(page);
    await page.evaluate(() => (window as any).ribbon.editor.setShowFormattingMarks(true));
    await page.waitForTimeout(300);
    expect(await layout(page)).toEqual(without);
    const names = Object.keys(KINDS), wrong: string[] = [];
    // (a tab has an arrow of the same color, the one after a number too, and a deleted paragraph a mark of its own)
    for (const [i, name] of names.entries()) if (!/tab|list|deleted/.test(name)) {
      const mark = await markBesideCaret(page, i);
      if (!mark || Math.abs(mark.x) > 4 || Math.abs(mark.y) > 6) wrong.push(`${name}: ${JSON.stringify(mark)}`);
    }
    expect(wrong).toEqual([]);
    await page.evaluate(() => (window as any).ribbon.editor.setShowFormattingMarks(false));
    expect(await layout(page)).toEqual(without);
    await open(page, { paged });    // (shown from the start)
    expect(await layout(page)).toEqual(without);
  });

  for (const tracked of [false, true]) for (const kind of ['empty', 'empty, bold', 'empty list item', 'empty, centered', 'ends in a line break', 'text']) test(`typing, deleting and new lines are the same with the marks shown: ${kind}, in ${paged ? 'page' : 'flow'} view${tracked ? ', changes tracked' : ''}`, async ({ page }) => {
    test.setTimeout(120_000);
    const steps: Array<[string, string[]]> = [
      ['typed', ['a', 'b']], ['erased', ['Backspace', 'Backspace']], ['typed again', ['c', ' ', 'd']], ['a new paragraph', ['Enter']], ['and another', ['Enter']], ['typed there', ['e']], ['a space after it', [' ']], ['stored', []],
      ['a line break', ['Shift+Enter']], ['a second', ['Shift+Enter']], ['typed after it', ['f']], ['erased after it', ['Backspace']], ['the break erased', ['Backspace']],
      ['all of it erased', ['Shift+Home', 'Backspace', 'Backspace']], ['undone', ['Control+z', 'Control+z', 'Control+z']], ['done again', ['Control+y', 'Control+y', 'Control+y']],
    ];
    const run = async (marks: boolean) => {
      const seen: string[] = [];
      for (const inCell of [false, true]) {
        await open(page, { paged, tracked, marks });
        await page.evaluate(([LINES, line]) => {
          const el = document.querySelectorAll<HTMLElement>(LINES as string)[line as number]; el.focus();
          const s = getSelection()!; s.selectAllChildren(el); s.collapseToEnd();
        }, [LINES, Object.keys(KINDS).indexOf(kind)] as const);
        if (inCell) {
          const at = await page.evaluate(([LINES, line]) => {
            const lines = Array.from(document.querySelectorAll<HTMLElement>(LINES as string)).filter((l) => l.closest('td'));
            const el = lines[(line as number) * 2]; el.scrollIntoView({ block: 'center' }); const r = el.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.bottom - 6 };
          }, [LINES, Object.keys(KINDS).indexOf(kind)] as const);
          await page.mouse.click(at.x, at.y);
        }
        await page.keyboard.press('End');
        for (const [step, keys] of steps) {
          for (const key of keys) await page.keyboard.press(key);
          await page.waitForTimeout(/^(erased|stored|done again)$/.test(step) ? 1150 : 60);    // (typing rests: it is stored)
          const caret = await page.evaluate((LINES) => { const s = getSelection()!, l = Array.from(document.querySelectorAll(LINES)).findIndex((b) => b.contains(s.focusNode)); const r = document.createRange(); r.selectNodeContents(document.querySelectorAll(LINES)[l] ?? document.body); r.setEnd(s.focusNode!, s.focusOffset); return `${l}:${r.toString().replace(/[\u200e\u200f\n]/g, '').length}+${r.cloneContents().querySelectorAll('br').length + r.toString().split('\n').length - 1}`; }, LINES);
          // (what the document holds: a space typed in the mark's own span stays a space)
          const held = await page.evaluate(() => { const ed = (window as any).ribbon.editor; return JSON.stringify(ed.sessionTextOf(ed.anchorIdOf(ed.activeBlock))); });
          seen.push(`${kind}${inCell ? ' in a cell' : ''}, ${step}: caret ${caret}, holds ${held}, ${(await layout(page)).join(' | ')}`);
        }
      }
      expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
      return seen;
    };
    const without = await run(false);
    const shown = await run(true);
    for (let i = 0; i < without.length; i++) expect.soft(shown[i]).toBe(without[i]);
  });
}
