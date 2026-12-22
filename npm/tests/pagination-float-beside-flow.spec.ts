import { test, expect, Page } from '@playwright/test';
import * as path from 'path';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

/**
 * A picture floated with square wrapping takes no height of its own in the flow: in Word the lines
 * after its paragraph run beside it, and the page holds as many lines as it would without it. The
 * picture must still fit the page from its paragraph's top, or the paragraph moves on. Its overhang
 * was counted as the paragraph's height, and every line beside it again below it: a document with
 * two such pictures printed a blank page Word does not (the dAHKxodus hand test DOC.doc).
 *
 * Notes keep clear of it, measured in Word 2024: a 200pt-wide square-wrapped shape anchored in the
 * first of 30 single lines, a note cited on line 3. While the shape ended above the note band the
 * page kept all 30 lines and the note; once it reached into the band, line 3 and every later line
 * went to page 2 with the note (cited on line 25: lines 25-30 went).
 *
 * Every page here is 300pt of body at 15pt lines: 20 lines.
 */

const LINE_PT = 15;

function picture(heightPt: number): string {
  return `<span data-docx-edge-picture="true" style="float:left;margin-right:9pt">`
    + `<img style="display:block;width:150pt;height:${heightPt}pt" alt=""
       src="data:image/gif;base64,R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw=="></span>`;
}

function reference(id: string): string {
  return `<a class="footnote-ref" data-footnote-id="${id}"><sup>${id}</sup></a>`;
}

function note(id: string, lineCount: number): string {
  return `
    <div class="footnote-item" data-footnote-id="${id}">
      <span class="footnote-number">${id}</span>
      <div class="footnote-content"><p>${Array.from({ length: lineCount }, (_, index) =>
        `note ${id} line ${index + 1}`).join('<br>')}</p></div>
    </div>`;
}

/** `before` plain lines, the anchor paragraph with its picture, then `after` lines; `cite` puts
 * a three-line note on that line after the anchor. */
function staging(before: number, pictureHeightPt: number, after: number, cite?: number): string {
  const line = (label: string, n: number) => `<p>${label} ${n}${cite === n && label === 'Beside' ? reference('1') : ''}</p>`;
  const blocks = [
    ...Array.from({ length: before }, (_, index) => line('Before', index + 1)),
    `<p>Anchor.${picture(pictureHeightPt)}</p>`,
    ...Array.from({ length: after }, (_, index) => line('Beside', index + 1)),
  ].join('');
  return `
    <style>
      body { font: 12pt/${LINE_PT}pt serif; }
      p { margin: 0; padding: 0; font: inherit; }
    </style>
    <div id="staging">
      <div id="pagination-footnote-registry">${cite ? note('1', 3) : ''}</div>
      <div data-section-index="0"
           data-page-width="400" data-page-height="320"
           data-content-width="380" data-content-height="300"
           data-margin-top="10" data-margin-right="10"
           data-margin-bottom="10" data-margin-left="10">
        ${blocks}
      </div>
    </div>
    <div id="container"></div>`;
}

interface Layout {
  /** Each page's body blocks, by their text. */
  body: string[][];
  /** The page each note appears on, by id. */
  notePage: Record<string, number>;
}

async function paginate(page: Page, html: string, fragmentParagraphs: boolean): Promise<Layout> {
  await page.setContent(html);
  await page.addScriptTag({ path: path.join(__dirname, '../dist/pagination.bundle.js') });
  return page.evaluate((fragmentParagraphs) => {
    const { PaginationEngine } = (window as any).DocxodusPagination;
    new PaginationEngine(document.getElementById('staging'), document.getElementById('container'), {
      scale: 1, showPageNumbers: false, fragmentParagraphs,
    }).paginate();
    const boxes = Array.from(document.querySelectorAll<HTMLElement>('#container .page-box'));
    const notePage: Record<string, number> = {};
    boxes.forEach((box, index) => box.querySelectorAll<HTMLElement>('.page-footnotes [data-footnote-id]')
      .forEach(item => { notePage[item.dataset.footnoteId!] ??= index + 1; }));
    return {
      body: boxes.map(box => Array.from(box.querySelector('.page-content')!.children)
        .map(block => (block.textContent || '').replace(/\s+/g, ' ').trim()).filter(Boolean)),
      notePage,
    };
  }, fragmentParagraphs);
}

const pageOf = (layout: Layout, text: string) =>
  layout.body.findIndex(blocks => blocks.some(block => block.startsWith(text))) + 1;

for (const fragmentParagraphs of [false, true]) {
  const mode = fragmentParagraphs ? 'split paragraphs' : 'editor';
  test.describe(`floated picture beside the flow (${mode})`, () => {
    test('the lines after its paragraph run beside it: the page holds 20 lines', async ({ page }) => {
      const layout = await paginate(page, staging(0, 180, 25), fragmentParagraphs);
      expect(layout.body[0]).toHaveLength(20);
      expect(layout.body[0][19]).toBe('Beside 19');
      expect(pageOf(layout, 'Beside 20')).toBe(2);
    });

    test('a picture that does not fit from its paragraph moves the paragraph on', async ({ page }) => {
      const layout = await paginate(page, staging(15, 180, 5), fragmentParagraphs);
      expect(pageOf(layout, 'Before 15')).toBe(1);
      expect(pageOf(layout, 'Anchor.')).toBe(2);
    });

    test('a note starts below the picture: with room there, its citing line stays', async ({ page }) => {
      const layout = await paginate(page, staging(0, 180, 25, 3), fragmentParagraphs);
      expect(pageOf(layout, 'Beside 3')).toBe(1);
      expect(layout.notePage['1']).toBe(1);
    });

    test('a note cannot start beside the picture: it starts on the next page', async ({ page }) => {
      const layout = await paginate(page, staging(0, 290, 25, 3), fragmentParagraphs);
      expect(pageOf(layout, 'Beside 2')).toBe(1);
      expect(layout.notePage['1']).toBe(2);
      // Splitting paragraphs, the citing line goes with its note, as in Word. The editor keeps
      // the line and defers the note, its rule for any note that cannot start beside its citation.
      expect(pageOf(layout, 'Beside 3')).toBe(fragmentParagraphs ? 2 : 1);
    });
  });
}
