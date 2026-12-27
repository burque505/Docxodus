import { test, expect, Page } from '@playwright/test';
import * as fs from 'fs';
import * as path from 'path';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const TEST_FILES_DIR = path.join(__dirname, '../../TestFiles');

/**
 * The page numbers a print's fields take (dAHKxodus fork). A print is laid out with paragraphs split across pages and
 * baselines on Word's, as Word lays the document out, so the contents and PAGEREF fields updated before printing must
 * take the numbers of those pages: `pageMap(false, { splitParagraphs: true })`, and `updateFields(scope, at, layout)`
 * with it. The page view keeps paragraphs whole when asked to (`splitParagraphs: false`; the only way it could until
 * page-split.ts): NVCA's charter then runs 3 pages longer than Word (52 against 49). With paragraphs that run on
 * across its pages it keeps up with Word.
 *
 * The expected numbers are Word's (desktop Word 2024, Range.Information(wdActiveEndAdjustedPageNumber)) for
 * headings of the charter's second section, whose numbering starts at 1 on its first page.
 */
const WORD_PAGES: Array<[string, string]> = [
  ['Termination of Conversion Rights', '21'],
  ['Adjustment for Merger or Reorganization', '31'],
  ['Redeemed or Otherwise Acquired Shares', '40'],
];

async function openCharter(page: Page) {
  await page.setViewportSize({ width: 1440, height: 1100 });
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 60000 });
  const bytes = Array.from(fs.readFileSync(path.join(TEST_FILES_DIR, 'NVCA-Model-COI.docx')));
  await page.evaluate((array: number[]) => {
    const D = (window as any).Docxodus;
    const container = document.createElement('div');
    container.style.cssText = 'width:1200px;margin:0 auto;background:white';
    document.body.appendChild(container);
    (window as any).charter = D.DocxEditor.open(container, new Uint8Array(array), D, { paginated: true, headerFooter: true });
  }, bytes);
}

test.describe('Page numbers for a print', () => {
  test('a split layout gives the pages Word gives, the page view its own; with paragraphs whole it falls behind', async ({ page }) => {
    test.setTimeout(300000);
    await openCharter(page);
    const found = await page.evaluate((headings: string[]) => {
      const editor = (window as any).charter;
      const view: Record<string, string> = editor.pageMap();
      const split: Record<string, string> = editor.pageMap(false, { splitParagraphs: true });
      editor.setSplitParagraphs(false);
      const whole: Record<string, string> = editor.pageMap();
      const blocks = Array.from(document.querySelectorAll<HTMLElement>('.page-box [data-anchor]'));
      return headings.map((heading) => {
        const block = blocks.find((b) => (b.textContent ?? '').replace(/\s+/g, ' ').slice(0, 24).includes(heading.slice(0, 16)));
        const unid = block?.getAttribute('data-anchor') ?? '';
        return { heading, view: view[unid], split: split[unid], whole: whole[unid] };
      });
    }, WORD_PAGES.map(([heading]) => heading));
    for (const [index, [heading, wordPage]] of WORD_PAGES.entries()) {
      expect(found[index].heading).toBe(heading);
      expect(found[index].split, heading).toBe(wordPage);
      expect(Math.abs(Number(found[index].view) - Number(wordPage)), `${heading} in the page view`).toBeLessThanOrEqual(1);
    }
    // (with its paragraphs whole the page view falls behind as it goes: the last of them is pages later there)
    const last = found[found.length - 1];
    expect(Number(last.whole), last.heading).toBeGreaterThan(Number(last.split));
  });
});
