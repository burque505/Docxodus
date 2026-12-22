import { expect, test } from '@playwright/test';
import { fileURLToPath } from 'node:url';

const bundle = fileURLToPath(new URL('../dist/pagination.bundle.js', import.meta.url));

/**
 * A page break alone on its line (a paragraph whose first piece, before the break, is empty), at
 * the foot of a page with no room left for that line. Measured in Word 2024 with 12pt Calibri
 * single lines and a page that held 45 of them: after 45 lines, compatibility mode 11 sets the
 * break on page 1 (2 pages), mode 15 moves the line to page 2 and its break leaves that page blank
 * (3 pages). A file that states no mode is read as 14 (the converter's default), as Word does: the
 * converted DOC.doc of the dAHKxodus hand tests, which states none, prints on 11 pages in Word.
 *
 * Lines are exactly 20pt and the text area holds `whole` of them plus `sparePt`.
 */
const cases = [
  { name: 'before mode 15 the break ends a full page', mode: '11', sparePt: 8, pages: 2 },
  { name: 'a file stating no mode counts as 14', mode: '', sparePt: 8, pages: 2 },
  { name: 'in mode 15 the line moves on and leaves a blank page', mode: '15', sparePt: 8, pages: 3 },
  { name: 'with room for the line, mode 15 keeps it too', mode: '15', sparePt: 26, pages: 2 },
  { name: 'before mode 15 a page with no room at all still moves the line', mode: '11', sparePt: 0, pages: 3 },
];

for (const entry of cases) test(`page break line at the page foot: ${entry.name}`, async ({ page }) => {
  await page.setContent('<style>body{font:12pt/20pt "Liberation Serif","Times New Roman",serif} p{margin:0;line-height:20pt}</style>');
  await page.addScriptTag({ path: bundle });
  const result = await page.evaluate(({ mode, sparePt }) => {
    const whole = 30;
    const height = whole * 20 + sparePt;
    const lines = Array.from({ length: whole }, (_, index) => `<p>Line ${index + 1} of the harbor log.</p>`).join('');
    // The converter's split of <w:p><w:r><w:br w:type="page"/></w:r></w:p>: the empty piece before
    // the break, the break marker, and the empty tail that carries the paragraph mark.
    const breakParagraph = '<p data-docx-page-break-after="label"><br></p><div data-page-break="true"></div>'
      + '<p data-docx-paragraph-mark="empty"><br></p>';
    document.body.insertAdjacentHTML('beforeend', `<div id="staging" data-docx-compatibility-mode="${mode}"><section data-section-index="0"
      data-page-width="612" data-page-height="${height + 144}" data-content-width="468" data-content-height="${height}"
      data-margin-top="72" data-margin-bottom="72" data-margin-left="72" data-margin-right="72">${lines}${breakParagraph}<p id="after">After the break.</p></section></div>
      <div id="container"></div>`);
    new (window as any).DocxodusPagination.PaginationEngine(document.getElementById('staging'),
      document.getElementById('container'), { fragmentParagraphs: true, showPageNumbers: false }).paginate();
    const pages = Array.from(document.querySelectorAll('#container .page-content'));
    return {
      pages: pages.length,
      afterOnPage: pages.findIndex((content) => content.textContent?.includes('After the break.')) + 1,
    };
  }, entry);
  expect(result.pages).toBe(entry.pages);
  expect(result.afterOnPage).toBe(entry.pages);
});
