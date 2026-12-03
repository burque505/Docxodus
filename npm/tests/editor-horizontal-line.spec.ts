import { expect, test, type Page } from '@playwright/test';
import { horizontalLineDocx } from './docx-horizontal-line-fixture.js';

// Word's horizontal lines (VML o:hr) are drawn, and are objects the caret passes: a click on one must not leave the
// caret inside the line's empty box, where typing went out of sight.

async function open(page: Page, paginated: boolean): Promise<void> {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ bytes, paginated }) => {
    const w = window as any;
    const D = w.Docxodus;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = D.DocxEditor.open(container, new Uint8Array(bytes), D,
      { paginated, onEditFailed: (e: unknown) => w.failures.push(e) });
  }, { bytes: Array.from(horizontalLineDocx()), paginated });
  await page.waitForSelector('[data-docx-hr]');
}

for (const paginated of [false, true]) {
  test(`a horizontal line is drawn across the column and keeps the caret out (${paginated ? 'page view' : 'continuous view'})`, async ({ page }) => {
    await open(page, paginated);
    const lines = page.locator('[data-docx-hr]');
    await expect(lines).toHaveCount(2);
    const paragraph = page.locator('p[data-anchor]', { hasText: 'Parties named above.' });
    const [line, para] = await Promise.all([lines.first().boundingBox(), paragraph.boundingBox()]);
    expect(line!.width).toBeGreaterThan(para!.width * 0.9);
    expect(await lines.first().getAttribute('contenteditable')).toBe('false');

    await lines.first().click();
    await page.keyboard.type('Q');
    // (the caret went just after the line: the text typed is the paragraph's, in the engine too)
    await expect.poll(() => page.evaluate(() => (window as any).editor.documentText())).toBe('QParties named above.\nClosing paragraph.');
    expect(await lines.evaluateAll((all) => all.map((l) => l.textContent))).toEqual(['', '']);
    expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
  });
}
