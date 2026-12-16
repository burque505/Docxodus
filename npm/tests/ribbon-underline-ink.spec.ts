import { test, expect } from '@playwright/test';

/**
 * An underline goes through the letters that reach below it (g, p, y), as Word draws it: the page
 * turns off the browser's skipping of the line around them (text-decoration-skip-ink), in page view,
 * in continuous view and in the header and footer bands.
 */

for (const paginated of [true, false]) {
  test(`an underline is not broken around descenders (${paginated ? 'page' : 'continuous'} view)`, async ({ page }) => {
    await page.goto('/test-harness.html');
    await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
    const seen = await page.evaluate((paginated) => {
      const host = document.createElement('div');
      host.style.height = '700px';
      document.body.appendChild(host);
      const r = (window as any).DocxodusEditor.mountRibbon(host, { paginated });
      r.setExports((window as any).Docxodus);
      r.openBlank('underline.docx');
      r.loader.done();
      const block = host.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!;
      block.focus();
      r.exec('pasteText', { text: 'Typing gyp' });
      const text = host.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!;
      const bands = Array.from(host.querySelectorAll<HTMLElement>('.docx-hf-band'));
      return {
        body: getComputedStyle(text).textDecorationSkipInk,
        bands: bands.map((b) => getComputedStyle(b).textDecorationSkipInk),
      };
    }, paginated);
    expect(seen.body).toBe('none');
    for (const band of seen.bands) expect(band).toBe('none');
  });
}
