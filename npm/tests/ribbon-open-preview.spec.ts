import { test, expect } from '@playwright/test';

/**
 * Page view's open with a preview: the first pages show, read-only, while the rest of the document
 * renders and is laid out off screen. The preview must be ON screen. (0.0.12.5 lays the new
 * document out in the live surface itself, moved off screen; the preview was a copy of that
 * surface, off screen with it, so nothing showed until the whole document was in.)
 */

test('page view open: the preview of the first pages is on screen while the rest loads', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  const seen = await page.evaluate(async () => {
    const host = document.createElement('div');
    host.id = 'op-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const r = (window as any).DocxodusEditor.mountRibbon(host, { paginated: true });
    r.setExports((window as any).Docxodus);
    r.openBlank('first.docx');
    r.loader.done();
    // A long document to open: 300 lines, made in the blank one and saved.
    host.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!.focus();
    r.exec('pasteText', { text: Array.from({ length: 300 }, (_, i) => `Line ${i + 1} of the document`).join('\n') });
    const bytes: Uint8Array = r.editor.save();
    let preview: { left: number; top: number; width: number; height: number; pages: number; pageLeft: number | null } | null = null;
    await r.openAsync(bytes, 'second.docx', {
      preview: true, windowSize: 20, firstWindowSize: 10,
      onPreview: () => {
        const surface = host.querySelector<HTMLElement>('[data-dxr-preview]');
        if (!surface) return;
        const rect = surface.getBoundingClientRect();
        const first = surface.querySelector<HTMLElement>('.page-box');
        preview = {
          left: rect.left, top: rect.top, width: rect.width, height: rect.height,
          pages: surface.querySelectorAll('.page-box').length,
          pageLeft: first ? first.getBoundingClientRect().left : null,
        };
      },
    });
    return { preview, viewport: window.innerWidth };
  });
  expect(seen.preview, 'no preview was shown').not.toBeNull();
  const p = seen.preview!;
  expect(p.pages).toBeGreaterThan(0);
  // on screen: inside the window, with a size
  expect(p.width).toBeGreaterThan(100);
  expect(p.height).toBeGreaterThan(100);
  expect(p.left).toBeGreaterThanOrEqual(0);
  expect(p.left).toBeLessThan(seen.viewport);
  expect(p.pageLeft).not.toBeNull();
  expect(p.pageLeft!).toBeGreaterThanOrEqual(0);
  expect(p.pageLeft!).toBeLessThan(seen.viewport);
});
