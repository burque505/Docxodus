import { expect, test, type Page } from '@playwright/test';
import { readFileSync } from 'node:fs';

/**
 * The browser export converts in a runtime the caller supplies (`runtime`), not the WASM worker:
 * a desktop host passes its native engine and the page loads no WASM. Here the supplied runtime is
 * built from the page's own main-thread bridges (exportRuntimeFromBridges), so it must lay out
 * exactly the pages the worker does, without starting a worker or reading the asset graph.
 */

test.use({ launchOptions: { chromiumSandbox: true,
  ...(process.env.DOCXODUS_CHROMIUM_PATH ? { executablePath: process.env.DOCXODUS_CHROMIUM_PATH } : {}),
} });

const tracked = readFileSync(new URL('../../TestFiles/RA001-Tracked-Revisions-01.docx', import.meta.url));

/** Each option set's export, by the worker (runtime: false) or the supplied runtime: page texts, status, fingerprint. */
async function exportBoth(page: Page, source: Uint8Array, options: Record<string, unknown>) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 60_000 });
  return page.evaluate(async ({ bytes, options, moduleUrl }) => {
    const docxodus = (window as any).Docxodus;
    const exporter = await import(moduleUrl);
    let workers = 0;
    const NativeWorker = window.Worker;
    (window as any).Worker = class extends NativeWorker {
      constructor(...args: ConstructorParameters<typeof Worker>) { workers++; super(...args); }
    };
    const run = async (supplied: boolean) => {
      const before = workers;
      const result = await exporter.convertDocxToPaginatedHtml(new Uint8Array(bytes), supplied
        // A path with no runtime behind it: the supplied runtime needs none.
        ? { ...options, wasmBasePath: './no-such-runtime/', runtime: exporter.exportRuntimeFromBridges({
          DocumentConverter: docxodus.DocumentConverter, DocxDiffBridge: docxodus.DocxDiffBridge }, 'test: main-thread WASM') }
        : { ...options, wasmBasePath: './' });
      const html = new DOMParser().parseFromString(result.html, 'text/html');
      return {
        workers: workers - before,
        status: result.renderReport.status,
        fingerprint: result.rendererFingerprint,
        pages: Array.from(html.querySelectorAll('.page-box'), (p) => p.textContent!.replace(/\s+/g, ' ').trim()),
        pageCount: result.pageCount,
      };
    };
    try {
      return { worker: await run(false), supplied: await run(true) };
    } finally {
      (window as any).Worker = NativeWorker;
    }
  }, { bytes: Array.from(source), options, moduleUrl: '/export-browser.js' });
}

for (const [name, options] of [
  ['final (accepts the changes)', { reviewProfile: 'final', commentProfile: 'hidden' }],
  ['original (rejects them)', { reviewProfile: 'original', commentProfile: 'hidden' }],
  ['markup', { reviewProfile: 'markup', commentProfile: 'margin', markupPresentation: 'word' }],
] as const) {
  test(`a supplied runtime lays out the worker's pages: ${name}`, async ({ page }) => {
    const { worker, supplied } = await exportBoth(page, tracked, options);
    expect(worker.workers).toBe(1);
    expect(supplied.workers).toBe(0);
    expect(supplied.status).toBe('complete');
    expect(supplied.pageCount).toBe(worker.pageCount);
    expect(supplied.pages.length).toBeGreaterThan(0);
    expect(supplied.pages).toEqual(worker.pages);
    // The report names the engine that converted.
    expect(supplied.fingerprint).toMatch(/^[0-9a-f]{64}$/);
    expect(supplied.fingerprint).not.toBe(worker.fingerprint);
  });
}

test('a supplied runtime keeps the export limits and is checked', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, null, { timeout: 60_000 });
  const outcome = await page.evaluate(async ({ bytes, moduleUrl }) => {
    const docxodus = (window as any).Docxodus;
    const exporter = await import(moduleUrl);
    const runtime = exporter.exportRuntimeFromBridges({
      DocumentConverter: docxodus.DocumentConverter, DocxDiffBridge: docxodus.DocxDiffBridge }, 'test');
    const code = async (options: Record<string, unknown>) => {
      try {
        await exporter.convertDocxToPaginatedHtml(new Uint8Array(bytes),
          { reviewProfile: 'final', commentProfile: 'hidden', ...options });
        return 'converted';
      } catch (error: any) {
        return `${error.code}/${error.phase}`;
      }
    };
    let bridgesRefused = false;
    try { exporter.exportRuntimeFromBridges({ DocumentConverter: docxodus.DocumentConverter }, 'test'); }
    catch { bridgesRefused = true; }
    return {
      tooBig: await code({ runtime, limits: { htmlOutputBytes: 1000 } }),
      notARuntime: await code({ runtime: { identity: 'x' } }),
      noIdentity: await code({ runtime: { ...runtime, identity: '' } }),
      bridgesRefused,
    };
  }, { bytes: Array.from(tracked), moduleUrl: '/export-browser.js' });
  expect(outcome).toEqual({
    tooBig: 'resource_limit/docx_conversion',
    notARuntime: 'invalid_argument/input_validation',
    noIdentity: 'invalid_argument/input_validation',
    bridgesRefused: true,
  });
});
