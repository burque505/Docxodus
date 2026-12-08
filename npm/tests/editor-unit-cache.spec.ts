import { test, expect, Page } from '@playwright/test';
import * as fs from 'fs';
import * as path from 'path';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
// 117 body units across four sections, bordered headings, tables, a footnote and an endnote.
const fixture = new Uint8Array(fs.readFileSync(
  path.join(__dirname, '../../TestFiles/HC031-Complicated-Document.docx'),
));

async function waitForDocxodus(page: Page) {
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
}

// Page view's rebuild after an edit (a remount) renders only the units that changed since the open
// or the last rebuild, keeping the HTML rendered for the rest (M13). The pages it lands must be
// exactly those a whole-document render lands: each rebuild here is compared with one made, right
// after it, with the cache unavailable (the same exports without GetRenderContextKey).
//
// `globalThis.docxodusVerifyUnitCache` also renders every unit afresh at each rebuild and lists the
// kept nodes that differ (`lastPageRebuild.mismatched`).

/** Opens the fixture in page view through the windowed mount (which fills the cache), runs `edit`
 *  (a function of the editor, source text) and reports the rebuild it caused next to a whole one. */
const REBUILD = `
  async ({ bytes, edit }) => {
    const D = window.Docxodus;
    const base = D.getWasmExports ? D.getWasmExports() : D;
    // A copy the test can take GetRenderContextKey out of, for the whole render to compare with.
    const bridge = { ...base.DocxSessionBridge };
    const exports = { ...base, DocxSessionBridge: bridge };
    const container = document.createElement('div');
    document.body.appendChild(container);
    globalThis.docxodusVerifyUnitCache = true;
    const editor = await D.DocxEditor.openAsync(container, new Uint8Array(bytes), exports, {
      paginated: true, windowSize: 40, onPreview: () => {},
    });
    try {
      const blocks = () => Array.from(container.querySelectorAll('.page-box [data-anchor][contenteditable="true"]'))
        .filter((b) => !b.closest('[data-hf-band]') && !b.closest('td'));
      await (new Function('editor', 'blocks', 'return (' + edit + ')(editor, blocks)'))(editor, blocks);
      const rebuild = editor.lastPageRebuild;
      const cached = container.innerHTML;
      const pages = container.querySelectorAll('.page-box').length;
      // The same document rebuilt from a whole render.
      delete bridge.GetRenderContextKey;
      editor.remount();
      const whole = container.innerHTML;
      const at = [...cached].findIndex((ch, i) => ch !== whole[i]);
      const diff = at < 0 && cached.length === whole.length ? null
        : { at, cached: cached.slice(Math.max(0, at - 80), at + 120), whole: whole.slice(Math.max(0, at - 80), at + 120) };
      return { rebuild, wholeRebuild: editor.lastPageRebuild, pages, diff };
    } finally {
      globalThis.docxodusVerifyUnitCache = false;
      editor.close();
      container.remove();
    }
  }`;

interface Outcome {
  rebuild: { units: number; rendered: number; whole: boolean; mismatched?: string[] } | null;
  wholeRebuild: { whole: boolean } | null;
  pages: number;
  diff: { at: number; cached: string; whole: string } | null;
}

async function rebuild(page: Page, edit: string): Promise<Outcome> {
  return await page.evaluate(`(${REBUILD})(${JSON.stringify({ bytes: Array.from(fixture), edit })})`) as Outcome;
}

function expectSameAsWhole(outcome: Outcome) {
  expect(outcome.diff, `cached: …${outcome.diff?.cached}…\nwhole:  …${outcome.diff?.whole}…`).toBeNull();
  expect(outcome.rebuild?.mismatched ?? []).toEqual([]);
  expect(outcome.wholeRebuild?.whole).toBe(true);
  expect(outcome.pages).toBeGreaterThan(1);
}

test.describe('DocxEditor — page view rebuilds render only what changed (unit cache)', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/test-harness.html');
    await waitForDocxodus(page);
  });

  test('undoing an inserted paragraph renders a few units, and lands the pages a whole render lands', async ({ page }) => {
    // Insert two paragraphs in the middle (the pages patch in place), then undo: page view's
    // reconcile cannot remove paragraphs in place, so the undo rebuilds the pages.
    const outcome = await rebuild(page, `(editor, blocks) => {
      const list = blocks();
      list[Math.floor(list.length / 2)].focus();
      editor.exec('insertText', { text: 'An inserted line\\nAnother one' });
      editor.exec('undo');
    }`);
    expectSameAsWhole(outcome);
    expect(outcome.rebuild?.whole).toBe(false);
    expect(outcome.rebuild?.units).toBeGreaterThan(100);
    expect(outcome.rebuild?.rendered).toBeGreaterThan(0);
    // (the changed units, their neighbours and the volatile ones: far from all of them)
    expect(outcome.rebuild!.rendered).toBeLessThan(outcome.rebuild!.units / 2);
  });

  test('two rebuilds in a row: the second keeps what the first rendered', async ({ page }) => {
    const outcome = await rebuild(page, `(editor, blocks) => {
      blocks()[3].focus();
      editor.exec('insertText', { text: 'One\\nTwo' });
      editor.exec('undo');
      const first = editor.lastPageRebuild.rendered;
      blocks()[blocks().length - 3].focus();
      editor.exec('insertText', { text: 'Three\\nFour' });
      editor.exec('undo');
      if (editor.lastPageRebuild.rendered > first + 20) throw new Error('second rebuild rendered ' + editor.lastPageRebuild.rendered);
    }`);
    expectSameAsWhole(outcome);
    expect(outcome.rebuild?.whole).toBe(false);
  });

  test('a changed style renders every unit again (its definition is not in the units)', async ({ page }) => {
    const outcome = await rebuild(page, `(editor, blocks) => {
      blocks()[2].focus();
      editor.exec('insertText', { text: 'X\\nY' });
      editor.exec('setStyle', { styleId: 'Normal', run: { fontSizePts: 13 } });
      editor.exec('undo');
      editor.exec('undo');
    }`);
    expectSameAsWhole(outcome);
  });

  test('list numbers after Restart numbering: the list items render again with the right numbers', async ({ page }) => {
    const outcome = await rebuild(page, `(editor, blocks) => {
      const at = Math.floor(blocks().length / 2);
      for (let i = at; i < at + 4; i++) { blocks()[i].focus(); editor.exec('listFormat', { format: 'decimal' }); }
      blocks()[at + 2].focus();
      editor.exec('restartNumbering');
      const numbers = blocks().slice(at, at + 4).map((b) => b.querySelector('[data-list-marker]')?.textContent ?? '');
      if (JSON.stringify(numbers) !== JSON.stringify(['1.', '2.', '1.', '2.'])) throw new Error('numbers ' + JSON.stringify(numbers));
    }`);
    expectSameAsWhole(outcome);
  });
});
