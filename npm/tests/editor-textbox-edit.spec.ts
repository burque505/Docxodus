import { test, expect, type Page } from '@playwright/test';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

// (dAHKxodus fork) Typing in a text box, as in Word. A box is a story of its own: its paragraphs are
// edited as blocks of the box (Enter and Backspace split and join them there, Ctrl+A selects the box's
// text), and to the paragraph that anchors the box it is no text at all. Word saves each box twice (the
// DrawingML choice and a VML fallback); both copies take every edit.

const BYTES = Array.from(fs.readFileSync(path.join(
  path.dirname(fileURLToPath(import.meta.url)), '..', '..', 'TestFiles', 'WC', 'WC065-Textbox.docx')));
const BOX_PARAGRAPH = '[data-docx-textbox] [data-anchor][contenteditable="true"]';

async function mount(page: Page, paginated: boolean): Promise<void> {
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
  }, { bytes: BYTES, paginated });
  await page.waitForFunction((sel) => !!document.querySelector(sel), BOX_PARAGRAPH, { timeout: 30000 });
}

/** The saved document's boxes (each copy: its paragraphs' text) and the anchoring paragraph's own text. */
async function saved(page: Page): Promise<{ boxes: string[][]; host: string; failures: unknown[] }> {
  return page.evaluate(() => {
    const w = window as any;
    const D = w.Docxodus;
    (document.activeElement as HTMLElement | null)?.blur();
    const s = D.openTypedSession(w.editor.save());
    const ids = Object.keys(s.project().anchorIndex).filter((id) => id.startsWith('p:'));
    const hostId = ids.find((id) => (s.raw.getXml(id) as string).includes('txbxContent'))!;
    const xml = s.raw.getXml(hostId) as string;
    s.close();
    const text = (x: string) => Array.from(x.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)).map((m) => m[1]).join('');
    const boxes = Array.from(xml.matchAll(/<w:txbxContent[^>]*>([\s\S]*?)<\/w:txbxContent>/g))
      .map((m) => m[1].split('</w:p>').slice(0, -1).map(text));
    return { boxes, host: text(xml.replace(/<w:txbxContent[\s\S]*?<\/w:txbxContent>/g, '')), failures: w.failures };
  });
}

/** Put the caret at the start or the end of the box's `index`th paragraph. */
async function caretInBox(page: Page, index: number, atEnd: boolean): Promise<void> {
  await page.evaluate(({ sel, index, atEnd }) => {
    const p = document.querySelectorAll<HTMLElement>(sel)[index];
    p.focus();
    const r = document.createRange();
    r.selectNodeContents(p);
    r.collapse(!atEnd);
    const s = getSelection()!;
    s.removeAllRanges();
    s.addRange(r);
  }, { sel: BOX_PARAGRAPH, index, atEnd });
}

for (const paginated of [true, false]) {
  test.describe(`text box editing (${paginated ? 'page view' : 'continuous view'})`, () => {
    test('a box paragraph is typed in, and both copies of the box take the text', async ({ page }) => {
      await mount(page, paginated);
      const before = await saved(page);
      expect(before.boxes).toEqual([['In text box.'], ['In text box.']]);
      await caretInBox(page, 0, true);
      await page.keyboard.type(' More');
      const after = await saved(page);
      expect(after.boxes).toEqual([['In text box. More'], ['In text box. More']]);
      expect(after.host).toBe(before.host);
      expect(after.failures).toEqual([]);
    });

    test('Enter splits a box paragraph inside the box, and Backspace joins it again', async ({ page }) => {
      await mount(page, paginated);
      await caretInBox(page, 0, true);
      await page.keyboard.press('Enter');
      await page.keyboard.type('Second');
      let out = await saved(page);
      expect(out.boxes).toEqual([['In text box.', 'Second'], ['In text box.', 'Second']]);
      expect(await page.locator(BOX_PARAGRAPH).count()).toBe(2);

      await caretInBox(page, 1, false);
      await page.keyboard.press('Backspace');
      out = await saved(page);
      expect(out.boxes.length).toBe(2);
      expect(out.boxes[0].length).toBe(1);
      expect(out.boxes[0][0]).toContain('In text box.');
      expect(out.boxes[0][0]).toContain('Second');
      expect(out.boxes[1]).toEqual(out.boxes[0]);
      expect(out.failures).toEqual([]);
    });

    test('Backspace at the start of the box does not join it to the text', async ({ page }) => {
      await mount(page, paginated);
      const before = await saved(page);
      await caretInBox(page, 0, false);
      await page.keyboard.press('Backspace');
      const after = await saved(page);
      expect(after.boxes).toEqual(before.boxes);
      expect(after.host).toBe(before.host);
    });

    test('Ctrl+A in a box selects the text of the box', async ({ page }) => {
      await mount(page, paginated);
      await caretInBox(page, 0, true);
      await page.keyboard.press('Enter');
      await page.keyboard.type('Two');
      await page.keyboard.press('Control+a');
      // (Chromium's toString() stops at an editing host's edge: read the selection's two ends)
      const ends = await page.evaluate(() => {
        const s = getSelection()!;
        return [s.anchorNode?.textContent, s.focusNode?.textContent];
      });
      expect(ends).toEqual(['In text box.', 'Two']);
    });

    test('typing in the paragraph that anchors the box leaves the box alone', async ({ page }) => {
      await mount(page, paginated);
      const before = await saved(page);
      // The caret after "Video" in the anchoring paragraph (the box comes before it in the paragraph).
      await page.evaluate(() => {
        const host = Array.from(document.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
          .find((b) => !b.closest('[data-docx-textbox]') && (b.textContent ?? '').includes('Video provides'))!;
        host.focus();
        const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
        for (let t = walker.nextNode(); t; t = walker.nextNode()) {
          if (t.parentElement!.closest('[data-docx-textbox]')) continue;
          const at = (t.textContent ?? '').indexOf('Video');
          if (at < 0) continue;
          getSelection()!.collapse(t, at + 'Video'.length);
          return;
        }
        throw new Error('no text');
      });
      await page.keyboard.type('X');
      const after = await saved(page);
      expect(after.host).toBe(before.host.replace('Video', 'VideoX'));
      expect(after.boxes).toEqual(before.boxes);
      expect(after.failures).toEqual([]);
    });
  });
}

// Word's Insert > Text Box: a box at the caret, the caret in it, ready to type.
for (const paginated of [true, false]) {
  test(`Insert > Text Box puts a box at the caret and the caret in it (${paginated ? 'page view' : 'continuous view'})`, async ({ page }) => {
    await page.goto('/test-harness.html');
    await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
    await page.evaluate((paginated) => {
      const w = window as any;
      const D = w.Docxodus;
      const container = document.createElement('div');
      document.body.appendChild(container);
      w.failures = [];
      w.editor = D.DocxEditor.open(container, D.DocxSessionBridge.CreateBlankDocx(), D,
        { paginated, onEditFailed: (e: unknown) => w.failures.push(e) });
    }, paginated);
    const body = page.locator('p[data-anchor][contenteditable="true"]').first();
    await body.waitFor({ timeout: 30000 });
    await body.click();
    await page.keyboard.type('Body text');
    expect(await page.evaluate(() => (window as any).editor.insertTextBox())).toBe(true);
    await page.waitForFunction((sel) => document.activeElement?.matches(sel) ?? false, BOX_PARAGRAPH, { timeout: 10000 });
    await page.keyboard.type('Boxed');
    const out = await saved(page);
    expect(out.boxes).toEqual([['Boxed']]);
    expect(out.host).toBe('Body text');
    expect(out.failures).toEqual([]);

    // Undo takes back the typing, then the box.
    await page.evaluate(() => { (window as any).editor.undo(); (window as any).editor.undo(); });
    expect((await saved(page).catch(() => null))?.boxes ?? []).toEqual([]);
  });
}
