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

// Word's frame round a text box: dashed while the caret is in its text; Esc (or a click on the border)
// selects the box itself, where Delete deletes it; the handles size it, and in page view the border moves it.
async function blankWithBox(page: Page, paginated: boolean): Promise<void> {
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
}

const FRAME = '.docx-picture-overlay[data-frame]';
const box = (page: Page) => page.evaluate(() => (window as any).editor.selectedTextBox());

for (const paginated of [true, false]) {
  test(`the frame follows the caret into a box; Esc selects the box and Delete deletes it (${paginated ? 'page view' : 'continuous view'})`, async ({ page }) => {
    await blankWithBox(page, paginated);
    await page.waitForFunction((sel) => { const f = document.querySelector<HTMLElement>(sel); return !!f && !f.hidden; }, FRAME);
    expect(await page.locator(FRAME).getAttribute('data-editing')).toBe('');
    expect((await box(page))?.selected).toBe(false);

    await page.keyboard.press('Escape');
    await page.waitForFunction(() => (window as any).editor.selectedTextBox()?.selected === true);
    expect(await page.locator(FRAME).getAttribute('data-editing')).toBeNull();

    await page.keyboard.press('Delete');
    await page.waitForFunction(() => !document.querySelector('[data-docx-textbox]'));
    expect(await box(page)).toBeNull();
    expect(await page.locator(FRAME).isHidden()).toBe(true);
    // The paragraph's text is as it was; undo brings the box back.
    expect(await page.evaluate(() => (window as any).editor.exec('text'))).toContain('Body text');
    await page.evaluate(() => (window as any).editor.undo());
    await page.waitForFunction(() => !!document.querySelector('[data-docx-textbox]'));
    expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
  });

  test(`the handles size a box: a side its width, the bottom its height, which stops it fitting its text (${paginated ? 'page view' : 'continuous view'})`, async ({ page }) => {
    await blankWithBox(page, paginated);
    const handle = async (h: string, dx: number, dy: number) => {
      const r = (await page.locator(`${FRAME} .docx-picture-handle[data-h="${h}"]`).boundingBox())!;
      await page.mouse.move(r.x + r.width / 2, r.y + r.height / 2);
      await page.mouse.down();
      await page.mouse.move(r.x + r.width / 2 + dx, r.y + r.height / 2 + dy, { steps: 5 });
      await page.mouse.up();
    };
    await page.waitForFunction((sel) => !document.querySelector<HTMLElement>(sel)?.hidden, FRAME);
    const before = await box(page);
    expect(before.autoFit).toBe(true);
    await handle('e', 60, 0);
    await page.waitForFunction((w) => ((window as any).editor.selectedTextBox()?.widthPoints ?? 0) > w + 10, before.widthPoints);
    const wider = await box(page);
    expect(wider.autoFit).toBe(true);
    expect(wider.selected).toBe(true);
    await handle('s', 0, 50);
    await page.waitForFunction(() => (window as any).editor.selectedTextBox()?.autoFit === false);
    const taller = await box(page);
    expect(taller.heightPoints).toBeGreaterThan(wider.heightPoints + 10);
    expect(taller.widthPoints).toBe(wider.widthPoints);
    expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
  });

  test(`textBoxFormat sets fill, outline, margins and alignment; textBoxWrap the wrapping (${paginated ? 'page view' : 'continuous view'})`, async ({ page }) => {
    await blankWithBox(page, paginated);
    await page.evaluate(() => (window as any).editor.exec('textBoxFormat', { format: {
      fillColor: 'none', lineColor: 'C00000', lineWidthPoints: 2, leftInsetPoints: 0, rightInsetPoints: 0,
      topInsetPoints: 0, bottomInsetPoints: 0, verticalAnchor: 'center' } }));
    await page.evaluate(() => (window as any).editor.exec('textBoxWrap', { wrap: 'topAndBottom' }));
    const info = await box(page);
    expect(info).toMatchObject({ fillColor: 'none', lineColor: 'C00000', lineWidthPoints: 2, verticalAnchor: 'center',
      wrap: 'topAndBottom', insets: { left: 0, top: 0, right: 0, bottom: 0 } });
    // The box's text is as it was typed.
    expect((await saved(page)).boxes).toEqual([['Boxed']]);
    expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
  });
}

test('textBoxFormat takes AutoHotkey\'s 1 and 0 for its booleans, in the box and in its layout', async ({ page }) => {
  await blankWithBox(page, true);
  await page.evaluate(() => (window as any).editor.exec('textBoxFormat', { format: { autoFit: 0, heightPoints: 60 } }));
  expect(await box(page)).toMatchObject({ autoFit: false, heightPoints: 60 });
  const layout = (await box(page)).layout;
  await page.evaluate((l) => (window as any).editor.exec('textBoxFormat', { format: { autoFit: 1, floatingLayout: { ...l, allowOverlap: 0 } } }), layout);
  const after = await box(page);
  expect(after).toMatchObject({ autoFit: true });
  expect(after.layout.allowOverlap).toBe(false);
  expect(await page.evaluate(() => (window as any).failures)).toEqual([]);
});

test('in page view the border moves a box: across from the page edge, down from its paragraph', async ({ page }) => {
  await blankWithBox(page, true);
  await page.evaluate(() => (window as any).editor.exec('textBoxWrap', { wrap: 'inFront' }));
  await page.waitForFunction((sel) => !document.querySelector<HTMLElement>(sel)?.hidden, FRAME);
  const before = await box(page);
  const r = (await page.locator(`${FRAME} .docx-picture-edge[data-e="n"]`).boundingBox())!;
  await page.mouse.move(r.x + r.width / 4, r.y + r.height / 2);
  await page.mouse.down();
  await page.mouse.move(r.x + r.width / 4 + 80, r.y + r.height / 2 + 60, { steps: 8 });
  await page.mouse.up();
  await page.waitForFunction((v) => ((window as any).editor.selectedTextBox()?.layout?.verticalOffsetEmu ?? 0) > v,
    before.layout.verticalOffsetEmu ?? 0);
  const after = await box(page);
  expect(after.layout.horizontalRelativeFrom).toBe('page');
  expect(after.layout.verticalRelativeFrom).toBe('paragraph');
  expect(after.layout.verticalOffsetEmu).toBeGreaterThan(12700 * 20);
  expect(after.selected).toBe(true);
  expect((await saved(page)).boxes).toEqual([['Boxed']]);
});

test('the ribbon shows Shape Format while the caret is in a box, and its controls change the box', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(() => {
    const w = window as any;
    const host = document.createElement('div');
    host.id = 'shape-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    w.ribbon = w.DocxodusEditor.mountRibbon(host, {});
    w.ribbon.setExports(w.Docxodus);
    w.ribbon.openBlank('shape.docx');
    w.ribbon.loader.done();
  });
  await page.locator('#shape-host p[data-anchor][contenteditable="true"]').first().click();
  await page.keyboard.type('Body');
  const tab = page.locator('#shape-host .dxr-tab[data-tab="shape"]');
  expect(await tab.isHidden()).toBe(true);
  await page.evaluate(() => (window as any).ribbon.exec('textBox'));
  await page.waitForFunction((sel) => document.activeElement?.matches(sel) ?? false, BOX_PARAGRAPH, { timeout: 10000 });
  await page.keyboard.type('Boxed');
  await expect(tab).toBeVisible();
  await tab.click();
  await page.locator('#shape-host [data-dxr="shapemargins"]').selectOption('none');
  await page.waitForFunction(() => (window as any).ribbon.exec('selectedTextBox')?.insets?.left === 0);
  await page.locator('#shape-host [data-dxr="shapevalign"]').selectOption('bottom');
  await page.waitForFunction(() => (window as any).ribbon.exec('selectedTextBox')?.verticalAnchor === 'bottom');
  await page.locator('#shape-host [data-dxr="shapenofill"]').click();
  await page.waitForFunction(() => (window as any).ribbon.exec('selectedTextBox')?.fillColor === 'none');
  // Leaving the box (a click in the body text) hides the tab.
  await page.locator('#shape-host p[data-anchor][contenteditable="true"]').first().click({ position: { x: 2, y: 4 } });
  await expect(tab).toBeHidden();
});
