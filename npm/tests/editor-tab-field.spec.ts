import { test, expect, Page } from '@playwright/test';

/**
 * A line as Word's footers have it: text, a tab to a centre stop, a tab to a right stop, then a PAGE field (the page
 * number at the right margin). The caret keys and selections must act on the tab or the field beside the caret, and a
 * selection to the line's end takes the field too, so that formatting the line formats the number.
 */

async function waitForDocxodus(page: Page) {
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
}

/** Mounts a document whose body (or footer) line is "Made-up case name", tab, tab, PAGE. */
async function mount(page: Page, where: 'body' | 'footer') {
  await page.evaluate((where) => {
    const w = window as any;
    const D = w.Docxodus;
    const B = D.DocxSessionBridge;
    const h = B.OpenSession(B.CreateBlankDocx(), '{}');
    const anchors = () => Object.keys(JSON.parse(B.Project(h)).anchorIndex);
    const body = anchors().find((k) => k.startsWith('p:body:'))!;
    B.ReplaceText(h, body, where === 'body' ? 'Made-up case name\t\t' : 'Body text.');
    let line = body;
    if (where === 'footer') {
      B.SetFooterText(h, body, 'default', 'Made-up case name\t\t');
      line = anchors().find((k) => k.includes(':ftr'))!;
    }
    B.SetTabStops(h, line, JSON.stringify([{ positionTwips: 4680, alignment: 'center' }, { positionTwips: 9360, alignment: 'right' }]));
    B.InsertPageNumberField(h, line, 'currentPage', '');
    const bytes: Uint8Array = B.Save(h);
    B.CloseSession(h);
    const container = document.createElement('div');
    container.id = 'tab-field';
    container.style.width = '900px';
    document.body.prepend(container);
    w.__tfEditor = D.DocxEditor.open(container, bytes, D, { headerFooter: true });
    w.__tfSaved = () => {
      const out = B.OpenSession(w.__tfEditor.save(), '{}');
      const id = Object.keys(JSON.parse(B.Project(out)).anchorIndex).find((k) => where === 'body' ? k.startsWith('p:body:') : k.includes(':ftr'))!;
      const xml = B.RawGetXml(out, id) as string;
      B.CloseSession(out);
      return {
        tabs: (xml.match(/<w:tab\b(?![^>]*w:pos)/g) || []).length,
        field: /<w:instrText[^>]*>\s*PAGE\b/.test(xml),
        // the sizes of the field's result run and of the text's run (half-points)
        fieldSize: (xml.match(/<w:fldChar w:fldCharType="separate"[\s\S]*?<w:sz w:val="(\d+)"[\s\S]*?<w:t[ >]/) || [])[1] ?? null,
        textSize: (xml.match(/<w:sz w:val="(\d+)"[^]*?<w:t[^>]*>Made-up/) || [])[1] ?? null,
      };
    };
  }, where);
  return page.locator(where === 'body' ? '#tab-field [data-anchor][contenteditable="true"]:not([data-hf-anchor])' : '#tab-field [data-hf-band="footer"] [data-anchor][contenteditable="true"]').first();
}

/** A click on the field's right half: the caret after it. */
async function clickAfterField(page: Page, line: ReturnType<Page['locator']>) {
  const field = line.locator('[data-field]').first();
  await field.scrollIntoViewIfNeeded();
  const bb = (await field.boundingBox())!;
  await page.mouse.click(bb.x + bb.width * 0.8, bb.y + bb.height / 2);
}

async function commit(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
}

for (const where of ['footer'] as const) {    // (a body PAGE field is drawn as its text, not as a field)
  test.describe(`a line of text, two tabs and a page number (${where})`, () => {
    test.beforeEach(async ({ page }) => {
      await page.goto('/test-harness.html');
      await waitForDocxodus(page);
    });

    test('ArrowLeft from after the number, then Delete, deletes the number and keeps both tabs', async ({ page }) => {
      const line = await mount(page, where);
      await clickAfterField(page, line);
      await page.keyboard.press('ArrowLeft');
      await page.keyboard.press('Delete');
      await commit(page);
      const saved = await page.evaluate(() => (window as any).__tfSaved());
      expect({ tabs: saved.tabs, field: saved.field }).toEqual({ tabs: 2, field: false });
    });

    test('Backspace after the number deletes it, and a second Backspace the tab before it', async ({ page }) => {
      const line = await mount(page, where);
      await clickAfterField(page, line);
      await page.keyboard.press('Backspace');
      await page.keyboard.press('Backspace');
      await commit(page);
      const saved = await page.evaluate(() => (window as any).__tfSaved());
      expect({ tabs: saved.tabs, field: saved.field }).toEqual({ tabs: 1, field: false });
    });

    test('Home, Shift+End selects the whole line, the number too: a font size then sizes the number', async ({ page }) => {
      const line = await mount(page, where);
      await clickAfterField(page, line);
      await page.keyboard.press('Home');
      await page.keyboard.press('Shift+End');
      await page.evaluate(() => (window as any).__tfEditor.setFontSize(14));
      await commit(page);
      const saved = await page.evaluate(() => (window as any).__tfSaved());
      expect({ field: saved.field, fieldSize: saved.fieldSize, textSize: saved.textSize }).toEqual({ field: true, fieldSize: '28', textSize: '28' });
    });
  });
}
