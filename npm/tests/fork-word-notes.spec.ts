import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// (dAHKxodus fork) Word's behaviour where upstream keeps the citation (#1924): a deletion that takes a note citation with
// the text around it deletes the note, as Word does, in the same undo step; the notes left are numbered again. With
// changes tracked the citation stays (the session would delete the note outright, untracked). Also: End goes past the
// citations that end its line, and Ctrl+Z in the find bar's fields undoes in the document (one step after Replace all).

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const tab = '<w:r><w:tab/></w:r>';
const citation = (id: number) => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const note = (id: number, text: string) =>
  `<w:footnote w:id="${id}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>${run(` ${text}`)}</w:p></w:footnote>`;

function docx(body: string, notes: string): Uint8Array {
  const type = (part: string, kind: string) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>' + type('document', 'document.main')
      + type('styles', 'styles') + type('footnotes', 'footnotes') + '</Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rDoc', 'officeDocument', 'word/document.xml')}</Relationships>`,
    'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + rel('rStyles', 'styles', 'styles.xml') + rel('rNotes', 'footnotes', 'footnotes.xml') + '</Relationships>',
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    'word/footnotes.xml': `<w:footnotes xmlns:w="${W_NS}">`
      + '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
      + '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
      + `${notes}</w:footnotes>`,
  };
  return storedZip(Object.entries(parts).map(([name, value]) => ({ name, data: xml(value) })));
}

const twoNotes = () => docx(`<w:p>${run('Lead Vis')}${citation(1)}${run('it tail')}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`,
  note(1, 'First note.') + note(2, 'Second note.'));

async function open(page: Page, bytes: Uint8Array, options: object = {}) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(([b, o]) => {
    const w = window as any;
    const container = document.createElement('div');
    document.body.appendChild(container);
    w.failures = [];
    w.editor = w.Docxodus.DocxEditor.open(container, new Uint8Array(b as number[]), w.Docxodus,
      { ...(o as object), onEditFailed: (failure: unknown) => w.failures.push(failure) });
    w.block = (text: string) => Array.from(container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((block) => (block.textContent ?? '').includes(text));
  }, [Array.from(bytes), options] as const);
}

async function select(page: Page, text: string, startText: string, start: number, endText = startText, end = start) {
  await page.evaluate(({ text, startText, start, endText, end }) => {
    const block: HTMLElement = (window as any).block(text);
    block.focus();
    const nodes: Text[] = [];
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) nodes.push(node as Text);
    const find = (holding: string) => nodes.find((node) => node.data.includes(holding))!;
    const range = document.createRange();
    range.setStart(find(startText), start);
    range.setEnd(find(endText), end);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
  }, { text, startText, start, endText, end });
}

/** The saved body paragraphs (citations as [w:id]), the session's note count and the numbers the page shows. */
function state(page: Page) {
  return page.evaluate(() => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const saved = Object.keys(session.project().anchorIndex).filter((id) => /^(p|li):body:/.test(id)).map((id) =>
        Array.from(new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml').getElementsByTagNameNS(W, '*'))
          .map((el) => el.localName === 't' ? el.textContent : el.localName === 'tab' ? '\t'
            : el.localName === 'footnoteReference' ? `[${el.getAttributeNS(W, 'id')}]` : '').join(''));
      return {
        saved,
        notes: JSON.parse(w.Docxodus.DocxSessionBridge.ListNotes(w.editor.sessionHandle, false)).length,
        shown: Array.from(document.querySelectorAll('[data-anchor] a.footnote-ref')).map((a) => a.textContent),
        failures: w.failures.length,
      };
    } finally {
      session.close();
    }
  });
}

test('a selection holding a note citation, deleted, deletes the note; the next note is numbered 1; Ctrl+Z brings it back', async ({ page }) => {
  await open(page, twoNotes());
  await select(page, 'Lead', 'Lead Vis', 'Lead '.length, 'it tail', 'it'.length);
  await page.keyboard.press('Delete');
  // Typing at once in the other paragraph is kept, though the page is drawn again for the numbers.
  await select(page, 'Next', 'Next', 'Next'.length);
  await page.keyboard.type('X');
  await page.waitForTimeout(100);
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  await expect.poll(() => state(page)).toEqual({ saved: ['Lead  tail', 'NextX[2]'], notes: 1, shown: ['1'], failures: 0 });
  await page.evaluate(() => (window as any).editor.undo());
  await page.evaluate(() => (window as any).editor.undo());
  await expect.poll(() => state(page)).toEqual({ saved: ['Lead Vis[1]it tail', 'Next[2]'], notes: 2, shown: ['1', '2'], failures: 0 });
});

test('with changes tracked, the citation stays', async ({ page }) => {
  await open(page, twoNotes(), { trackedChanges: 1, revisionAuthor: 'Reviewer' });
  await select(page, 'Lead', 'Lead Vis', 'Lead '.length, 'it tail', 'it'.length);
  await page.keyboard.press('Delete');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  expect((await state(page)).notes).toBe(2);
});

test('End after a tab goes past the note citation that ends the line', async ({ page }) => {
  await open(page, docx(`<w:p>${run('Name:')}${tab}${run('Jane Doe')}${tab}${run('Plaintiff')}${citation(1)}</w:p>`, note(1, 'A note.')));
  await select(page, 'Name', 'Jane Doe', 3);
  await page.keyboard.press('End');
  await page.keyboard.type('X');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  expect((await state(page)).saved).toEqual(['Name:\tJane Doe\tPlaintiff[1]X']);
});

test('Ctrl+Z in the find bar after Replace all undoes every replacement at once', async ({ page }) => {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(() => {
    const host = document.createElement('div');
    host.id = 'fw-host';
    host.style.height = '700px';
    document.body.appendChild(host);
    const ribbon = (window as any).DocxodusEditor.mountRibbon(host, {});
    ribbon.setExports((window as any).Docxodus);
    ribbon.openBlank('find.docx');
    ribbon.loader.done();
    (window as any).__ribbon = ribbon;
  });
  const block = page.locator('#fw-host [data-anchor][contenteditable="true"]').first();
  await block.click();
  await page.keyboard.type('An apple a day. The apple tree.');
  await page.keyboard.press('Control+h');
  await page.keyboard.type('apple');
  await page.locator('#fw-host [data-dxr="replacetext"]').click();
  await page.keyboard.type('pear');
  await page.locator('#fw-host [data-dxr="replaceall"]').click();
  await expect(block).toHaveText('An pear a day. The pear tree.');
  await page.keyboard.press('Control+z');
  await expect(page.locator('#fw-host [data-anchor][contenteditable="true"]').first()).toHaveText('An apple a day. The apple tree.');
  expect(await page.locator('#fw-host [data-dxr="replacetext"]').inputValue()).toBe('pear');
});
