import { test, expect, Page } from '@playwright/test';
import { storedZip, xml, W_NS, R_NS } from './docx-zip.js';

// (dAHKxodus fork) Word's behaviour where upstream keeps the citation (#1924): a deletion that takes a note citation with
// the text around it deletes the note, as Word does, in the same undo step; the notes left are numbered again. With
// changes tracked the citation is recorded as deleted, and the note goes when that is accepted. Backspace just after a
// citation and Delete just before it select it, and delete it when pressed again. A word deletion (Ctrl+Backspace,
// Ctrl+Delete) stops at a citation and never takes it, however often it is pressed, tracked or not. Also: End goes past the
// citations that end its line, and Ctrl+Z in the find bar's fields undoes in the document (one step after Replace all).

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const tab = '<w:r><w:tab/></w:r>';
const citation = (id: number) => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const note = (id: number, text: string) =>
  `<w:footnote w:id="${id}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>${run(` ${text}`)}</w:p></w:footnote>`;

function docx(body: string, notes: string, kind: 'footnote' | 'endnote' = 'footnote'): Uint8Array {
  const type = (part: string, kind: string) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const rel = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/>`;
  const parts: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>' + type('document', 'document.main')
      + type('styles', 'styles') + type(`${kind}s`, `${kind}s`) + '</Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rDoc', 'officeDocument', 'word/document.xml')}</Relationships>`,
    'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + rel('rStyles', 'styles', 'styles.xml') + rel('rNotes', `${kind}s`, `${kind}s.xml`) + '</Relationships>',
    'word/document.xml': `<w:document xmlns:w="${W_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
    'word/styles.xml': `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    [`word/${kind}s.xml`]: `<w:${kind}s xmlns:w="${W_NS}">`
      + `<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}>`
      + `<w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`
      + `${notes}</w:${kind}s>`,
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

/** The saved body paragraphs (citations as [w:id], as [-w:id-] when their deletion is recorded, which their text then is
 *  not in), the session's note count and the numbers the page shows. */
function state(page: Page) {
  return page.evaluate(() => {
    const w = window as any;
    const session = w.Docxodus.openTypedSession(w.editor.save());
    try {
      const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const saved = Object.keys(session.project().anchorIndex).filter((id) => /^(p|li):body:/.test(id)).map((id) =>
        Array.from(new DOMParser().parseFromString(session.raw.getXml(id), 'application/xml').getElementsByTagNameNS(W, '*'))
          .map((el) => el.localName === 't' ? el.textContent : el.localName === 'tab' ? '\t' : el.localName === 'br' ? '|'
            : !/^(foot|end)noteReference$/.test(el.localName) ? ''
              : el.closest('del') ? `[-${el.getAttributeNS(W, 'id')}-]` : `[${el.getAttributeNS(W, 'id')}]`).join(''));
      return {
        saved,
        notes: [false, true].map((endnotes) =>
          JSON.parse(w.Docxodus.DocxSessionBridge.ListNotes(w.editor.sessionHandle, endnotes)).length).reduce((a, b) => a + b),
        shown: Array.from(document.querySelectorAll('[data-anchor] :is(a.footnote-ref, a.endnote-ref)')).map((a) => a.textContent),
        failures: w.failures.length,
      };
    } finally {
      session.close();
    }
  });
}

/** `state` once the focused paragraph has been left, and so committed, and the page has settled. */
async function blurredState(page: Page) {
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  await page.evaluate(() => new Promise((done) => setTimeout(done, 50)));
  return state(page);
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

test('with changes tracked, the citation is recorded as deleted with the text; the note goes when that is accepted', async ({ page }) => {
  await open(page, twoNotes(), { trackedChanges: 1, revisionAuthor: 'Reviewer' });
  await select(page, 'Lead', 'Lead Vis', 'Lead '.length, 'it tail', 'it'.length);
  await page.keyboard.press('Delete');
  expect(await blurredState(page)).toEqual({ saved: ['Lead [-1-] tail', 'Next[2]'], notes: 2, shown: ['1', '2'], failures: 0 });
  expect(await page.locator('[data-anchor] del a.footnote-ref').allTextContents()).toEqual(['1']);
  await page.evaluate(() => (window as any).editor.acceptAllRevisions());
  await expect.poll(() => state(page)).toEqual({ saved: ['Lead  tail', 'Next[2]'], notes: 1, shown: ['1'], failures: 0 });
  await page.evaluate(() => { (window as any).editor.undo(); (window as any).editor.rejectAllRevisions(); });
  await expect.poll(() => state(page)).toEqual({ saved: ['Lead Vis[1]it tail', 'Next[2]'], notes: 2, shown: ['1', '2'], failures: 0 });
});

// Measured in Word 16 with real keys: Backspace just after a note's number, or Delete just before it, selects the number;
// pressed again, it deletes it, and the note with it. With changes tracked the second press records the deletion, the number
// staying in sight, the caret before it (Backspace) or after it (Delete). (Word does nothing at a number that starts the
// paragraph; here it goes as anywhere else.) `caret` is a text and an offset into the text node holding it.
const plainKeys: { name: string; lead: string; caret: [string, number]; key: string; saved: (number: string) => string }[] = [
  { name: 'Backspace after the number', lead: `${run('Lead Visit')}${citation(1)}${run(' tail')}`, caret: [' tail', 0], key: 'Backspace', saved: (n) => `Lead Visit${n} tail` },
  { name: 'Delete before the number', lead: `${run('Lead Visit')}${citation(1)}${run(' tail')}`, caret: ['Lead Visit', 10], key: 'Delete', saved: (n) => `Lead Visit${n} tail` },
  { name: 'Delete before a number that ends the paragraph', lead: `${run('Lead Visit')}${citation(1)}`, caret: ['Lead Visit', 10], key: 'Delete', saved: (n) => `Lead Visit${n}` },
  { name: 'Backspace after a number that starts the paragraph', lead: `${citation(1)}${run('Visit tail')}`, caret: ['Visit tail', 0], key: 'Backspace', saved: (n) => `${n}Visit tail` },
];
const selected = (page: Page) => page.evaluate(() => {
  const selection = getSelection()!;
  return { text: selection.toString(), citations: selection.rangeCount ? selection.getRangeAt(0).cloneContents().querySelectorAll('a.footnote-ref, a.endnote-ref').length : 0 };
});
for (const [view, options] of [['flow view', {}], ['page view', { paginated: true }], ['typing undone word by word', { typingUndo: 'word' }],
  ['tracked', { trackedChanges: 1, revisionAuthor: 'Reviewer' }], ['tracked, page view, typing undone word by word',
    { trackedChanges: 1, revisionAuthor: 'Reviewer', paginated: true, typingUndo: 'word' }]] as const) {
  const tracked = 'trackedChanges' in options;
  for (const { name, lead, caret, key, saved } of plainKeys) {
    const start = async (page: Page) => {
      await open(page, docx(`<w:p>${lead}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`, note(1, 'First note.') + note(2, 'Second note.')), options);
      await page.waitForFunction((text) => (window as any).block(text) !== undefined, caret[0]);
      await select(page, caret[0], caret[0], caret[1]);
      await page.keyboard.press(key);
    };
    test(`${name} selects it and, pressed again, deletes it and its note (${view})`, async ({ page }) => {
      await start(page);
      expect(await selected(page)).toEqual({ text: '1', citations: 1 });
      expect(await state(page)).toEqual({ saved: [saved('[1]'), 'Next[2]'], notes: 2, shown: ['1', '2'], failures: 0 });
      await page.keyboard.press(key);
      const deleted = tracked ? { saved: [saved('[-1-]'), 'Next[2]'], notes: 2, shown: ['1', '2'], failures: 0 }
        : { saved: [saved(''), 'Next[2]'], notes: 1, shown: ['1'], failures: 0 };
      // With typing undone word by word the note goes at once; else, as any edit, when the paragraph is left.
      if (!('typingUndo' in options)) await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
      await expect.poll(() => state(page)).toEqual(deleted);
      if (tracked) {
        expect(await page.locator('[data-anchor] del a.footnote-ref').allTextContents()).toEqual(['1']);
        await page.evaluate(() => (window as any).editor.acceptAllRevisions());
        await expect.poll(() => state(page)).toEqual({ saved: [saved(''), 'Next[2]'], notes: 1, shown: ['1'], failures: 0 });
        await page.evaluate(() => (window as any).editor.undo());
      }
      await page.evaluate(() => (window as any).editor.undo());
      await expect.poll(() => state(page)).toEqual({ saved: [saved('[1]'), 'Next[2]'], notes: 2, shown: ['1', '2'], failures: 0 });
    });
    test(`${name}, then an arrow key or typing: the number stays, or the text replaces it (${view})`, async ({ page }) => {
      await start(page);
      await page.keyboard.press(key === 'Delete' ? 'ArrowLeft' : 'ArrowRight');
      expect((await selected(page)).citations).toBe(0);
      expect(await state(page)).toEqual({ saved: [saved('[1]'), 'Next[2]'], notes: 2, shown: ['1', '2'], failures: 0 });
      await page.keyboard.press(key);
      expect(await selected(page)).toEqual({ text: '1', citations: 1 });
      await page.keyboard.type('XY');
      const after = await blurredState(page);
      expect([saved('XY[-1-]'), saved('[-1-]XY'), saved('XY')]).toContain(after.saved[0]);
      expect(after).toMatchObject(tracked ? { notes: 2, shown: ['1', '2'], failures: 0 } : { notes: 1, shown: ['1'], failures: 0 });
      expect(after.saved[0].includes('[-1-]')).toBe(tracked);
    });
  }

  test(`of two numbers side by side, the key takes the nearer one, then the other (${view})`, async ({ page }) => {
    for (const [caret, key, first] of [[[' tail', 0], 'Backspace', 3], [['Lead Visit', 10], 'Delete', 1]] as const) {
      await open(page, docx(`<w:p>${run('Lead Visit')}${citation(1)}${citation(3)}${run(' tail')}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`,
        note(1, 'First note.') + note(2, 'Second note.') + note(3, 'Third note.')), options);
      await page.waitForFunction(() => (window as any).block('Lead') !== undefined);
      await select(page, 'Lead', caret[0], caret[1]);
      await page.keyboard.press(key);
      expect(await selected(page)).toEqual({ text: first === 3 ? '2' : '1', citations: 1 });
      await page.keyboard.press(key);
      const left = first === 3 ? '[1]' : '[3]';
      if ('typingUndo' in options) {
        await expect.poll(async () => (await state(page)).saved[0]).toBe(tracked ? (first === 3 ? 'Lead Visit[1][-3-] tail' : 'Lead Visit[-1-][3] tail') : `Lead Visit${left} tail`);
      }
      await page.keyboard.press(key);
      expect((await selected(page)).citations).toBe(1);
      await page.keyboard.press(key);
      await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
      await expect.poll(() => state(page)).toEqual(tracked ? { saved: ['Lead Visit[-1-][-3-] tail', 'Next[2]'], notes: 3, shown: ['1', '2', '3'], failures: 0 }
        : { saved: ['Lead Visit tail', 'Next[2]'], notes: 1, shown: ['1'], failures: 0 });
      // Past the numbers the key goes on in the text.
      await page.waitForFunction(() => (window as any).block('Lead') !== undefined);
    }
  });
}

test('Backspace after the tab or line break that follows the number takes that, then selects the number', async ({ page }) => {
  for (const [atom, after] of [[tab, 'tail'], ['<w:r><w:br/></w:r>', 'tail'], [run('xy'), 'xy']] as const) {
    for (const pause of [0, 1100]) {
      await open(page, docx(`<w:p>${run('A')}${tab}${run('Lead Visit')}${citation(1)}${atom}${after === 'tail' ? run(after) : ''}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`,
        note(1, 'First note.') + note(2, 'Second note.')), { typingUndo: 'word' });
      await select(page, 'Lead', after, after === 'tail' ? 0 : 2);
      for (let i = 0; i < (after === 'tail' ? 1 : 2); i++) await page.keyboard.press('Backspace');
      await page.waitForTimeout(pause);
      await page.keyboard.press('Backspace');
      expect(await selected(page)).toEqual({ text: '1', citations: 1 });
      expect((await blurredState(page)).saved[0]).toBe(`A\tLead Visit[1]${after === 'tail' ? after : ''}`);
    }
  }
});

for (const [view, options] of [['flow view', {}], ['page view', { paginated: true }],
  ['tracked, page view', { trackedChanges: 1, revisionAuthor: 'Reviewer', paginated: true }]] as const) {
  const tracked = 'trackedChanges' in options;
  test(`text typed where the number stood alone in its paragraph is kept (${view})`, async ({ page }) => {
    await open(page, docx(`<w:p>${citation(1)}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`, note(1, 'First note.') + note(2, 'Second note.')),
      { ...options, typingUndo: 'word' });
    await page.waitForFunction(() => (window as any).block('Next') !== undefined);
    await page.evaluate(() => {
      const block = document.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!;
      block.focus();
      getSelection()!.selectAllChildren(block);
      getSelection()!.collapseToEnd();
    });
    for (let i = 0; i < 2; i++) await page.keyboard.press('Backspace');
    await page.keyboard.type('new text');
    expect(await blurredState(page)).toMatchObject({ saved: [tracked ? 'new text[-1-]' : 'new text', 'Next[2]'], notes: tracked ? 2 : 1, failures: 0 });
  });
  test(`a selection from one paragraph into the next, deleted or typed over, deletes the notes it holds (${view})`, async ({ page }) => {
    for (const key of ['Delete', 'Backspace', 'Q']) {
      await open(page, docx(`<w:p>${run('One')}${citation(1)}${run(' Lead Visit')}${citation(3)}</w:p><w:p>${run('Next')}${citation(2)}${run(' end')}${citation(4)}</w:p>`,
        [1, 2, 3, 4].map((id) => note(id, `Note ${id}.`)).join('')), options);
      await page.waitForFunction(() => (window as any).block('Next') !== undefined);
      const before = await state(page);
      await page.evaluate(() => {
        const nodes: Text[] = [];
        const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
        for (let node = walker.nextNode(); node; node = walker.nextNode()) if (node.parentElement!.closest('[data-anchor][contenteditable="true"]')) nodes.push(node as Text);
        const from = nodes.find((node) => node.data.includes(' Lead'))!, to = nodes.find((node) => node.data.includes(' end'))!;
        from.parentElement!.closest<HTMLElement>('[data-anchor]')!.focus();
        getSelection()!.setBaseAndExtent(from, ' Lead'.length, to, ' '.length);
      });
      await page.keyboard.press(key);
      const typed = key === 'Q' ? 'Q' : '';
      const after = await blurredState(page);
      expect(after).toMatchObject({ notes: tracked ? 4 : 2, failures: 0 });
      if (!tracked) expect(after.saved).toEqual([`One[1] Lead${typed}end[4]`]);
      else {
        // (the join is recorded, too, with the space it puts between the two)
        expect(after.saved[0].replace(typed, '').trimEnd()).toBe('One[1] Lead[-3-]');
        expect(after.saved[1]).toBe('[-2-]end[4]');
      }
      await page.evaluate(() => (window as any).editor.undo());
      await expect.poll(() => state(page)).toEqual(before);
    }
  });
}

test('a later number keeps its number in a paragraph with a tab, as typing there is saved and as it is recorded as deleted', async ({ page }) => {
  // The paragraph is drawn again for its tab once the typing pauses, by itself, which numbers its notes from 1.
  await open(page, docx(`<w:p>${run('First')}${citation(1)}</w:p><w:p>${run('A')}${tab}${run('Next')}${citation(2)}${run(' tail')}</w:p>`,
    note(1, 'First note.') + note(2, 'Second note.')), { typingUndo: 'word', trackedChanges: 1, revisionAuthor: 'Reviewer' });
  await select(page, 'Next', ' tail', 5);
  await page.keyboard.type('X');
  await page.waitForTimeout(1200);
  expect(await state(page)).toMatchObject({ saved: ['First[1]', 'A\tNext[2] tailX'], shown: ['1', '2'], failures: 0 });
  await select(page, 'Next', ' tail', 0);
  for (let i = 0; i < 2; i++) await page.keyboard.press('Backspace');
  await expect.poll(() => state(page)).toMatchObject({ saved: ['First[1]', 'A\tNext[-2-] tailX'], shown: ['1', '2'], failures: 0 });
  expect(await page.locator('[data-anchor] del a.footnote-ref').allTextContents()).toEqual(['2']);
});

test('Backspace goes on in the text past a number just recorded as deleted, and Delete too', async ({ page }) => {
  for (const [caret, key, saved] of [[[' tail', 0], 'Backspace', 'Lead Visi[-1-] tail'], [['Lead Visit', 10], 'Delete', 'Lead Visit[-1-]tail']] as const) {
    await open(page, docx(`<w:p>${run('Lead Visit')}${citation(1)}${run(' tail')}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`,
      note(1, 'First note.') + note(2, 'Second note.')), { trackedChanges: 1, revisionAuthor: 'Reviewer', typingUndo: 'word' });
    await select(page, 'Lead', caret[0], caret[1]);
    for (let i = 0; i < 2; i++) await page.keyboard.press(key);
    await expect.poll(async () => (await state(page)).saved[0]).toBe('Lead Visit[-1-] tail');
    // The caret stands before the number (Backspace) or after it (Delete).
    expect(await page.evaluate(() => {
      const number = document.querySelector('[data-anchor] del a.footnote-ref')!, caret = getSelection()!.getRangeAt(0);
      return caret.comparePoint(number, 0) < 0 ? 'after' : 'before';
    })).toBe(key === 'Backspace' ? 'before' : 'after');
    await page.keyboard.press(key);
    expect((await blurredState(page)).saved[0]).toBe(saved);
  }
});

test('a note added with changes tracked is taken back whole, as in Word', async ({ page }) => {
  await open(page, twoNotes(), { trackedChanges: 1, revisionAuthor: 'Reviewer', typingUndo: 'word' });
  await select(page, 'Lead', 'it tail', 2);
  await page.evaluate(() => (window as any).editor.insertFootnote('A draft.'));
  await expect.poll(async () => (await state(page)).notes).toBe(3);
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  await select(page, 'Lead', ' tail', 0);
  for (let i = 0; i < 2; i++) await page.keyboard.press('Backspace');
  // (the note added took the second note's id, which moved up to 3)
  await expect.poll(() => state(page)).toEqual({ saved: ['Lead Vis[1]it tail', 'Next[3]'], notes: 2, shown: ['1', '2'], failures: 0 });
  expect(await page.evaluate(() => JSON.parse((window as any).Docxodus.DocxSessionBridge.ListRevisions((window as any).editor.sessionHandle)).length)).toBe(0);
});

// Measured in Word 16 (DeleteBackWord and DeleteWord, which Ctrl+Backspace and Ctrl+Delete are bound to): the key takes the
// text up to the note's number and stops there; pressed again it takes nothing. (Word also takes the space before a word
// Ctrl+Delete leaves nothing of; the editor leaves it, as it does away from a citation.) `caret` is a text and an offset
// into the text node holding it; `typed`, what X typed next leaves. The caret stands beside the number then, but for
// `away`, where another press would go on from the number.
const cited = (before: string, after: string) => `${run(before)}${citation(1)}${after ? run(after) : ''}`;
const wordDeletions: { name: string; lead: string; caret: [string, number]; key: string; presses: number; saved: string; typed: string; away?: boolean }[] = [
  { name: 'Ctrl+Backspace after the rest of the word the number is in', lead: cited('Lead Vis', 'it tail'), caret: ['it tail', 2],
    key: 'Control+Backspace', presses: 1, saved: 'Lead Vis[1] tail', typed: 'Lead Vis[1]X tail' },
  { name: 'Ctrl+Delete before the word the number is in', lead: cited('Lead Vis', 'it tail'), caret: ['Lead Vis', 5],
    key: 'Control+Delete', presses: 1, saved: 'Lead [1]it tail', typed: 'Lead X[1]it tail' },
  { name: 'Ctrl+Delete before a word the number follows', lead: cited('Lead Visit', ' tail'), caret: ['Lead Visit', 5],
    key: 'Control+Delete', presses: 1, saved: 'Lead [1] tail', typed: 'Lead X[1] tail' },
  { name: 'Ctrl+Backspace before the number', lead: cited('Lead Visit', ' tail'), caret: ['Lead Visit', 10],
    key: 'Control+Backspace', presses: 1, saved: 'Lead [1] tail', typed: 'Lead X[1] tail', away: true },
  { name: 'Ctrl+Backspace at the start of the word after the number and a space', lead: cited('Lead Visit', ' tail'), caret: [' tail', 1],
    key: 'Control+Backspace', presses: 1, saved: 'Lead Visit[1]tail', typed: 'Lead Visit[1]Xtail' },
  { name: 'Ctrl+Backspace at the start of the sentence after the number', lead: cited('Lead visit.', ' Then more'), caret: [' Then', 1],
    key: 'Control+Backspace', presses: 1, saved: 'Lead visit.[1]Then more', typed: 'Lead visit.[1]XThen more' },
  { name: 'Ctrl+Backspace over the last word after the number, then the space', lead: cited('Lead Visit', ' tail'), caret: [' tail', 5],
    key: 'Control+Backspace', presses: 2, saved: 'Lead Visit[1]', typed: 'Lead Visit[1]X' },
  { name: 'Ctrl+Backspace over the whole text after the number', lead: cited('Lead Visit', 'tail'), caret: ['tail', 4],
    key: 'Control+Backspace', presses: 1, saved: 'Lead Visit[1]', typed: 'Lead Visit[1]X' },
  { name: 'Ctrl+Delete at the start of a paragraph of one word and its number', lead: cited('Lead', ''), caret: ['Lead', 0],
    key: 'Control+Delete', presses: 1, saved: '[1]', typed: 'X[1]' },
  { name: 'Ctrl+Backspace over a word of two runs after the number', lead: `${cited('Lead Visit', ' ta')}<w:r><w:rPr><w:b/></w:rPr><w:t>il</w:t></w:r>`,
    caret: ['il', 2], key: 'Control+Backspace', presses: 2, saved: 'Lead Visit[1]', typed: 'Lead Visit[1]X' },
  { name: 'Ctrl+Delete after a line break, before a word the number follows', lead: `${run('Lead')}<w:r><w:br/></w:r>${cited('Visit', ' tail')}`,
    caret: ['Visit', 0], key: 'Control+Delete', presses: 1, saved: 'Lead|[1] tail', typed: 'Lead|X[1] tail' },
  { name: 'Ctrl+Backspace after a word that follows a line break and the number', lead: `${run('Lead')}<w:r><w:br/></w:r>${citation(1)}${run('Visit tail')}`,
    caret: ['Visit tail', 5], key: 'Control+Backspace', presses: 1, saved: 'Lead|[1] tail', typed: 'Lead|[1]X tail' },
  { name: 'Ctrl+Backspace after a word between two numbers', lead: `${run('Lead')}${citation(1)}${run('Visit')}${citation(3)}${run(' tail')}`,
    caret: ['Visit', 5], key: 'Control+Backspace', presses: 1, saved: 'Lead[1][3] tail', typed: 'Lead[1]X[3] tail' },
];
for (const [view, options] of [['flow view', {}], ['page view', { paginated: true }],
  ['tracked', { trackedChanges: 1, revisionAuthor: 'Reviewer' }]] as const) {
  for (const { name, lead, caret, key, presses, saved, typed, away } of wordDeletions) {
    const numbers = lead.includes(citation(3)) ? ['1', '2', '3'] : ['1', '2'];
    const document = () => docx(`<w:p>${lead}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`,
      note(1, 'First note.') + note(2, 'Second note.') + (numbers.length > 2 ? note(3, 'Third note.') : ''));
    test(`${name} stops at the number (${view})`, async ({ page }) => {
      await open(page, document(), options);
      await page.waitForFunction((text) => (window as any).block(text) !== undefined, caret[0]);
      await select(page, caret[0], caret[0], caret[1]);
      // Pressed twice more than it takes, it takes nothing more.
      for (let i = 0; i < presses + (away ? 0 : 2); i++) await page.keyboard.press(key);
      await page.keyboard.type('X');
      await page.keyboard.press('Backspace');
      expect(await blurredState(page)).toEqual({ saved: [saved, 'Next[2]'], notes: numbers.length, shown: numbers, failures: 0 });
    });
    test(`${name}: text typed next goes on the caret's side of the number (${view})`, async ({ page }) => {
      await open(page, document(), options);
      await page.waitForFunction((text) => (window as any).block(text) !== undefined, caret[0]);
      await select(page, caret[0], caret[0], caret[1]);
      for (let i = 0; i < presses; i++) await page.keyboard.press(key);
      await page.keyboard.type('X');
      expect(await blurredState(page)).toEqual({ saved: [typed, 'Next[2]'], notes: numbers.length, shown: numbers, failures: 0 });
    });
  }
}

// Whatever stands beside the number stays too. The browser's own deletion of `te` below took the tab or the merged link after
// it, and the rest of the paragraph.
const instruction = (text: string) => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
const fieldChar = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (code: string, result: string) => fieldChar('begin') + code + fieldChar('separate') + result + fieldChar('end');
const mergedLink = (shown: string) => field(instruction(' HYPERLINK "') + field(instruction(' MERGEFIELD Url '), run('#merged')) + instruction('" '), shown);
const link = (shown: string) => `<w:hyperlink w:anchor="there">${shown}</w:hyperlink>`;
const neighbours: [string, string][] = [['another number', citation(3)], ['a field', field(instruction(' REF there '), run('7'))],
  ['a link', link(run('Link'))], ['a link with a merged address', mergedLink(run('Here'))], ['a tab', tab], ['a line break', '<w:r><w:br/></w:r>']];
for (const [view, options] of [['flow view', {}], ['page view', { paginated: true }]] as const) {
  for (const [name, x] of neighbours) {
    test(`a word deletion that stops at the number leaves ${name} beside it (${view})`, async ({ page }) => {
      for (const [lead, at, key, taken] of [
        [`${run('Lead Visit')}${citation(1)}${x}${run(' tail')}`, ['Lead Visit', 5], 'Control+Delete', 'Visit'],
        [`${run('head ')}${x}${citation(1)}${run('Visit')}${run(' tail')}`, ['Visit', 5], 'Control+Backspace', 'Visit'],
        [`${run('Lead ')}${link(run('Ga') + citation(1) + run('te'))}${x}${run(' tail')}`, ['te', 2], 'Control+Backspace', 'te'],
        [`${run('Lead ')}${mergedLink(run('Ga') + citation(1) + run('te'))}${x}${run(' tail')}`, ['te', 2], 'Control+Backspace', 'te'],
        [`${run('head ')}${x}${link(run('Ga') + citation(1) + run('te'))}${run(' tail')}`, ['te', 2], 'Control+Backspace', 'te'],
      ] as [string, [string, number], string, string][]) {
        const notes = name === 'another number' ? 3 : 2;
        await open(page, docx(`<w:p>${lead}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`,
          note(1, 'First note.') + note(2, 'Second note.') + (notes > 2 ? note(3, 'Third note.') : '')), options);
        await page.waitForFunction((text) => (window as any).block(text) !== undefined, at[0]);
        const before = await state(page);
        await select(page, at[0], at[0], at[1]);
        await page.keyboard.press(key);
        expect(await blurredState(page)).toEqual({ ...before, saved: [before.saved[0].replace(taken, ''), 'Next[2]'], notes, failures: 0 });
      }
    });
  }
}

for (const [view, options] of [['flow view', {}], ['page view', { paginated: true }],
  ['tracked', { trackedChanges: 1, revisionAuthor: 'Reviewer' }]] as const) {
  for (const [name, x] of neighbours) {
    test(`the number deleted by the second press leaves ${name} beside it (${view})`, async ({ page }) => {
      for (const [lead, at, key] of [
        [`${run('Lead Visit')}${citation(1)}${x}${run(' tail')}`, ['Lead Visit', 10], 'Delete'],
        [`${run('head ')}${x}${citation(1)}${run('Visit tail')}`, ['Visit tail', 0], 'Backspace'],
        [`${run('Lead ')}${link(run('Ga') + citation(1))}${x}${run(' tail')}`, ['Ga', 2], 'Delete'],
        [`${run('Lead ')}${link(run('Ga') + citation(1) + run('te'))}${x}${run(' tail')}`, ['te', 0], 'Backspace'],
        [`${run('Lead ')}${mergedLink(run('Ga') + citation(1) + run('te'))}${x}${run(' tail')}`, ['te', 0], 'Backspace'],
      ] as [string, [string, number], string][]) {
        const notes = name === 'another number' ? 3 : 2;
        await open(page, docx(`<w:p>${lead}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`,
          note(1, 'First note.') + note(2, 'Second note.') + (notes > 2 ? note(3, 'Third note.') : '')), options);
        await page.waitForFunction((text) => (window as any).block(text) !== undefined, at[0]);
        const before = await state(page);
        await select(page, at[0], at[0], at[1]);
        await page.keyboard.press(key);
        expect((await selected(page)).citations).toBe(1);
        await page.keyboard.press(key);
        await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
        const tracked = 'trackedChanges' in options;
        await expect.poll(() => state(page)).toMatchObject({ failures: 0, notes: tracked ? notes : notes - 1,
          saved: [before.saved[0].replace('[1]', tracked ? '[-1-]' : ''), 'Next[2]'] });
      }
    });
  }
}

test('Backspace beside an endnote\'s number selects it, then deletes the endnote', async ({ page }) => {
  const reference = (id: number) => citation(id).replace('footnoteReference', 'endnoteReference');
  const endnote = (id: number, text: string) => note(id, text).replace(/footnote/g, 'endnote');
  await open(page, docx(`<w:p>${run('Lead Visit')}${reference(1)}${run(' tail')}</w:p><w:p>${run('Next')}${reference(2)}</w:p>`,
    endnote(1, 'First note.') + endnote(2, 'Second note.'), 'endnote'), { typingUndo: 'word' });
  await select(page, 'Lead', ' tail', 0);
  await page.keyboard.press('Backspace');
  expect((await selected(page)).citations).toBe(1);
  expect(await state(page)).toMatchObject({ saved: ['Lead Visit[1] tail', 'Next[2]'], notes: 2 });
  await page.keyboard.press('Backspace');
  await expect.poll(() => state(page)).toMatchObject({ saved: ['Lead Visit tail', 'Next[2]'], notes: 1, failures: 0 });
});

test('Ctrl+Z after a word deletion that stopped at the number brings the text back', async ({ page }) => {
  await open(page, twoNotes());
  await select(page, 'Lead', 'it tail', 2);
  await page.keyboard.press('Control+Backspace');
  expect((await blurredState(page)).saved).toEqual(['Lead Vis[1] tail', 'Next[2]']);
  await page.evaluate(() => (window as any).editor.undo());
  await expect.poll(() => state(page)).toEqual({ saved: ['Lead Vis[1]it tail', 'Next[2]'], notes: 2, shown: ['1', '2'], failures: 0 });
});

test('a word deletion stops at an endnote\'s number too; a selection holding it deletes the note', async ({ page }) => {
  const reference = (id: number) => citation(id).replace('footnoteReference', 'endnoteReference');
  const endnote = (id: number, text: string) => note(id, text).replace(/footnote/g, 'endnote');
  await open(page, docx(`<w:p>${run('Lead Visit')}${reference(1)}${run(' tail')}</w:p><w:p>${run('Next')}${reference(2)}</w:p>`,
    endnote(1, 'First note.') + endnote(2, 'Second note.'), 'endnote'));
  expect(await state(page)).toMatchObject({ saved: ['Lead Visit[1] tail', 'Next[2]'], notes: 2 });
  await select(page, 'Lead', 'Lead Visit', 5);
  await page.keyboard.press('Control+Delete');
  await page.keyboard.press('Control+Delete');
  expect(await blurredState(page)).toMatchObject({ saved: ['Lead [1] tail', 'Next[2]'], notes: 2, failures: 0 });
  expect(await page.locator('[data-anchor] a.endnote-ref').count()).toBe(2);
  await select(page, 'Lead', 'Lead ', 0, ' tail', 1);
  await page.keyboard.press('Delete');
  await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
  await expect.poll(() => state(page)).toMatchObject({ saved: ['tail', 'Next[2]'], notes: 1 });
});

test('with changes tracked, a word deletion stops at a number before a shown deletion it does not reach', async ({ page }) => {
  // `gone` is a tracked deletion just before the number: the browser's word runs into it, the key's does not.
  const gone = '<w:del w:id="90" w:author="Reviewer" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>gone</w:delText></w:r></w:del>';
  await open(page, docx(`<w:p>${run('Lead ')}${gone}${citation(1)}${run(' tail')}</w:p><w:p>${run('Next')}${citation(2)}</w:p>`,
    note(1, 'First note.') + note(2, 'Second note.')), { trackedChanges: 1, revisionAuthor: 'Reviewer' });
  await select(page, 'Lead', ' tail', 1);
  await page.keyboard.press('Control+Backspace');
  expect(await blurredState(page)).toEqual({ saved: ['Lead [1]tail', 'Next[2]'], notes: 2, shown: ['1', '2'], failures: 0 });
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
