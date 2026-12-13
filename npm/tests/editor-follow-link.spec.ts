import { test, expect, Page } from '@playwright/test';

// (dAHKxodus fork) Links as Word shows and follows them: a tooltip with the address and "Ctrl+Click to follow link";
// Ctrl+click on a web or mail address hands it to the host (onOpenLink), on a link to a bookmark goes there; a plain
// click edits, and an address that is neither web nor mail (a file) is not followed.

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const code = (text: string) => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
const char = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (instr: string, result: string) => char('begin') + instr + char('separate') + result + char('end');
const hyperlink = (address: string, text: string) => field(code(` HYPERLINK "${address}" `), run(text));

const content = run('Lead ') + hyperlink('https://example.com/a', 'Web') + run(' then ')
  + '<w:hyperlink w:anchor="Target">' + run('Inside') + '</w:hyperlink>' + run(' and ')
  + hyperlink('file:///C:/notes.txt', 'Bad') + run(' or ')
  + field(code(' HYPERLINK "') + field(code(' MERGEFIELD Url '), run('https://example.com/merged')) + code('" '), run('Merged'))
  + run(' to ') + '<w:bookmarkStart w:id="0" w:name="Target"/>' + run('Marked') + '<w:bookmarkEnd w:id="0"/>' + run(' end');

async function open(page: Page, withHandler = true) {
  await page.goto('/test-harness.html');
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
  await page.evaluate(({ content, withHandler }) => {
    const w = window as any;
    const D = w.Docxodus;
    const s = D.openTypedSession(D.DocxSessionBridge.CreateBlankDocx());
    const anchor = Object.keys(s.project().anchorIndex).find((id) => id.startsWith('p:'))!;
    const start = (s.raw.getXml(anchor) as string).match(/^<w:p\b[^>]*>/)![0].replace(/\/>$/, '>');
    if (!s.raw.replaceXml(anchor, `${start}${content}</w:p>`).success) throw new Error('replace');
    const bytes = s.save();
    s.close();
    const container = document.createElement('div');
    container.id = 'link-host';
    document.body.appendChild(container);
    w.opened = [];
    w.windows = [];
    window.open = ((url: string) => { w.windows.push(url); return null; }) as typeof window.open;
    w.editor = D.DocxEditor.open(container, bytes, D, withHandler ? { onOpenLink: (href: string) => w.opened.push(href) } : {});
    w.block = () => container.querySelector('p[data-anchor][contenteditable="true"]');
  }, { content, withHandler });
}

const link = (page: Page, text: string) => page.locator('#link-host a[href]', { hasText: text });
const opened = (page: Page) => page.evaluate(() => (window as any).opened);
const selected = (page: Page) => page.evaluate(() => window.getSelection()!.toString());

test('Ctrl+click on a web link hands its address to the host; a plain click edits', async ({ page }) => {
  await open(page);
  await link(page, 'Web').click();
  expect(await opened(page)).toEqual([]);
  await link(page, 'Web').click({ modifiers: ['Control'] });
  expect(await opened(page)).toEqual(['https://example.com/a']);
  expect(page.url()).toContain('test-harness.html');
});

test('Ctrl+click on a link built from a merged address opens the merged address', async ({ page }) => {
  await open(page);
  await link(page, 'Merged').click({ modifiers: ['Control'] });
  expect(await opened(page)).toEqual(['https://example.com/merged']);
});

test('Ctrl+click on a link to a bookmark selects the bookmarked text', async ({ page }) => {
  await open(page);
  await link(page, 'Inside').click({ modifiers: ['Control'] });
  expect(await selected(page)).toBe('Marked');
  expect(await opened(page)).toEqual([]);
});

test('a link to a file is not followed (only web and mail addresses are)', async ({ page }) => {
  await open(page);
  await link(page, 'Bad').click({ modifiers: ['Control'] });
  expect(await opened(page)).toEqual([]);
  expect(await page.evaluate(() => (window as any).windows)).toEqual([]);
});

test('without a host handler, a web link opens in a new window', async ({ page }) => {
  await open(page, false);
  await link(page, 'Web').click({ modifiers: ['Control'] });
  expect(await page.evaluate(() => (window as any).windows)).toEqual(['https://example.com/a']);
});

test('hovering a link shows its address and how to follow it, only while the pointer is on it', async ({ page }) => {
  await open(page);
  await link(page, 'Web').hover();
  await expect(link(page, 'Web')).toHaveAttribute('title', 'https://example.com/a\nCtrl+Click to follow link');
  await link(page, 'Inside').hover();
  await expect(link(page, 'Web')).not.toHaveAttribute('title', /.*/);
  await expect(link(page, 'Inside')).toHaveAttribute('title', 'Ctrl+Click to follow link');
  await page.mouse.move(0, 0);
  await expect(link(page, 'Inside')).not.toHaveAttribute('title', /.*/);
});
