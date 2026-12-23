import { test, expect, Page } from '@playwright/test';

/**
 * Custom document properties (Word's File > Properties > Custom) through the editor's commands
 * setCustomProperty and customProperties: kept in the saved file, one undo step, and the ribbon
 * counts setting one as a change of the document.
 */

async function waitForDocxodus(page: Page) {
  await page.waitForFunction(() => (window as any).DocxodusReady === true, { timeout: 30000 });
}

async function openBlank(page: Page) {
  await page.goto('/test-harness.html');
  await waitForDocxodus(page);
  await page.evaluate(() => {
    const D = (window as any).Docxodus;
    const container = document.createElement('div');
    document.body.appendChild(container);
    (window as any).__ed = D.DocxEditor.openBlank(container, D, {});
    container.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]')!.focus();
  });
}

const exec = (page: Page, name: string, args?: object) =>
  page.evaluate(({ name, args }) => (window as any).__ed.exec(name, args), { name, args });

/** The properties of the saved document, read back through a fresh editor. */
const savedProperties = (page: Page) => page.evaluate(() => {
  const D = (window as any).Docxodus;
  const reader = D.DocxEditor.open(document.createElement('div'), (window as any).__ed.save(), D, {});
  const properties = reader.exec('customProperties');
  reader.close();
  return properties;
});

test.describe('custom document properties', () => {
  test('set, read back from the saved file, replaced, removed, and undone a step at a time', async ({ page }) => {
    await openBlank(page);
    expect(await exec(page, 'customProperties')).toEqual([]);

    await exec(page, 'insertText', { text: 'Body text' });
    await exec(page, 'setCustomProperty', { name: 'Department', value: 'Sales' });
    await exec(page, 'setCustomProperty', { name: 'Client', value: 'Acme & Sons' });
    expect(await exec(page, 'customProperties')).toEqual([
      { name: 'Department', value: 'Sales' }, { name: 'Client', value: 'Acme & Sons' }]);
    expect(await savedProperties(page)).toEqual([
      { name: 'Department', value: 'Sales' }, { name: 'Client', value: 'Acme & Sons' }]);

    await exec(page, 'setCustomProperty', { name: 'department', value: 'Support' });
    await exec(page, 'setCustomProperty', { name: 'Client' });
    expect(await exec(page, 'customProperties')).toEqual([{ name: 'department', value: 'Support' }]);

    await exec(page, 'undo');
    expect(await exec(page, 'customProperties')).toEqual([
      { name: 'department', value: 'Support' }, { name: 'Client', value: 'Acme & Sons' }]);
    await exec(page, 'undo');
    await exec(page, 'undo');
    await exec(page, 'undo');
    expect(await exec(page, 'customProperties')).toEqual([]);
    expect(await exec(page, 'text')).toContain('Body text');
    await exec(page, 'redo');
    expect(await exec(page, 'customProperties')).toEqual([{ name: 'Department', value: 'Sales' }]);

    // The body still edits after the whole-package restores.
    await exec(page, 'insertText', { text: ' more' });
    expect(await exec(page, 'text')).toContain('more');
  });

  test('a name Word could not hold is refused and changes nothing', async ({ page }) => {
    await openBlank(page);
    const version = await exec(page, 'version');
    const error = await page.evaluate(() => {
      try { (window as any).__ed.exec('setCustomProperty', { name: '  ', value: 'x' }); return null; }
      catch (e: any) { return { name: e.name, code: e.code }; }
    });
    expect(error).toEqual({ name: 'EditorCommandError', code: 'refused' });
    expect(await exec(page, 'version')).toBe(version);
    expect(await exec(page, 'customProperties')).toEqual([]);
  });

  test('in the ribbon, setting one makes the document changed and Ctrl+Z takes it back', async ({ page }) => {
    await page.goto('/editor.html');
    await page.waitForFunction(() => !!(window as any).__demo, { timeout: 60000 });
    await page.click('#new');
    await page.waitForFunction(() => !!(window as any).__demo.getEditor());
    await page.addScriptTag({ url: '/editor.bundle.js' });
    await page.evaluate(() => {
      const { mountRibbon } = (window as any).DocxodusEditor;
      const demo = (window as any).__demo;
      const host = document.createElement('div');
      host.id = 'hosted';
      host.style.cssText = 'height:500px';
      document.body.prepend(host);
      const ribbon = mountRibbon(host, { exports: demo.exports, loader: false, hint: false, idPrefix: 'h-' });
      ribbon.open(demo.getEditor().save(), 'hosted.docx');
      (window as any).__hosted = ribbon;
    });
    const hosted = (name: string, args?: object) =>
      page.evaluate(({ name, args }) => (window as any).__hosted.exec(name, args), { name, args });
    const isDirty = () => page.evaluate(() => (window as any).__hosted.isDirty as boolean);

    expect(await isDirty()).toBe(false);
    await hosted('setCustomProperty', { name: 'Department', value: 'Sales' });
    await expect.poll(isDirty).toBe(true);
    expect(await hosted('customProperties')).toEqual([{ name: 'Department', value: 'Sales' }]);

    await page.evaluate(() => (window as any).__hosted.markSaved());
    await page.locator('#hosted [data-anchor][contenteditable="true"]').first().click();
    await page.keyboard.press('Control+z');
    await expect.poll(() => hosted('customProperties')).toEqual([]);
    await expect.poll(isDirty).toBe(true);
  });
});
