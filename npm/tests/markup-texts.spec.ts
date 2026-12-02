import { test, expect } from '@playwright/test';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { MARKUP_TEXTS, markupText } from '../src/markup-texts.js';

/**
 * `MARKUP_TEXTS` is the list a host checks its markup table against (`markupTexts`), so it must hold
 * every English text either side looks up: the .NET converter's (`T("…")` in MarkupTexts.cs,
 * WordFormatWording.cs and the converter's comment list) and this side's (`markupText(…, "…")`).
 */
const source = (path: string) => readFileSync(fileURLToPath(new URL(path, import.meta.url)), 'utf8');

/** The first string literal of each call, C# or TypeScript escapes undone. */
function lookedUp(text: string, call: RegExp): string[] {
  return [...text.matchAll(call)].map(m => JSON.parse(`"${m.slice(1).find(g => g !== undefined)}"`) as string);
}

test('MARKUP_TEXTS lists every text the converter and the balloons look up, once', () => {
  const dotnet = ['../../Docxodus/Internal/MarkupTexts.cs', '../../Docxodus/Internal/WordFormatWording.cs', '../../Docxodus/WmlToHtmlConverter.cs']
    .flatMap(path => lookedUp(source(path), /\bT\("((?:[^"\\]|\\.)*)"/g));
  // WordFormatWording's tables are looked up through T(name) too.
  const tables = lookedUp(source('../../Docxodus/Internal/WordFormatWording.cs'), /\] = "((?:[^"\\]|\\.)*)"|(?<=[{,] )\(W\.\w+, "((?:[^"\\]|\\.)*)"\)/g);
  const script = ['../src/markup-balloons.ts', '../src/balloon-appendix.ts']
    .flatMap(path => lookedUp(source(path), /markupText\([^,]+, (?:[^"]*\? )?"((?:[^"\\]|\\.)*)"/g));
  const listed = new Set<string>(MARKUP_TEXTS);
  for (const text of [...dotnet, ...tables, ...script]) expect(listed, `"${text}" is looked up but not listed`).toContain(text);
  expect(dotnet.length).toBeGreaterThan(50);
  expect(script).toEqual(expect.arrayContaining(['Commented [{0}]:', 'Page {0}: [{1}] {2}']));
  expect(MARKUP_TEXTS.length).toBe(listed.size);
});

test('markupText fills placeholders in the table\'s text, and keeps the English without one', () => {
  const spanish = { 'Commented [{0}]:': 'Comentado [{0}]:', 'Page {0}: [{1}] {2}': 'Página {0}: [{1}] {2}' };
  expect(markupText(spanish, 'Commented [{0}]:', 'AB1')).toBe('Comentado [AB1]:');
  expect(markupText(spanish, 'Page {0}: [{1}] {2}', 3, 1, 'Comentado [AB1]')).toBe('Página 3: [1] Comentado [AB1]');
  expect(markupText(undefined, 'Commented [{0}]:', 'AB1')).toBe('Commented [AB1]:');
  expect(markupText(spanish, 'Formatted:')).toBe('Formatted:');
  // A replacement is taken literally, "$&" included.
  expect(markupText(spanish, 'Commented [{0}]:', '$&')).toBe('Comentado [$&]:');
});
