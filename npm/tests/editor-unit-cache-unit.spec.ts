import { test, expect } from '@playwright/test';
import { UnitHtmlCache, isVolatileUnitHtml, unitsInRenderedHtml } from '../src/editor-unit-cache';

// The unit cache's bookkeeping, without an engine: which kept nodes still hold for a new plan, and
// which runs of units page view's rebuild must render again (M13). The editor's spec
// (editor-unit-cache.spec.ts) checks the result against a whole-document render.

type Unit = { id: string; kind: string; sig?: string; section?: number; group?: number };
const p = (unid: string, group?: number): Unit => ({ id: `p:body:${unid}`, kind: 'p', ...(group !== undefined ? { group } : {}) });
const html = (unid: string, extra = '') => `<p data-anchor="${unid}"${extra}>${unid}</p>`;

/** A cache holding one node per unit of `units`, rendered as `html`. */
function cacheOf(units: Unit[]): UnitHtmlCache {
  const cache = new UnitHtmlCache();
  cache.useContext('k');
  cache.replaceAll(UnitHtmlCache.nodesOfRun(units, 0, units.length, units.map((u) => html(u.id.split(':')[2]))));
  return cache;
}

const summary = (items: ReturnType<UnitHtmlCache['plan']>) =>
  items.map((i) => (i.kind === 'cached' ? `c${i.start}` : `r${i.start}-${i.end}`));

test('an unchanged document keeps every node', () => {
  const units = ['a', 'b', 'c', 'd'].map((u) => p(u));
  expect(summary(cacheOf(units).plan(units))).toEqual(['c0', 'c1', 'c2', 'c3']);
});

test('a changed unit is rendered again with its neighbours (contextual spacing reads them)', () => {
  const before = ['a', 'b', 'c', 'd', 'e'].map((u) => p(u));
  const after = ['a', 'b', 'X', 'd', 'e'].map((u) => p(u));
  // b and d were rendered next to c: they render again, a and e keep theirs.
  expect(summary(cacheOf(before).plan(after))).toEqual(['c0', 'r1-4', 'c4']);
});

test('an inserted unit re-renders the units it now stands between', () => {
  const before = ['a', 'b', 'c', 'd'].map((u) => p(u));
  const after = ['a', 'b', 'N', 'c', 'd'].map((u) => p(u));
  expect(summary(cacheOf(before).plan(after))).toEqual(['c0', 'r1-4', 'c4']);
});

test('a removed unit re-renders its former neighbours', () => {
  const before = ['a', 'b', 'c', 'd', 'e'].map((u) => p(u));
  const after = ['a', 'b', 'd', 'e'].map((u) => p(u));
  expect(summary(cacheOf(before).plan(after))).toEqual(['c0', 'r1-3', 'c3']);
});

test('a volatile node (a list number, a field, a note reference) is always rendered again', () => {
  const units = ['a', 'b', 'c'].map((u) => p(u));
  const cache = new UnitHtmlCache();
  cache.useContext('k');
  cache.replaceAll(UnitHtmlCache.nodesOfRun(units, 0, 3, [html('a'), html('b', ' data-list-marker="1."'), html('c')]));
  expect(summary(cache.plan(units))).toEqual(['c0', 'r1-2', 'c2']);
  expect(isVolatileUnitHtml('<p data-anchor="x"><span data-field="SEQ">1</span></p>')).toBe(true);
  expect(isVolatileUnitHtml('<p data-anchor="x"><a data-footnote-id="2">2</a></p>')).toBe(true);
  expect(isVolatileUnitHtml('<p data-anchor="x" data-section-mark="true"></p>')).toBe(true);
  expect(isVolatileUnitHtml('<p data-anchor="x"><b>plain</b></p>')).toBe(false);
});

test('another render context drops every node', () => {
  const units = ['a', 'b'].map((u) => p(u));
  const cache = cacheOf(units);
  cache.useContext('k');
  expect(cache.size).toBe(2);
  cache.useContext('other');
  expect(cache.size).toBe(0);
  expect(summary(cache.plan(units))).toEqual(['r0-2']);
});

test('a group the renderer draws as one node is kept or rendered whole', () => {
  const units = [p('a'), p('b', 7), p('c', 7), p('d')];
  const cache = new UnitHtmlCache();
  cache.useContext('k');
  // (the border box b+c is one rendered node)
  cache.replaceAll(UnitHtmlCache.nodesOfRun(units, 0, 4, [html('a'), `<div>${html('b')}${html('c')}</div>`, html('d')]));
  expect(summary(cache.plan(units))).toEqual(['c0', 'c1', 'c3']);
  // a paragraph joins the box: the box renders again, with it
  const joined = [p('a'), p('b', 7), p('c', 7), p('N', 7), p('d')];
  expect(summary(cache.plan(joined))).toEqual(['c0', 'r1-5']);
});

test('the units a rendered string holds are the plan units among its anchors', () => {
  const wanted = new Set(['t1', 'p2']);
  // (a table's cell paragraphs carry anchors that are not units)
  expect(unitsInRenderedHtml('<table data-anchor="t1"><tr><td><p data-anchor="cell">x</p></td></tr></table>', wanted)).toEqual(['t1']);
  expect(unitsInRenderedHtml('<div class="page-break"></div>', wanted)).toEqual([]);
});

test('a string holding no unit goes with the node before it', () => {
  const units = [p('a'), p('b')];
  const nodes = UnitHtmlCache.nodesOfRun(units, 0, 2, [html('a'), '<div class="marker"></div>', html('b')]);
  expect(nodes.map((n) => n.html.length)).toEqual([2, 1]);
  expect(nodes.map((n) => [n.prev, n.next])).toEqual([['', 'b'], ['a', '']]);
});
