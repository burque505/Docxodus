/**
 * The HTML the editor rendered for each body unit, kept so that page view's rebuild after an edit
 * renders only what changed (M13, issue: whole-document re-render on every structural edit, ~3 s
 * on a 440-page document).
 *
 * A rendered node (one string from `RenderEditorRangeHtml`) covers one body unit, or several when
 * the renderer groups them (a border box). Its HTML stays right while:
 * - the units it covers have the same tokens (a paragraph's unid is a hash of its XML; a table or
 *   note container adds a content signature, see editor-reconcile's `tokenOf`);
 * - the units next to it are the same (`w:contextualSpacing` and border grouping read them);
 * - the render context is the same: the render profile, the engine's `GetRenderContextKey`
 *   (formatting parts, comments, pictures) and the notes (note reference numbers);
 * - it shows nothing that depends on the rest of the document ({@link isVolatileUnitHtml}: list
 *   numbers, fields, note references, section marks), which is rendered again every time.
 *
 * Pure bookkeeping: the editor renders and places (DocxEditor.renderPagedHtmlFromCache).
 */
import { type RenderUnit, tokenOf, unidOf } from "./editor-reconcile.js";

/** One rendered node and what it was rendered next to. */
export interface CachedUnitNode {
  /** Tokens of the body units the node covers, in order (at least one). */
  tokens: string[];
  /** The rendered strings, in order: the node's own, then any following string that held no
   *  body unit (it is placed with the node, as a window's placement does). */
  html: string[];
  /** Token of the unit before the first covered unit ("" at the document's start). */
  prev: string;
  /** Token of the unit after the last covered unit ("" at the document's end). */
  next: string;
  /** Shows something the rest of the document decides: always rendered again. */
  volatile: boolean;
}

/** What a rebuild does, in document order: keep a cached node, or render a run of units. */
export type UnitCachePlanItem =
  | { kind: "cached"; node: CachedUnitNode; start: number }
  | { kind: "render"; start: number; end: number };

const VOLATILE = /\sdata-(?:list-marker|field|footnote-id|endnote-number|note-run|section-mark)[\s=>-]/;

/** Whether a unit's rendered HTML shows something the rest of the document decides (a list
 *  number, a field's result, a note reference's number, a section mark). */
export function isVolatileUnitHtml(html: string): boolean {
  return VOLATILE.test(html);
}

const ANCHOR = /\sdata-anchor="([^"]*)"/g;

/** The body units a rendered string holds, in order: its `data-anchor` values that are units of
 *  `wanted` (a table's cell paragraphs carry anchors too, which are not units). */
export function unitsInRenderedHtml(html: string, wanted: ReadonlySet<string>): string[] {
  const found: string[] = [];
  for (const m of html.matchAll(ANCHOR)) {
    const unid = m[1]!;
    if (wanted.has(unid) && !found.includes(unid)) found.push(unid);
  }
  return found;
}

/** Same group (a border box) for two adjacent units: a rendered node never splits one. */
function sameGroup(units: readonly RenderUnit[], a: number, b: number): boolean {
  const ua = units[a], ub = units[b];
  return !!ua && !!ub && ua.group !== undefined && ua.group === ub.group;
}

export class UnitHtmlCache {
  /** The render context the nodes were rendered in (profile, context key, notes). */
  private key: string | null = null;
  /** Nodes by the token of their first unit. */
  private byFirst = new Map<string, CachedUnitNode>();

  get size(): number {
    return this.byFirst.size;
  }

  clear(): void {
    this.key = null;
    this.byFirst.clear();
  }

  /** Use the cache for this render context: a different one drops every node. */
  useContext(key: string): void {
    if (key !== this.key) {
      this.byFirst.clear();
      this.key = key;
    }
  }

  /**
   * Which cached nodes still hold for the body `units`, and which runs of units must be rendered
   * (as runs: the range render lays out contiguous units as the whole render does). A run never
   * starts or ends inside a group of units the renderer draws as one node.
   */
  plan(units: readonly RenderUnit[]): UnitCachePlanItem[] {
    const tokens = units.map(tokenOf);
    const items: UnitCachePlanItem[] = [];
    let runStart = -1;
    const endRun = (end: number): void => {
      if (runStart >= 0) items.push({ kind: "render", start: runStart, end });
      runStart = -1;
    };
    for (let i = 0; i < units.length;) {
      const node = this.byFirst.get(tokens[i]!);
      const k = node?.tokens.length ?? 0;
      const holds = !!node && !node.volatile
        && node.tokens.every((t, j) => tokens[i + j] === t)
        && node.prev === (tokens[i - 1] ?? "") && node.next === (tokens[i + k] ?? "")
        // (the renderer would now group it with a unit being rendered, or with the unit after it)
        && !(runStart >= 0 && sameGroup(units, i - 1, i)) && !sameGroup(units, i + k - 1, i + k);
      if (holds) {
        endRun(i);
        items.push({ kind: "cached", node: node!, start: i });
        i += k;
      } else {
        if (runStart < 0) runStart = i;
        i++;
      }
    }
    endRun(units.length);
    return items;
  }

  /**
   * The nodes rendered for the run `units[start, end)`: each rendered string with the units it
   * holds (strings holding none go with the node before them, or the first node after when they
   * lead). Units no string holds are left out (the caller renders them on their own).
   */
  static nodesOfRun(units: readonly RenderUnit[], start: number, end: number, rendered: readonly string[]): CachedUnitNode[] {
    const tokens = units.map(tokenOf);
    const indexOf = new Map<string, number>();
    for (let i = start; i < end; i++) indexOf.set(unidOf(units[i]!.id), i);
    const wanted = new Set(indexOf.keys());
    const nodes: CachedUnitNode[] = [];
    let leading: string[] = [];
    for (const html of rendered) {
      const held = unitsInRenderedHtml(html, wanted);
      if (held.length === 0) {
        if (nodes.length > 0) nodes[nodes.length - 1]!.html.push(html);
        else leading.push(html);
        continue;
      }
      const first = indexOf.get(held[0]!)!;
      const last = indexOf.get(held[held.length - 1]!)!;
      nodes.push({
        tokens: tokens.slice(first, last + 1),
        html: [...leading, html],
        prev: tokens[first - 1] ?? "",
        next: tokens[last + 1] ?? "",
        volatile: isVolatileUnitHtml(html),
      });
      leading = [];
    }
    if (leading.length > 0 && nodes.length > 0) nodes[nodes.length - 1]!.html.push(...leading);
    return nodes;
  }

  /** A single unit rendered on its own (the range render could not place it). */
  static nodeOfUnit(units: readonly RenderUnit[], index: number, html: string): CachedUnitNode {
    const tokens = units.map(tokenOf);
    return {
      tokens: [tokens[index]!],
      html: [html],
      prev: tokens[index - 1] ?? "",
      next: tokens[index + 1] ?? "",
      volatile: isVolatileUnitHtml(html),
    };
  }

  /** Keep these nodes (rendered in the current context). */
  remember(nodes: Iterable<CachedUnitNode>): void {
    for (const node of nodes) this.byFirst.set(node.tokens[0]!, node);
  }

  /** Keep exactly these nodes: the document's nodes after a rebuild (others are gone from it). */
  replaceAll(nodes: Iterable<CachedUnitNode>): void {
    this.byFirst.clear();
    this.remember(nodes);
  }
}
