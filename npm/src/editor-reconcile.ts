/**
 * Unit-sequence diff for the editor's incremental structural repaint.
 *
 * After a structural op (insert table/row, footnote, delete block, undo/redo)
 * the editor fetches the session's {@link RenderPlan} (`ListBlocks`) and diffs
 * each container's unit sequence against the DOM's, so unchanged blocks keep
 * their DOM nodes and only changed/created units re-render — replacing the
 * whole-document remount that cost seconds on large documents.
 *
 * Pure functions only: DOM walking, rendering, and fallback policy live in
 * `editor.ts` (`DocxEditor.reconcile`).
 */

/** One top-level render unit: a body block (`p`/`h`/`li`), one whole table
 *  (`tbl`), or one footnote/endnote definition (`fn`/`en`). Mirrors the wire
 *  shape of `DocxSessionBridge.ListBlocks`. `sig` (container units only) is a
 *  content signature: a table or note keeps its unid when content INSIDE it
 *  changes, so the diff tokens must include it or a changed container would be
 *  kept stale. */
export interface RenderUnit {
  id: string;
  kind: string;
  sig?: string;
  /** Index of the section wrapper (`[data-section-index]`) a body unit renders into. */
  section?: number;
  /** Ordinal of the border box the renderer groups adjacent bordered paragraphs into; units
   *  sharing a group render inside one wrapper, so a windowed mount never splits one. */
  group?: number;
}

/** The diff token for a unit: unid plus the container content signature. The DOM
 *  side composes the same token from a node's `data-anchor` + `data-render-sig`
 *  stamp, so a container whose inside changed diffs as an in-place substitution. */
export function tokenOf(unit: RenderUnit): string {
  return unidOf(unit.id) + (unit.sig ? "|" + unit.sig : "");
}

/** Per-container render plan — the wire shape of `DocxSessionBridge.ListBlocks`. */
export interface RenderPlan {
  body: RenderUnit[];
  footnotes: RenderUnit[];
  endnotes: RenderUnit[];
}

export interface UnitDiff {
  /** newIndex → oldIndex for units that keep their existing DOM node. */
  keep: Map<number, number>;
  /** Indices into the OLD DOM sequence whose nodes must be removed. */
  removed: number[];
  /** Indices into the NEW plan that need a fresh render. */
  added: number[];
  /**
   * added/removed pairs that are an IN-PLACE change (same number of kept units
   * on each side) — e.g. a text edit re-hashing a block's content-addressed
   * unid. A substituted list item keeps its list position, so it renumbers no
   * siblings and may reconcile where a pure li insert/remove may not.
   */
  substituted: Array<{ oldIndex: number; newIndex: number }>;
  /** Exact-token units whose existing DOM node moves to a new document slot. */
  moved: Array<{ oldIndex: number; newIndex: number }>;
}

/** unid ("a1b2…") from a full anchor id ("p:body:a1b2…"). */
export function unidOf(id: string): string {
  return id.substring(id.lastIndexOf(":") + 1);
}

/** The most units removed plus added {@link shortestEdit} looks for before it gives up (past it,
 *  {@link lcsPairs} fills the whole table, as for any count before). */
const MAX_EDITS = 1000;

/**
 * How many units a shortest edit of `a[aLo..aHi)` into `b[bLo..bHi)` removes plus adds, by the
 * forward pass of Myers' greedy diff: O((N+M)·D) time, O(N+M) memory. -1 past `maxEdits`.
 */
export function shortestEdit(a: readonly string[], b: readonly string[], aLo: number, aHi: number,
  bLo: number, bHi: number, maxEdits = MAX_EDITS): number {
  const N = aHi - aLo;
  const M = bHi - bLo;
  const max = Math.min(N + M, maxEdits);
  // v[off + k] = how far into `a` (x) the furthest path with d edits reaches on diagonal k = x - y
  const off = max + 1;
  const v = new Int32Array(2 * max + 3);
  for (let d = 0; d <= max; d++) {
    for (let k = -d; k <= d; k += 2) {
      // (down from diagonal k+1 = a unit of `b` added; right from k-1 = a unit of `a` removed)
      let x = k === -d || (k !== d && v[off + k - 1] < v[off + k + 1]) ? v[off + k + 1] : v[off + k - 1] + 1;
      let y = x - k;
      while (x < N && y < M && a[aLo + x] === b[bLo + y]) { x++; y++; }
      v[off + k] = x;
      if (x >= N && y >= M) return d;
    }
  }
  return -1;
}

/**
 * A longest common subsequence of `a[aLo..aHi)` and `b[bLo..bHi)`, as the index pairs it keeps, in
 * order: the LCS table's walk (matches first, then removals before additions), over the band of
 * the table a shortest edit can pass through. Every such edit removes R units and adds A, so its
 * path keeps i - j within [-A, R]; cells outside that band are on no longest path, and the walk
 * takes the same steps it takes over the whole table. An Undo that changes three paragraphs pages
 * apart fills a band 7 cells wide where the table had a cell for every pair of units between them
 * (~0.3 s on a 3,800-unit novel on a slower PC).
 */
export function lcsPairs(a: readonly string[], b: readonly string[], aLo: number, aHi: number,
  bLo: number, bHi: number, maxEdits = MAX_EDITS): { olds: number[]; news: number[] } {
  const n2 = aHi - aLo;
  const m2 = bHi - bLo;
  const d = shortestEdit(a, b, aLo, aHi, bLo, bHi, maxEdits);
  const common = d < 0 ? 0 : (n2 + m2 - d) / 2;    // (unknown: the whole table)
  const lo = common - m2;                            // -A
  const hi = n2 - common;                            // R
  // Row i holds j = first(i)..last(i): t[start[i] + j - first(i)] = LCS length of
  // a[aLo+i..aHi) vs b[bLo+j..bHi) along paths inside the band (-1 outside it).
  const first = (i: number): number => Math.max(0, i - hi);
  const last = (i: number): number => Math.min(m2, i - lo);
  const start = new Int32Array(n2 + 2);
  for (let i = 0; i <= n2; i++) start[i + 1] = start[i] + Math.max(0, last(i) - first(i) + 1);
  const t = new Int32Array(start[n2 + 1]);
  const at = (i: number, j: number): number => {
    const f = first(i);
    return j < f || j > last(i) ? -1 : t[start[i] + j - f];
  };
  for (let i = n2; i >= 0; i--) {
    const f = first(i);
    for (let j = last(i); j >= f; j--) {
      t[start[i] + j - f] = i === n2 || j === m2
        ? 0
        : a[aLo + i] === b[bLo + j]
          ? at(i + 1, j + 1) + 1
          : Math.max(at(i + 1, j), at(i, j + 1));
    }
  }
  const olds: number[] = [];
  const news: number[] = [];
  let i = 0;
  let j = 0;
  while (i < n2 && j < m2) {
    if (a[aLo + i] === b[bLo + j]) {
      olds.push(aLo + i++);
      news.push(bLo + j++);
    } else if (at(i + 1, j) >= at(i, j + 1)) {
      i++;
    } else {
      j++;
    }
  }
  return { olds, news };
}

/**
 * LCS diff of the DOM's unit-token sequence against the new plan's. Old entries
 * are tokens (see {@link tokenOf} — bare unids for leaf blocks, `unid|sig` for
 * containers). Equal tokens are interchangeable (content-addressed: equal token
 * ⇒ equal content ⇒ equal rendering, up to position-dependent chrome the caller
 * handles). O((n+m)·D) for D units removed plus added (see {@link lcsPairs}).
 */
export function diffUnits(oldUnids: string[], newUnits: RenderUnit[]): UnitDiff {
  const n = oldUnids.length;
  const m = newUnits.length;
  const newUnids = newUnits.map(tokenOf);

  // The equal units at both ends keep their nodes; the LCS runs only over the middle.
  // Matching equal ends first keeps the subsequence longest (it may pick another of equal length
  // where equal tokens repeat, which is as correct: equal tokens are interchangeable).
  let head = 0;
  while (head < n && head < m && oldUnids[head] === newUnids[head]) head++;
  let tail = 0;
  while (tail < n - head && tail < m - head && oldUnids[n - 1 - tail] === newUnids[m - 1 - tail]) tail++;
  const middle = lcsPairs(oldUnids, newUnids, head, n - tail, head, m - tail);

  const keep = new Map<number, number>();
  const removed: number[] = [];
  const added: number[] = [];
  for (let k = 0; k < head; k++) keep.set(k, k);
  let i = head;
  let j = head;
  for (let p = 0; p < middle.olds.length; p++) {
    const oi = middle.olds[p];
    const nj = middle.news[p];
    while (i < oi) removed.push(i++);
    while (j < nj) added.push(j++);
    keep.set(nj, oi);
    i++;
    j++;
  }
  while (i < n - tail) removed.push(i++);
  while (j < m - tail) added.push(j++);
  for (let k = 0; k < tail; k++) keep.set(m - tail + k, n - tail + k);

  // Substitutions: an added index and a removed index that are an IN-PLACE change
  // of one unit. Paired by UNID first — a block whose content changed keeps its
  // unid (unids are sticky in-session; only the content signature part of the
  // token moves), so an equal-unid add/remove pair is that block re-rendering in
  // place regardless of how many other units changed around it. Position-based
  // (kept-count) pairing is the fallback for genuine replacements; unid pairing
  // must run first or several same-position changes mispair, e.g. binding an
  // edited paragraph's fresh render to a NEIGHBOR's border-wrapped node — which
  // the DOM patcher can only resolve by bailing to a full remount.
  const bareUnid = (token: string): string => {
    const bar = token.indexOf("|");
    return bar < 0 ? token : token.slice(0, bar);
  };
  const moved: Array<{ oldIndex: number; newIndex: number }> = [];
  const usedRemoved = new Set<number>();
  const usedAdded = new Set<number>();

  // An exact token on both sides is a relocation, not a replacement. Pair these
  // before same-unid substitutions so a pure reorder preserves its live DOM node.
  const removedByToken = new Map<string, number[]>();
  for (const oi of removed) {
    (removedByToken.get(oldUnids[oi]) ?? removedByToken.set(oldUnids[oi], []).get(oldUnids[oi])!).push(oi);
  }
  for (const nj of added) {
    const candidates = removedByToken.get(newUnids[nj]);
    const oi = candidates?.find((i) => !usedRemoved.has(i));
    if (oi !== undefined) {
      moved.push({ oldIndex: oi, newIndex: nj });
      usedRemoved.add(oi);
      usedAdded.add(nj);
    }
  }

  const substituted: Array<{ oldIndex: number; newIndex: number }> = [];
  const removedByUnid = new Map<string, number[]>();
  for (const oi of removed) {
    if (usedRemoved.has(oi)) continue;
    const u = bareUnid(oldUnids[oi]);
    (removedByUnid.get(u) ?? removedByUnid.set(u, []).get(u)!).push(oi);
  }
  const unmatchedAdded: number[] = [];
  for (const nj of added) {
    if (usedAdded.has(nj)) continue;
    const candidates = removedByUnid.get(bareUnid(newUnids[nj]));
    const oi = candidates?.find((i) => !usedRemoved.has(i));
    if (oi !== undefined) {
      substituted.push({ oldIndex: oi, newIndex: nj });
      usedRemoved.add(oi);
    } else {
      unmatchedAdded.push(nj);
    }
  }
  // How many kept units come before an index, on each side (each count was a walk of `keep`, per
  // pair tried: quadratic in the changes on a long document).
  const keptBefore = (len: number, kept: Iterable<number>): Int32Array => {
    const before = new Int32Array(len + 1);
    for (const x of kept) before[x + 1] = 1;
    for (let x = 1; x <= len; x++) before[x] += before[x - 1];
    return before;
  };
  const keptBeforeOld = unmatchedAdded.length > 0 ? keptBefore(n, keep.values()) : null;
  const keptBeforeNew = unmatchedAdded.length > 0 ? keptBefore(m, keep.keys()) : null;
  for (const nj of unmatchedAdded) {
    const target = keptBeforeNew![nj];
    for (const oi of removed) {
      if (usedRemoved.has(oi)) continue;
      if (keptBeforeOld![oi] === target) {
        substituted.push({ oldIndex: oi, newIndex: nj });
        usedRemoved.add(oi);
        break;
      }
    }
  }

  return { keep, removed, added, substituted, moved };
}

/**
 * Whether this diff must fall back to a full remount:
 *  - a PURE li insert or removal (not an in-place substitution) — sibling list
 *    items renumber without their own XML changing, which a unit diff cannot see;
 *  - total churn above `threshold` (a remount is cheaper and simpler than
 *    rendering half the document block-by-block).
 *
 * `oldKinds[i]` is the kind of the old sequence's i-th unit (the DOM knows it).
 * An li substitution deliberately does NOT force a remount — its list position
 * is unchanged; the CALLER must still verify its list facts (numId/ilvl)
 * survived, and remount when they changed.
 */
export function needsRemount(
  diff: UnitDiff,
  newUnits: RenderUnit[],
  oldKinds: string[],
  threshold = 40,
): boolean {
  if (diff.added.length + diff.removed.length > threshold) return true;
  const subNew = new Set(diff.substituted.map((s) => s.newIndex));
  const subOld = new Set(diff.substituted.map((s) => s.oldIndex));
  for (const j of diff.added) {
    if (!subNew.has(j) && newUnits[j]?.kind === "li") return true;
  }
  for (const i of diff.removed) {
    if (!subOld.has(i) && oldKinds[i] === "li") return true;
  }
  return false;
}
