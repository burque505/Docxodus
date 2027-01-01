/**
 * Content controls on the editor's page (dAHKxodus fork): what the marks of a paragraph say of the controls its text is
 * in, and which place in or beside a control a caret has.
 *
 * The converter leaves the controls themselves out of the page and marks their text instead (the engine's
 * ContentControlMarks): each run's span names the controls it is in, `data-sdt`, and what they are, `data-sdt-kind`. So a
 * control in a paragraph is the text from its first marked element to its last.
 *
 * Its two EDGES take no room: at one offset of the text a caret can stand before the control, or first in it. As Word
 * does, the editor tells the two apart, and what is typed goes where the caret is. The edges of a paragraph's controls, in
 * order, part its text into stretches, each in one place: a SLOT is the number of edges before a caret. Slot 0 is before
 * the first edge; a control that holds text and stands between two other texts makes three slots.
 *
 *        Sold to  [ Ada Lovelace ]  of London
 *         slot 0       slot 1        slot 2
 *
 * A control around whole paragraphs has no edge in them: `around` names it.
 */

export type ControlKind = "text" | "rich" | "date" | "list" | "combo" | "check" | "picture" | "repeat" | "item" | "group" | "other";

/** What the page says of a content control. */
export interface ControlMark {
  /** Its unid, the last part of its anchor id. */
  id: string;
  kind: ControlKind;
  /** It shows its placeholder. */
  hint: boolean;
  /** Plain text of several lines. */
  multi: boolean;
  /** Its content cannot be changed. */
  locked: boolean;
  /** It cannot be deleted. */
  kept: boolean;
  /** It is around the paragraph, not in it. */
  block: boolean;
}

/** A content control in a paragraph. */
export interface ControlSpan extends ControlMark {
  /** Its text, as [start, end) in the paragraph's. */
  start: number;
  end: number;
  /** The first and the last element of the page that hold its content. */
  first: HTMLElement;
  last: HTMLElement;
  /** The control in the paragraph that it is in. */
  outer: ControlSpan | null;
  /** All it holds is struck through, deleted with changes tracked. */
  struck: boolean;
}

export interface ControlEdge {
  control: ControlSpan;
  /** Its start, not its end. */
  opens: boolean;
  /** Where it is in the paragraph's text. */
  at: number;
}

export interface ParagraphControls {
  /** The controls around the paragraph, outermost first. */
  around: ControlMark[];
  /** Those in it, in document order: an outer one before those in it. */
  inside: ControlSpan[];
  /** The edges of those in it, in document order. */
  edges: ControlEdge[];
  /** How long the paragraph's text is. */
  length: number;
}

/** A place in the page. */
export interface PagePoint { node: Node; offset: number }

/** How the editor reads a paragraph's text (its content offsets: chrome and direction marks left out). */
export interface PageText {
  /** The content offset of a place in `block`. */
  offsetOf(block: HTMLElement, node: Node, offset: number): number;
  /** The length of the text of a block, or of an element in one. */
  lengthOf(element: HTMLElement): number;
  /** The content length of a text node's data, and where in it a content offset is. */
  charsIn(data: string): number;
  rawOffset(data: string, offset: number): number;
  /** The length of a node that is one piece of the text, a tab, a line break or a field shown as a box; null for others. */
  pieceLength(node: Node): number | null;
  /** The outermost field shown as one box that `node` is in, or null. */
  boxAround(block: HTMLElement, node: Node): HTMLElement | null;
  /** Whether `node` is no part of the text: struck text, a list's number, a text box. */
  isChrome(node: Node): boolean;
}

const MARK = "data-sdt";
const KIND = "data-sdt-kind";

/** The attribute on the text of the control the caret is in. */
export const CONTROL_HERE_ATTRIBUTE = "data-sdt-here";

/** All that marks a control's text on the page: the page's own, left out of a copy. */
export const CONTROL_ATTRIBUTES = [MARK, KIND, CONTROL_HERE_ATTRIBUTE] as const;

/** The look of the control the caret is in, on screen only. (Drawn as an image: a copy would take a background color for the
 *  text's own.) */
export const CONTENT_CONTROL_CSS = `@media screen {
  [${CONTROL_HERE_ATTRIBUTE}] { background-image: linear-gradient(rgba(70, 120, 200, .16), rgba(70, 120, 200, .16)); }
}
`;

const childIndex = (node: Node): number => Array.prototype.indexOf.call(node.parentNode!.childNodes, node);

/** Whether `block`'s page shows any text of a content control. */
export function hasControls(block: HTMLElement): boolean {
  return !!block.querySelector(`[${MARK}]`);
}

/** The elements of `root` that hold a content control's text, in document order. */
export function markedElements(root: ParentNode): HTMLElement[] {
  return Array.from(root.querySelectorAll<HTMLElement>(`[${MARK}]`));
}

/** The controls the marked element `el` is in, outermost first. */
export function controlMarks(el: Element): ControlMark[] {
  const kinds = (el.getAttribute(KIND) ?? "").split(" ");
  return (el.getAttribute(MARK) ?? "").split(" ").filter(Boolean).map((id, i) => {
    const [kind, ...flags] = (kinds[i] || "other").split(".");
    const has = (flag: string) => flags.includes(flag);
    return { id, kind: kind as ControlKind, hint: has("hint"), multi: has("multi"), locked: has("locked"), kept: has("kept"), block: has("block") };
  });
}

/** Mark `el` as text of the controls the marked element `like` is in, down to the one named `id` (null: only those around
 *  the paragraph), none of them showing a placeholder any longer. With none to name, `el` gets no mark. */
function markAs(el: HTMLElement, like: Element, id: string | null): void {
  const ids = (like.getAttribute(MARK) ?? "").split(" "), kinds = (like.getAttribute(KIND) ?? "").split(" ");
  const last = id === null ? controlMarks(like).filter((mark) => mark.block).length - 1 : ids.indexOf(id);
  if (last < 0) return;
  el.setAttribute(MARK, ids.slice(0, last + 1).join(" "));
  el.setAttribute(KIND, kinds.slice(0, last + 1).map((kind) => kind.split(".").filter((flag) => flag !== "hint").join(".")).join(" "));
}

/** The content controls of paragraph `block`, or null when none of its text is in one. */
export function controlsOf(block: HTMLElement, text: PageText): ParagraphControls | null {
  if (!hasControls(block)) return null;
  const pieces: { el: HTMLElement; marks: ControlMark[]; start: number; end: number; struck: boolean }[] = [];
  for (const el of markedElements(block)) {
    if (el.closest("[data-anchor]") !== block) continue;    // (a text box's paragraph)
    const box = text.boxAround(block, el) ?? el;
    if (pieces[pieces.length - 1]?.el === box) continue;
    const at = childIndex(box);
    const start = text.offsetOf(block, box.parentNode!, at), end = text.offsetOf(block, box.parentNode!, at + 1);
    pieces.push({ el: box, marks: controlMarks(el), start, end, struck: start === end && text.isChrome(box) });
  }
  if (!pieces.length) return null;

  const lastPiece = new Map<string, number>();
  pieces.forEach((piece, i) => piece.marks.forEach((mark) => lastPiece.set(mark.id, i)));
  const inside: ControlSpan[] = [], edges: ControlEdge[] = [], open: ControlSpan[] = [];
  const close = () => {
    const control = open.pop()!;
    edges.push({ control, opens: false, at: control.end });
  };
  pieces.forEach((piece, i) => {
    // (text between two pieces of a control is in it, marked or not)
    while (open.length && lastPiece.get(open[open.length - 1].id)! < i) close();
    for (const mark of piece.marks) {
      if (mark.block || open.some((control) => control.id === mark.id)) continue;
      const control: ControlSpan = { ...mark, start: piece.start, end: piece.end, first: piece.el, last: piece.el,
        outer: open[open.length - 1] ?? null, struck: true };
      inside.push(control);
      open.push(control);
      edges.push({ control, opens: true, at: piece.start });
    }
    for (const control of open) {
      const mark = piece.marks.find((other) => other.id === control.id);
      if (!mark) continue;
      control.last = piece.el;
      control.end = piece.end;
      if (!piece.struck) control.struck = false;
      // (a control typed into shows no placeholder, whatever its other elements still say)
      if (!mark.hint) control.hint = false;
    }
  });
  while (open.length) close();
  // (nor one around a paragraph with other text: a letter just typed beside the struck placeholder)
  const length = text.lengthOf(block), marked = pieces.reduce((sum, { start, end }) => sum + end - start, 0);
  const shows = (id: string) => marked >= length && pieces.every((piece) => piece.marks.every((mark) => mark.id !== id || mark.hint));
  const around = pieces[0].marks.filter((mark) => mark.block).map((mark) => ({ ...mark, hint: mark.hint && shows(mark.id) }));
  return { around, inside, edges, length };
}

// ─── Places ─────────────────────────────────────────────────────────────────

/** Where an edge is on the page: just before the control's first element, or just after its last. */
function edgePoint({ control, opens }: ControlEdge): PagePoint {
  const el = opens ? control.first : control.last;
  return { node: el.parentNode!, offset: childIndex(el) + (opens ? 0 : 1) };
}

/** Climb from `point`, at the end (`after`) or the start (`before`) of its element, out of the elements it ends or starts,
 *  but not out of one that holds `limit`. */
function outOf(block: HTMLElement, point: PagePoint, limit: Node | null, side: "after" | "before"): PagePoint {
  let { node, offset } = point;
  while (node !== block && node.parentNode && !(limit && node.contains(limit))
    && (side === "after" ? offset === node.childNodes.length : offset === 0)) {
    offset = childIndex(node) + (side === "after" ? 1 : 0);
    node = node.parentNode;
  }
  return { node, offset };
}

/** The slots a caret at content offset `at` can be in, first and last. */
export function slotsAt({ edges }: ParagraphControls, at: number): [number, number] {
  return [edges.filter((edge) => edge.at < at).length, edges.filter((edge) => edge.at <= at).length];
}

/** The slot of the place (`node`, `offset`) of `block`. Just after a control whose text is all struck through, where no
 *  caret can stand in it, is in it. */
export function slotOf(block: HTMLElement, controls: ParagraphControls, text: PageText, point: PagePoint): number {
  const { edges } = controls;
  let [slot, last] = slotsAt(controls, text.offsetOf(block, point.node, point.offset));
  if (slot === last) return slot;
  const here = block.ownerDocument.createRange(), there = block.ownerDocument.createRange();
  here.setStart(point.node, point.offset);
  for (; slot < last; slot++) {
    const { control, opens } = edges[slot], struck = control.struck && !opens;
    const edge = struck ? outOf(block, edgePoint(edges[slot]), null, "after") : edgePoint(edges[slot]);
    there.setStart(edge.node, edge.offset);
    const order = here.compareBoundaryPoints(Range.START_TO_START, there);
    if (order < 0 || (order === 0 && (opens || struck))) break;
  }
  return slot;
}

/** The innermost control of the paragraph that `slot` is in; null when it is in none. */
export function controlAt({ edges }: ParagraphControls, slot: number): ControlSpan | null {
  const edge = edges[slot - 1];
  return !edge ? null : edge.opens ? edge.control : edge.control.outer;
}

/** The innermost control text at `slot` is in, the paragraph's own or one around it. */
export function ownerAt(controls: ParagraphControls, slot: number): ControlMark | null {
  return controlAt(controls, slot) ?? controls.around[controls.around.length - 1] ?? null;
}

/** The part of the text in `slot`. */
export function stretchOf({ edges, length }: ParagraphControls, slot: number): [number, number] {
  return [edges[slot - 1]?.at ?? 0, edges[slot]?.at ?? length];
}

/** The slot at `control`'s start, first in it (`opens`), or the one just after its end. */
export function slotBeside({ edges }: ParagraphControls, control: ControlSpan, opens: boolean): number {
  return edges.findIndex((edge) => edge.control === control && edge.opens === opens) + 1;
}

/** A placeholder shown, and the text it takes: a control's own, or the whole of a paragraph that is one. */
export interface Hint { id: string; from: number; to: number; inside: ControlSpan | null }

/** The placeholder of a control around the paragraph, when that is what the paragraph shows. */
function hintAround({ around, length }: ParagraphControls): Hint | null {
  const mark = around[around.length - 1];
  return mark?.hint && length > 0 ? { id: mark.id, from: 0, to: length, inside: null } : null;
}

/** The placeholder shown at `slot`. */
export function hintAt(controls: ParagraphControls, slot: number): Hint | null {
  const control = controlAt(controls, slot);
  if (!control) return hintAround(controls);
  return control.hint && control.start < control.end ? { id: control.id, from: control.start, to: control.end, inside: control } : null;
}

/** The text from `from` to `to`, with all of each placeholder it reaches into: a placeholder is one thing. */
export function overWholeHints(controls: ParagraphControls, from: number, to: number): [number, number] {
  if (hintAround(controls)) return [0, controls.length];
  const reached = controls.inside.filter((control) => control.hint && control.start < to && from < control.end);
  return [Math.min(from, ...reached.map((control) => control.start)), Math.max(to, ...reached.map((control) => control.end))];
}

/** Whether what a control holds can be typed over and deleted: not a locked one's, nor what stands directly in a group, a
 *  list's item (one is picked), a check box's mark or a picture's. */
export function takesText(mark: ControlMark | null): boolean {
  return !mark || !(mark.locked || mark.kind === "group" || mark.kind === "list" || mark.kind === "check" || mark.kind === "picture");
}

/** Whether a control holds one stretch of text, with no paragraphs or tabs of its own: Enter and Tab type nothing there. */
export function isPlain(mark: ControlMark): boolean {
  return mark.kind !== "rich" && mark.kind !== "group" && mark.kind !== "repeat" && mark.kind !== "item" && mark.kind !== "other";
}

/** The control that does not let an edit of the text from `from` (in slot `first`) to `to` (in slot `last`) be: one whose
 *  content it changes, or one it would take that cannot be deleted. Null when there is none. A control the edit reaches
 *  past at both ends goes with its text. */
export function refusingControl(controls: ParagraphControls, from: number, first: number, to: number, last: number): ControlMark | null {
  const goes = (control: ControlSpan) => from < control.start && control.end < to;
  const kept = controls.inside.find((control) => goes(control) && control.kept);
  if (kept) return kept;
  for (let slot = first; slot <= last; slot++) {
    const [start, end] = stretchOf(controls, slot);
    if (Math.max(start, from) >= Math.min(end, to)) continue;
    let owner = controlAt(controls, slot);
    while (owner && goes(owner)) owner = owner.outer;
    const holder = owner ?? controls.around[controls.around.length - 1] ?? null;
    if (!takesText(holder)) return holder;
  }
  return null;
}

/** Whether Find and Replace leaves the text from `from` to `to` as it is, as Word does: text of a placeholder, and text a
 *  control does not let be changed. */
export function keptFromReplace(controls: ParagraphControls, from: number, to: number): boolean {
  const first = slotsAt(controls, from)[1], last = slotsAt(controls, to)[0];
  for (let slot = first; slot <= last; slot++) if (hintAt(controls, slot)) return true;
  return refusingControl(controls, from, first, to, last) !== null;
}

/** The controls of the paragraph that hold any of the text from `from` to `to`. */
export function controlsOver(controls: ParagraphControls, from: number, to: number): ControlSpan[] {
  return controls.inside.filter((control) => control.start < to && from < control.end);
}

/**
 * Where the text that was at `from` in the paragraph is now that other text of it was replaced, which can have given its
 * other controls new text too: two that are bound to one value show the same. `text` was the paragraph's text and `now` its
 * controls and text now. Null when that text is gone: its control shows new text, and `edited`, the controls whose text was
 * replaced in place, does not name it.
 */
export function placeSince(was: ParagraphControls, text: string, now: { controls: ParagraphControls | null; text: string }, from: number,
  edited: ReadonlySet<string>): number | null {
  const slot = slotsAt(was, from)[1], control = controlAt(was, slot), edge = was.edges[slot - 1];
  if (control && !edited.has(control.id)) {
    // (what it holds itself: another control in it can have new text)
    const own = (controls: ParagraphControls, held: string): string | null => {
      const here = controls.inside.find((other) => other.id === control.id);
      return !here ? null : controls.edges.map((_, i) => controlAt(controls, i + 1) === here ? held.slice(...stretchOf(controls, i + 1)) : "").join("\n");
    };
    if (!now.controls || own(was, text) !== own(now.controls, now.text)) return null;
  }
  if (!edge) return from;
  const here = now.controls?.edges.find((other) => other.control.id === edge.control.id && other.opens === edge.opens);
  return here ? here.at + from - edge.at : null;
}

/** The control in the paragraph whose text an edit from `from` to `to` takes exactly: the innermost. */
export function controlHolding(controls: ParagraphControls, from: number, to: number): ControlSpan | null {
  return from >= to ? null : [...controls.inside].reverse().find((control) => control.start === from && control.end === to) ?? null;
}

/** The innermost control all the text from `from` to `to` is in, its id, or "" when it is in none of the paragraph's. */
export function placeOf(controls: ParagraphControls, from: number, to: number): string {
  return [...controls.inside].reverse().find((control) => !control.struck && control.start <= from && to <= control.end)?.id ?? "";
}

/** Where the text from `from` to `to`, in `slot`, goes for `ReplaceTextAtSpan`: the control it is in, "" for none of the
 *  paragraph's. Beside a control that holds no text, as when all of it is struck, the offset names both its sides, so that
 *  control is named, and the side of it. */
export function placeIn(controls: ParagraphControls, slot: number, from: number, to: number): string {
  const before = controls.edges[slot - 1], after = controls.edges[slot];
  const blank = ({ control }: ControlEdge) => control.start === control.end;
  if (before && !before.opens && before.at === from && blank(before)) return `after ${before.control.id}`;
  if (after?.opens && after.at === to && blank(after)) return `before ${after.control.id}`;
  return controlAt(controls, slot)?.id ?? "";
}

/** The slot that holds all the text from `from` to `to`, or null where an edge parts it. */
export function slotHolding(controls: ParagraphControls, from: number, to: number): number | null {
  const slot = slotsAt(controls, from)[1];
  return to <= stretchOf(controls, slot)[1] ? slot : null;
}

/** The place for a caret at content offset `at` in `slot`: in the text it follows or starts, where there is some there, so
 *  that what is typed goes on with that text; else beside the tab, line break or field there; else between the elements.
 *  `behind`: after the struck text there, not before it. */
export function pointIn(block: HTMLElement, controls: ParagraphControls, text: PageText, slot: number, at: number, behind = false): PagePoint {
  const { edges } = controls;
  const from = slot > 0 ? edgePoint(edges[slot - 1]) : { node: block, offset: 0 };
  const to = slot < edges.length ? edgePoint(edges[slot]) : { node: block, offset: block.childNodes.length };
  const range = block.ownerDocument.createRange();
  range.setStart(from.node, from.offset);
  range.setEnd(to.node, to.offset);
  let here = text.offsetOf(block, from.node, from.offset);
  // In the text that ends there or goes on, in the text that starts there, in a node with nothing but a direction mark (the
  // editor's own, that holds the caret), after a tab or another such piece, before one.
  const seen: { within?: PagePoint; starting?: PagePoint; held?: PagePoint; after?: PagePoint; before?: PagePoint; struck?: PagePoint } = {};
  const walk = (parent: Node): void => {
    parent.childNodes.forEach((node, i) => {
      if ((seen.within && !behind) || !range.intersectsNode(node)) return;
      if (text.isChrome(node)) {
        // (the struck text of a control the slot is beside is not in it)
        if (here === at && !node.contains(from.node) && !node.contains(to.node)) seen.struck = { node: parent, offset: i + 1 };
        return;
      }
      const piece = text.pieceLength(node);
      if (piece !== null) {
        if (piece > 0 && here + piece === at) seen.after = { node: parent, offset: i + 1 };
        else if (here === at) seen.before ??= { node: parent, offset: i };
        here += piece;
      } else if (node.nodeType === 3) {
        const data = (node as Text).data, length = text.charsIn(data);
        if (here < at && at <= here + length) seen.within ??= { node, offset: text.rawOffset(data, at - here) };
        else if (here === at && length > 0) seen.starting ??= { node, offset: 0 };
        else if (here === at && data) seen.held ??= { node, offset: data.length };
        here += length;
      } else walk(node);
    });
  };
  walk(block);
  if (behind && seen.struck) return seen.starting ?? outOf(block, seen.struck, to.node, "after");
  const found = seen.within ?? seen.starting ?? seen.held;
  if (found) return found;
  if (seen.after) return outOf(block, seen.after, to.node, "after");
  if (seen.before) return outOf(block, seen.before, from.node, "before");
  // Nothing there: between the elements, out of those that only the text beside it is in. In a control whose text is all
  // struck through, after that text.
  const control = controlAt(controls, slot);
  if (control?.struck) return outOf(block, edgePoint({ control, opens: false, at: control.end }), null, "after");
  return slot > 0 ? outOf(block, from, to.node, "after") : outOf(block, to, from.node, "before");
}

/** A place of the caret, told so that it is found again once the paragraph is drawn again: a control before it can hold
 *  other text by then, or be gone. */
export interface Spot {
  /** The edge before it, null when that is the paragraph's start, and how far after that it is. */
  edge: { id: string; opens: boolean } | null;
  past: number;
  /** How many edges the paragraph had. */
  edges: number;
  /** Its content offset, and the control it is in, or null: where to look when the edge is gone. */
  at: number;
  id: string | null;
  /** The text between the edges it is between, where that can be other text once it is found again. */
  held?: string;
}

/** The place at content offset `at` in `slot`, `more` characters on once an edit put them there. */
export function spotAt(controls: ParagraphControls, slot: number, at: number, more = 0): Spot {
  const edge = controls.edges[slot - 1];
  return { edge: edge ? { id: edge.control.id, opens: edge.opens } : null, past: at + more - (edge?.at ?? 0), edges: controls.edges.length,
    at: at + more, id: controlAt(controls, slot)?.id ?? null };
}

export function spotOf(block: HTMLElement, controls: ParagraphControls, text: PageText, point: PagePoint): Spot {
  return spotAt(controls, slotOf(block, controls, text, point), text.offsetOf(block, point.node, point.offset));
}

/** `spot` with the text beside it, `text` being the paragraph's (`placeOfSpot`). */
export function withText(controls: ParagraphControls, text: string, spot: Spot): Spot {
  const { edge } = spot;
  const slot = edge ? controls.edges.findIndex((other) => other.control.id === edge.id && other.opens === edge.opens) + 1 : 0;
  return { ...spot, held: text.slice(...stretchOf(controls, slot)) };
}

/** Where the place `past` characters into the text `held` is in `now`, one stretch of which is new: before it, the same
 *  characters are before the place; else the same are after it. */
function pastSince(held: string, now: string, past: number): number {
  if (held === now) return past;
  let same = 0;
  while (same < held.length && same < now.length && held[same] === now[same]) same++;
  return past <= same ? past : Math.max(same, now.length - (held.length - past));
}

/** Where `spot` is now. With `text`, the paragraph's now, a place told `withText` stays beside the same characters where a
 *  control got new text: one bound to the value that was typed in another. */
export function placeOfSpot(controls: ParagraphControls, spot: Spot, text?: string): { slot: number; at: number } {
  const { edge } = spot, before = edge ? controls.edges.findIndex((other) => other.control.id === edge.id && other.opens === edge.opens) : -1;
  if (edge && before < 0) {
    const at = Math.min(spot.at, controls.length), [first, last] = slotsAt(controls, at);
    for (let slot = first; slot <= last; slot++) if ((controlAt(controls, slot)?.id ?? null) === spot.id) return { slot, at };
    return { slot: last, at };
  }
  let slot = before + 1;
  const past = text === undefined || spot.held === undefined || controls.edges.length !== spot.edges ? spot.past
    : pastSince(spot.held, text.slice(...stretchOf(controls, slot)), spot.past);
  const at = (controls.edges[before]?.at ?? 0) + Math.max(0, past);
  // (a control that was not on the page can be back in the text after the edge: the place is past it)
  if (controls.edges.length !== spot.edges) while (slot < controls.edges.length && at > stretchOf(controls, slot)[1]) slot++;
  return { slot, at: Math.min(at, stretchOf(controls, slot)[1]) };
}

/** The slot a click at an edge means, at content offset `at`: in the control there, whichever side of the edge was clicked;
 *  between two that stand side by side, in the one clicked (`right`: the click was right of the edge, in reading order). */
export function clickedSlot(controls: ParagraphControls, at: number, right: boolean): number | null {
  const [first, last] = slotsAt(controls, at);
  if (first === last) return null;
  const left = controlAt(controls, first), next = controlAt(controls, last);
  const holds = (outer: ControlSpan, inner: ControlSpan | null): boolean => !!inner && (inner.outer === outer || holds(outer, inner.outer));
  if (left && next && left !== next) return holds(left, next) ? last : holds(next, left) ? first : right ? last : first;
  return left ? first : next ? last : null;
}

// ─── What an edit did ───────────────────────────────────────────────────────

/** What an edit did to the controls of a paragraph, by the marks before it and now. */
export interface ControlChange {
  /** Each edge of the controls still there: where it was, and where it is. */
  edges: [number, number][];
  /** The controls no longer on the page: where each was, as [start, length]. */
  gone: [number, number][];
  /** The placeholders typed over: where each was, as [start, end). */
  hints: [number, number][];
}

/** `old` and `next` are the paragraph's text before and now. Null when it had no control that the edit can have touched. */
export function controlChange(was: ParagraphControls | undefined, now: ParagraphControls | null, old: string, next: string): ControlChange | null {
  if (!was) return null;
  const around = hintAround(was);
  if (!was.inside.length && !around) return null;
  const current = new Map((now?.inside ?? []).map((control) => [control.id, control]));
  const change: ControlChange = { edges: [], gone: [], hints: [] };
  for (const { control, opens, at } of was.edges) {
    const here = current.get(control.id);
    if (here) change.edges.push([at, opens ? here.start : here.end]);
  }
  for (const control of was.inside) {
    const here = current.get(control.id);
    if (!here) {
      if (control.end > control.start) change.gone.push([control.start, control.end - control.start]);
    } else if (control.hint && control.start < control.end
      && (!here.hint || old.slice(control.start, control.end) !== next.slice(here.start, here.end))) change.hints.push([control.start, control.end]);
  }
  if (around && (!now || !hintAround(now) || old !== next)) change.hints.push([0, old.length]);
  return change;
}

/** The innermost control `was` lists that is no longer on the page, or null. */
export function lostControl(block: HTMLElement, was: ParagraphControls | undefined): ControlSpan | null {
  if (!was?.inside.length) return null;
  const shown = new Set(markedElements(block).flatMap((el) => (el.getAttribute(MARK) ?? "").split(" ")));
  return [...was.inside].reverse().find((control) => !shown.has(control.id)) ?? null;
}

// ─── Typing by script ───────────────────────────────────────────────────────

/** The runs of `block` that show text, a field's box and struck text aside, with where each is in the paragraph's text. */
function textRuns(block: HTMLElement, text: PageText): { run: HTMLElement; start: number; end: number }[] {
  return Array.from(block.querySelectorAll<HTMLElement>("span")).filter((span) =>
    Array.from(span.childNodes).some((child) => child.nodeType === 3 && !!(child as Text).data) && text.pieceLength(span) === null
    && span.closest("[data-anchor]") === block && !text.isChrome(span) && !text.boxAround(block, span)).map((run) => {
      const start = text.offsetOf(block, run, 0);
      return { run, start, end: start + text.lengthOf(run) };
    });
}

const inControl = (run: Element): boolean => controlMarks(run).some((mark) => !mark.block);

/** The run that text put at content offset `at`, in no control of the paragraph, looks like: the nearest one in none before
 *  it, else the first after it. */
function runBeside(block: HTMLElement, text: PageText, at: number): HTMLElement | null {
  const runs = textRuns(block, text).filter(({ run }) => !inControl(run));
  return (runs.filter(({ start }) => start < at).pop() ?? runs[0])?.run ?? null;
}

/** The first element of `control`'s that is marked: itself, or in the box of a field. */
function markedElement(control: ControlSpan): HTMLElement {
  return control.first.hasAttribute(MARK) ? control.first : control.first.querySelector<HTMLElement>(`[${MARK}]`) ?? control.first;
}

/** A run holding `typed` that looks like `like` (not in the color of a placeholder: that is not its text's), as text of
 *  `control`, or of none of the paragraph's. */
function runOf(typed: string, like: HTMLElement | null, control: ControlSpan | null, controls: ParagraphControls, doc: Document): HTMLElement {
  const run = like?.matches("span") ? like.cloneNode(false) as HTMLElement : doc.createElement("span");
  for (const name of run.getAttributeNames())
    if (name.startsWith("data-") || name === "id" || name === "contenteditable") run.removeAttribute(name);
  if (like && controlMarks(like).some((mark) => mark.hint)) run.style.color = "inherit";
  const marked = control ? markedElement(control) : controls.inside[0] ? markedElement(controls.inside[0]) : like;
  if (marked?.hasAttribute(MARK)) markAs(run, marked, control?.id ?? null);
  run.textContent = typed;
  return run;
}

/** `typed` as a text node beside the runs holds it: the paragraph's own text collapses a space, so it is a no-break one
 *  there, as the browser's own typing writes it. */
function asHeld(node: Node, typed: string): string {
  const holder = node.parentElement?.closest('span, [contenteditable="true"]');
  return holder && holder.tagName !== "SPAN" ? typed.replace(/ /g, "\u00a0") : typed;
}

/** Struck text in the caret's slot, at its offset, and whether the caret is after it: the last of it then, else the first. */
export interface StruckBeside { island: Element; after: boolean }

/** Put `typed` at content offset `at` in `slot` of `block`, as text of the control there, on the caret's side of the struck
 *  text there. Returns where the caret goes: after it. An element made for it is handed to `made`. */
export function insertAt(block: HTMLElement, controls: ParagraphControls, text: PageText, slot: number, at: number, typed: string,
  made: (el: Element) => void, struck: StruckBeside | null = null): PagePoint {
  let point = pointIn(block, controls, text, slot, at, struck?.after);
  // (before it: in the text that ends there, else just before its element)
  if (struck && !struck.after && !(point.node.nodeType === 3 && point.offset > 0)) {
    point = outOf(block, { node: struck.island.parentNode!, offset: childIndex(struck.island) },
      slot > 0 ? edgePoint(controls.edges[slot - 1]).node : null, "before");
  }
  if (point.node.nodeType === 3) {
    (point.node as Text).insertData(point.offset, asHeld(point.node, typed));
    return { node: point.node, offset: point.offset + typed.length };
  }
  const control = controlAt(controls, slot);
  const like = control ? markedElement(control)
    : runBeside(block, text, at) ?? (controls.inside[0] ? markedElement(controls.inside[0]) : null);
  const run = runOf(typed, like, control, controls, block.ownerDocument);
  const range = block.ownerDocument.createRange();
  range.setStart(point.node, point.offset);
  range.insertNode(run);
  made(run);
  return { node: run.firstChild!, offset: typed.length };
}

/** Where text typed over a selection goes, and the caret after deleting one, as Word has it. */
export type OverPlace =
  /** Into a control: over its whole text, or over more from its start on. */
  | { into: ControlSpan }
  /** After what is left of a control: over the end of its text and more. */
  | { after: ControlSpan }
  /** In this slot: where the selection starts, or ends. */
  | { slot: number };

/** The place for what is typed over the text from `from`, in slot `first`, to `to`, in slot `last`. `tracked`: the text goes
 *  on standing there, struck, and what is typed goes where it ends. */
export function placeOver(controls: ParagraphControls, from: number, first: number, to: number, last: number, tracked: boolean): OverPlace {
  const whole = controlHolding(controls, from, to);
  if (whole) return { into: whole };
  if (tracked) return { slot: last };
  const cut = controls.inside.find((control) => control.start < from && from < control.end && control.end < to);
  if (cut) return { after: cut };
  const start = controlAt(controls, first);
  return start && start.start === from && start.end < to ? { into: start } : { slot: first };
}

/** Where on the page `place` is, for text typed over a selection from content offset `from` on. */
export function landingOf(controls: ParagraphControls, place: OverPlace, from: number): { slot: number; at: number } {
  if ("into" in place) return { slot: slotBeside(controls, place.into, true), at: place.into.start };
  if ("after" in place) return { slot: slotBeside(controls, place.after, false), at: place.after.end };
  return { slot: place.slot, at: Math.max(from, stretchOf(controls, place.slot)[0]) };
}

/** Put `typed` over the text from `from` to `to`, which `range` covers on the page, at `place`. Returns where the caret goes:
 *  after it. An element made for it is handed to `made`. */
export function insertOver(block: HTMLElement, controls: ParagraphControls, text: PageText, range: Range, from: number, to: number,
  place: OverPlace, typed: string, made: (el: Element) => void): PagePoint {
  const { startContainer: node, startOffset: offset, endContainer: end } = range;
  if ("slot" in place && node.nodeType === 3 && (offset > 0 && from > stretchOf(controls, place.slot)[0]
    || end === node && from < to && range.endOffset < (node as Text).data.length)) {
    // (it goes on with the text before it there, or with what is left of the text it starts in)
    range.deleteContents();
    (node as Text).insertData(offset, asHeld(node, typed));
    return { node, offset: offset + typed.length };
  }
  const control = "into" in place ? place.into : "after" in place ? place.after.outer : controlAt(controls, place.slot);
  // It looks like the first of the text it replaces that was in its place, and stands before that; else like the text
  // beside it there.
  const taken = textRuns(block, text).find((held) => held.start < to && from < held.end
    && (control ? controlMarks(held.run).some((mark) => mark.id === control.id) : !inControl(held.run)));
  const like = taken?.run ?? (control ? markedElement(control) : runBeside(block, text, from));
  let point: PagePoint;
  if ("into" in place) point = edgePoint({ control: place.into, opens: true, at: from });
  else if ("after" in place) point = outOf(block, edgePoint({ control: place.after, opens: false, at: to }), end, "after");
  else if (taken && taken.start === from) point = { node: taken.run.parentNode!, offset: childIndex(taken.run) };
  else {
    point = pointIn(block, controls, text, place.slot, landingOf(controls, place, from).at);
    if (point.node.nodeType === 3 && point.offset === 0)
      point = outOf(block, { node: point.node.parentNode!, offset: childIndex(point.node) }, end, "before");
  }
  const run = runOf(typed, like, control, controls, block.ownerDocument);
  // The text goes in first, and then the selection goes on both sides of it.
  const whole = range.cloneRange();
  if ("into" in place && place.into.end === to) whole.setEndAfter(place.into.last);
  const at = block.ownerDocument.createRange();
  at.setStart(point.node, point.offset);
  at.insertNode(run);
  made(run);
  const before = whole.cloneRange(), after = whole.cloneRange();
  before.setEndBefore(run);
  after.setStartAfter(run);
  before.deleteContents();
  after.deleteContents();
  return { node: run.firstChild!, offset: typed.length };
}
