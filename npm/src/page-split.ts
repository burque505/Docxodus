/**
 * A paragraph that runs on across a page boundary in the editor's page view (dAHKxodus fork).
 *
 * The print and PDF layout splits such a paragraph into one element per page. The editor cannot: a
 * paragraph is one editable element there, with one caret, one selection and one undo history. So
 * it stays one element, on the page it starts on, and only its LINES are parted: a floated
 * `::before` box as wide as the paragraph leaves room for text everywhere but in a band
 * (`shape-outside`) that begins in the first line that no longer fits and ends where the next page's
 * text area begins. The browser itself then lays that line, and every later one, on the next page.
 * An empty box at the top of the next page keeps the room those lines take there, so what follows
 * the paragraph starts below them.
 *
 *   page n    [data-page-split="id"]        the paragraph, whole, with the gap in it
 *   page n+1  [data-page-split-rest="id"]   the room for its lines there (one box per later page)
 *
 * The paginator decides where such a paragraph breaks (`placePageSplits`), by the rules of the
 * print layout. While the user edits, `syncPageSplits` keeps the gap and the boxes in step with the
 * text before the browser paints; what it cannot settle by itself (a paragraph that has to move
 * whole, a note that changes pages) it leaves to the editor's next lay-out of the pages.
 */

import { trailingLeadingPx } from "./line-metrics.js";
import { ptToPx, pxToPt } from "./page-geometry.js";

/** On the paragraph: the id of its split. */
export const PAGE_SPLIT_ATTRIBUTE = "data-page-split";
/** On the box that keeps the room of its later lines: the same id. */
export const PAGE_SPLIT_REST_ATTRIBUTE = "data-page-split-rest";
/** The notes cited in this part of the paragraph (their ids, a space between). */
export const PAGE_SPLIT_NOTES_ATTRIBUTE = "data-page-split-notes";
/** On the box: the paragraph's `data-anchor`. */
export const PAGE_SPLIT_OF_ATTRIBUTE = "data-page-split-of";
/** On the box: the paragraph's line (from 0) it begins with. */
const FROM_ATTRIBUTE = "data-page-split-from";
/** On a page box whose last paragraph runs on below it. */
const PAGE_ATTRIBUTE = "data-page-split-page";
/** On a paragraph with a change bar, which its `::before` drew. */
const BAR_ATTRIBUTE = "data-page-split-bar";
/** On a page's first paragraph, whose space before is left out: the inline margin it had. */
export const PAGE_TOP_SPACE_ATTRIBUTE = "data-page-top-space";
/** On the box of paragraphs laid out in a later section's own column (pagination.ts). */
export const PAGE_SECTION_GROUP_ATTRIBUTE = "data-page-section-group";

const CSS = `
[${PAGE_SPLIT_ATTRIBUTE}][${PAGE_SPLIT_ATTRIBUTE}]::before {
  content: "" !important; display: block !important; position: static !important; float: left !important;
  box-sizing: border-box; width: 100% !important; height: var(--page-split-height, 0) !important;
  margin: 0 !important; padding: 0 !important; border: 0 !important; background: none !important;
  shape-outside: var(--page-split-shape, none); shape-margin: 0; pointer-events: none;
}
[${PAGE_SPLIT_ATTRIBUTE}] { clip-path: var(--page-split-clip, none); }
[${BAR_ATTRIBUTE}] {
  border-image: linear-gradient(90deg, #000 1px, transparent 0) fill 0 / 0 / 0 0 0 var(--page-split-bar);
}
[${PAGE_SPLIT_REST_ATTRIBUTE}] {
  display: block !important; box-sizing: border-box; margin-top: 0 !important; padding: 0 !important; border: 0 !important;
  pointer-events: none; user-select: none; -webkit-user-select: none;
}
[${PAGE_ATTRIBUTE}] { overflow: visible !important; contain: layout !important; }
[${PAGE_ATTRIBUTE}] > .page-content { overflow-y: visible !important; clip-path: none !important; }
`;

const styledDocuments = new WeakSet<Document>();
function ensureStyles(doc: Document): void {
  if (styledDocuments.has(doc)) return;
  styledDocuments.add(doc);
  const style = doc.createElement("style");
  style.dataset.docxodusPageSplit = "true";
  style.textContent = CSS;
  (doc.head ?? doc.documentElement).appendChild(style);
}

const PARAGRAPH = /^(P|H[1-6])$/;
/** What a paragraph must not hold: boxes with a layout of their own, which the gap would move or cut. */
const UNSPLITTABLE = [
  "img", "picture", "svg", "math", "canvas", "video", "audio", "iframe", "object", "embed", "input", "button", "select",
  "textarea", "table", "ol", "ul", "li", "dl", "div", "p", "hr", "section", "article", "aside", "figure", "fieldset",
  "details", "ruby", "[data-docx-hr]", "[data-docx-drawing-anchor]", "[data-docx-textbox]",
].join(", ");
/** What makes a page's lines run beside a picture or a frame. */
const EXCLUSIONS = "[data-docx-edge-picture], [data-docx-shape-exclusion], [data-docx-shape-clearance], "
  + "[data-docx-frame-exclusion], [data-docx-header-exclusion]";

/** Whether the lines of the paragraph `p` can be parted at a page boundary: plain text in a plain box. */
export function canSplitParagraph(p: HTMLElement): boolean {
  const view = p.ownerDocument.defaultView;
  if (!view || !PARAGRAPH.test(p.tagName) || p.hasAttribute("data-docx-drop-cap")
    || p.hasAttribute("data-docx-hosts-promoted-drawing") || p.querySelector(UNSPLITTABLE)
    || p.previousElementSibling?.hasAttribute("data-docx-drop-cap")) return false;
  const style = view.getComputedStyle(p);
  return (style.display === "block" || style.display === "list-item") && style.float === "none"
    && (style.position === "static" || style.position === "relative")
    && style.writingMode === "horizontal-tb" && style.columnCount === "auto" && style.columnWidth === "auto"
    && [style.paddingTop, style.paddingBottom, style.borderTopWidth, style.borderBottomWidth].every((v) => !(parseFloat(v) > 0));
}

const px = (value: number): string => `${Number(value.toFixed(3))}px`;

/** Part the lines of `p` at `bands`: [from, to] pairs in the paragraph's own pixels, from its top, where no line goes. */
function setGap(p: HTMLElement, bands: ReadonlyArray<readonly [number, number]>): void {
  p.style.setProperty("--page-split-height", px(bands[bands.length - 1][1]));
  p.style.setProperty("--page-split-shape", `polygon(${bands.map(([from, to]) =>
    `0 ${px(from)}, 100% ${px(from)}, 100% ${px(to)}, 0 ${px(to)}`).join(", ")})`);
}

/** Take the gap out of `p`: its lines follow one another again. */
function clearGap(p: HTMLElement): void {
  p.removeAttribute(PAGE_SPLIT_ATTRIBUTE);
  p.removeAttribute(PAGE_SPLIT_NOTES_ATTRIBUTE);
  p.removeAttribute(BAR_ATTRIBUTE);
  for (const name of ["height", "shape", "clip", "bar"]) p.style.removeProperty(`--page-split-${name}`);
}

/** A paragraph's lines as they are laid out without a gap, in its own pixels from its top. */
export interface ParagraphLines {
  count: number;
  height: number;
  /** The middle of each line's text. */
  middles: number[];
  /** The top of line `line` (`count`: the paragraph's bottom); NaN when the paragraph's lines cannot be parted there.
   *  Asked first while the paragraph is laid out without a gap; the answers are kept. */
  top(line: number): number;
}

/**
 * The lines of `p`, which has no gap in it now, or null when it shows no text. `scale`: what a pixel of `p` is on
 * screen (its page's zoom). Lines of one height are told from their count; else a line's top is measured by parting the
 * paragraph there and reading how tall it grows.
 */
export function paragraphLines(p: HTMLElement, scale = 1): ParagraphLines | null {
  const doc = p.ownerDocument;
  ensureStyles(doc);
  const box = p.getBoundingClientRect();
  const height = box.height / scale;
  if (!(height > 0)) return null;
  const found: Array<{ top: number; bottom: number }> = [];
  const add = (r: DOMRect): void => {
    if (!(r.height > 0)) return;
    const top = (r.top - box.top) / scale, bottom = (r.bottom - box.top) / scale, middle = (top + bottom) / 2;
    for (let i = found.length - 1; i >= 0; i--) {
      const line = found[i];
      if (middle < line.top || middle > line.bottom) continue;
      line.top = Math.min(line.top, top);
      line.bottom = Math.max(line.bottom, bottom);
      return;
    }
    found.push({ top, bottom });
  };
  const range = doc.createRange();
  const walker = doc.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    // (a run of spaces alone can have no line height of its own, and a box that reaches into the line above)
    if (!/\S/.test(node.textContent ?? "")) continue;
    range.selectNodeContents(node);
    for (const r of Array.from(range.getClientRects())) if (r.width > 0) add(r);
  }
  // (a line that holds only its line break)
  for (const br of Array.from(p.querySelectorAll("br"))) for (const r of Array.from(br.getClientRects())) add(r);
  if (found.length === 0) return null;
  found.sort((a, b) => a.top - b.top);
  const middles = found.map((line) => (line.top + line.bottom) / 2);
  const count = found.length, pitch = height / count;
  const even = middles.every((middle, i) => Math.abs(middle - middles[0] - i * pitch) < 0.75);
  const tops = new Map<number, number>([[0, 0], [count, height]]);
  const measured = (line: number): number => {
    // Part the paragraph in this line, down to a depth no line reaches: what it grows by tells where the line began.
    const middle = middles[line], end = middle + 4000;
    const before = p.getAttribute(PAGE_SPLIT_ATTRIBUTE);
    if (before !== null || !p.isConnected) return NaN;
    p.setAttribute(PAGE_SPLIT_ATTRIBUTE, "");
    setGap(p, [[middle, end]]);
    const top = end + height - p.getBoundingClientRect().height / scale;
    clearGap(p);
    return top > 0 && top <= middle + 0.5 ? top : NaN;
  };
  return {
    count, height, middles,
    top(line) {
      let top = tops.get(line);
      if (top === undefined) tops.set(line, top = even ? line * pitch : measured(line));
      return top;
    },
  };
}

/**
 * The line the next page starts with, when the lines from `from` on have `room` pixels: the last one that leaves all
 * lines before it in that room (their last line's `leading` may run past it) and that `accept` takes. With widow
 * control at least two lines stay on each side. Null when there is none.
 */
export function pageBreakLine(lines: ParagraphLines, from: number, room: number, leading: number, widowControl: boolean,
  accept: (line: number) => boolean = () => true): number | null {
  const least = widowControl ? 2 : 1;
  const base = lines.top(from), pitch = lines.height / lines.count;
  let line = lines.count - least;
  // (between the text of two lines, near enough to where the second begins to pass by what is far too low)
  const near = (k: number): number => (lines.middles[k - 1] + lines.middles[k]) / 2;
  while (line >= from + least && near(line) - base - leading > room + pitch / 2) line--;
  for (; line >= from + least; line--) {
    const top = lines.top(line);
    if (Number.isNaN(top)) return null;
    if (top - base - leading <= room && accept(line)) return line;
  }
  return null;
}

/** The box that keeps the room of a paragraph's lines from `from` on, on a later page. */
export function createPageSplitRest(doc: Document, rest: { id: string; of: string | null; from: number; height: number;
  marginBottom: string; section?: string; widowControl?: string; notes?: readonly string[] }): HTMLElement {
  const box = doc.createElement("div");
  box.setAttribute(PAGE_SPLIT_REST_ATTRIBUTE, rest.id);
  if (rest.of) box.setAttribute(PAGE_SPLIT_OF_ATTRIBUTE, rest.of);
  box.setAttribute(FROM_ATTRIBUTE, String(rest.from));
  box.setAttribute("contenteditable", "false");
  box.setAttribute("aria-hidden", "true");
  if (rest.section !== undefined) box.dataset.paginationSection = rest.section;
  if (rest.widowControl !== undefined) box.dataset.widowControl = rest.widowControl;
  box.setAttribute(PAGE_SPLIT_NOTES_ATTRIBUTE, (rest.notes ?? []).join(" "));
  box.style.height = px(rest.height);
  box.style.marginBottom = rest.marginBottom;
  return box;
}

/** Where a paragraph breaks: its line `line`, whose top and text middle are as without a gap, goes on in `rest`. */
interface PageBreak { line: number; top: number; middle: number }

/** What a split was placed with: `syncPageSplits` measures the paragraph again only when one of these has changed. */
interface PlacedSplit {
  /** The paragraph's height with the gap in it, its top below its page's text area's, and that area's height. */
  height: number;
  offset: number;
  area: number;
  /** The height without the gap, the breaks, where each later part starts, and the boxes' heights. */
  natural: number;
  breaks: PageBreak[];
  starts: number[];
  rests: number[];
}
const placed = new WeakMap<HTMLElement, PlacedSplit>();

/** The `::before` of a paragraph with a change bar draws the bar: with the gap in its place, the border image does. */
function keepChangeBar(p: HTMLElement): void {
  if (!/changed-line/.test(p.className)) return;
  p.removeAttribute(PAGE_SPLIT_ATTRIBUTE);
  const bar = p.ownerDocument.defaultView!.getComputedStyle(p, "::before");
  const offset = -parseFloat(bar.left);
  if (bar.position !== "absolute" || !(offset > 0)) return;
  p.style.setProperty("--page-split-bar", px(offset));
  p.setAttribute(BAR_ATTRIBUTE, "");
}

/** Part `p` at `breaks`, the lines after each going on at `starts` (its own pixels, from its top). */
function setSplit(p: HTMLElement, id: string, breaks: readonly PageBreak[], starts: readonly number[], pitch: number): boolean {
  const bands: Array<[number, number]> = [];
  // What shows of the paragraph's box: all of it but the bands, and room around it for its focus frame, a first line
  // that hangs left of it and a change bar. Clicks between the parts reach the pages' own headers and footers.
  const left = "-1000px", right = "calc(100% + 1000px)", frame = Math.max(4, pitch / 4);
  const clip = [`${left} -60px`, `${right} -60px`];
  let shift = 0;
  for (let i = 0; i < breaks.length; i++) {
    const { line, top, middle } = breaks[i];
    const from = (line === 0 ? 0 : middle) + shift, to = starts[i];
    if (!(to > from)) return false;
    bands.push([from, to]);
    const above = Math.min(top + shift + (line === 0 ? 0 : frame), to), below = Math.max(above, to - frame);
    clip.push(`${right} ${px(above)}`, `${left} ${px(above)}`, `${left} ${px(below)}`, `${right} ${px(below)}`);
    shift = to - top;
  }
  clip.push(`${right} calc(100% + 60px)`, `${left} calc(100% + 60px)`);
  ensureStyles(p.ownerDocument);
  keepChangeBar(p);
  setGap(p, bands);
  p.style.setProperty("--page-split-clip", `polygon(${clip.join(", ")})`);
  p.setAttribute(PAGE_SPLIT_ATTRIBUTE, id);
  return true;
}

/** What a pixel of a page is on screen. (Its declared height is exact; a laid-out one is rounded to whole pixels.) */
function scaleOf(page: HTMLElement): number {
  const declared = /^([\d.]+)pt$/.exec(page.style.height);
  const own = declared ? ptToPx(parseFloat(declared[1])) : page.offsetHeight;
  const scale = own > 0 ? page.getBoundingClientRect().height / own : 1;
  return scale > 0 ? scale : 1;
}

const isRest = (el: Element | null | undefined): boolean => !!el?.hasAttribute(PAGE_SPLIT_REST_ATTRIBUTE);

const PAGE = "[data-page-number][data-section-index]";
/** The page boxes of `root`, in order: its children, or (beside a column of comments) further in. */
function pagesOf(root: HTMLElement): HTMLElement[] {
  const own = (Array.from(root.children) as HTMLElement[]).filter((el) => el.matches(PAGE));
  return own.length > 0 ? own : Array.from(root.querySelectorAll<HTMLElement>(PAGE));
}
const pageOf = (el: Element): HTMLElement | null => el.closest<HTMLElement>(PAGE);
const contentOf = (page: HTMLElement): HTMLElement | null => page.querySelector<HTMLElement>(":scope > .page-content");

/** A page's body blocks, those of a section with a column of its own out of their wrapper. */
function blocksOf(content: HTMLElement): HTMLElement[] {
  const blocks: HTMLElement[] = [];
  for (const el of Array.from(content.children) as HTMLElement[]) {
    if (el.hasAttribute(PAGE_SECTION_GROUP_ATTRIBUTE)) blocks.push(...Array.from(el.children) as HTMLElement[]);
    else if (!el.hasAttribute("data-docx-header-exclusion")) blocks.push(el);
  }
  return blocks;
}

/** The box at the top of `page` that keeps the room of a paragraph begun on an earlier page, or null. */
export function pageSplitRestOn(page: HTMLElement): HTMLElement | null {
  const content = contentOf(page);
  const first = content ? blocksOf(content)[0] : null;
  return first && isRest(first) ? first : null;
}

/** The boxes of split `id` on the pages after `pages[at]`: one on each page the paragraph runs on to. */
function restsAfter(pages: readonly HTMLElement[], at: number, id: string): HTMLElement[] {
  const out: HTMLElement[] = [];
  for (let i = at + 1; i < pages.length; i++) {
    const rest = pageSplitRestOn(pages[i]);
    if (rest?.getAttribute(PAGE_SPLIT_REST_ATTRIBUTE) !== id) break;
    out.push(rest!);
  }
  return out;
}

/** The paragraph a box keeps the room of. */
export function splitParagraphOf(root: ParentNode, rest: HTMLElement): HTMLElement | null {
  return root.querySelector<HTMLElement>(`[${PAGE_SPLIT_ATTRIBUTE}="${rest.getAttribute(PAGE_SPLIT_REST_ATTRIBUTE)}"]`);
}

/** Which line `page` starts with, of which paragraph, and how much room it has there: two lay-outs of the same pages
 *  agree on what follows only when they agree on this. Empty when the page starts with a paragraph of its own. */
export function pageSplitKey(page: HTMLElement | undefined): string {
  const rest = page ? pageSplitRestOn(page) : null;
  return rest ? `${rest.getAttribute(PAGE_SPLIT_OF_ATTRIBUTE) ?? ""}@${rest.getAttribute(FROM_ATTRIBUTE)}:${Math.round(parseFloat(rest.style.height))}` : "";
}

/** The page box the point `y` (on screen) of the paragraph `p` is on: a paragraph that runs on is on several. */
export function pageAt(p: HTMLElement, y: number): HTMLElement | null {
  const id = p.getAttribute(PAGE_SPLIT_ATTRIBUTE), first = pageOf(p);
  if (!id || !first?.parentElement) return first;
  const pages = pagesOf(first.parentElement);
  let page = first;
  for (const rest of restsAfter(pages, pages.indexOf(first), id)) {
    if (rest.getBoundingClientRect().top <= y + 1) page = pageOf(rest) ?? page;
  }
  return page;
}

/** The boxes that keep the room of `p`'s later lines, in order. */
export function pageSplitRests(p: HTMLElement): HTMLElement[] {
  const id = p.getAttribute(PAGE_SPLIT_ATTRIBUTE), page = pageOf(p);
  if (!id || !page?.parentElement) return [];
  const pages = pagesOf(page.parentElement);
  return restsAfter(pages, pages.indexOf(page), id);
}

/** Between which heights on screen the lines of `p` are on `page`, one of the pages it is on. */
export function pageSplitSpan(p: HTMLElement, page: HTMLElement): { top: number; bottom: number } {
  const starts = pageSplitRests(p).map((rest) => ({ page: pageOf(rest), top: rest.getBoundingClientRect().top }));
  const at = starts.findIndex((start) => start.page === page);
  return { top: at < 0 ? -Infinity : starts[at].top, bottom: starts[at + 1]?.top ?? Infinity };
}

/**
 * `scrollIntoView` for a paragraph that runs on across pages: what has to show is `rect`, a line of it, not the whole
 * paragraph, which can be taller than the view. False when `p` does not run on (the caller scrolls to it).
 */
export function scrollPageSplit(p: HTMLElement, rect: DOMRect | null | undefined, block: "nearest" | "center", smooth = false): boolean {
  if (!rect || !p.hasAttribute(PAGE_SPLIT_ATTRIBUTE)) return false;
  const view = p.ownerDocument.defaultView!, root = p.ownerDocument.scrollingElement as HTMLElement | null;
  let scroller = p.parentElement;
  while (scroller && !(scroller.scrollHeight > scroller.clientHeight && /auto|scroll/.test(view.getComputedStyle(scroller).overflowY)))
    scroller = scroller.parentElement;
  scroller ??= root;
  if (!scroller) return true;
  const top = scroller === root ? 0 : scroller.getBoundingClientRect().top + scroller.clientTop;
  const height = scroller === root ? view.innerHeight : scroller.clientHeight;
  const above = rect.top - top, below = rect.bottom - top - height;
  const by = block === "center" ? above - (height - rect.height) / 2 : above < 0 ? above : below > 0 ? below : 0;
  if (Math.abs(by) >= 1) scroller.scrollBy({ top: by, behavior: smooth ? "smooth" : "auto" });
  return true;
}

/** The part of the paragraph `p` on the page that the point `y` (on screen) of it is on; its whole box when it does not
 *  run on. */
export function partAt(p: HTMLElement, y: number): DOMRect {
  const box = p.getBoundingClientRect();
  const id = p.getAttribute(PAGE_SPLIT_ATTRIBUTE), split = placed.get(p), page = pageOf(p);
  if (!id || !split || !page) return box;
  const scale = scaleOf(page);
  let top = box.top, bottom = box.bottom, shift = 0;
  for (let i = 0; i < split.breaks.length; i++) {
    const start = box.top + split.starts[i] * scale;
    if (y < start - 1) { bottom = box.top + (split.breaks[i].top + shift) * scale; break; }
    top = start;
    shift = split.starts[i] - split.breaks[i].top;
  }
  return new DOMRect(box.left, top, box.width, Math.max(0, bottom - top));
}

/** The first text of `p` on the page `rest` is on: a point in its text, or null. */
export function pageSplitStart(p: HTMLElement, rest: HTMLElement): { node: Text; offset: number } | null {
  const y = rest.getBoundingClientRect().top;
  const range = p.ownerDocument.createRange();
  const walker = p.ownerDocument.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    range.selectNodeContents(node);
    const boxes = Array.from(range.getClientRects()).filter((r) => r.width > 0 && r.height > 0);
    const last = boxes[boxes.length - 1];
    if (!last || (last.top + last.bottom) / 2 <= y) continue;
    const text = node, length = node.data.length;
    // (a space the line wraps at has no box: the character after it tells)
    const after = (at: number): boolean => {
      for (let k = at; k < length; k++) {
        range.setStart(text, k);
        range.setEnd(text, k + 1);
        const own = Array.from(range.getClientRects()).filter((r) => r.width > 0 && r.height > 0);
        if (own.length) return (own[own.length - 1].top + own[own.length - 1].bottom) / 2 > y;
      }
      return true;
    };
    let low = 0, high = length;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (after(middle)) high = middle;
      else low = middle + 1;
    }
    if (low < length) return { node: text, offset: low };
  }
  return null;
}

/**
 * Every page whose last paragraph runs on lets it show below the page, above the pages it runs on to: those come later
 * in the document and would paint over it. A page with drawings or tables still ends at its paper's edges.
 */
function markSplitPages(root: HTMLElement, pages = pagesOf(root)): void {
  const order = new Array<number>(pages.length).fill(0);
  const runsOn = new Map<HTMLElement, HTMLElement>();
  for (const p of Array.from(root.querySelectorAll<HTMLElement>(`[${PAGE_SPLIT_ATTRIBUTE}]`))) {
    const page = pageOf(p);
    if (page) runsOn.set(page, p);
  }
  for (let i = pages.length - 1; i >= 0; i--) {
    const page = pages[i], p = runsOn.get(page);
    if (!p) {
      if (page.hasAttribute(PAGE_ATTRIBUTE)) {
        page.removeAttribute(PAGE_ATTRIBUTE);
        page.style.zIndex = "";
        page.style.clipPath = "";
      }
      continue;
    }
    const last = i + restsAfter(pages, i, p.getAttribute(PAGE_SPLIT_ATTRIBUTE)!).length;
    order[i] = 1 + Math.max(0, ...order.slice(i + 1, last + 1));
    if (!page.hasAttribute(PAGE_ATTRIBUTE)) page.setAttribute(PAGE_ATTRIBUTE, "");
    const z = String(order[i]);
    if (page.style.zIndex !== z) page.style.zIndex = z;
    const split = placed.get(p);
    const sticksOut = split && (page.querySelector("table") !== null || Array.from(page.children).some((el) => !/^page-|docx-line-numbers/.test(el.className)));
    const clip = sticksOut ? `inset(-3px -3px ${px(-Math.ceil(split.offset + split.height + 60))} -3px)` : "";
    if (page.style.clipPath !== clip) page.style.clipPath = clip;
  }
  // (the pages' order among themselves is no one else's)
  if (runsOn.size > 0 && root.style.isolation !== "isolate") root.style.isolation = "isolate";
}

/**
 * Part the paragraphs the paginator split, once every page is laid out: `lines` has each split's paragraph's lines, by
 * the split's id. A box that came to stand on the same page as the part before it goes: the paragraph does not break there.
 */
export function placePageSplits(root: HTMLElement, lines: ReadonlyMap<string, ParagraphLines>): void {
  const work: Array<{ p: HTMLElement; id: string; rests: HTMLElement[]; lines: ParagraphLines }> = [];
  const restsOf = new Map<string, HTMLElement[]>();
  for (const rest of Array.from(root.querySelectorAll<HTMLElement>(`[${PAGE_SPLIT_REST_ATTRIBUTE}]`))) {
    const id = rest.getAttribute(PAGE_SPLIT_REST_ATTRIBUTE)!;
    restsOf.set(id, [...restsOf.get(id) ?? [], rest]);
  }
  for (const p of Array.from(root.querySelectorAll<HTMLElement>(`[${PAGE_SPLIT_ATTRIBUTE}]`))) {
    const id = p.getAttribute(PAGE_SPLIT_ATTRIBUTE)!;
    const known = lines.get(id);
    const kept: HTMLElement[] = [];
    let page = pageOf(p);
    for (const rest of restsOf.get(id) ?? []) {
      const own = pageOf(rest);
      if (own !== page) { kept.push(rest); page = own; continue; }
      const before = kept[kept.length - 1];
      if (before) before.style.height = px(parseFloat(before.style.height) + parseFloat(rest.style.height));
      rest.remove();
    }
    if (kept.length === 0 || !known) clearGap(p);
    else work.push({ p, id, rests: kept, lines: known });
  }
  const measured = work.map(({ p, rests }) => {
    const page = pageOf(p)!, scale = scaleOf(page), top = p.getBoundingClientRect().top;
    const area = contentOf(page)!.getBoundingClientRect();
    return { offset: (top - area.top) / scale, area: area.height / scale,
      starts: rests.map((rest) => (rest.getBoundingClientRect().top - top) / scale) };
  });
  work.forEach(({ p, id, rests, lines: known }, i) => {
    const breaks = rests.map((rest) => {
      const line = Number(rest.getAttribute(FROM_ATTRIBUTE));
      return { line, top: known.top(line), middle: known.middles[line] };
    });
    const { offset, area, starts } = measured[i];
    if (!setSplit(p, id, breaks, starts, known.height / known.count)) { clearGap(p); return; }
    placed.set(p, { offset, area, starts, breaks, natural: known.height, rests: rests.map((rest) => parseFloat(rest.style.height)),
      height: starts[starts.length - 1] + known.height - breaks[breaks.length - 1].top });
  });
  markSplitPages(root);
}

let sequence = 0;
/** An id no other split of this document has. */
export function newPageSplitId(): string {
  return `s${++sequence}`;
}

/**
 * Before the boxes of the pages in `stale` go: the paragraph that runs on from the last of the pages put in their place
 * goes on in the boxes the later pages already have. Returns what gives those boxes its id, once the pages are in.
 */
export function adoptPageSplitRests(root: HTMLElement, later: HTMLElement | undefined, freshLater: HTMLElement | undefined): () => void {
  const old = later ? pageSplitRestOn(later)?.getAttribute(PAGE_SPLIT_REST_ATTRIBUTE) : null;
  const id = freshLater ? pageSplitRestOn(freshLater)?.getAttribute(PAGE_SPLIT_REST_ATTRIBUTE) : null;
  const pages = pagesOf(root);
  const boxes = old && later ? restsAfter(pages, pages.indexOf(later) - 1, old) : [];
  return () => { if (id) for (const box of boxes) box.setAttribute(PAGE_SPLIT_REST_ATTRIBUTE, id); };
}

/** Give a paragraph drawn afresh, now in the page, what the layout gave the one it replaces: no space before at the top
 *  of a page, and the gap, so what is measured before the next sync (the caret, a scroll position) is where it will be. */
export function carryPageSplit(from: HTMLElement, to: HTMLElement): void {
  if (!PARAGRAPH.test(to.tagName)) return;
  if (from.hasAttribute(PAGE_TOP_SPACE_ATTRIBUTE) && !to.hasAttribute(PAGE_TOP_SPACE_ATTRIBUTE)) {
    to.setAttribute(PAGE_TOP_SPACE_ATTRIBUTE, to.style.getPropertyValue("margin-top"));
    to.style.setProperty("margin-top", "0", "important");
  }
  const id = from.getAttribute(PAGE_SPLIT_ATTRIBUTE);
  if (!id) return;
  keepChangeBar(to);
  to.setAttribute(PAGE_SPLIT_ATTRIBUTE, id);
  to.setAttribute(PAGE_SPLIT_NOTES_ATTRIBUTE, from.getAttribute(PAGE_SPLIT_NOTES_ATTRIBUTE) ?? "");
  for (const name of ["height", "shape", "clip"]) to.style.setProperty(`--page-split-${name}`, from.style.getPropertyValue(`--page-split-${name}`));
  const split = placed.get(from);
  if (split) placed.set(to, split);
}

/** What an editor gives `syncPageSplits`. */
export interface PageSplitHost {
  /** Run `move`, which puts paragraphs on another page: the caret stays where it is in them, and none counts as left. */
  keepCaret(move: () => void): void;
  /** Whether what changes on this page has to show now (it is on screen, or near it). */
  near(page: HTMLElement): boolean;
}

/** What `syncPageSplits` leaves to a lay-out of the pages, as page indexes (-1: nothing). */
export interface PageSplitSync {
  /** The first page it could not settle: a paragraph has to move whole, or a note changes pages. */
  unsettled: number;
  /** The first page it did not get to: too far from the screen to matter yet. */
  pending: number;
  /** Whether a paragraph began or stopped running on, or runs on elsewhere. */
  changed: boolean;
}

/** The space left out above a page's first paragraph is back: something stands above it now. */
function restoreTopSpace(block: HTMLElement | undefined): void {
  const space = block?.getAttribute(PAGE_TOP_SPACE_ATTRIBUTE);
  if (!block || space === null || space === undefined) return;
  block.removeAttribute(PAGE_TOP_SPACE_ATTRIBUTE);
  if (space) block.style.setProperty("margin-top", space);
  else block.style.removeProperty("margin-top");
}

/** The space before a paragraph that comes to stand first on a later page of its section is left out, as Word does. */
function dropTopSpace(page: HTMLElement, block: HTMLElement | undefined): void {
  if (!block || !PARAGRAPH.test(block.tagName) || !(Number(page.dataset.pageInSection) > 1)
    || block.hasAttribute(PAGE_TOP_SPACE_ATTRIBUTE)) return;
  block.setAttribute(PAGE_TOP_SPACE_ATTRIBUTE, block.style.getPropertyValue("margin-top"));
  block.style.setProperty("margin-top", "0", "important");
}

const citesNotes = (el: HTMLElement): boolean => el.querySelector("[data-footnote-id]") !== null;
/** Whether a layout of the pages put part of this block, or its notes, elsewhere on its page: moving it alone leaves that. */
const tiedToPage = (el: HTMLElement): boolean => citesNotes(el)
  || el.hasAttribute("data-docx-hosts-promoted-drawing") || el.querySelector("[data-docx-hosts-promoted-drawing]") !== null;

/** End a page's last paragraph by its last line's text height, as the paginator does when only that line's leading
 *  reaches past the page's foot. */
function endByText(p: HTMLElement, height: number): void {
  p.style.setProperty("--docx-word-text-height", `${pxToPt(height)}pt`);
  p.style.height = "var(--docx-word-text-height)";
}

/** Whether each part of the split paragraph `p` still cites the notes the layout put on its page. */
function notesStand(p: HTMLElement, rests: readonly HTMLElement[]): boolean {
  if (!citesNotes(p)) return true;
  const starts = rests.map((rest) => rest.getBoundingClientRect().top);
  const parts: string[][] = [[], ...rests.map(() => [])];
  for (const ref of Array.from(p.querySelectorAll<HTMLElement>("[data-footnote-id]"))) {
    const id = ref.dataset.footnoteId!, box = ref.getBoundingClientRect();
    if (!id || box.height === 0 || parts.some((part) => part.includes(id))) continue;
    let at = 0;
    while (at < starts.length && (box.top + box.bottom) / 2 > starts[at]) at++;
    parts[at].push(id);
  }
  return [p, ...rests].every((part, i) => (part.getAttribute(PAGE_SPLIT_NOTES_ATTRIBUTE) ?? "") === parts[i].join(" "));
}

/** The notes cited in lines [from, to) of `p`, which has no gap in it now. */
export function notesInLines(p: HTMLElement, lines: ParagraphLines, scale = 1): Array<{ id: string; line: number }> {
  const out: Array<{ id: string; line: number }> = [];
  const refs = Array.from(p.querySelectorAll<HTMLElement>("[data-footnote-id]"));
  if (refs.length === 0) return out;
  const top = p.getBoundingClientRect().top;
  for (const ref of refs) {
    const id = ref.dataset.footnoteId;
    if (!id || out.some((note) => note.id === id)) continue;
    const range = p.ownerDocument.createRange();
    range.selectNodeContents(ref);
    const box = range.getBoundingClientRect();
    if (box.height === 0) continue;
    const middle = ((box.top + box.bottom) / 2 - top) / scale;
    let line = 0;
    for (let i = 1; i < lines.count; i++) if (Math.abs(lines.middles[i] - middle) < Math.abs(lines.middles[line] - middle)) line = i;
    out.push({ id, line });
  }
  return out;
}

/** How much taller the lines of `p` are without a zoom than as `lines` has them; 1 when they are not all of one height. */
function unzoomedRatio(p: HTMLElement, lines: ParagraphLines): number {
  const height = Math.floor(parseFloat(p.ownerDocument.defaultView!.getComputedStyle(p).lineHeight) * 64) / 64;
  const ratio = height / (lines.height / lines.count);
  return Math.abs(ratio - 1) < 0.004 ? ratio : 1;
}

/** Whether a paragraph's own rules let it break across pages. */
const mayBreak = (p: HTMLElement): boolean =>
  p.dataset.keepLines !== "true" && p.dataset.keepWithNext !== "true" && p.dataset.pageBreakBefore !== "true";

/** Whether the text of page `next` simply goes on from that of the page before, whose last block is `last`. */
function goesOn(next: HTMLElement | undefined, last: HTMLElement): boolean {
  if (!next || next.dataset.sectionFiller === "true" || !(Number(next.dataset.pageInSection) > 1)
    || last.hasAttribute("data-docx-page-break-after")) return false;
  const content = contentOf(next);
  if (!content || content.querySelector(EXCLUSIONS)) return false;
  return blocksOf(content)[0]?.dataset.pageBreakBefore !== "true";
}

/** Whether lines of this page run beside something floated. */
function hasFloats(content: HTMLElement): boolean {
  if (content.querySelector(EXCLUSIONS) || content.querySelector("[data-docx-drop-cap]")) return true;
  const view = content.ownerDocument.defaultView;
  for (const img of Array.from(content.querySelectorAll<HTMLElement>("img"))) {
    for (let el: HTMLElement | null = img; el && el !== content; el = el.parentElement) {
      if (view && view.getComputedStyle(el).float !== "none") return true;
    }
  }
  return false;
}

/**
 * Keep the paragraphs that run on across pages in step with an edit: `dirty` has the pages it changed (null: every
 * page). A paragraph that now reaches past its page's text area runs on to the next page, one that no longer does stops
 * running on, and what stands after a paragraph that runs on goes to the page it ends on. Each change can push the next
 * page's last paragraph on in turn; that goes on as far as it shows (`host.near`), or as pages run on anyway.
 */
export function syncPageSplits(root: HTMLElement, dirty: ReadonlySet<HTMLElement> | null, host: PageSplitHost): PageSplitSync {
  const pages = pagesOf(root);
  const out: PageSplitSync = { unsettled: -1, pending: -1, changed: false };
  const unsettled = (i: number): void => { if (out.unsettled < 0 || i < out.unsettled) out.unsettled = i; };
  const due = new Set<number>();
  pages.forEach((page, i) => { if (!dirty || dirty.has(page)) due.add(i); });
  const started = new Set(due);

  const remove = (rests: readonly HTMLElement[]): void => {
    for (const rest of rests) {
      const page = pageOf(rest), at = page ? pages.indexOf(page) : -1;
      rest.remove();
      const content = page ? contentOf(page) : null;
      const first = content ? blocksOf(content)[0] : undefined;
      if (at < 0) continue;
      if (first) dropTopSpace(page!, first);
      else unsettled(Math.max(0, at - 1));    // (a page with nothing on it: it goes when the pages are laid out again)
      due.add(at);
    }
  };

  const syncPage = (i: number): void => {
    const page = pages[i], content = contentOf(page);
    if (!content) return;
    const blocks = blocksOf(content);
    const last = blocks[blocks.length - 1];
    const next = pages[i + 1] as HTMLElement | undefined;
    if (!last) return;
    if (isRest(last)) {
      // (one paragraph fills this page: the page it starts on sees to it)
      const owner = splitParagraphOf(root, last);
      const from = owner ? pages.indexOf(pageOf(owner)!) : -1;
      if (from < 0) { out.changed = true; remove([last]); }
      else if (from < i && !started.has(from)) { started.add(from); syncPage(from); }
      return;
    }
    const scale = scaleOf(page);
    const area = content.getBoundingClientRect();
    const old = blocks.find((block) => block.hasAttribute(PAGE_SPLIT_ATTRIBUTE)) ?? null;
    const above = next ? pageSplitRestOn(next) : null;
    // (boxes whose paragraph is gone, or is not the one on this page)
    const stray = above !== null && above.getAttribute(PAGE_SPLIT_REST_ATTRIBUTE) !== old?.getAttribute(PAGE_SPLIT_ATTRIBUTE);
    const box = last.getBoundingClientRect();
    if (old === last && !stray) {
      const split = placed.get(old);
      const rests = split ? restsAfter(pages, i, old.getAttribute(PAGE_SPLIT_ATTRIBUTE)!) : [];
      const near = (a: number, b: number, by = 3): boolean => Math.abs(a - b) < by;
      if (split && rests.length === split.rests.length && rests.every((rest, k) => near(parseFloat(rest.style.height), split.rests[k], 0.5))
        && near(box.height / scale, split.height) && near((box.top - area.top) / scale, split.offset) && near(area.height / scale, split.area)) {
        const starts = rests.map((rest) => (rest.getBoundingClientRect().top - box.top) / scale);
        if (starts.some((start, k) => !near(start, split.starts[k], 0.25))) {
          setSplit(old, old.getAttribute(PAGE_SPLIT_ATTRIBUTE)!, split.breaks, starts, split.natural / Math.max(1, split.breaks.length));
          const height = starts[starts.length - 1] + split.natural - split.breaks[split.breaks.length - 1].top;
          placed.set(old, { ...split, starts, height });
        }
        if (notesStand(old, rests)) return;
      }
    } else if (!old && !stray && box.bottom <= area.bottom + 2) {
      // (a last line that ends by its text height alone has its paragraph's height set; more text makes it taller)
      if (!/word-text-height/.test(last.style.height)
        || last.scrollHeight <= last.clientHeight + trailingLeadingPx(last) + 3) return;
    }

    // Lay the page out without the gap, and see which block no longer fits it.
    out.changed = true;
    const id = old?.getAttribute(PAGE_SPLIT_ATTRIBUTE) ?? null;
    const rests = restsAfter(pages, i, (stray ? above!.getAttribute(PAGE_SPLIT_REST_ATTRIBUTE) : id) ?? "");
    const heights = new Map(rests.map((rest) => [rest, parseFloat(rest.style.height)]));
    const notesWere = [old, ...rests].map((part) => part?.getAttribute(PAGE_SPLIT_NOTES_ATTRIBUTE) ?? "").join("|");
    for (const block of blocks) {
      if (block.hasAttribute(PAGE_SPLIT_ATTRIBUTE)) clearGap(block);
      if (/word-text-height/.test(block.style.height)) block.style.removeProperty("height");
    }
    let over = blocks.length;
    while (over > 0 && blocks[over - 1].getBoundingClientRect().bottom > area.bottom + 2) over--;
    const p = blocks[over] as HTMLElement | undefined;
    const follow = blocks.slice(over + 1);
    const leading = p && PARAGRAPH.test(p.tagName) ? trailingLeadingPx(p) : 0;
    if (!p) {
      remove(rests);
      return;
    }
    const whole = p.getBoundingClientRect();
    if (follow.length === 0 && leading > 0 && whole.bottom - leading * scale <= area.bottom + 1) {
      endByText(p, whole.height / scale - leading);
      remove(rests);
      return;
    }
    if (isRest(p)) {
      // (the rest of a paragraph is more than this page holds beside what follows it: the page it begins on sees to it)
      const owner = splitParagraphOf(root, p);
      remove(rests);
      unsettled(owner ? Math.max(0, pages.indexOf(pageOf(owner)!)) : i);
      return;
    }
    const possible = canSplitParagraph(p) && (isRest(pageStart(next)) || goesOn(next, last)) && (p === old || !hasFloats(content));
    const lines = possible ? paragraphLines(p, scale) : null;
    if (!lines) {
      remove(rests);
      unsettled(i);
      return;
    }
    const widowControl = p.dataset.widowControl !== "false";
    // As the paginator measured them, unzoomed: the browser cuts each line's height down to 1/64 pixel of the screen, so
    // zoomed lines are a trace shorter or taller, enough over a page to take in a line too many.
    const taller = unzoomedRatio(p, lines);
    const room = area.height / scale / taller - (whole.top - area.top) / scale + 0.1;
    // (a paragraph that keeps its lines together, or stays with the next one, still breaks when it is alone on its page)
    const breaksHere = p === old || over === 0 || mayBreak(p);
    let line = breaksHere ? pageBreakLine(lines, 0, room, leading, widowControl) : null;
    if (line === null) {
      // It has to move whole, or with fewer lines than it may leave: that is a lay-out of the pages. Until then nothing
      // is cut off: the lines that do not fit, or all of them, already show on the next page.
      line = breaksHere ? pageBreakLine(lines, 0, room, leading, false) ?? 0 : 0;
      unsettled(i);
    }
    const notes = notesInLines(p, lines, scale);
    const notesOf = (from: number, to: number): string =>
      notes.filter((note) => note.line >= from && note.line < to).map((note) => note.id).join(" ");
    const notesNow = [notesOf(0, line)];

    const own = p === old && id ? id : newPageSplitId();
    const breaks: PageBreak[] = [], used: HTMLElement[] = [];
    let at = i;
    for (let from: number | null = line; from !== null;) {
      at++;
      const onto = pages[at], ontoContent = contentOf(onto)!;
      const first = blocksOf(ontoContent)[0] as HTMLElement | undefined;
      let rest: HTMLElement;
      if (first && isRest(first)) {
        rest = first;
        const k = rests.indexOf(rest);
        if (k >= 0) rests.splice(k, 1);
        rest.setAttribute(PAGE_SPLIT_REST_ATTRIBUTE, own);
        rest.setAttribute(FROM_ATTRIBUTE, String(from));
        if (p.dataset.anchor) rest.setAttribute(PAGE_SPLIT_OF_ATTRIBUTE, p.dataset.anchor);
      } else {
        rest = createPageSplitRest(root.ownerDocument, { id: own, of: p.dataset.anchor ?? null, from, height: 0, marginBottom: "0",
          section: p.dataset.paginationSection, widowControl: p.dataset.widowControl });
        const group = ontoContent.firstElementChild;
        if (group?.hasAttribute(PAGE_SECTION_GROUP_ATTRIBUTE) && p.parentElement?.hasAttribute(PAGE_SECTION_GROUP_ATTRIBUTE)) group.prepend(rest);
        else ontoContent.prepend(rest);
        restoreTopSpace(first);
        due.add(at);
      }
      rest.style.marginBottom = root.ownerDocument.defaultView!.getComputedStyle(p).marginBottom;
      used.push(rest);
      const begins = lines.top(from);
      breaks.push({ line: from, top: Number.isNaN(begins) ? lines.middles[from] : begins, middle: lines.middles[from] });
      const left = lines.height - breaks[breaks.length - 1].top;
      const holds = ontoContent.getBoundingClientRect().height / scaleOf(onto);
      const others = blocksOf(ontoContent).filter((block) => block !== rest);
      const tall = left - leading > holds + 0.5;
      // (more than this page holds: it goes on on the next one, and what stood after it here with it)
      const cut: number | null = tall && (isRest(pageStart(pages[at + 1])) || goesOn(pages[at + 1], others[others.length - 1] ?? p))
        ? pageBreakLine(lines, from, holds / taller + 0.1, leading, widowControl) : null;
      if (tall && cut === null) unsettled(i);
      if (cut !== null) follow.push(...others);
      const full = cut !== null ? lines.top(cut) - breaks[breaks.length - 1].top : left;
      // (the last line on its page fits by its text height; see `trailingLeadingPx`)
      const height = full > holds && (cut !== null || (others.length === 0 && follow.length === 0)) ? full - leading : full;
      if (!(Math.abs((heights.get(rest) ?? -1) - height) < 0.25)) due.add(at);
      rest.style.height = px(height);
      const cited = notesOf(from, cut ?? lines.count);
      rest.setAttribute(PAGE_SPLIT_NOTES_ATTRIBUTE, cited);
      notesNow.push(cited);
      from = cut;
    }
    if ((notes.length > 0 && notesNow.join("|") !== notesWere)
      || follow.some((block) => tiedToPage(block) || block.parentElement !== p.parentElement)) unsettled(i);
    remove(rests);
    if (follow.length > 0) {
      host.keepCaret(() => { used[used.length - 1].after(...follow); });
      due.add(at);
    }
    const top = p.getBoundingClientRect().top;
    const starts = used.map((rest) => (rest.getBoundingClientRect().top - top) / scale);
    if (!setSplit(p, own, breaks, starts, lines.height / lines.count)) {
      clearGap(p);
      remove(used);
      unsettled(i);
      return;
    }
    p.setAttribute(PAGE_SPLIT_NOTES_ATTRIBUTE, notesNow[0]);
    placed.set(p, { offset: (top - area.top) / scale, area: area.height / scale, starts, breaks, natural: lines.height,
      rests: used.map((rest) => parseFloat(rest.style.height)),
      height: starts[starts.length - 1] + lines.height - breaks[breaks.length - 1].top });
  };

  for (let i = 0; i < pages.length; i++) {
    if (!due.has(i)) continue;
    // A page further on that no paragraph runs on from can wait; one a paragraph runs on from shows a wrong gap until
    // it is seen to.
    if (!started.has(i) && !host.near(pages[i]) && !pages[i].hasAttribute(PAGE_ATTRIBUTE)) {
      if (out.pending < 0) out.pending = i;
      continue;
    }
    started.add(i);
    syncPage(i);
  }
  if (out.changed) markSplitPages(root, pages);
  return out;
}

/** A page's first body block. */
function pageStart(page: HTMLElement | undefined): HTMLElement | null {
  const content = page ? contentOf(page) : null;
  return content ? blocksOf(content)[0] ?? null : null;
}

/** The pages of `root` whose last paragraph runs on to the next. */
export function pagesWithSplits(root: HTMLElement): Set<HTMLElement> {
  return new Set(pagesOf(root).filter((page) => page.hasAttribute(PAGE_ATTRIBUTE)));
}

/** Whether any paragraph under `root` runs on across pages. */
export function hasPageSplits(root: ParentNode): boolean {
  return root.querySelector(`[${PAGE_SPLIT_ATTRIBUTE}]`) !== null;
}
