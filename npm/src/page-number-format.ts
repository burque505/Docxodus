/**
 * Rendering a page number in an OOXML number format — the browser-side counterpart of the .NET
 * `NumberFormats.Render`, used by the paginator to fill in `[data-field]` page-number markers.
 *
 * Two vocabularies reach this module and both are handled here so callers never have to know which
 * one they hold:
 *
 * - `ST_NumberFormat` tokens (`"lowerRoman"`, …), from a section's `w:pgNumType/@w:fmt` —
 *   stamped on the section wrapper as `data-page-num-fmt`.
 * - Field `\*` general-formatting switch arguments (`"roman"`, `"ROMAN"`, `"alphabetic"`,
 *   `"ALPHABETIC"`, `"Arabic"`), from a field's own instruction — stamped as `data-field-format`.
 *   Case is load-bearing: `roman` is `i, ii, iii` and `ROMAN` is `I, II, III`.
 *
 * An unrecognized token renders as decimal, matching how Word treats a format it does not
 * implement — a page number that reads "12" is wrong in style; one that reads "" is a hole.
 */

/** Formats this module renders. Anything else falls back to decimal. */
type Renderer = (value: number) => string;

const ROMAN_ONES = ["", "i", "ii", "iii", "iv", "v", "vi", "vii", "viii", "ix"];
const ROMAN_TENS = ["", "x", "xx", "xxx", "xl", "l", "lx", "lxx", "lxxx", "xc"];
const ROMAN_HUNDREDS = ["", "c", "cc", "ccc", "cd", "d", "dc", "dcc", "dccc", "cm"];
const ROMAN_THOUSANDS = ["", "m", "mm", "mmm"];

function toRoman(value: number): string {
  // Word renders anything outside the classical range as a plain number rather than nothing.
  if (value <= 0 || value >= 4000) return String(value);
  return (
    ROMAN_THOUSANDS[Math.floor(value / 1000)] +
    ROMAN_HUNDREDS[Math.floor((value % 1000) / 100)] +
    ROMAN_TENS[Math.floor((value % 100) / 10)] +
    ROMAN_ONES[value % 10]
  );
}

/** `1 → a`, `26 → z`, `27 → aa` — Word repeats the letter rather than carrying like a base-26 number. */
function toLetter(value: number): string {
  if (value <= 0) return String(value);
  const wrapped = value % 780 === 0 ? 780 : value % 780;
  const repeats = Math.floor((wrapped - 1) / 26) + 1;
  return "abcdefghijklmnopqrstuvwxyz".charAt((wrapped - 1) % 26).repeat(repeats);
}

const RENDERERS: Record<string, Renderer> = {
  // ST_NumberFormat tokens (w:pgNumType/@w:fmt, w:numFmt).
  decimal: (v) => String(v),
  lowerRoman: toRoman,
  upperRoman: (v) => toRoman(v).toUpperCase(),
  lowerLetter: toLetter,
  upperLetter: (v) => toLetter(v).toUpperCase(),
  // Field `\*` general-formatting switch arguments.
  Arabic: (v) => String(v),
  roman: toRoman,
  ROMAN: (v) => toRoman(v).toUpperCase(),
  alphabetic: toLetter,
  ALPHABETIC: (v) => toLetter(v).toUpperCase(),
};

/**
 * Render `value` in `format`. `format` may be an `ST_NumberFormat` token or a `\*` switch argument;
 * an absent or unrecognized one renders as decimal.
 */
export function formatPageNumber(value: number, format?: string | null): string {
  const renderer = format ? RENDERERS[format] : undefined;
  return (renderer ?? RENDERERS.decimal)(value);
}

/**
 * Show `text` as the result of a PAGE / NUMPAGES marker (`[data-field]`), keeping what the marker holds: the field
 * result's runs, each a span of its own size, font and colour. Writing the marker's textContent dropped them, so the
 * number showed in the paragraph's size whatever its run said, and a line laid out for the run's size could overflow.
 * The text goes into the first text the marker holds, any other text is emptied.
 */
export function setFieldShownText(marker: HTMLElement, text: string): void {
  const walker = marker.ownerDocument.createTreeWalker(marker, 4 /* NodeFilter.SHOW_TEXT */);
  const texts: Text[] = [];
  for (let node = walker.nextNode(); node; node = walker.nextNode()) texts.push(node as Text);
  const first = texts.find((node) => node.data.length > 0) ?? texts[0];
  if (!first) { marker.textContent = text; return; }
  if (first.data !== text) first.data = text;
  for (const node of texts) if (node !== first && node.data) node.data = "";
}

/** {@link keepTabbedTextOnItsLine} for the paragraphs that hold these page-number markers. */
export function keepPageNumbersOnTheirLine(markers: Iterable<HTMLElement>): void {
  const paragraphs = new Set<HTMLElement>();
  for (const marker of markers) {
    if (marker.dataset.field !== "PAGE" && marker.dataset.field !== "NUMPAGES") continue;
    const paragraph = marker.closest<HTMLElement>("p");
    if (paragraph) paragraphs.add(paragraph);
  }
  keepTabbedTextOnItsLine(paragraphs);
}

/** A paragraph's element: a heading is one too. */
const PARAGRAPH_SELECTOR = "p, h1, h2, h3, h4, h5, h6";

/** (dAHKxodus fork) The paragraphs of `root`, itself among them, that have a right or centre tab. */
export function alignedTabParagraphs(root: ParentNode): Set<HTMLElement> {
  const paragraphs = new Set<HTMLElement>();
  for (const tab of Array.from(root.querySelectorAll<HTMLElement>('[data-docx-tab="right"], [data-docx-tab="center"]'))) {
    const paragraph = tab.closest<HTMLElement>(PARAGRAPH_SELECTOR);
    if (paragraph) paragraphs.add(paragraph);
  }
  return paragraphs;
}

/** The paragraphs of the headers and footers in `root` that have tabs. */
export function tabbedStoryParagraphs(root: ParentNode, within = ""): Set<HTMLElement> {
  const paragraphs = new Set<HTMLElement>();
  for (const tab of Array.from(root.querySelectorAll<HTMLElement>(`${within}[data-docx-tab]`))) {
    const paragraph = tab.closest<HTMLElement>(PARAGRAPH_SELECTOR);
    if (paragraph) paragraphs.add(paragraph);
  }
  return paragraphs;
}

/** Where the last of the text after a tab ends, against the tab: `out` when it is not whole on the tab's line. */
function endAfterTab(tab: HTMLElement, last: Range, edge: number): { out: boolean; right: number } | null {
  const rects = last.getClientRects();
  const end = rects[rects.length - 1];
  if (!end || !(end.height > 0)) return null;
  const at = tab.getBoundingClientRect();
  return { out: end.top >= at.bottom + 1 || end.left < at.right - 1 || end.right > edge, right: end.right };
}

/**
 * Text after a right or centre tab stays on the tab's line. The converter sizes the tab from its
 * own font measure, and a browser that draws the text or rounds the line a hair wider than that wraps the text, or its
 * last word, to the start of the next line ("Name, tab, tab, 1" in a footer: the 1 at the left under the name; "Page 1
 * of 3": the 3). Word never wraps there: the text after a right tab ends on the stop. A tab whose text ran off the line
 * gives back what it overran by, as this browser measures it, with half a pixel to spare; text too long for the line
 * even with no tab at all wraps as it did. The paginator runs it after fitPageNumberTabs (which fits only numbers that
 * changed), and on a story before it measures its height; the header and footer editor on the story it draws.
 * (dAHKxodus fork) Body text does so too ("Alder Creek LLC, tab, tab, Maple Harbor LLC" in a signature block put LLC on
 * a line of its own): the paginator runs it before it measures the body, the editor on a paragraph it draws or that is
 * typed in.
 */
export function keepTabbedTextOnItsLine(paragraphs: Iterable<HTMLElement>): void {
  // (`part`: the element whose width gives way, and `closed` its width with no tab at all)
  const wide: Array<{ part: HTMLElement; closed: number; tab: HTMLElement; last: Range; edge: number; screenWidth: number; cssWidth: number; inline: string; priority: string }> = [];
  for (const paragraph of paragraphs) {
    const view = paragraph.ownerDocument.defaultView;
    if (!view) continue;
    // (every line's last tab: a paragraph may hold several, "NDA{PAGE}<tab><tab>{PAGE}", and more than one line)
    const marks = Array.from(paragraph.querySelectorAll<HTMLElement>("[data-docx-tab], br")).filter((m) => m.closest(PARAGRAPH_SELECTOR) === paragraph);
    const tabs = marks.filter((m, i) => m.tagName !== "BR" && (i + 1 === marks.length || marks[i + 1].tagName === "BR")
      && (m.dataset.docxTab === "right" || m.dataset.docxTab === "center"));
    if (tabs.length === 0) continue;
    const style = view.getComputedStyle(paragraph);
    if (style.direction === "rtl") continue;
    const box = paragraph.getBoundingClientRect();
    if (!(box.width > 0) || !(paragraph.offsetWidth > 0)) continue;
    const edge = box.right - ((parseFloat(style.paddingRight) || 0) + (parseFloat(style.borderRightWidth) || 0)) * box.width / paragraph.offsetWidth;
    for (const tab of tabs) {
      const last = lastTextAfter(tab, marks[marks.indexOf(tab) + 1] ?? null, paragraph, view);
      if (!last || !endAfterTab(tab, last, edge)?.out) continue;
      // A tab that fills the rest of a flex wrapper shrinks by itself when the text after it is in the wrapper too. When
      // only the text before it is, the wrapper's width is what pushes the text after it off the line.
      const fills = (el: HTMLElement) => el.style.width.endsWith("%") || view.getComputedStyle(el).width.endsWith("%");
      let part: HTMLElement | null = tab;
      while (part && part !== paragraph && (part !== tab ? !/(pt|px)$/.test(part.style.width) : fills(tab))) part = part.parentElement;
      if (!part || part === paragraph || (part !== tab && part.contains(last.startContainer))) continue;
      const cssWidth = parseFloat(view.getComputedStyle(part).width), screenWidth = part.getBoundingClientRect().width;
      if (!(screenWidth > 0) || !(cssWidth > 0)) continue;
      const closed = part === tab ? 0 : Math.max(0, cssWidth - tab.getBoundingClientRect().width * cssWidth / screenWidth);
      wide.push({ part, closed, tab, last, edge, screenWidth, cssWidth,
        inline: part.style.getPropertyValue("width"), priority: part.style.getPropertyPriority("width") });
    }
  }
  if (wide.length === 0) return;
  // How long the text is on one line: read with the tabs closed, all at once (one layout for every page's).
  for (const { part, closed } of wide) part.style.setProperty("width", `${closed}px`, "important");
  const by = wide.map(({ part, tab, last, edge, screenWidth }) => {
    const end = endAfterTab(tab, last, edge);
    return end && !end.out ? end.right + screenWidth - part.getBoundingClientRect().width - edge : 0;
  });
  wide.forEach(({ part, closed, screenWidth, cssWidth, inline, priority }, i) => {
    const width = cssWidth - (by[i] + 0.5) * cssWidth / screenWidth;
    if (by[i] > 0 && width >= closed) part.style.setProperty("width", `${width}px`, "important");
    else if (inline) part.style.setProperty("width", inline, priority);
    else part.style.removeProperty("width");
  });
}

/** The last text between `tab` and `until` (the paragraph's end when null) that stands in the line, or null. */
function lastTextAfter(tab: HTMLElement, until: HTMLElement | null, paragraph: HTMLElement, view: Window): Range | null {
  const walker = paragraph.ownerDocument.createTreeWalker(paragraph, 4 /* NodeFilter.SHOW_TEXT */);
  let last: Text | null = null;
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    if (until && until.compareDocumentPosition(node) & 4 /* DOCUMENT_POSITION_FOLLOWING */) break;
    if (!(tab.compareDocumentPosition(node) & 4) || tab.contains(node) || !node.data.trim()) continue;
    let inLine = true;
    for (let el = node.parentElement; el && el !== paragraph && inLine; el = el.parentElement) {
      const position = view.getComputedStyle(el).position;
      inLine = position !== "absolute" && position !== "fixed" && !el.matches(PARAGRAPH_SELECTOR);
    }
    if (inLine) last = node;
  }
  if (!last) return null;
  const range = paragraph.ownerDocument.createRange();
  range.setStart(last, last.data.length - last.data.trimStart().length);
  range.setEnd(last, last.data.trimEnd().length);
  return range;
}
