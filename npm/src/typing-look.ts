import type { FormatOp, RunFormattingInfo } from "./types.js";
import { HIGHLIGHT_COLORS } from "./ribbon-chrome.js";

/**
 * (dAHKxodus fork) Formatting chosen with nothing selected, as Word has it (`formatAtCaret: "typing"`): it waits at the
 * caret for what is typed next, and goes when the caret goes elsewhere.
 */
export interface TypingLook {
  /** The paragraph's `data-anchor`. */
  unid: string;
  /** Where in its text the look was chosen: as the page shows it, and as the session holds it. */
  at: number;
  start: number;
  /** How long the page's text was then. */
  length: number;
  op: FormatOp;
}

/** What turns text with the effective formatting `from` into text with that of `to`, or null when they are the same. */
export function lookDifference(to: RunFormattingInfo, from: RunFormattingInfo): FormatOp | null {
  const op: FormatOp = {};
  for (const key of ["bold", "italic", "underline", "strike", "caps", "smallCaps"] as const) if (!!to[key] !== !!from[key]) op[key] = !!to[key];
  if (to.fontSizePts && to.fontSizePts !== from.fontSizePts) op.fontSizePts = to.fontSizePts;
  if (to.fontFamily && to.fontFamily !== from.fontFamily) op.fontFamily = to.fontFamily;
  if ((to.color ?? "auto") !== (from.color ?? "auto")) op.color = to.color ?? "auto";
  if ((to.highlight ?? "none") !== (from.highlight ?? "none")) op.highlight = to.highlight ?? "none";
  if ((to.vertAlign ?? "baseline") !== (from.vertAlign ?? "baseline")) op.vertAlign = to.vertAlign === "baseline" ? "" : to.vertAlign ?? "";
  return Object.keys(op).length > 0 ? op : null;
}

/** Show `el`, a run of its own, in the look `op` beside `beside`, until its text is stored and the document draws it. */
export function showLook(el: HTMLElement, op: FormatOp, beside: HTMLElement): void {
  const style = el.style, now = getComputedStyle(beside);
  if (op.bold !== undefined) style.fontWeight = op.bold ? "bold" : "normal";
  if (op.italic !== undefined) style.fontStyle = op.italic ? "italic" : "normal";
  if (op.underline !== undefined || op.strike !== undefined) {
    const on = (set: boolean | undefined, line: string) => (set ?? now.textDecorationLine.includes(line)) ? [line] : [];
    style.textDecoration = [...on(op.underline, "underline"), ...on(op.strike, "line-through")].join(" ") || "none";
  }
  if (op.fontFamily) style.fontFamily = `"${op.fontFamily.replace(/"/g, "")}"`;
  // (raised or lowered text: at the size and the height the converter draws it, `ScriptElement`, and the line no taller)
  const around = beside.closest<HTMLElement>("sup, sub"), was = around?.tagName.toLowerCase() ?? "";
  const script = op.vertAlign === undefined ? was : /^su[pb]/.exec(op.vertAlign)?.[0] ?? "";
  if (op.fontSizePts || script !== was) {
    const before = parseFloat(getComputedStyle(around?.parentElement ?? beside).fontSize), size = op.fontSizePts ? op.fontSizePts * 4 / 3 : before;
    const raise = (of: string, size: number) => (of === "sup" ? 0.5308 : of === "sub" ? -0.1308 : 0) * 0.65 * size;
    style.fontSize = `${size * (script ? 0.65 : 1)}px`;
    if (script || was) style.verticalAlign = `${raise(script, size) - raise(was, before)}px`;
    if (script && !was) [style.lineHeight, style.top] = ["0", now.top];
  }
  if (op.color) style.color = op.color === "auto" ? "#000" : `#${op.color.replace(/^#/, "")}`;
  if (op.highlight !== undefined) style.backgroundColor = HIGHLIGHT_COLORS.find(({ value }) => value === op.highlight)?.css ?? "transparent";
  if (op.caps !== undefined) style.textTransform = op.caps ? "uppercase" : "none";
  if (op.smallCaps !== undefined) style.fontVariantCaps = op.smallCaps ? "small-caps" : "normal";
}
