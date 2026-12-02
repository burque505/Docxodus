/**
 * The words Word prints with All Markup, for a host that prints them in another language
 * (`markupTexts`): a table keyed by Word's English, with {0}-style placeholders. A text without an
 * entry stays English.
 *
 * Some are written here (the balloons' labels, the comment appendix's headings); the rest by the
 * .NET converter (`MarkupTexts.cs`: a formatting balloon's wording, the comment list's heading,
 * badge and dates), which gets the same table. `MARKUP_TEXTS` lists every key either side reads, so
 * a host can check its table against it.
 */
export type MarkupTexts = Readonly<Record<string, string>>;

/**
 * Keys that are settings rather than texts: `unit` ("cm" gives lengths in centimetres, otherwise
 * inches), `decimal` (the decimal separator, "." by default), `MMM d, yyyy` (the comment list's
 * .NET date pattern; month names stay English there, so a numeric one suits another language) and
 * `locale` (the BCP 47 locale of the dates in the comment appendix, "en-US" by default).
 */
export const MARKUP_TEXT_SETTINGS = ["unit", "decimal", "MMM d, yyyy", "locale"] as const;

/** Every key a markup table may hold: its settings and Word's English texts. */
export const MARKUP_TEXTS = [
  ...MARKUP_TEXT_SETTINGS,
  // Balloon labels and the comment appendix (this side).
  "Commented [{0}]:", "Formatted:", "Page {0}: [{1}] {2}",
  // The comment list (comments after the text).
  "Comments", "Resolved", "(empty comment)",
  // A formatting change's wording.
  "Formatted", "Formatted: {0}",
  "Font: {0}", "(Default) {0}", "(Asian) {0}", "{0} pt", "{0}\"", "{0} cm",
  "Bold", "Italic", "All caps", "Small caps", "Hidden", "Not {0}",
  "Superscript", "Subscript", "Not Superscript/ Subscript",
  "Font color: {0}", "No underline", "Double underline", "Underline",
  "Strikethrough", "Double strikethrough", "Highlight",
  "Left", "Centered", "Right", "Justified", "Distributed",
  "Indent: {0}", "Left: {0}", "Hanging: {0}", "First line: {0}", "Right: {0}",
  "Space {0}", "Before: {0}", "After: {0}",
  "Line spacing: {0}", "At least {0}", "Exactly {0}", "single", "1.5 lines", "Double", "Multiple {0} li",
  "No bullets or numbering", "Level: {0}", "Numbered + {0}", "Aligned at: {0} + Indent at: {1}", "Bulleted + {0} + {1}",
  "Numbered + {0} + Numbering Style: {1} + Start at: {2} + Alignment: {3} + {4}",
  "1, 2, 3, …", "a, b, c, …", "A, B, C, …", "i, ii, iii, …", "I, II, III, …",
  "Don't add space between paragraphs of the same style", "Add space between paragraphs of the same style",
  "Keep with next", "Don't keep with next", "Keep lines together", "Don't keep lines together",
  "Page break before", "No page break before",
  "Text 1", "Text 2", "Background 1", "Background 2", "Hyperlink", "Followed Hyperlink",
  "Accent {0}", "{0}, Darker {1}%", "{0}, Lighter {1}%",
  "Auto", "Black", "White", "Dark Red", "Red", "Orange", "Yellow", "Light Green", "Green",
  "Light Blue", "Blue", "Dark Blue", "Purple", "Custom Color(RGB({0},{1},{2}))",
] as const;

/** The text in the table's language, its {0}, {1}, ... replaced by `args`. */
export function markupText(texts: MarkupTexts | undefined, english: string, ...args: (string | number)[]): string {
  return (texts?.[english] ?? english).replace(/\{(\d+)\}/g, (whole, i: string) =>
    Number(i) < args.length ? String(args[Number(i)]) : whole);
}
