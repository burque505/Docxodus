/**
 * (dAHKxodus fork) Show/Hide ¶ in a paragraph whose last line is empty: an empty paragraph, or one that ends in a line break.
 *
 * Such a line stands only by the `<br>` the browser holds the caret with. The mark is the paragraph's `::after`, which takes
 * no room in a line, but anything after that `<br>` in an editable element is given a line of its own: the paragraph was a
 * line taller with the marks shown, and its mark stood on that line. So there the mark is drawn before the `<br>`, by the
 * element that holds it. A `<br>` with nothing of its own around it gets a plain `<span>`, which counts in no offset.
 */

const BLOCKS = '[data-anchor][contenteditable="true"]';
/** On the paragraph: its `::after` draws nothing. */
const MOVED = "data-docx-mark-moved";
/** On the element whose `::before` draws the mark. */
const HOLDER = "data-docx-mark-holder";

export const END_MARKS_CSS = `
.docx-show-marks [${MOVED}][contenteditable="true"]::after { content: none !important; }
.docx-show-marks [data-anchor][contenteditable="true"]:not([data-docx-mark-fit]) { --docx-mark-label: initial; }
.docx-show-marks [${MOVED}] [${HOLDER}]::before {
  content: var(--docx-mark-label, "¶"); position: absolute; color: #4a7fc1; font-weight: normal; font-style: normal;
  text-decoration: none; pointer-events: none; user-select: none; padding-left: 1px; text-indent: 0;
}
.docx-show-marks .page-box [${MOVED}][data-docx-mark-fit] [${HOLDER}]::before {
  white-space: nowrap; font: 11px/1.4 system-ui, sans-serif; padding-left: var(--docx-mark-pad, 0px);
  max-width: var(--docx-mark-max, none); overflow: hidden;
}
.docx-show-marks .page-box [${MOVED}][data-section-break-moved] [${HOLDER}]::before,
.docx-show-marks [${MOVED}][data-docx-drop-cap] [${HOLDER}]::before { content: none; }
`;

/** The `<br>` that holds the caret on the empty last line of `block`, or null: the last thing in it, and no line break of
 *  the document's. */
function endBreak(block: Element): Element | null {
  let last: Node | null = block.lastChild;
  while (last && last.nodeType === 1 && (last as Element).tagName !== "BR") last = last.lastChild;
  const br = last?.nodeType === 1 ? last as Element : null;
  return br && !br.hasAttribute("data-docx-break") && br.closest('[contenteditable]') === block ? br : null;
}

/** The element whose first content `br` is, given one when it has none (`made` hears of it). */
function holderOf(block: Element, br: Element, made: (block: Element, holder: Element) => void): Element {
  const parent = br.parentElement!;
  let before = br.previousSibling;
  while (before?.nodeType === 3 && !(before as Text).data) before = before.previousSibling;
  if (parent !== block && !before) return parent;
  const holder = br.ownerDocument.createElement("span"), selection = br.ownerDocument.defaultView?.getSelection();
  const [anchor, focus] = [selection?.anchorNode === br, selection?.focusNode === br];
  // (as in a run, a space typed in it stays one: elsewhere the browser writes a no-break space)
  holder.style.whiteSpace = "pre-wrap";
  made(block, holder);
  br.before(holder);
  holder.append(br);
  // (a caret in the `<br>` itself was put after the span)
  if (selection?.anchorNode && selection.focusNode && (anchor || focus)) {
    selection.setBaseAndExtent(anchor ? holder : selection.anchorNode, anchor ? 0 : selection.anchorOffset,
      focus ? holder : selection.focusNode, focus ? 0 : selection.focusOffset);
  }
  return holder;
}

function place(block: Element, made: (block: Element, holder: Element) => void): void {
  const br = endBreak(block), holder = br && holderOf(block, br, made);
  if (!holder && !block.hasAttribute(MOVED)) return;
  for (const old of Array.from(block.querySelectorAll(`[${HOLDER}]`)))
    if (old !== holder && old.closest(BLOCKS) === block) old.removeAttribute(HOLDER);
  if (holder && !holder.hasAttribute(HOLDER)) holder.setAttribute(HOLDER, "");
  if (block.hasAttribute(MOVED) !== !!holder) block.toggleAttribute(MOVED, !!holder);
}

/** Keeps those marks in place while Show/Hide ¶ is on, whatever changes the paragraphs of its container. */
export class EndMarks {
  private readonly observer = new MutationObserver((records) => this.follow(records));
  private container: Element | null = null;

  /** `made` hears of each `<span>` put in a paragraph. */
  constructor(private readonly made: (block: Element, holder: Element) => void) {}

  /** Draws the marks in `container` from now on. */
  watch(container: Element): void {
    this.stop();
    this.container = container;
    container.querySelectorAll(BLOCKS).forEach((block) => place(block, this.made));
    this.observer.observe(container, { childList: true, characterData: true, subtree: true, attributes: true, attributeFilter: ["contenteditable"] });
  }

  /** Puts them in place now, where the paragraphs just changed are about to be measured. */
  update(): void {
    if (this.container) this.follow(this.observer.takeRecords());
  }

  stop(): void {
    this.observer.disconnect();
    for (const name of [MOVED, HOLDER]) this.container?.querySelectorAll(`[${name}]`).forEach((el) => el.removeAttribute(name));
    this.container = null;
  }

  private follow(records: MutationRecord[]): void {
    const blocks = new Set<Element>();
    for (const { target, addedNodes } of records) {
      const block = (target.nodeType === 1 ? target as Element : target.parentElement)?.closest(BLOCKS);
      if (block) blocks.add(block);
      for (const node of Array.from(addedNodes)) {
        if (node.nodeType === 1 && node.isConnected) (node as Element).querySelectorAll(BLOCKS).forEach((el) => blocks.add(el));
      }
    }
    blocks.forEach((block) => { if (block.isConnected) place(block, this.made); });
  }
}
