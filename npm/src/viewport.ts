/**
 * The document viewport — what a word processor calls the page view's zoom.
 *
 * The editor's continuous view used to have no page geometry at all: it injected the
 * converter's body into whatever box the host gave it, so the text column was the DEVICE's
 * width. Three things follow from that, and all three are wrong:
 *
 *  - Line breaking differs on every screen, and matches neither Word nor the editor's own
 *    paginated view of the same document.
 *  - A table authored at, say, 496pt cannot fit a 354pt phone column. A table box never
 *    shrinks below its content's minimum, so it overflows the sheet and is clipped by the
 *    window — the document visibly runs off the paper.
 *  - Enlarging a run's font size makes that minimum grow, so the overflow gets worse exactly
 *    when the user is editing.
 *
 * Word and LibreOffice hold the column at the section's authored width and ZOOM the page to
 * fit the window. This class does the same: it stamps each section wrapper with its own
 * `w:sectPr` geometry (content width + margins, so the section IS the sheet), then observes
 * the host and applies a fit-to-width zoom. Narrow screens get a smaller — never a reflowed —
 * page, so what the user sees is what the document says.
 */

import {
  applyZoom,
  fitScale,
  parseSectionDimensions,
  ptToPx,
  pxToPt,
  sectionWrappers,
} from "./page-geometry.js";

/**
 * How the continuous view sizes its text column.
 *
 * - `"section"` (default): the section's own content width, as Word lays it out. Fidelity.
 * - `"fluid"`: the host's width, the pre-geometry behavior. For embeds that want the document
 *   to reflow as ordinary web text and accept that line breaking will not match Word.
 */
export type ColumnWidth = "section" | "fluid";

export interface DocumentViewportOptions {
  /** Text-column sizing for the continuous view. Default `"section"`. */
  columnWidth?: ColumnWidth;
  /**
   * Scale the page down when it is wider than the host, the way a word processor's
   * fit-to-width zoom does. Default true. With it off, an oversized page simply overflows
   * (the host may scroll).
   */
  fitToWidth?: boolean;
  /** Author-pinned zoom, applied on top of fit-to-width (which never magnifies past it). Default 1. */
  scale?: number;
  /** Called after the zoom was applied: what was measured on screen before it no longer holds. */
  onZoom?: () => void;
}

/** What page width leaves beside the page: about a scrollbar's width (see fitScaleNow). */
const PAGE_WIDTH_SLACK_PX = 24;
/** What one page leaves above and below the page, so its edges show (see fitScaleNow). */
const PAGE_HEIGHT_SLACK_PX = 48;

export class DocumentViewport {
  private host: HTMLElement;
  private readonly options: Required<Omit<DocumentViewportOptions, "onZoom">>;
  private readonly onZoom?: () => void;
  private root: HTMLElement | null = null;
  /** Natural page size in points — the widest section's PAGE box, which is what must fit, and
   *  the tallest page (for one page). */
  private natural = { width: 0, height: 0 };
  private observer: ResizeObserver | null = null;
  /** Page width (fitPageWidth) or one page (fitOnePage): the zoom follows the host's size,
   *  larger or smaller; "none" while a zoom is pinned (setScale). */
  private fit: "none" | "width" | "page" = "none";
  /** The zoom refresh last applied, and the host width it last measured (0: none yet). */
  private applied: number | null = null;
  private measuredWidth = 0;
  /** After adoptHost, until the ResizeObserver's first callback: the zoom applied stands, so
   *  nothing reads the host's width while the adopted document still needs laying out. */
  private measurePending = false;

  constructor(host: HTMLElement, options: DocumentViewportOptions = {}) {
    this.host = host;
    this.options = {
      columnWidth: options.columnWidth ?? "section",
      fitToWidth: options.fitToWidth ?? true,
      scale: options.scale ?? 1,
    };
    this.onZoom = options.onZoom;
  }

  /** Retarget the mounted document to an equivalent host after its DOM is adopted. */
  adoptHost(host: HTMLElement): void {
    if (host === this.host) return;
    this.observer?.disconnect();
    this.observer = null;
    this.host.style.removeProperty("--docx-sheet-width");
    this.host = host;
    // The host is equivalent (the same width), so the zoom applied stands: reading the width now
    // would force a layout of the whole adopted document, which the browser lays out again anyway
    // once the caller is done with it. The observer's first callback, which comes after that
    // layout, measures and corrects the zoom if the width did differ.
    const observed = this.root !== null && typeof ResizeObserver !== "undefined";
    if (observed && this.applied !== null && this.measuredWidth > 0) {
      this.measurePending = true;
      this.publishSheetWidth(this.applied);
    } else {
      this.refresh();
    }
    if (observed) this.observe();
  }

  /**
   * Adopt a freshly mounted document root (a continuous flow, or the paginated page stack).
   * Safe to call on every remount; the previous root is released first.
   *
   * `applySectionGeometry` is false for the paginated view, which already builds real page
   * boxes at the section's dimensions — there the viewport contributes only the fit zoom.
   */
  attach(root: HTMLElement, applySectionGeometry: boolean): void {
    this.release();
    this.root = root;
    this.natural = applySectionGeometry ? this.stampSections(root) : this.measurePages(root);
    this.refresh();
    if (typeof ResizeObserver !== "undefined") this.observe();
  }

  /** Follow the host's size, and the scrolling area's (one page fits its height). The scrolling
   *  area is looked up in the first callback, which comes after the browser's layout: looking it up
   *  now reads computed styles, which would restyle the whole document just mounted. It is observed
   *  from the next frame: an ancestor of the host observed inside the callback cannot be delivered
   *  in this frame, and the browser reports "ResizeObserver loop completed with undelivered
   *  notifications". */
  private observe(): void {
    let scrollerObserved = false;
    // The fit zoom follows the host's width and the scrolling area's size. The host's height
    // follows its own content (the zoomed document), so a height-only change is the document
    // growing or shrinking: re-applying the zoom then would resize the host again inside this
    // delivery, which the browser reports as "ResizeObserver loop completed with undelivered
    // notifications".
    const sizes = new WeakMap<Element, { width: number; height: number }>();
    let refreshFrame = 0;
    const observer = new ResizeObserver((entries) => {
      let first = false;
      if (!scrollerObserved) {
        scrollerObserved = first = true;
        const scroller = this.scroller();
        const view = this.host.ownerDocument.defaultView;
        if (scroller && view)
          view.requestAnimationFrame(() => {
            if (this.observer === observer) observer.observe(scroller);
          });
      }
      let changed = first;
      for (const { target, contentRect: { width, height } } of entries) {
        const before = sizes.get(target);
        sizes.set(target, { width, height });
        if (!before || before.width !== width || (target !== this.host && before.height !== height)) changed = true;
      }
      if (!changed) return;
      // A new zoom resizes the host this observer watches: applied inside the delivery, the
      // browser could not deliver that resize in this frame and reports the loop. Measured now
      // (the layout is fresh), applied in the next frame; a zoom that stands changes nothing.
      this.measurePending = false;
      if (this.root && this.scale === this.applied) return;
      const view = this.host.ownerDocument.defaultView;
      if (!view) { this.refresh(); return; }
      if (refreshFrame) return;
      refreshFrame = view.requestAnimationFrame(() => {
        refreshFrame = 0;
        if (this.observer === observer) this.refresh();
      });
    });
    this.observer = observer;
    observer.observe(this.host);
  }

  /** Recompute the fit zoom against the host's current width. */
  refresh(): void {
    this.measurePending = false;
    if (!this.root) return;
    const scale = this.scale;
    this.applied = scale;
    applyZoom(this.root, scale, this.natural);
    this.publishSheetWidth(scale);
    this.onZoom?.();
  }

  /** Publish the page's on-screen width so chrome docked OUTSIDE the zoomed sheet — the
   *  header/footer bands — can line up with it at whatever zoom is in force. */
  private publishSheetWidth(scale: number): void {
    this.host.style.setProperty(
      "--docx-sheet-width",
      this.natural.width > 0 ? `${ptToPx(this.natural.width) * scale}px` : "100%",
    );
  }

  /**
   * Change the author-pinned zoom and re-apply it. Fit-to-width still caps it: a page wider
   * than the host never magnifies past what fits, so "100%" on a phone is the fit zoom.
   */
  setScale(scale: number): void {
    this.fit = "none";
    this.options.scale = Math.max(0.1, Math.min(4, scale));
    this.refresh();
  }

  /**
   * Word's Page Width: the zoom that makes the widest page exactly as wide as the host (up or
   * down), kept as the host's width changes, until `setScale` pins a zoom again.
   */
  fitPageWidth(): void {
    this.fit = "width";
    this.refresh();
  }

  /**
   * Word's One Page: the zoom at which a whole page shows, its width in the host and its height
   * in the scrolling area around it, kept as either changes, until `setScale` pins a zoom again.
   */
  fitOnePage(): void {
    this.fit = "page";
    this.refresh();
  }

  /** Whether the zoom follows the host's width (fitPageWidth). */
  get fitsPageWidth(): boolean {
    return this.fit === "width";
  }

  /** Whether the zoom keeps one whole page in view (fitOnePage). */
  get fitsOnePage(): boolean {
    return this.fit === "page";
  }

  /** The author-pinned zoom (the value a zoom control shows), before fit-to-width caps it; in
   *  page width, the zoom that fits. */
  get requestedScale(): number {
    return this.fit !== "none" ? this.scale : this.options.scale;
  }

  /** The zoom currently applied (1 = 100%). Reported by the ribbon's anchor rail. */
  get scale(): number {
    if (!this.root) return this.options.scale;
    if (this.measurePending && this.applied !== null) return this.applied;
    const fitted = this.fitScaleNow();
    if (fitted !== null) return fitted;
    return this.options.fitToWidth
      ? fitScale(this.availableWidthPx(), this.natural.width, this.options.scale)
      : this.options.scale;
  }

  dispose(): void {
    this.release();
    this.root = null;
  }

  private release(): void {
    this.observer?.disconnect();
    this.observer = null;
    this.measurePending = false;
    if (this.root) applyZoom(this.root, 1);
    this.host.style.removeProperty("--docx-sheet-width");
  }

  /**
   * In page width, the zoom at which the widest page fills the host; in one page, the zoom at
   * which the tallest page's height fits the scrolling area too; null otherwise, or when there is
   * no page to measure (a fluid column). A few pixels are left over, so a scrollbar the new zoom
   * brings or takes away does not tip the width back and forth, and the page's edges show.
   */
  private fitScaleNow(): number | null {
    if (this.fit === "none" || !(this.natural.width > 0)) return null;
    const available = this.availableWidthPx() - PAGE_WIDTH_SLACK_PX;
    if (!(available > 0)) return null;
    let scale = available / ptToPx(this.natural.width);
    if (this.fit === "page" && this.natural.height > 0) {
      const scroller = this.scroller();
      const high = (scroller ? scroller.clientHeight : (this.host.ownerDocument.defaultView?.innerHeight ?? 0))
        - PAGE_HEIGHT_SLACK_PX;
      if (high > 0) scale = Math.min(scale, high / ptToPx(this.natural.height));
    }
    return Math.max(0.1, Math.min(4, scale));
  }

  /** The nearest ancestor of the host that scrolls vertically: the window onto the pages. */
  private scroller(): HTMLElement | null {
    const view = this.host.ownerDocument.defaultView;
    for (let el = this.host.parentElement; el; el = el.parentElement) {
      const overflow = view?.getComputedStyle(el).overflowY ?? "";
      if (overflow === "auto" || overflow === "scroll") return el;
    }
    return null;
  }

  /** The host's content box, which is the space a page has to fit into. */
  private availableWidthPx(): number {
    const style = typeof getComputedStyle === "function" ? getComputedStyle(this.host) : null;
    const padding = style
      ? (parseFloat(style.paddingLeft) || 0) + (parseFloat(style.paddingRight) || 0)
      : 0;
    return (this.measuredWidth = Math.max(0, this.host.clientWidth - padding));
  }

  /**
   * Give each section wrapper its `w:sectPr` geometry: the authored text column, guttered by
   * the authored margins. The wrapper then measures exactly one page wide, which is what the
   * sheet chrome paints and what the fit zoom scales.
   */
  private stampSections(root: HTMLElement): { width: number; height: number } {
    const sections = sectionWrappers(root);
    if (this.options.columnWidth === "fluid") {
      // The pre-geometry behavior: the host's width is the column. Nothing to fit.
      root.style.removeProperty("width");
      for (const section of sections) {
        section.style.removeProperty("width");
        section.style.removeProperty("padding-left");
        section.style.removeProperty("padding-right");
      }
      return { width: 0, height: 0 };
    }

    let widest = 0, tallest = 0;
    for (const section of sections) {
      const dims = parseSectionDimensions(section);
      tallest = Math.max(tallest, dims.pageHeight);
      section.style.width = `${dims.contentWidth}pt`;
      section.style.paddingLeft = `${dims.marginLeft}pt`;
      section.style.paddingRight = `${dims.marginRight}pt`;
      section.style.boxSizing = "content-box";
      section.style.marginLeft = "auto";
      section.style.marginRight = "auto";
      widest = Math.max(widest, dims.pageWidth);
    }
    // The sheet is exactly as wide as the widest page it holds, so the chrome that paints it
    // paints a page rather than a full-bleed panel — and centering it is the host's business.
    if (widest > 0 && sections[0] !== root) root.style.width = `${widest}pt`;
    return { width: widest, height: tallest };
  }

  /**
   * The paginated view's page boxes are already page-sized — `pagination.ts` writes each
   * box's `width` in points — so the widest of those is the natural width. Reading the
   * inline width rather than the laid-out box keeps this independent of the per-box zoom
   * pagination may itself have applied.
   */
  private measurePages(root: HTMLElement): { width: number; height: number } {
    let widest = 0, tallest = 0;
    for (const box of Array.from(root.children) as HTMLElement[]) {
      const declared = /^([\d.]+)pt$/.exec(box.style.width || "");
      widest = Math.max(widest, declared ? parseFloat(declared[1]) : pxToPt(box.offsetWidth));
      const high = /^([\d.]+)pt$/.exec(box.style.height || "");
      tallest = Math.max(tallest, high ? parseFloat(high[1]) : pxToPt(box.offsetHeight));
    }
    return { width: widest, height: tallest };
  }
}
