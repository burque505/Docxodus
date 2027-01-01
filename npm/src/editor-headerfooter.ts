/**
 * HeaderFooterRegion — the DocxEditor's header/footer editing surface.
 *
 * Header and footer stories live in their own OOXML parts (HeaderPart/FooterPart) *outside*
 * the body, so they cannot be another block in the body flow. This module presents them two
 * ways, both composed PER STORY PARAGRAPH via the editor's block renderer, which resolves
 * `hdr`/`ftr` anchors natively:
 *
 *  - **Continuous view** — two bands, one docked above the body and one below, drawn as the
 *    top and bottom margin of the sheet (a dashed rule and a small "Header"/"Footer" tag, the
 *    look Word has while a header is being edited).
 *  - **Page view** — no bands. The paginator clones each story onto every page as inert
 *    presentation; clicking a page's header or footer area swaps THAT page's clone for the
 *    real, editable story paragraphs. A commit re-renders the paragraph and re-clones the story
 *    onto every other page that shows it, so all pages update live, and page-number fields on
 *    each clone are substituted per page just as the paginator does.
 *
 * Once rendered, a story paragraph is an ORDINARY editable block: DocxSession's anchor
 * resolution indexes every scope and routes by part, so ReplaceText/ApplyFormat/SetParagraphFormat
 * all accept a `p:hdr1:<unid>` anchor. The editor wires story blocks with the same `wireBlock` it
 * uses for the body, which is why the whole ribbon works inside a story with no new command code.
 *
 * "Different first page" and "Different odd & even pages" are Word's two checkboxes, backed by
 * `w:titlePg` (per section) and `w:evenAndOddHeaders` (document-global). Enabling one seeds BOTH
 * the header and the footer story of that kind, exactly as Word does — page 1 stops using the
 * default stories the moment `w:titlePg` is set, so seeding only one side would silently leave
 * page 1 with no footer.
 */

import { CONTROL_HERE_ATTRIBUTE } from "./content-controls.js";
import { formatPageNumber, keepTabbedTextOnItsLine, setFieldShownText, tabbedStoryParagraphs } from "./page-number-format.js";
import type { HeaderFooterKind, NumberFormat } from "./types.js";

/** Which of the two stories an operation targets. */
export type BandWhich = "header" | "footer";

/** The bridge slice the region needs. Structurally satisfied by `DocxEditorExports.DocxSessionBridge`;
 *  declared locally so this module and `editor.ts` don't import each other. */
export interface HeaderFooterBridge {
  Project: (handle: number) => string;
  ListAnchors?: (handle: number) => string;
  GetSectionInfo: (handle: number, anchorId: string) => string;
  SetHeaderText: (handle: number, anchor: string, kind: string, markdown: string) => string;
  SetFooterText: (handle: number, anchor: string, kind: string, markdown: string) => string;
  InsertPageNumberField: (handle: number, anchor: string, field: string, format: string) => string;
  EnsureHeaderFooterVisible: (handle: number, anchor: string, kind: string) => string;
  /** Turn `w:titlePg` / `w:evenAndOddHeaders` on or off (optional: older bundles can only enable). */
  SetHeaderFooterKindEnabled?: (handle: number, anchor: string, kind: string, enabled: boolean) => string;
  /** Word's "Link to Previous" for one story ("header" | "footer") of one kind (optional: older bundles lack it). */
  SetHeaderFooterLinked?: (handle: number, anchor: string, story: string, kind: string, linked: boolean) => string;
  /** Every section's info, in document order (optional: older bundles lack it). */
  ListSections?: (handle: number) => string;
  SetPageNumbering: (handle: number, anchor: string, opJson: string) => string;
  ClearPageNumbering: (handle: number, anchor: string) => string;
}

export interface HeaderFooterRegionCallbacks {
  /** Wire a freshly rendered story paragraph as an editable block (DocxEditor.wireBlock). */
  wireBlock: (el: HTMLElement) => void;
  /** Render one story paragraph by full anchor id, with the editor's own render profile. */
  renderBlock: (anchorId: string) => HTMLElement | null;
  /** Rebuild the editor's unid → full-anchor map (a seed adds a part, changing the projection). */
  refreshAnchorMap: () => void;
  /** Full anchor id of a rendered BODY block's unid, or undefined. */
  bodyAnchorIdOf: (unid: string) => string | undefined;
  /** Re-render the whole document (page view: a story changed height, or a kind flag flipped). */
  remount: () => void;
  /** The story host that is active changed (null = the caret left every story). */
  onActiveChange?: (host: HTMLElement | null, which: BandWhich | null) => void;
  /** Read a mutation's result JSON the way body edits are read (DocxEditor.parseEdit), so a
   *  refusal reaches the host's `onEditFailed` instead of being dropped here. */
  parseEdit: (json: string) => { success: boolean; created?: { id: string }[]; modified?: { id: string }[] };
  /** Take a field marker's counted text off the DOM, into the editor's keeping (issue #1898). */
  keepFieldText: (field: HTMLElement) => void;
  /** A story on `page` is about to take the caret: closing it brings the caret back to where it was in the body, or,
   *  if that was on another page, to the body text of this one nearest the story. */
  leavingBody?: (page: HTMLElement, which: BandWhich) => void;
  /** A click in a page's margin, no story open: the caret goes to the body text nearest it (Word). */
  placeInBody?: (page: HTMLElement, which: BandWhich, x: number) => void;
  /** After a click at (`x`, `y`): a caret in the room a tab takes goes to the tab's nearer side (`leaveTab`, editor.ts). */
  leaveTab?: (block: HTMLElement, x: number, y: number) => void;
  /** A phrase of the region's own (labels, tooltips) in the user's language; `{0}`, `{1}` are filled in after. */
  text?: (phrase: string) => string;
}

/** What a right-click menu for a header or footer needs to know (`DocxEditor.headerFooterMenu`). */
export interface HeaderFooterMenuState {
  which: BandWhich;
  /** Page view: the page clicked, from 1. Null in the continuous view. */
  page: number | null;
  /** The story is open for editing: the menu's commands act on it. False over a page's closed header or footer. */
  open: boolean;
  /** The story holds no text, field or picture. */
  empty: boolean;
  /** Word's Different First Page and Different Odd & Even Pages. */
  firstPage: boolean;
  oddEven: boolean;
  /** Word's Same as Previous: this section shows the previous section's story. */
  sameAsPrevious: boolean;
  /** There is a previous section to share it with. */
  hasPrevious: boolean;
  /** Changes are being tracked: Word's choices that no revision records are refused. */
  tracking: boolean;
}

/** The region's own phrases; a host translates them through {@link HeaderFooterRegionCallbacks.text}. */
export const HEADER_FOOTER_TEXTS = {
  header: "Header",
  footer: "Footer",
  firstHeader: "First Page Header",
  firstFooter: "First Page Footer",
  evenHeader: "Even Page Header",
  evenFooter: "Even Page Footer",
  inSection: "{0}, Section {1}",
  sameAsPrevious: "Same as Previous Section",
  clickHeader: "Click to edit the header",
  clickFooter: "Click to edit the footer",
  addHeader: "Double-click to add a header",
  addFooter: "Double-click to add a footer",
} as const;

interface HeaderFooterRefLite {
  kind: HeaderFooterKind;
  partUri: string;
  inherited?: boolean;
  /** The previous section shows this very story (older bundles omit it: `inherited` then says it). */
  sameAsPrevious?: boolean;
}

interface SectionInfoLite {
  /** Accepted as the section's address by every section operation. */
  anchorId?: string;
  sectionUnid: string;
  /** Which section it is, from 0 (older bundles omit it). */
  sectionIndex?: number;
  headerRefs?: HeaderFooterRefLite[];
  footerRefs?: HeaderFooterRefLite[];
  pageNumberStart?: number;
  pageNumberFormat?: NumberFormat;
  /** `w:titlePg` on the governing sectPr (older bundles omit it: absent = unknown). */
  titlePage?: boolean;
  /** `w:evenAndOddHeaders` in the settings part. */
  evenAndOddHeaders?: boolean;
}

interface AnchorEntryLite {
  partUri: string;
  unid: string;
  kind: string;
  scope: string;
}

/** Kinds/scopes the markdown projection addresses as editable text blocks. */
const STORY_BLOCK_KINDS = new Set(["p", "h", "li"]);

const KIND_LABELS: Record<HeaderFooterKind, { header: string; footer: string }> = {
  default: { header: HEADER_FOOTER_TEXTS.header, footer: HEADER_FOOTER_TEXTS.footer },
  first: { header: HEADER_FOOTER_TEXTS.firstHeader, footer: HEADER_FOOTER_TEXTS.firstFooter },
  even: { header: HEADER_FOOTER_TEXTS.evenHeader, footer: HEADER_FOOTER_TEXTS.evenFooter },
};

/** Attributes the editor stamps on live story blocks and that a page clone must not carry. */
const LIVE_BLOCK_ATTRS = [
  "contenteditable", "data-anchor", "data-hf-anchor", "data-hf-adopted", "data-hf-focused",
  "data-committed-text", "data-render-sig", "tabindex", CONTROL_HERE_ATTRIBUTE,
];

export class HeaderFooterRegion {
  readonly headerBand: HTMLElement;
  readonly footerBand: HTMLElement;

  private readonly bridge: HeaderFooterBridge;
  private readonly handle: number;
  private readonly callbacks: HeaderFooterRegionCallbacks;

  /** The body anchor whose section the region currently describes (needed to seed a story). */
  private bodyAnchorId: string | null = null;
  private sectionInfo: SectionInfoLite | null = null;
  /** Memoized body anchor → governing sectionUnid, so repeat focus costs no bridge call. */
  private readonly sectionOfAnchor = new Map<string, string>();

  /** Which story kind each continuous band shows. */
  private readonly kinds: Record<BandWhich, HeaderFooterKind> = { header: "default", footer: "default" };

  /** Page view: the page stack being edited in place, and the hosts currently holding live blocks. */
  private pageRoot: HTMLElement | null = null;
  private readonly pageHosts = new Set<HTMLElement>();
  private activeHost: HTMLElement | null = null;
  private readonly pageListeners = new Map<HTMLElement, (event: Event) => void>();
  /** The page showing the hint that a double-click adds a header or footer, or null. */
  private hintPage: HTMLElement | null = null;
  /** The story whose typing is stored while its other pages still show the text before it (`storyTyped`), or null. */
  private typedHost: HTMLElement | null = null;
  private typedTimer: ReturnType<typeof setTimeout> | null = null;

  constructor(bridge: HeaderFooterBridge, handle: number, callbacks: HeaderFooterRegionCallbacks) {
    this.bridge = bridge;
    this.handle = handle;
    this.callbacks = callbacks;
    this.headerBand = this.buildBand("header");
    this.footerBand = this.buildBand("footer");
  }

  // ─── public surface ──────────────────────────────────────────────────

  /**
   * Point the region at the section governing `bodyAnchorId` and repaint if it changed.
   * Cheap to call on every focus change: the anchor → section lookup is memoized, and an
   * unchanged `sectionUnid` returns without touching the DOM (so it never clobbers the
   * user's kind selection).
   */
  syncToBody(bodyAnchorId: string | null): void {
    if (!bodyAnchorId) return;
    const cached = this.sectionOfAnchor.get(bodyAnchorId);
    if (cached !== undefined && cached === this.sectionInfo?.sectionUnid) {
      this.bodyAnchorId = bodyAnchorId; // same section — keep it as the seed target
      return;
    }
    const info = this.readSectionInfo(bodyAnchorId);
    if (!info) return; // not a body anchor (or no sectPr) — leave things as they are
    this.sectionOfAnchor.set(bodyAnchorId, info.sectionUnid);
    const changed = info.sectionUnid !== this.sectionInfo?.sectionUnid;
    this.bodyAnchorId = bodyAnchorId;
    this.sectionInfo = info;
    if (changed && !this.pageRoot) {
      // A kind the new section cannot show falls back to its default story.
      for (const which of ["header", "footer"] as BandWhich[]) {
        if (!this.partUriFor(which, this.kinds[which])) this.kinds[which] = "default";
      }
      this.refreshAll();
    }
  }

  /** Re-read the section and repaint one story (band, or the active page host and its clones). */
  refresh(which: BandWhich): void {
    this.sectionInfo = this.bodyAnchorId ? this.readSectionInfo(this.bodyAnchorId) : null;
    if (this.pageRoot) this.repaintPageStory(which);
    else this.renderBand(which);
  }

  /** Repaint both stories from the live session (after a remount, undo/redo, or section change). */
  refreshAll(): void {
    if (this.pageRoot) {
      this.repaintPageStory("header");
      this.repaintPageStory("footer");
      return;
    }
    this.renderBand("header");
    this.renderBand("footer");
  }

  /** Select (and, if absent, create) the story kind a continuous band shows. */
  setKind(which: BandWhich, kind: HeaderFooterKind): void {
    // Selecting first/even IS the user saying "use a different first/even page", so the
    // section's flag must be set even when the part already exists: Word leaves first/even parts
    // behind when those options are switched off, so a real document commonly has the reference
    // WITHOUT the flag; without this the typed story is saved but never rendered. The flag goes
    // first: when the engine refuses it (the even/odd setting under tracked changes), nothing is
    // seeded and the band stays on the kind it showed.
    if (this.bodyAnchorId && kind !== "default"
      && !this.callbacks.parseEdit(this.bridge.EnsureHeaderFooterVisible(this.handle, this.bodyAnchorId, kind)).success) {
      return;
    }
    this.kinds[which] = kind;
    if (!this.partUriFor(which, kind)) this.seedStory(which, kind);
    this.refresh(which);
  }

  /** The kind a band (or the active page host) is currently editing. */
  kindOf(which: BandWhich): HeaderFooterKind {
    if (this.pageRoot && this.activeHost && this.whichOf(this.activeHost) === which) {
      return (this.activeHost.dataset.hfType as HeaderFooterKind) ?? "default";
    }
    return this.kinds[which];
  }

  /** Word's checkbox state: whether `w:titlePg` (first) / `w:evenAndOddHeaders` (even) is set. */
  kindEnabled(kind: "first" | "even"): boolean {
    const info = this.sectionInfo;
    if (!info) return false;
    if (kind === "first") return info.titlePage ?? this.refsFor("header").some((r) => r.kind === "first" && !r.inherited);
    return info.evenAndOddHeaders ?? false;
  }

  /**
   * Word's "Different first page" / "Different odd & even pages". Enabling seeds BOTH stories of
   * that kind when absent (page 1 uses its own header AND footer once `w:titlePg` is set, so a
   * missing first-page footer would leave page 1 footer-less) and sets the flag; disabling clears
   * the flag and leaves the parts in place, as Word does. Returns false when the bundle predates
   * the disable op and `enabled` is false.
   */
  setKindEnabled(kind: "first" | "even", enabled: boolean): boolean {
    if (!this.bodyAnchorId) return false;
    if (enabled) {
      // The flag first, so a refusal (the even/odd setting under tracked changes) is reported
      // once and leaves no seeded stories behind.
      const res = this.callbacks.parseEdit(this.bridge.EnsureHeaderFooterVisible(this.handle, this.bodyAnchorId, kind));
      if (!res.success) return false;
      for (const which of ["header", "footer"] as BandWhich[]) {
        // The odd/all-pages story too: once the option is on, its pages need somewhere to
        // type as much as the first/even ones do (Word shows an empty area for both).
        if (!this.partUriFor(which, "default")) this.seedStory(which, "default");
        if (!this.partUriFor(which, kind)) this.seedStory(which, kind);
      }
    } else {
      if (!this.bridge.SetHeaderFooterKindEnabled) return false;
      const res = this.callbacks.parseEdit(this.bridge.SetHeaderFooterKindEnabled(this.handle, this.bodyAnchorId, kind, false));
      if (!res.success) return false;
      for (const which of ["header", "footer"] as BandWhich[]) {
        if (this.kinds[which] === kind) this.kinds[which] = "default";
      }
    }
    this.keepOpen(() => {
      this.reloadSection();
      // Page view selects stories per page from the flags, so the pages themselves must rebuild.
      if (this.pageRoot) this.callbacks.remount();
    });
    return true;
  }

  /** Run `change`, which lays the pages out again, and put the caret back in the header or footer it was in, on the
   *  page it was on: whichever story that page shows now (Word stays in the footer as Different First Page is ticked). */
  private keepOpen(change: () => void): void {
    const host = this.pageRoot ? this.activeHost : null;
    const page = host?.closest<HTMLElement>(".page-box") ?? null;
    if (!host || !page || !this.pageRoot) { change(); return; }
    const which = this.whichOf(host);
    const at = Array.from(this.pageRoot.querySelectorAll(".page-box")).indexOf(page);
    change();
    if (!this.pageRoot || this.activeHost) return;
    const pages = this.pageRoot.querySelectorAll<HTMLElement>(".page-box");
    const now = pages[Math.min(Math.max(0, at), pages.length - 1)];
    if (now) this.openOnPage(which, now);
  }

  /** Word's "Same as Previous": whether the section shows the previous section's story here. */
  sameAsPrevious(which: BandWhich, kind: HeaderFooterKind = this.kindOf(which)): boolean {
    if (!this.hasPreviousSection()) return false;
    const ref = this.refFor(which, kind);
    return ref ? ref.sameAsPrevious ?? ref.inherited === true : true;
  }

  /** Whether the section described has one before it. */
  hasPreviousSection(): boolean {
    return (this.sectionInfo?.sectionIndex ?? 0) > 0;
  }

  /**
   * Word's "Link to Previous" for the story `which` shows: off, the section gets a copy of it as its own, which it and
   * the sections after it then show; on, its own goes and the previous section's is shown again. False when refused.
   */
  setSameAsPrevious(which: BandWhich, same: boolean): boolean {
    if (!this.bodyAnchorId || !this.bridge.SetHeaderFooterLinked) return false;
    const res = this.callbacks.parseEdit(
      this.bridge.SetHeaderFooterLinked(this.handle, this.bodyAnchorId, which, this.kindOf(which), same));
    if (!res.success) return false;
    this.callbacks.refreshAnchorMap();
    this.keepOpen(() => {
      this.reloadSection();
      if (this.pageRoot) this.callbacks.remount();
    });
    return true;
  }

  private text(phrase: string, ...values: Array<string | number>): string {
    const said = this.callbacks.text?.(phrase) ?? phrase;
    return values.reduce<string>((text, value, i) => text.replace(`{${i}}`, String(value)), said);
  }

  /** The label of an open story: its kind, and in a document of several sections which one it is (Word's
   *  "Footer -Section 3-"). */
  private openLabel(which: BandWhich, kind: HeaderFooterKind): string {
    const name = this.text(KIND_LABELS[kind][which]);
    const index = this.sectionInfo?.sectionIndex;
    return index === undefined || (index === 0 && this.sections().length < 2) ? name : this.text(HEADER_FOOTER_TEXTS.inSection, name, index + 1);
  }

  private sections(): SectionInfoLite[] {
    try {
      const parsed = this.bridge.ListSections ? JSON.parse(this.bridge.ListSections(this.handle)) as unknown : [];
      return Array.isArray(parsed) ? parsed as SectionInfoLite[] : [];
    } catch {
      return [];
    }
  }

  /** Human label for the story a band (or the active host) shows — "First Page Header". */
  storyLabel(which: BandWhich): string {
    return this.text(KIND_LABELS[this.kindOf(which)][which]);
  }

  /** The kinds a band could show right now (those with a story or an enabled flag). */
  availableKinds(which: BandWhich): HeaderFooterKind[] {
    const kinds: HeaderFooterKind[] = ["default"];
    if (this.kindEnabled("first") || this.partUriFor(which, "first")) kinds.push("first");
    if (this.kindEnabled("even") || this.partUriFor(which, "even")) kinds.push("even");
    return kinds;
  }

  /** Append a PAGE / NUMPAGES field to the story paragraph addressed by `anchorId`.
   *  Deliberately a PLAIN field (no `\*` switch), exactly as Word inserts one, so it follows the
   *  section's page-number format — see {@link setPageNumbering}. */
  insertPageNumber(which: BandWhich, anchorId: string, field: "currentPage" | "totalPages" | "pageOfTotal"): boolean {
    const res = this.callbacks.parseEdit(this.bridge.InsertPageNumberField(this.handle, anchorId, field, ""));
    if (!res.success) return false;
    this.refresh(which);
    return true;
  }

  /** Insert a page number into a story's own target paragraph (focused, else last). Seeds the
   *  story first if the selected kind has none, so the command is never a silent no-op. */
  insertPageNumberInBand(which: BandWhich, field: "currentPage" | "totalPages" | "pageOfTotal"): boolean {
    // Page view: the field goes into a live story, so open the story on the current page
    // first (Word does the same — inserting a page number takes you into the footer).
    if (this.pageRoot && !(this.activeHost && this.whichOf(this.activeHost) === which)) {
      const near = this.activeHost ?? null;
      if (!this.focusStory(which, near)) return false;
    }
    const kind = this.kindOf(which);
    if (!this.partUriFor(which, kind)) {
      this.seedStory(which, kind);
      this.refresh(which);
    }
    const target = this.pageNumberTarget(which);
    return target ? this.insertPageNumber(which, target, field) : false;
  }

  /** Open a story for a page number put by position (Insert > Page Number > Top/Bottom of Page): the story on the current
   *  page in page view (seeded when the kind has none), the band otherwise. Returns its live paragraphs, in order (empty:
   *  it could not be opened). */
  openStoryForPageNumber(which: BandWhich): HTMLElement[] {
    if (this.pageRoot && !(this.activeHost && this.whichOf(this.activeHost) === which)) {
      if (!this.focusStory(which, this.activeHost ?? null)) return [];
    }
    const kind = this.kindOf(which);
    if (!this.partUriFor(which, kind)) {
      this.seedStory(which, kind);
      this.refresh(which);
    }
    const host = this.pageRoot
      ? (this.activeHost && this.whichOf(this.activeHost) === which ? this.activeHost : null)
      : (which === "header" ? this.headerBand : this.footerBand);
    return host ? Array.from(host.querySelectorAll<HTMLElement>('[data-hf-anchor][contenteditable="true"]')) : [];
  }

  /** The body anchor whose section the region describes (its page size and margins), or null. */
  get sectionBodyAnchor(): string | null {
    return this.bodyAnchorId;
  }

  /** Set this section's page numbering (`w:pgNumType`) — Word's *Format Page Numbers…*. */
  setPageNumbering(op: { start?: number; format?: NumberFormat }): boolean {
    if (!this.bodyAnchorId) return false;
    const res = this.callbacks.parseEdit(this.bridge.SetPageNumbering(this.handle, this.bodyAnchorId, JSON.stringify(op)));
    if (!res.success) return false;
    this.reloadSection();
    return true;
  }

  /** This section's page numbering as the live document states it (fields absent, not defaulted). */
  pageNumbering(): { start?: number; format?: NumberFormat } {
    return { start: this.sectionInfo?.pageNumberStart, format: this.sectionInfo?.pageNumberFormat };
  }

  /** Remove this section's page-numbering start/format. */
  clearPageNumbering(): boolean {
    if (!this.bodyAnchorId) return false;
    const res = this.callbacks.parseEdit(this.bridge.ClearPageNumbering(this.handle, this.bodyAnchorId));
    if (!res.success) return false;
    this.reloadSection();
    return true;
  }

  /** The story host (continuous band or active page area) containing `node`, or null. */
  bandOf(node: Node | null): HTMLElement | null {
    const el = node && node.nodeType === 1 ? (node as HTMLElement) : node?.parentElement ?? null;
    const band = el?.closest<HTMLElement>("[data-hf-band]") ?? null;
    if (!band) return null;
    return band === this.headerBand || band === this.footerBand || this.pageHosts.has(band) ? band : null;
  }

  /** The block-list root (a story's container) owning `node`, or null. */
  blockRootOf(node: Node | null): HTMLElement | null {
    const band = this.bandOf(node);
    return band ? band.querySelector<HTMLElement>("[data-hf-body]") : null;
  }

  /** True when `node` is inside a story host (band or page area). */
  contains(node: Node | null): boolean {
    return this.bandOf(node) !== null;
  }

  /** `"header"` / `"footer"` for a story host produced by this region. */
  whichOf(band: HTMLElement): BandWhich {
    return band.getAttribute("data-hf-band") === "footer" ? "footer" : "header";
  }

  /** The story host currently being edited (page view), or null. */
  get active(): HTMLElement | null {
    return this.activeHost;
  }

  /** True while the caret is in a story (either view) — drives the contextual ribbon tab. */
  isStoryActive(): boolean {
    return this.activeHost !== null;
  }

  /**
   * Track focus: the editor calls this whenever any block takes focus. A body block leaving a
   * page story deactivates it (and re-paginates if the story grew past its band); a story block
   * activates its host.
   */
  noteFocus(el: HTMLElement | null): void {
    const host = el ? this.bandOf(el) : null;
    if (host === this.activeHost) return;
    const previous = this.activeHost;
    this.activeHost = host;
    if (previous) this.deactivateHost(previous);
    if (host) {
      host.setAttribute("data-hf-active", "");
      if (this.pageHosts.has(host)) host.style.overflow = "visible";
    }
    this.callbacks.onActiveChange?.(host, host ? this.whichOf(host) : null);
  }

  /** Leave story editing: the caret goes back to the body (Word's "Close Header and Footer"). */
  close(): void {
    const previous = this.activeHost;
    this.activeHost = null;
    if (previous) this.deactivateHost(previous);
    this.callbacks.onActiveChange?.(null, null);
  }

  /**
   * Move the caret into a story (Word's "Go to Header / Go to Footer"). Page view activates the
   * area on the page the caret is on (else the first page); continuous view focuses the band.
   */
  focusStory(which: BandWhich, near?: HTMLElement | null): boolean {
    if (this.pageRoot) {
      const pages = Array.from(this.pageRoot.querySelectorAll<HTMLElement>(".page-box"));
      // (the caret's page; with no caret in the pages, the page most in view, as Word goes to the one on screen)
      const page = (near?.isConnected ? near.closest<HTMLElement>(".page-box") : null) ?? mostInView(pages) ?? pages[0] ?? null;
      return page ? this.openOnPage(which, page) : false;
    }
    const band = which === "header" ? this.headerBand : this.footerBand;
    const editable = () => band.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]');
    if (!editable() && this.bodyAnchorId) {
      this.seedStory(which, this.kinds[which]);
      this.refresh(which);
    }
    const block = editable();
    if (!block) return false;
    placeCaretAtStart(block);
    band.scrollIntoView({ block: "nearest" });
    return true;
  }

  /** Open the header or footer of `page` (made, empty, when that page has none): the caret at `event`'s point, else at
   *  its start. False when it could not be opened. */
  openOnPage(which: BandWhich, page: HTMLElement, event?: MouseEvent): boolean {
    if (!this.pageRoot) return false;
    let area = page.querySelector<HTMLElement>(`:scope > .page-${which}`);
    if (!area) {
      // No story of this kind exists, so the paginator drew no area to click. Seed it and
      // re-paginate; the page then carries an (empty) area for the caret to land in.
      const pageIndex = Array.from(this.pageRoot.querySelectorAll(".page-box")).indexOf(page);
      const bodyAnchor = this.bodyAnchorForPage(page);
      if (!bodyAnchor) return false;
      this.syncToBody(bodyAnchor);
      const kind = this.kindOfPage(page);
      this.callbacks.leavingBody?.(page, which);
      if (!this.partUriFor(which, kind)) this.seedStory(which, kind);
      this.callbacks.remount();
      if (!this.pageRoot) return false;
      area = this.pageRoot.querySelectorAll<HTMLElement>(".page-box")[Math.max(0, pageIndex)]
        ?.querySelector<HTMLElement>(`:scope > .page-${which}`) ?? null;
      if (!area) return false;
    }
    this.editInPage(area, event ? "point" : "start", event);
    return true;
  }

  /** The kind of story `page` shows, from its place in the section and the two options. */
  private kindOfPage(page: HTMLElement): HeaderFooterKind {
    const shown = page.querySelector<HTMLElement>(":scope > .page-header[data-hf-type], :scope > .page-footer[data-hf-type]")?.dataset.hfType;
    if (shown) return shown as HeaderFooterKind;
    const before = page.previousElementSibling as HTMLElement | null;
    if (this.kindEnabled("first") && before?.dataset.sectionIndex !== page.dataset.sectionIndex) return "first";
    const number = parseInt(page.dataset.displayedPageNumber || page.dataset.pageNumber || "1", 10);
    return this.kindEnabled("even") && number % 2 === 0 ? "even" : "default";
  }

  /** What a right-click at `at` finds: the header or footer there, closed or open, or null when it is elsewhere. */
  menuState(at: MarginPoint): Omit<HeaderFooterMenuState, "tracking"> | null {
    const target = at.target instanceof Element ? at.target : null;
    const live = this.bandOf(target);
    const inPage = live ? null : this.marginAt(at);
    if (!live && !inPage) return null;
    const which = live ? this.whichOf(live) : inPage!.which;
    const page = live?.closest<HTMLElement>(".page-box") ?? inPage?.page ?? null;
    const area = live ?? page?.querySelector<HTMLElement>(`:scope > .page-${which}`) ?? null;
    const open = area !== null && area === this.activeHost;
    return {
      which,
      page: page && this.pageRoot ? Array.from(this.pageRoot.querySelectorAll(".page-box")).indexOf(page) + 1 : null,
      open,
      empty: !area || (!(area.querySelector("[data-hf-body]") ?? area).textContent?.trim() && !area.querySelector("img, svg, [data-field]"))
        || !!area.querySelector("[data-hf-placeholder]"),
      firstPage: this.kindEnabled("first"),
      oddEven: this.kindEnabled("even"),
      sameAsPrevious: open && this.sameAsPrevious(which),
      hasPrevious: open && this.hasPreviousSection() && !!this.bridge.SetHeaderFooterLinked,
    };
  }

  /** Whether a mouse point is in a page's top or bottom margin, which this region takes the press of. */
  ownsMargin(at: MarginPoint): boolean {
    return this.marginAt(at) !== null;
  }

  /** The page margin at a mouse point, over its header or footer or the empty paper around it, or null. */
  private marginAt(at: MarginPoint): { which: BandWhich; page: HTMLElement } | null {
    const target = at.target instanceof Element ? at.target : null;
    const page = target?.closest<HTMLElement>(".page-box") ?? null;
    if (!target || !page || !this.pageRoot?.contains(page) || page.dataset.sectionFiller !== undefined) return null;
    const area = target.closest<HTMLElement>(".page-header, .page-footer");
    if (area) return { which: area.classList.contains("page-footer") ? "footer" : "header", page };
    const lifted = target.closest<HTMLElement>(LIFTED_STORY_SELECTOR);
    const story = lifted ? storyOfAnchor(liftedAnchorOf(lifted) ?? "") : null;
    if (story) return { which: story, page };
    if (target !== page) return null;
    const body = page.querySelector<HTMLElement>(":scope > .page-content")?.getBoundingClientRect();
    if (!body) return null;
    const notes = page.querySelector<HTMLElement>(":scope > .page-footnotes")?.getBoundingClientRect();
    return at.clientY >= Math.max(body.bottom, notes?.bottom ?? 0) ? { which: "footer", page }
      : at.clientY <= body.top ? { which: "header", page } : null;
  }

  /**
   * A press in a page's top or bottom margin that no text took. With a header or footer open, that margin's story takes
   * the caret, at its nearest text: beside or under its lines too, where the caret was lost before. With none open the
   * caret goes to the nearest body text (a double-click opens the story), and a right click leaves it where it is.
   */
  private readonly onMarginDown = (event: MouseEvent): void => {
    if (event.defaultPrevented || (event.button !== 0 && event.button !== 2) || event.shiftKey) return;
    if (event.target instanceof Element && event.target.closest('[data-anchor][contenteditable="true"]')) {
      // (a story opened before and closed since: a right click on its text opens the menu, not the story)
      const host = event.button === 2 ? this.bandOf(event.target) : null;
      if (host && host !== this.activeHost) event.preventDefault();
      return;
    }
    const at = this.marginAt(event);
    if (!at) return;
    event.preventDefault();
    const area = at.page.querySelector<HTMLElement>(`:scope > .page-${at.which}`);
    if (area && (event.button === 0 ? this.activeHost !== null : area === this.activeHost)) this.editInPage(area, "point", event);
    else if (event.button === 0 && !this.activeHost) this.callbacks.placeInBody?.(at.page, at.which, event.clientX);
  };

  /** A click on an open story's own text, which the browser takes: out of a tab too. */
  private readonly onStoryClick = (event: MouseEvent): void => {
    if (event.button !== 0 || event.detail !== 1 || event.shiftKey || !(event.target instanceof Element) || !this.activeHost?.contains(event.target)) return;
    const block = event.target.closest<HTMLElement>('[data-anchor][contenteditable="true"]');
    if (block) this.callbacks.leaveTab?.(block, event.clientX, event.clientY);
  };

  /** Word's way in: a double-click in a page's top or bottom margin opens its header or footer, made if there is none. */
  private readonly onMarginDoubleClick = (event: MouseEvent): void => {
    if (event.button !== 0 || (event.target instanceof Element && event.target.closest('[data-anchor][contenteditable="true"]'))) return;
    const at = this.marginAt(event);
    if (!at) return;
    event.preventDefault();
    this.showHint(null);
    this.openOnPage(at.which, at.page, event);
  };

  /** Over the margin of a page that has no header or footer there: a hint that a double-click adds one. */
  private readonly onMarginMove = (event: MouseEvent): void => {
    const at = event.target instanceof Element && event.target.classList.contains("page-box") && event.buttons === 0 ? this.marginAt(event) : null;
    this.showHint(at && !at.page.querySelector(`:scope > .page-${at.which}`) ? at : null);
  };

  private readonly onMarginLeave = (): void => this.showHint(null);

  private showHint(at: { which: BandWhich; page: HTMLElement } | null): void {
    if (this.hintPage && this.hintPage !== at?.page) {
      this.hintPage.removeAttribute("data-hf-hint");
      this.hintPage.removeAttribute("data-hf-hint-at");
    }
    this.hintPage = at?.page ?? null;
    if (!at || at.page.getAttribute("data-hf-hint-at") === at.which) return;
    at.page.setAttribute("data-hf-hint-at", at.which);
    at.page.setAttribute("data-hf-hint", this.text(at.which === "footer" ? HEADER_FOOTER_TEXTS.addFooter : HEADER_FOOTER_TEXTS.addHeader));
  }

  /** After the editor swapped/split/merged a story block in place: show this page's own numbers
   *  in the fresh render, then mirror it to the page clones. */
  afterStoryEdit(el: HTMLElement): void {
    const host = this.bandOf(el);
    if (!host || !this.pageRoot) return;
    this.substituteFields([host]);
    this.propagate(host);
  }

  /** The story paragraph `el` was drawn again in place, its page numbers as the document has them: show its page's own. */
  afterRedraw(el: HTMLElement): void {
    const host = this.bandOf(el);
    if (host && this.pageRoot) this.substituteFields([host]);
  }

  /**
   * Text typed in the story paragraph `el` was stored, and its own page left as it is (a finished word, a pause, a save, a
   * command that then changed nothing). Its other pages show the text once the typing rests, as Word's do, or at once as
   * the caret leaves the paragraph (`showTyped`); not at each word, as a long document has hundreds of pages to show it on.
   */
  storyTyped(el: HTMLElement): void {
    const host = this.bandOf(el);
    if (!host || !this.pageRoot) return;
    this.typedHost = host;
    this.typingGoesOn();
  }

  /** The typing did not rest yet: the other pages wait again. */
  typingGoesOn(): void {
    if (!this.typedHost) return;
    if (this.typedTimer !== null) clearTimeout(this.typedTimer);
    this.typedTimer = setTimeout(() => this.showTyped(), TYPING_RESTS_MS);
  }

  /** Show the typing `storyTyped` told of on the story's other pages, now. */
  showTyped(): void {
    const host = this.typedHost;
    this.forgetTyped();
    if (host && this.pageRoot?.contains(host)) this.propagate(host);
  }

  /**
   * The paragraph `anchorId` of a story not open changed: a content control in it shows the same value as one just typed
   * into. Every page that shows it as the paginator drew it shows its new text, each with its own page numbers.
   */
  storyChanged(anchorId: string): void {
    const shown = Array.from(this.pageRoot?.querySelectorAll<HTMLElement>(`[data-source-anchor-id="${CSS.escape(anchorId)}"]`) ?? []);
    const fresh = shown.length > 0 ? this.callbacks.renderBlock(anchorId) : null;
    if (!fresh) return;
    const numbers = (el: HTMLElement) => Array.from(el.querySelectorAll<HTMLElement>('[data-field="PAGE"], [data-field="NUMPAGES"]'));
    const tabbed = new Set<HTMLElement>();
    for (const el of shown) {
      const own = numbers(el);
      el.replaceChildren(...Array.from(inertClone(fresh).childNodes));
      numbers(el).forEach((number, i) => { if (own[i]?.dataset.field === number.dataset.field) number.replaceWith(own[i]); });
      for (const paragraph of tabbedStoryParagraphs(el.closest<HTMLElement>(".page-header, .page-footer") ?? el)) tabbed.add(paragraph);
    }
    keepTabbedTextOnItsLine(tabbed);
  }

  /** The caret is about to go from the open story to `area`, on another page: what was typed is stored and shown there
   *  first. Done as the focus moved, it drew `area` again under the click, and the caret, and the typing after it, was lost.
   *  True when that drew `area` again. */
  private leaveFor(area: HTMLElement): boolean {
    if (!this.activeHost || this.activeHost === area) return false;
    const block = area.querySelector("[data-anchor]");
    const focused = area.ownerDocument.activeElement;
    if (focused instanceof HTMLElement && this.activeHost.contains(focused)) focused.blur();
    this.showTyped();
    return block !== area.querySelector("[data-anchor]");
  }

  private forgetTyped(): void {
    if (this.typedTimer !== null) clearTimeout(this.typedTimer);
    this.typedTimer = null;
    this.typedHost = null;
  }

  // ─── page view: edit in place ────────────────────────────────────────

  /**
   * Adopt a page stack: every page's header/footer area becomes click-to-edit. The paginator's
   * clones stay as they are until a click swaps one for the live story.
   */
  attachPages(pageRoot: HTMLElement, editable = true): void {
    this.detachPages();
    this.pageRoot = pageRoot;
    for (const area of Array.from(pageRoot.querySelectorAll<HTMLElement>(".page-header, .page-footer"))) {
      area.setAttribute("data-hf-page", area.classList.contains("page-footer") ? "footer" : "header");
      area.setAttribute("data-hf-inert", "");
      area.title = this.text(area.classList.contains("page-footer") ? HEADER_FOOTER_TEXTS.clickFooter : HEADER_FOOTER_TEXTS.clickHeader);
      const listener = (event: Event) => {
        if ((event as MouseEvent).button !== 0) return; // (a right click opens its menu, not the story)
        // Already live: the click lands in a block, unless what was typed on another page has just drawn it again.
        if (this.pageHosts.has(area) && !this.leaveFor(area)) return;
        event.preventDefault();
        this.editInPage(area, "point", event as MouseEvent);
      };
      area.addEventListener("mousedown", listener);
      this.pageListeners.set(area, listener);
    }
    // A framed page number (Word's page number in a frame at the margin) is lifted out of its area onto the page by
    // the paginator: a click on it opens its story too, the caret in its paragraph.
    for (const frame of Array.from(pageRoot.querySelectorAll<HTMLElement>(LIFTED_STORY_SELECTOR))) {
      const anchor = liftedAnchorOf(frame);
      const which = anchor ? storyOfAnchor(anchor) : null;
      const area = which ? frame.closest(".page-box")?.querySelector<HTMLElement>(`.page-${which}`) : null;
      if (!anchor || !area) continue;
      const listener = (event: Event) => {
        if (this.pageHosts.has(area) || (event as MouseEvent).button !== 0) return;
        event.preventDefault();
        this.editInPage(area, "point", event as MouseEvent, anchor);
      };
      frame.addEventListener("mousedown", listener);
      this.pageListeners.set(frame, listener);
    }
    if (!editable) return;
    pageRoot.addEventListener("mousedown", this.onMarginDown);
    pageRoot.addEventListener("click", this.onStoryClick);
    pageRoot.addEventListener("dblclick", this.onMarginDoubleClick);
    pageRoot.addEventListener("mousemove", this.onMarginMove);
    pageRoot.addEventListener("mouseleave", this.onMarginLeave);
  }

  /** Release a page stack (before a remount replaces it). */
  detachPages(): void {
    this.forgetTyped();
    for (const [area, listener] of this.pageListeners) area.removeEventListener("mousedown", listener);
    this.pageListeners.clear();
    this.showHint(null);
    this.pageRoot?.removeEventListener("mousedown", this.onMarginDown);
    this.pageRoot?.removeEventListener("click", this.onStoryClick);
    this.pageRoot?.removeEventListener("dblclick", this.onMarginDoubleClick);
    this.pageRoot?.removeEventListener("mousemove", this.onMarginMove);
    this.pageRoot?.removeEventListener("mouseleave", this.onMarginLeave);
    this.pageHosts.clear();
    const hadActive = this.activeHost !== null;
    this.activeHost = null;
    this.pageRoot = null;
    // The pages are being thrown away, so there is no host to deactivate — but the caret WAS
    // in a story, and the ribbon's contextual tab and story label follow this callback. Without
    // it, the next body focus compared null to null and never published "back in the body".
    if (hadActive) this.callbacks.onActiveChange?.(null, null);
  }

  /** True when the region is presenting stories inside page boxes rather than as bands. */
  get inPageMode(): boolean {
    return this.pageRoot !== null;
  }

  /**
   * Swap a page's cloned story for the live, editable one and put the caret in it. The page
   * advertises which story it shows (`data-hf-type`, stamped by the paginator) and which
   * section it belongs to (`data-section-index`); the section's body anchor comes from the
   * first anchored block on the page (or an earlier page of the same section).
   */
  private editInPage(area: HTMLElement, caret: "point" | "start", event?: MouseEvent, framed?: string): void {
    if (!this.pageRoot) return;
    this.leaveFor(area);
    const which: BandWhich = area.getAttribute("data-hf-page") === "footer" ? "footer" : "header";
    const kind = (area.dataset.hfType as HeaderFooterKind | undefined) ?? "default";
    const page = area.closest<HTMLElement>(".page-box");
    const bodyAnchor = page ? this.bodyAnchorForPage(page) : null;
    if (!bodyAnchor) return;
    this.syncToBody(bodyAnchor);
    this.kinds[which] = kind;
    if (!this.activeHost && page) this.callbacks.leavingBody?.(page, which);

    if (!this.pageHosts.has(area)) {
      area.setAttribute("data-hf-band", which);
      area.removeAttribute("data-hf-inert");
      area.removeAttribute("title");    // (open: its label says what it is)
      area.dataset.hfLabel = this.openLabel(which, kind);
      if (this.sameAsPrevious(which, kind)) area.dataset.hfSame = this.text(HEADER_FOOTER_TEXTS.sameAsPrevious);
      else delete area.dataset.hfSame;
      this.pageHosts.add(area);
      this.renderHostStory(area, which, kind);
    }
    const blocks = Array.from(area.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'));
    if (blocks.length === 0) return;
    if (caret === "point" && event) {
      // The click's target was the page's clone, which the live story has just replaced: the paragraph clicked is
      // found again by the click's point, in the live story (laid out as the clone was).
      const doc = area.ownerDocument;
      const over = (b: HTMLElement) => {
        const r = b.getBoundingClientRect();
        return event.clientX >= r.left && event.clientX <= r.right && event.clientY >= r.top && event.clientY <= r.bottom;
      };
      const point = caretFromPoint(doc, event.clientX, event.clientY);
      const hit = point ? blocks.find((b) => b.contains(point.node)) : undefined;
      // A click on a lifted frame: its paragraph, at the point if the live frame lies under it, else at its end.
      const frameBlock = framed ? blocks.find((b) => b.getAttribute("data-hf-anchor") === framed) : undefined;
      if (frameBlock && hit !== frameBlock) {
        frameBlock.focus({ preventScroll: true });
        placeCaretAtEnd(frameBlock);
        return;
      }
      if (point && hit && over(hit)) {
        hit.focus({ preventScroll: true });
        doc.getSelection()?.collapse(point.node, point.offset);
        this.callbacks.leaveTab?.(hit, event.clientX, event.clientY);
        return;
      }
      // (no text at the point: the paragraph on the click's line, above them all the first one, below them all the last,
      // at the place in it nearest the point, as Word takes a click in the empty part of the margin)
      const line = blocks.find(over) ?? blocks.find((b) => event.clientY <= b.getBoundingClientRect().bottom) ?? blocks[blocks.length - 1];
      const box = line.getBoundingClientRect();
      const within = (at: number, from: number, to: number) => Math.max(from + 2, Math.min(at, to - 2));
      const near = line.textContent?.trim()
        ? caretFromPoint(doc, within(event.clientX, box.left, box.right), within(event.clientY, box.top, box.bottom)) : null;
      placeCaretAtEnd(line);
      if (near && line.contains(near.node)) doc.getSelection()?.collapse(near.node, near.offset);
      this.callbacks.leaveTab?.(line, event.clientX, event.clientY);
      return;
    }
    // Go to Header / Go to Footer: the story's first paragraph, at its start (as Word), the area scrolled into view.
    placeCaretAtStart(blocks[0]);
    area.scrollIntoView({ block: "nearest" });
  }

  /** The full body anchor of the first anchored block on `page`, walking back to earlier pages. */
  private bodyAnchorForPage(page: HTMLElement): string | null {
    let box: HTMLElement | null = page;
    while (box) {
      const block = box.querySelector<HTMLElement>(".page-content [data-anchor]");
      const unid = block?.getAttribute("data-anchor");
      const id = unid ? this.callbacks.bodyAnchorIdOf(unid) : undefined;
      if (id) return id;
      box = box.previousElementSibling as HTMLElement | null;
    }
    return null;
  }

  /** Render the live story into a page host (replacing the paginator's clone). */
  private renderHostStory(host: HTMLElement, which: BandWhich, kind: HeaderFooterKind): void {
    let body = host.querySelector<HTMLElement>(":scope > [data-hf-body]");
    if (!body) {
      host.replaceChildren();
      body = host.ownerDocument.createElement("div");
      body.className = "docx-hf-body";
      body.setAttribute("data-hf-body", "");
      host.appendChild(body);
    }
    const partUri = this.partUriFor(which, kind);
    if (!partUri) {
      // The page shows nothing because the story does not exist; Word still lets you click into
      // the margin and type. Seed it and render the empty paragraph.
      this.seedStory(which, kind);
    }
    this.fillStoryBody(body, which, kind);
    this.substituteFields([host]);
  }

  /** Repaint the page story `which` (active host first, then every clone of the same story). */
  private repaintPageStory(which: BandWhich): void {
    const host = this.activeHost && this.whichOf(this.activeHost) === which ? this.activeHost : null;
    if (host) {
      const body = host.querySelector<HTMLElement>(":scope > [data-hf-body]");
      if (body) this.fillStoryBody(body, which, this.kindOf(which));
      this.substituteFields([host]);
      this.propagate(host);
      return;
    }
    // No live host for this story — page clones carry the paginator's render; nothing to do
    // until the next remount picks the change up.
  }

  /** Mirror a live host's story onto every other page area showing the same story. */
  private propagate(host: HTMLElement): void {
    if (!this.pageRoot) return;
    const which = this.whichOf(host);
    const kind = (host.dataset.hfType as HeaderFooterKind | undefined) ?? "default";
    const partUri = this.partUriFor(which, kind);
    const sourceBody = host.querySelector<HTMLElement>(":scope > [data-hf-body]");
    if (!sourceBody) return;
    if (host === this.typedHost) this.forgetTyped();
    const sectionParts = new Map<string, string | null>();
    const shown: HTMLElement[] = [];
    for (const area of Array.from(this.pageRoot.querySelectorAll<HTMLElement>(`.page-${which}`))) {
      if (area === host) continue;
      if ((area.dataset.hfType ?? "default") !== kind) continue;
      const page = area.closest<HTMLElement>(".page-box");
      if (!page) continue;
      const sectionIndex = page.dataset.sectionIndex ?? "0";
      let part = sectionParts.get(sectionIndex);
      if (part === undefined) {
        const anchor = this.bodyAnchorForPage(page);
        const info = anchor ? this.readSectionInfo(anchor) : null;
        const refs = (which === "header" ? info?.headerRefs : info?.footerRefs) ?? [];
        part = refs.find((r) => r.kind === kind)?.partUri ?? null;
        sectionParts.set(sectionIndex, part);
      }
      if (!partUri || part !== partUri) continue;
      if (this.pageHosts.has(area)) {
        // Another page already holds a live copy of this story: re-render it from truth too.
        const body = area.querySelector<HTMLElement>(":scope > [data-hf-body]");
        if (body) this.fillStoryBody(body, which, kind);
      } else {
        area.replaceChildren();
        for (const child of Array.from(sourceBody.children)) area.appendChild(inertClone(child as HTMLElement));
      }
      shown.push(area);
    }
    this.substituteFields(shown);
  }

  /** Substitute PAGE / NUMPAGES markers in page areas from each page's own numbering; an area's frames shown in it,
   *  in place of the copies the paginator lifted onto its page (`showFramesInArea`). */
  private substituteFields(areas: HTMLElement[]): void {
    if (!this.pageRoot) return;
    const total = this.pageRoot.querySelectorAll(".page-box:not([data-section-filler])").length;
    const format = this.sectionInfo?.pageNumberFormat;
    const tabbed = new Set<HTMLElement>();
    for (const area of areas) {
      const page = area.closest<HTMLElement>(".page-box");
      if (!page) continue;
      showFramesInArea(area, page);
      const displayed = parseInt(page.dataset.displayedPageNumber || page.dataset.pageNumber || "1", 10);
      for (const marker of Array.from(area.querySelectorAll<HTMLElement>("[data-field]"))) {
        const kind = marker.dataset.field;
        if (kind !== "PAGE" && kind !== "NUMPAGES") continue;
        // Keep the session's cached result for the element: the editor's offset space counts THAT,
        // not the per-page number shown here, so a later edit diffs against the right text.
        this.callbacks.keepFieldText(marker);
        setFieldShownText(marker, formatPageNumber(kind === "PAGE" ? displayed : total, marker.dataset.fieldFormat ?? format));
      }
      for (const paragraph of tabbedStoryParagraphs(area)) tabbed.add(paragraph);
    }
    // (the stories drawn here, not by the paginator: the text after their tabs kept on their lines too; every page's in
    // one go, which lays them out once, not once a page)
    keepTabbedTextOnItsLine(tabbed);
  }

  private deactivateHost(host: HTMLElement): void {
    host.removeAttribute("data-hf-active");
    if (!this.pageHosts.has(host)) return;
    host.style.overflow = "hidden";
    // The story may have grown past the band the paginator reserved for it; re-flow the pages
    // rather than clip it (Word pushes the body down).
    const body = host.querySelector<HTMLElement>(":scope > [data-hf-body]");
    // A couple of pixels of slack: the paginator measured the story in a detached box, and
    // sub-pixel rounding between that and the live host must not read as growth.
    if (body && body.scrollHeight > host.clientHeight + 3) {
      this.callbacks.remount();
    }
  }

  // ─── section + anchor resolution ─────────────────────────────────────

  private readSectionInfo(bodyAnchorId: string): SectionInfoLite | null {
    try {
      const parsed = JSON.parse(this.bridge.GetSectionInfo(this.handle, bodyAnchorId)) as SectionInfoLite | null;
      return parsed && typeof parsed.sectionUnid === "string" ? parsed : null;
    } catch {
      return null;
    }
  }

  private reloadSection(): void {
    this.sectionInfo = this.bodyAnchorId ? this.readSectionInfo(this.bodyAnchorId) : null;
    this.refreshAll();
  }

  private refsFor(which: BandWhich): HeaderFooterRefLite[] {
    const info = this.sectionInfo;
    if (!info) return [];
    return (which === "header" ? info.headerRefs : info.footerRefs) ?? [];
  }

  private refFor(which: BandWhich, kind: HeaderFooterKind): HeaderFooterRefLite | null {
    return this.refsFor(which).find((r) => r.kind === kind) ?? null;
  }

  private partUriFor(which: BandWhich, kind: HeaderFooterKind): string | null {
    return this.refFor(which, kind)?.partUri ?? null;
  }

  /** Full anchor ids of the story paragraphs held in `partUri`, in document order. */
  private storyAnchors(partUri: string): string[] {
    let index: Record<string, AnchorEntryLite>;
    try {
      const raw = this.bridge.ListAnchors ? this.bridge.ListAnchors(this.handle) : this.bridge.Project(this.handle);
      index = (JSON.parse(raw) as { anchorIndex: Record<string, AnchorEntryLite> }).anchorIndex;
    } catch {
      return [];
    }
    return Object.entries(index)
      .filter(([, t]) => t.partUri === partUri && STORY_BLOCK_KINDS.has(t.kind))
      .map(([id]) => id);
  }

  /** Create an empty story for `kind` so there is a paragraph to click into. */
  private seedStory(which: BandWhich, kind: HeaderFooterKind): void {
    this.emptyStory(which, kind);
  }

  /** Make the story `which` of the shown kind one empty paragraph, its content gone (Insert > Page Number > Top or Bottom
   *  of Page, as Word replaces it): that paragraph's anchor, or null when the session refused. Not drawn again here. */
  emptyStory(which: BandWhich, kind: HeaderFooterKind = this.kindOf(which)): string | null {
    if (!this.bodyAnchorId) return null;
    const set = which === "header" ? this.bridge.SetHeaderText : this.bridge.SetFooterText;
    const res = this.callbacks.parseEdit(set(this.handle, this.storyOwner(which, kind) ?? this.bodyAnchorId, kind, ""));
    if (!res.success) return null;
    this.callbacks.refreshAnchorMap();
    this.sectionInfo = this.readSectionInfo(this.bodyAnchorId);
    // (under tracked changes the story's last paragraph is kept, and comes back as modified)
    return res.created?.[0]?.id ?? res.modified?.[0]?.id ?? null;
  }

  /**
   * The section whose story the current one shows, as an address for the section operations: in Word a section's header
   * and footer are the previous section's until it is given its own, so one that shows an earlier section's writes there,
   * and the first text put in a document with none goes to its first section, for every section to show. Null: the
   * current section itself. A first-page story is made in the section itself, whose option it belongs to.
   */
  private storyOwner(which: BandWhich, kind: HeaderFooterKind): string | null {
    const index = this.sectionInfo?.sectionIndex ?? 0;
    if (index === 0 || this.refsFor(which).some((r) => r.kind === kind && !r.inherited)) return null;
    const sections = this.sections().slice(0, index);
    const owner = sections.reverse().find((s) => ((which === "header" ? s.headerRefs : s.footerRefs) ?? []).some((r) => r.kind === kind && !r.inherited));
    if (owner) return kind === "first" && !owner.titlePage ? null : owner.anchorId ?? null;
    return kind === "first" ? null : sections[sections.length - 1]?.anchorId ?? null;
  }

  // ─── continuous view: bands ──────────────────────────────────────────

  private buildBand(which: BandWhich): HTMLElement {
    const band = document.createElement("div");
    band.className = "docx-hf-band";
    band.setAttribute("data-hf-band", which);

    const tag = document.createElement("div");
    tag.className = "docx-hf-tag";
    const label = document.createElement("span");
    label.className = "docx-hf-label";
    label.setAttribute("data-hf-label", "");
    label.textContent = KIND_LABELS.default[which];
    tag.appendChild(label);
    const kinds = document.createElement("span");
    kinds.className = "docx-hf-kinds";
    kinds.setAttribute("data-hf-kinds", "");
    kinds.hidden = true;
    tag.appendChild(kinds);
    const note = document.createElement("span");
    note.className = "docx-hf-inherited";
    note.setAttribute("data-hf-inherited-note", "");
    note.hidden = true;
    tag.appendChild(note);
    band.appendChild(tag);

    const body = document.createElement("div");
    body.className = "docx-hf-body";
    body.setAttribute("data-hf-body", "");
    band.appendChild(body);
    return band;
  }

  /** Which story paragraph a page-number insert targets: the focused one, else the last. */
  private pageNumberTarget(which: BandWhich): string | null {
    const host = this.pageRoot
      ? (this.activeHost && this.whichOf(this.activeHost) === which ? this.activeHost : null)
      : (which === "header" ? this.headerBand : this.footerBand);
    const body = host?.querySelector<HTMLElement>("[data-hf-body]");
    if (!body) return null;
    const focused = body.querySelector<HTMLElement>('[data-hf-focused="true"][data-hf-anchor]');
    const blocks = Array.from(body.querySelectorAll<HTMLElement>("[data-hf-anchor]"));
    return (focused ?? blocks[blocks.length - 1])?.getAttribute("data-hf-anchor") ?? null;
  }

  private renderBand(which: BandWhich): void {
    const band = which === "header" ? this.headerBand : this.footerBand;
    const body = band.querySelector<HTMLElement>("[data-hf-body]");
    if (!body) return;
    const kind = this.kinds[which];

    const label = band.querySelector<HTMLElement>("[data-hf-label]");
    if (label) label.textContent = this.text(KIND_LABELS[kind][which]);

    // The story switcher shows only when there is more than one story to switch between.
    const kinds = band.querySelector<HTMLElement>("[data-hf-kinds]");
    if (kinds) {
      const available = this.availableKinds(which);
      kinds.hidden = available.length < 2;
      kinds.replaceChildren();
      for (const k of available) {
        const button = document.createElement("button");
        button.type = "button";
        button.setAttribute("data-hf-kind", k);
        button.textContent =
          k === "default"
            ? (this.kindEnabled("even") ? "Odd pages" : "All pages")
            : k === "first" ? "First page" : "Even pages";
        button.toggleAttribute("data-on", k === kind);
        button.addEventListener("mousedown", (e) => e.preventDefault());
        button.addEventListener("click", () => this.setKind(which, k));
        kinds.appendChild(button);
      }
    }

    const inherited = this.sameAsPrevious(which, kind) && this.refFor(which, kind) !== null;
    band.toggleAttribute("data-hf-inherited", inherited);
    const note = band.querySelector<HTMLElement>("[data-hf-inherited-note]");
    if (note) {
      note.hidden = !inherited;
      note.textContent = inherited ? this.text(HEADER_FOOTER_TEXTS.sameAsPrevious) : "";
    }

    this.fillStoryBody(body, which, kind);
  }

  /** Render the story's paragraphs into `body` (a placeholder when there is no story yet). */
  private fillStoryBody(body: HTMLElement, which: BandWhich, kind: HeaderFooterKind): void {
    // A repaint replaces the story's nodes; if the caret was in one of them, put it back at the
    // end of the story (where a page-number field just landed) instead of dropping it.
    const hadFocus = body.contains(body.ownerDocument.activeElement);
    body.innerHTML = "";
    const band = body.closest<HTMLElement>("[data-hf-band]");
    const partUri = this.partUriFor(which, kind);
    const anchors = partUri ? this.storyAnchors(partUri) : [];
    if (anchors.length === 0) {
      body.appendChild(this.placeholder(which, kind));
      band?.setAttribute("data-hf-empty", "true");
      return;
    }
    band?.removeAttribute("data-hf-empty");
    let last: HTMLElement | null = null;
    for (const anchorId of anchors) {
      const el = this.callbacks.renderBlock(anchorId);
      if (!el) continue;
      body.appendChild(el);
      // Adopt BEFORE wiring: the editor resolves a block's anchor from `data-hf-anchor` first,
      // because a story paragraph's content-addressed unid can collide with another part's.
      this.adoptBlock(el, anchorId);
      this.callbacks.wireBlock(el);
      last = el;
    }
    if (hadFocus && last) placeCaretAtEnd(last);
  }

  /**
   * Mark a story paragraph as belonging to this region. The full anchor id is stamped alongside
   * `data-anchor` (which carries only the bare unid) so chrome can address the block without
   * going through the editor's unid map. Called on first render AND after an incremental swap.
   */
  adoptBlock(el: HTMLElement, anchorId: string): void {
    const body = this.blockRootOf(el);
    if (!body) return;
    el.setAttribute("data-hf-anchor", anchorId);
    if (el.dataset.hfAdopted === "true") return;
    el.dataset.hfAdopted = "true";
    el.addEventListener("focus", () => {
      body.querySelectorAll("[data-hf-focused]").forEach((sib) => sib.removeAttribute("data-hf-focused"));
      el.setAttribute("data-hf-focused", "true");
    });
  }

  private placeholder(which: BandWhich, kind: HeaderFooterKind): HTMLElement {
    const el = document.createElement("div");
    el.className = "docx-hf-placeholder";
    el.setAttribute("data-hf-placeholder", "");
    el.textContent = `No ${KIND_LABELS[kind][which].toLowerCase()} yet — click here to add one.`;
    el.addEventListener("mousedown", (event) => {
      event.preventDefault();
      if (!this.bodyAnchorId) return;
      this.seedStory(which, kind);
      this.refresh(which);
      const block = el.parentElement?.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]');
      if (block) placeCaretAtEnd(block);
    });
    return el;
  }
}

/** How long typing in a header or footer rests before its other pages show it. */
const TYPING_RESTS_MS = 500;

/** A presentation-only copy of a live story block for another page. */
function inertClone(el: HTMLElement): HTMLElement {
  const clone = el.cloneNode(true) as HTMLElement;
  for (const node of [clone, ...Array.from(clone.querySelectorAll<HTMLElement>("*"))]) {
    for (const attr of LIVE_BLOCK_ATTRS) node.removeAttribute(attr);
  }
  return clone;
}

/** Of `pages`, the one showing the most of itself in the window (null when none shows at all). */
function mostInView(pages: HTMLElement[]): HTMLElement | null {
  const view = pages[0]?.ownerDocument.defaultView;
  if (!view) return null;
  let best: HTMLElement | null = null;
  let most = 0;
  for (const page of pages) {
    const r = page.getBoundingClientRect();
    const shown = Math.min(r.bottom, view.innerHeight) - Math.max(r.top, 0);
    if (shown > most) { most = shown; best = page; }
  }
  return best;
}

function placeCaretAtStart(el: HTMLElement): void {
  const doc = el.ownerDocument;
  el.focus({ preventScroll: true });
  const sel = doc.getSelection();
  if (!sel) return;
  const range = doc.createRange();
  range.selectNodeContents(el);
  range.collapse(true);
  sel.removeAllRanges();
  sel.addRange(range);
}

function placeCaretAtEnd(el: HTMLElement): void {
  const doc = el.ownerDocument;
  el.focus({ preventScroll: true });
  const sel = doc.getSelection();
  if (!sel) return;
  const range = doc.createRange();
  range.selectNodeContents(el);
  range.collapse(false);
  sel.removeAllRanges();
  sel.addRange(range);
}

function caretFromPoint(doc: Document, x: number, y: number): { node: Node; offset: number } | null {
  const d = doc as Document & {
    caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null;
    caretRangeFromPoint?: (x: number, y: number) => Range | null;
  };
  const position = d.caretPositionFromPoint?.(x, y);
  if (position) return { node: position.offsetNode, offset: position.offset };
  const range = d.caretRangeFromPoint?.(x, y);
  return range ? { node: range.startContainer, offset: range.startOffset } : null;
}

/** Where the mouse is: a mouse event, or what a host kept of one (a menu is asked about after its click). */
export type MarginPoint = Pick<MouseEvent, "target" | "clientX" | "clientY">;

/** What the paginator lifted out of a header or footer onto its page: a framed page number, a footer text box. */
const LIFTED_STORY_SELECTOR = ".page-box > [data-docx-running-story-content]";

/** The anchor of the story paragraph a lifted frame shows, or null. */
function liftedAnchorOf(frame: HTMLElement): string | null {
  return frame.querySelector<HTMLElement>("[data-source-anchor-id]")?.dataset.sourceAnchorId ?? null;
}

/** Which story a header or footer paragraph's anchor ("p:ftr1:…", "p:hdr2:…") belongs to, or null. */
function storyOfAnchor(anchor: string): BandWhich | null {
  const part = anchor.split(":")[1] ?? "";
  return part.startsWith("ftr") ? "footer" : part.startsWith("hdr") ? "header" : null;
}

/**
 * Once an area shows its story from the session (live, or a live story's copy), its paragraphs come flat, a framed one
 * too: each paragraph the paginator lifted onto the page in a frame is put where that frame stood (measured once, before
 * the lifted copy is hidden), as Word draws a page number framed at the margin, and the lifted copy is hidden, or the
 * page showed the number twice and the copy, on top, took the clicks.
 */
function showFramesInArea(area: HTMLElement, page: HTMLElement): void {
  const which = area.classList.contains("page-footer") ? "footer" : "header";
  for (const lifted of Array.from(page.querySelectorAll<HTMLElement>(":scope > [data-docx-running-story-content]"))) {
    const anchor = liftedAnchorOf(lifted);
    if (!anchor || storyOfAnchor(anchor) !== which) continue;
    const unid = anchor.split(":").pop() ?? "";
    const block = Array.from(area.querySelectorAll<HTMLElement>("[data-anchor]")).find((b) =>
      b.getAttribute("data-hf-anchor") === anchor || b.getAttribute("data-anchor") === unid);
    if (!block) continue;
    if (lifted.dataset.hfLeft === undefined) {
      // (in the area's own pixels: a zoomed page stack scales what getBoundingClientRect reads)
      const box = area.getBoundingClientRect();
      const at = lifted.getBoundingClientRect();
      const scale = box.width > 0 ? area.offsetWidth / box.width : 1;
      lifted.dataset.hfLeft = String((at.left - box.left) * scale);
      lifted.dataset.hfTop = String((at.top - box.top) * scale);
    }
    block.style.position = "absolute";
    block.style.left = `${lifted.dataset.hfLeft}px`;
    block.style.top = `${lifted.dataset.hfTop}px`;
    lifted.style.display = "none";
  }
}
