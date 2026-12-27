/**
 * DocxEditor — a framework-agnostic, in-browser DOCX block editor.
 *
 * Architecture (see docs/architecture/ir_editor_feasibility.md, "Option B"):
 *   - model-of-record: a live DocxSession in WASM (lossless save);
 *   - rendering: WmlToHtmlConverter HTML (faithful) stamped with data-anchor;
 *   - editing: each block is contenteditable; on commit, the edit goes through
 *     DocxSession by anchor, then ONLY that block is re-rendered from the live
 *     session (session-attached RenderBlockHtml) and patched into the DOM.
 *
 * The IR/anchor system is the addressing spine; the live OOXML is the truth.
 * This is the pure-TypeScript core; a React wrapper can sit on top.
 *
 * MVP scope: per-block, commit-on-blur editing of paragraphs/headings. An edited
 * block's content is replaced from its plain text (inline formatting within an
 * edited block is not preserved — a documented MVP limit); UNTOUCHED blocks keep
 * full fidelity, and save() is lossless for them.
 */

import { DRAWING_HOST_ATTRIBUTE, HOSTS_PROMOTED_DRAWING_ATTRIBUTE, liftedDrawingHomes, paginateHtml } from "./pagination.js";
import { startSpan, timed } from "./timing.js";
import { drawLineNumbers, hasLineNumbers } from "./line-numbers.js";
import { applyUnroundedNormalLineHeights } from "./line-metrics.js";
import { DocumentViewport } from "./viewport.js";
import type { ColumnWidth } from "./viewport.js";
import {
  adoptPageSplitRests,
  canSplitParagraph,
  carryPageSplit,
  hasPageSplits,
  PAGE_SPLIT_ATTRIBUTE,
  PAGE_SPLIT_OF_ATTRIBUTE,
  PAGE_SPLIT_REST_ATTRIBUTE,
  pageAt,
  pageSplitKey,
  pageSplitRestOn,
  pageSplitRests,
  pageSplitStart,
  pagesWithSplits,
  scrollPageSplit,
  splitParagraphOf,
  syncPageSplits,
} from "./page-split.js";
import { parseSectionDimensions } from "./page-geometry.js";
import { formatPageNumber, setFieldShownText } from "./page-number-format.js";
import { HeaderFooterRegion } from "./editor-headerfooter.js";
import { countedText, FieldTexts } from "./field-text.js";
import type { BandWhich } from "./editor-headerfooter.js";
import { CommentGutter, COMMENT_GUTTER_CSS } from "./editor-comments.js";
import type { CommentTarget } from "./editor-comments.js";
import {
  draggable,
  dropTargetForElements,
  monitorForElements,
} from "@atlaskit/pragmatic-drag-and-drop/element/adapter";
import { setCustomNativeDragPreview } from "@atlaskit/pragmatic-drag-and-drop/element/set-custom-native-drag-preview";
import { pointerOutsideOfPreview } from "@atlaskit/pragmatic-drag-and-drop/element/pointer-outside-of-preview";
import {
  autoScrollForElements,
  autoScrollWindowForElements,
} from "@atlaskit/pragmatic-drag-and-drop-auto-scroll/element";
import { ProjectionScopes, TrackedChangeMode } from "./types.js";
import { requireRevisionIdentitySupport } from "./session.js";
import type {
  CommentListEntry,
  EditErrorCode,
  EditResult,
  FormattingInspection,
  FormatOp,
  RunFormattingInfo,
  StyleDefinitionOp,
  InlineSpan,
  HeaderFooterKind,
  HyperlinkInfo,
  BookmarkInfo,
  DocumentRange,
  OutlineEntry,
  ImageInsertOptions,
  TextBoxInsertOptions,
  TextBoxOccurrence,
  TextBoxFormat,
  TextBoxVerticalAnchor,
  ImageOccurrence,
  FloatingImageLayout,
  ListFormat,
  ListLevelInfo,
  ListLevelSpec,
  NumberFormat,
  PageSetupOp,
  TabStop,
  TabStopsInfo,
  ColumnsOp,
  ColumnsApplyTo,
  ParagraphFormatting,
  RevisionListEntry,
  RevisionIdentity,
  RevisionAuthorNameInfo,
  SectionInfo,
  LineNumbering,
  SectionStart,
  StyleInfo,
  TableBorderSpec,
  TablePropertiesOp,
  TablePropertiesInfo,
  TableRowOptions,
  TableRowHeightRule,
  TableCellMargins,
  CellPropertiesOp,
  TableCellScope,
  TableOfContentsOptions,
  TableOfFiguresOptions,
  TableOfAuthoritiesOptions,
  CitationOptions,
  CitationInfo,
  CitationMarkInfo,
  CaptionOptions,
  CaptionInfo,
  ReferenceTargetPart,
  CrossReferenceOptions,
  UpdateFieldsOptions,
} from "./types.js";
import { diffUnits, needsRemount, tokenOf, unidOf } from "./editor-reconcile.js";
import { EditorCommandError, editorCommands, runEditorCommand } from "./editor-commands.js";
import type { EditorCommandArgs, EditorCommandInfo } from "./editor-commands.js";
import { imageOnlyDelta, patchImageAttributes } from "./editor-image-patch.js";
import { PictureOverlay } from "./editor-picture.js";
import { cleanPastedHtml, pastedPlainText, serializePaste } from "./paste-html.js";
import { extractPastedFields, FIELD_MARK_PATTERN } from "./paste-fields.js";
import { FORMAT_PAINTER_CSS, pickRunFormat, runOpFromDirect, wordSpanAt } from "./format-painter.js";
import { compileFind, expandReplacement, type FindOptions } from "./find-query.js";
import { changeCase, DEFAULT_HEADLINE_CASE_LISTS, nextCycleCase, type CaseMode, type HeadlineCaseLists } from "./change-case.js";
import type { RenderPlan, RenderUnit, UnitDiff } from "./editor-reconcile.js";
import { type CachedUnitNode, UnitHtmlCache } from "./editor-unit-cache.js";
import { OutlineLayer, isOutlineHidden, type OutlineBlock } from "./editor-outline.js";
import {
  CELL_SELECTED_CLASS, CELL_SELECTING_ATTR, TableGrid, TableHandle, commonTableCells, ensureCellSelectionStyles, ownCell,
  type CellRect,
} from "./cell-selection.js";

/** The subset of WASM bridge exports the editor needs (as exposed on `window.Docxodus`). */
export interface DocxEditorExports {
  DocxSessionBridge: {
    GetVersion?: (handle: number) => string;
    OpenSession: (bytes: Uint8Array, settingsJson: string) => number;
    CloseSession: (handle: number) => void;
    CreateBlankDocx: () => Uint8Array;
    Project: (handle: number) => string;
    ReplaceText: (handle: number, anchor: string, md: string) => string;
    ReplaceTextAtSpan: (
      handle: number,
      anchor: string,
      spanStart: number,
      spanLength: number,
      replace: string,
      deletedTextSide?: string,
    ) => string;
    /** `deletedTextSide`: "before" | "after" | "" — see `splitSideAt`; an engine older than issue #1958 ignores it. */
    SplitParagraph: (handle: number, anchor: string, offset: number, deletedTextSide?: string) => string;
    MergeParagraphs: (handle: number, first: string, second: string) => string;
    /** An anchor's live facts (`AnchorInfo` JSON); its visibleText checks a merge's join. */
    GetAnchorInfo?: (handle: number, anchorId: string) => string;
    DeleteBlock: (handle: number, anchor: string) => string;
    /** Delete the sibling blocks from `fromAnchor` up to (not including) `toAnchorExclusive`. */
    DeleteRange?: (handle: number, fromAnchor: string, toAnchorExclusive: string) => string;
    BeginTransaction?: (handle: number) => number;
    CommitTransaction?: (transactionHandle: number) => void;
    RollbackTransaction?: (transactionHandle: number) => void;
    MoveBlock?: (handle: number, sourceAnchor: string, targetAnchor: string, pos: string) => string;
    MoveBlockRange?: (handle: number, firstAnchor: string, lastAnchor: string, targetAnchor: string, pos: string) => string;
    ListOutline?: (handle: number) => string;
    InsertParagraph?: (handle: number, anchor: string, pos: string, md: string) => string;
    /** JSON `{anchorId, before, after}[]`: where a block may legally move, per side. Optional —
     *  without it the drag UI offers every block and lets the engine refuse, as it did before. */
    ValidMoveTargets?: (handle: number, sourceAnchor: string) => string;
    InsertHorizontalRule: (handle: number, anchor: string, pos: string, ruleJson: string) => string;
    InsertTable: (
      handle: number,
      anchor: string,
      pos: string,
      rows: number,
      cols: number,
      optionsJson: string,
    ) => string;
    InsertTableRow: (handle: number, cellAnchor: string, pos: string) => string;
    InsertTableColumn: (handle: number, cellAnchor: string, pos: string) => string;
    DeleteTableRow: (handle: number, cellAnchor: string) => string;
    DeleteTableColumn: (handle: number, cellAnchor: string) => string;
    ApplyFormat: (handle: number, anchor: string, spanJson: string, opJson: string) => string;
    SetParagraphStyle: (handle: number, anchor: string, styleId: string) => string;
    SetParagraphFormat: (handle: number, anchor: string, opJson: string) => string;
    ApplyListFormat: (handle: number, anchor: string, kind: string) => string;
    SetListLevel: (handle: number, anchor: string, delta: number) => string;
    GetListMembership: (handle: number, anchor: string) => string;
    GetListLevels?: (handle: number, anchor: string) => string;
    SetListLevels?: (handle: number, anchor: string, levelsJson: string) => string;
    ContinueNumbering?: (handle: number, anchor: string) => string;
    SetListMembership?: (handle: number, anchor: string, numId: number, level: number) => string;
    SetListStartOverride?: (handle: number, anchor: string, value: number) => string;
    RenderBlockHtml: (
      handle: number,
      anchorId: string,
      cssPrefix: string,
      fabricateClasses: boolean,
    ) => string;
    RenderBlockHtmlForReview?: (
      handle: number,
      anchorId: string,
      cssPrefix: string,
      fabricateClasses: boolean,
      renderTrackedChanges: boolean,
    ) => string;
    /** Session-attached full-document render (optional: older WASM bundles lack it). */
    RenderHtml?: (
      handle: number,
      cssPrefix: string,
      fabricateClasses: boolean,
      paginated: boolean,
      scale: number,
    ) => string;
    RenderHtmlForReview?: (
      handle: number,
      cssPrefix: string,
      fabricateClasses: boolean,
      paginated: boolean,
      scale: number,
      renderTrackedChanges: boolean,
    ) => string;
    Save: (handle: number) => Uint8Array;
    /** Save keeping the projector's Unid bookkeeping — remount only, never a user download.
     *  Optional so a bridge predating it still satisfies this type. */
    SaveWithAnchorIds?: (handle: number) => Uint8Array;
    Undo: (handle: number) => boolean;
    Redo: (handle: number) => boolean;
    /** Header/footer region: the section a body anchor belongs to (kind → part mapping). */
    GetSectionInfo: (handle: number, anchorId: string) => string;
    /** Every body section's GetSectionInfo object, in document order, from one walk (a JSON array).
     *  Optional so a bridge predating it still satisfies this type. */
    ListSections?: (handle: number) => string;
    /** Custom document properties (docProps/custom.xml): optional, older bundles predate them. */
    ListCustomProperties?: (handle: number) => string;
    SetCustomProperty?: (handle: number, name: string, value: string | null) => string;
    SetHeaderText: (handle: number, anchor: string, kind: string, markdown: string) => string;
    SetFooterText: (handle: number, anchor: string, kind: string, markdown: string) => string;
    InsertPageNumberField: (handle: number, anchor: string, field: string, format: string) => string;
    EnsureHeaderFooterVisible: (handle: number, anchor: string, kind: string) => string;
    SetPageNumbering: (handle: number, anchor: string, opJson: string) => string;
    ClearPageNumbering: (handle: number, anchor: string) => string;
    /** Note authoring (optional: older WASM bundles predate it). */
    InsertFootnote?: (
      handle: number,
      anchor: string,
      characterOffset: number,
      markdown: string,
    ) => string;
    InsertEndnote?: (
      handle: number,
      anchor: string,
      characterOffset: number,
      markdown: string,
    ) => string;
    /** Native comment authoring (optional: older WASM bundles predate it; issue #580). */
    AddComment?: (
      handle: number,
      anchor: string,
      spanJson: string,
      author: string,
      initials: string,
      date: string,
      markdown: string,
    ) => string;
    SetCommentResolved?: (handle: number, commentAnchor: string, resolved: boolean) => string;
    ListComments?: (handle: number) => string;
    AddCommentReply?: (
      handle: number,
      parentCommentAnchor: string,
      author: string,
      initials: string,
      date: string,
      markdown: string,
    ) => string;
    UpdateComment?: (handle: number, commentAnchor: string, markdown: string) => string;
    RemoveComment?: (handle: number, commentAnchor: string) => string;
    /** The editor's own render profile as one JSON object — the comment-aware twin of
     *  RenderHtml / RenderBlockHtml / RenderBlocksHtml (optional: older bundles lack it). */
    RenderEditorHtml?: (handle: number, optionsJson: string) => string;
    RenderEditorBlockHtml?: (handle: number, anchorId: string, optionsJson: string) => string;
    RenderEditorBlocksHtml?: (handle: number, anchorIdsJson: string, optionsJson: string) => string;
    RenderEditorChromeHtml?: (handle: number, optionsJson: string) => string;
    RenderEditorRangeHtml?: (handle: number, anchorIdsJson: string, optionsJson: string) => string;
    /** Optional, a host's: start rendering these windows (each the exact anchorIdsJson a later
     *  RenderEditorRangeHtml call will pass, in order) ahead of those calls, e.g. on another
     *  thread while the page places the windows before. The calls still answer as without it. */
    PrefetchEditorRanges?: (handle: number, windowsJson: string, optionsJson: string) => void;
    /** Optional: a key for what a body unit's render reads besides its own XML. With it, page
     *  view's rebuild after an edit renders only the units that changed (see UnitHtmlCache). */
    GetRenderContextKey?: (handle: number) => string;
    /** Review-mode controls (optional). */
    SetTrackedChanges?: (handle: number, mode: number) => void;
    SetRevisionAuthor?: (handle: number, author: string) => void;
    SetRevisionIdentities?: (handle: number, identitiesJson: string) => void;
    GetRevisionAuthorNameStatus?: (handle: number, author: string) => string;
    ListRevisions?: (handle: number) => string;
    AcceptRevision?: (handle: number, revisionId: string) => string;
    RejectRevision?: (handle: number, revisionId: string) => string;
    AcceptAllRevisions?: (handle: number) => string;
    RejectAllRevisions?: (handle: number) => string;
    /** Links, images, references (optional). */
    ListHyperlinks?: (handle: number, scopes: number) => string;
    AddHyperlink?: (
      handle: number,
      anchor: string,
      start: number,
      length: number,
      kind: string,
      target: string,
    ) => string;
    RemoveHyperlink?: (handle: number, hyperlinkId: string) => string;
    ListBookmarks?: (handle: number, scopes: number) => string;
    AddBookmark?: (handle: number, name: string, startAnchor: string, startOffset: number, endAnchor: string, endOffset: number) => string;
    MoveBookmark?: (handle: number, name: string, startAnchor: string, startOffset: number, endAnchor: string, endOffset: number) => string;
    RemoveBookmark?: (handle: number, name: string) => string;
    AddReferenceBookmark?: (handle: number, anchor: string) => string;
    AddReferenceBookmarkPart?: (handle: number, anchor: string, part: string) => string;
    InsertCaption?: (handle: number, anchor: string, optionsJson: string) => string;
    ListCaptions?: (handle: number) => string;
    UpdateFields?: (handle: number, optionsJson: string) => string;
    ExpandRangeToFields?: (handle: number, startAnchor: string, startOffset: number, endAnchor: string, endOffset: number) => string;
    RepairFields?: (handle: number, anchorId: string) => string;
    InsertCrossReference?: (handle: number, anchor: string, characterOffset: number, bookmarkName: string, optionsJson: string) => string;
    InsertField?: (handle: number, anchor: string, characterOffset: number, code: string, cachedResult: string) => string;
    SetFieldCode?: (handle: number, anchor: string, characterOffset: number, code: string) => string;
    InsertImage?: (
      handle: number,
      anchor: string,
      characterOffset: number,
      imageBase64: string,
      optionsJson: string,
    ) => string;
    /** JSON `ImageOccurrence[]`, and the removal of one; a picture an edit took out is removed by its id. */
    ListImages?: (handle: number, scopes: number) => string;
    /** Word's Insert > Text Box (fork); `created[0]` is the box's first paragraph. */
    InsertTextBox?: (handle: number, anchor: string, characterOffset: number, optionsJson: string) => string;
    ListTextBoxes?: (handle: number) => string;
    SetTextBoxFormat?: (handle: number, textBoxId: string, formatJson: string) => string;
    RemoveTextBox?: (handle: number, textBoxId: string) => string;
    RemoveHorizontalLine?: (handle: number, anchor: string, index: number) => string;
    SetImageDimensions?: (handle: number, imageId: string, dimensionsJson: string) => string;
    SetImageMetadata?: (handle: number, imageId: string, altText: string | null, title: string | null) => string;
    SetImageFloatingLayout?: (handle: number, imageId: string, layoutJson: string) => string;
    SetImagePlacement?: (handle: number, imageId: string, placement: string, layoutJson: string | null) => string;
    ReplaceImage?: (handle: number, imageId: string, imageBase64: string) => string;
    RemoveImage?: (handle: number, imageId: string) => string;
    InsertTableOfContents?: (handle: number, anchor: string, pos: string, optionsJson: string) => string;
    InsertTableOfFigures?: (handle: number, anchor: string, pos: string, optionsJson: string) => string;
    InsertTableOfAuthorities?: (handle: number, anchor: string, pos: string, optionsJson: string) => string;
    MarkCitation?: (handle: number, startAnchor: string, startOffset: number, endAnchor: string, endOffset: number, optionsJson: string) => string;
    MarkAllCitations?: (handle: number, optionsJson: string) => string;
    ListCitations?: (handle: number) => string;
    ListCitationMarks?: (handle: number) => string;
    RemoveCitationMarks?: (handle: number, startAnchor: string, startOffset: number, endAnchor: string, endOffset: number) => string;
    RemoveCitation?: (handle: number, shortCitation: string) => string;
    /** Paste (optional): the clipboard's HTML as XHTML, or plain text, at a caret. */
    InsertHtml?: (
      handle: number,
      anchor: string,
      characterOffset: number,
      replaceLength: number,
      html: string,
      optionsJson: string,
    ) => string;
    InsertPastedText?: (handle: number, anchor: string, characterOffset: number, replaceLength: number, text: string) => string;
    /** Table cell structure and appearance (optional). */
    MergeCells?: (handle: number, cellAnchor: string, rowSpan: number, colSpan: number, content: string) => string;
    UnmergeCells?: (handle: number, cellAnchor: string) => string;
    SetTableBorders?: (handle: number, cellAnchor: string, specJson: string) => string;
    SetCellShading?: (handle: number, cellAnchor: string, fill: string, scope: string) => string;
    SetRepeatHeaderRow?: (handle: number, cellAnchor: string, repeat: boolean) => string;
    SetTableRowOptions?: (handle: number, cellAnchor: string, repeatHeader: boolean | null,
      allowBreakAcrossPages: boolean | null, heightTwips: number | null, heightRule: string) => string;
    SetColumnWidths?: (handle: number, cellAnchor: string, widthsJson: string) => string;
    /** Table Properties (optional: older engine builds lack them). */
    SetTableProperties?: (handle: number, cellAnchor: string, opJson: string) => string;
    SetCellProperties?: (handle: number, cellAnchor: string, opJson: string, scope: string) => string;
    GetTableProperties?: (handle: number, cellAnchor: string) => string;
    /** Section page setup and header/footer flags (optional). */
    SetPageSetup?: (handle: number, anchor: string, opJson: string) => string;
    /** Tab stops (optional: older engine builds lack them). */
    SetTabStops?: (handle: number, anchorId: string, stopsJson: string) => string;
    GetTabStops?: (handle: number, anchorId: string) => string;
    SetDefaultTabStop?: (handle: number, twips: number) => string;
    /** Create or change a style (optional: older engine builds lack it). */
    SetStyle?: (handle: number, opJson: string) => string;
    /** Copy Styles from another file (optional: older engine builds lack it). */
    ListStylesIn?: (documentBase64: string) => string;
    CopyStyles?: (handle: number, documentBase64: string, styleIdsJson: string) => string;
    DeleteStyle?: (handle: number, styleId: string) => string;
    /** Word's Layout > Breaks (optional: absent on older bundles). */
    InsertSectionBreak?: (handle: number, anchor: string, offset: number, sectionStart: string) => string;
    RemoveSectionBreak?: (handle: number, anchor: string) => string;
    InsertBreak?: (handle: number, anchor: string, offset: number, kind: string) => string;
    /** Word's Layout > Columns (optional: absent on older bundles). */
    SetColumns?: (handle: number, anchor: string, offset: number, opJson: string, applyTo: string, endAnchor: string, endOffset: number) => string;
    SetHeaderFooterKindEnabled?: (handle: number, anchor: string, kind: string, enabled: boolean) => string;
    /** Introspection (optional). */
    ListStyles?: (handle: number) => string;
    GetFormatting?: (handle: number, anchorId: string) => string;
    ReplaceTextRange?: (handle: number, anchor: string, find: string, replace: string, optionsJson: string) => string;
    /** Incremental-reconcile endpoints (optional: older WASM bundles predate them;
     *  the editor falls back to full remounts / full projections without them). */
    ListBlocks?: (handle: number) => string;
    ListRenderedBlocks?: (handle: number, renderTrackedChanges: boolean) => string;
    ListNotes?: (handle: number, endnotes: boolean) => string;
    ListAnchors?: (handle: number) => string;
    ListAnchorIds?: (handle: number) => string;
    RenderBlocksHtml?: (
      handle: number,
      anchorIdsJson: string,
      cssPrefix: string,
      fabricateClasses: boolean,
    ) => string;
    RenderBlocksHtmlForReview?: (
      handle: number,
      anchorIdsJson: string,
      cssPrefix: string,
      fabricateClasses: boolean,
      renderTrackedChanges: boolean,
    ) => string;
  };
  DocumentConverter: {
    ConvertDocxToHtmlComplete: (...args: any[]) => string;
  };
}

export interface DocxEditorOptions {
  /** CSS class prefix for rendered HTML. Default "docx-". */
  cssPrefix?: string;
  /**
   * Fabricate CSS classes (vs inline styles). Default FALSE for the editor: a per-block
   * re-render must be self-contained, but fabricated class names are per-conversion and
   * have no matching stylesheet on the page, so re-rendered blocks would lose styling.
   * Inline styles keep every block's formatting intact on incremental re-render.
   */
  fabricateClasses?: boolean;
  /** Make paragraph/heading blocks editable. Default true. */
  editable?: boolean;
  /** Render block-flow pages (page boxes via pagination.ts) vs a continuous view. Default false. */
  paginated?: boolean;
  /** Author-pinned page render scale (1.0 = 100%). Default 1. */
  scale?: number;
  /**
   * How the continuous view sizes its text column. `"section"` (default) uses the width the
   * document's `w:sectPr` defines, so line breaking matches Word on every screen; `"fluid"`
   * lets the column follow the host, the pre-geometry behavior.
   */
  columnWidth?: ColumnWidth;
  /**
   * Zoom the page down to fit a host narrower than it, the way a word processor's
   * fit-to-width does, instead of letting it overflow. Default true.
   */
  fitToWidth?: boolean;
  /**
   * Start in Word's Page Width ("width") or One Page ("page") zoom instead of the `scale`: the
   * pages are attached at that zoom, so no second layout follows the mount (a zoom changed after
   * it lays a long document out again: ~1 s on a 440-page one on a slow PC).
   */
  fit?: "width" | "page";
  /**
   * In page view, let a paragraph that does not fit on its page run on to the next, as Word does: its later lines
   * stand on the next page while it stays one editable block (page-split.ts). Default true. Off, every paragraph is
   * whole on one page, and one longer than a page is cut off at its foot. See {@link DocxEditor.setSplitParagraphs}.
   */
  splitParagraphs?: boolean;
  /**
   * Render docked Header/Footer editing bands around the body flow. Default FALSE — with it off
   * the editor's DOM is unchanged, so existing consumers are unaffected. When on, the body flow
   * is wrapped in a `.docx-body-flow` element that becomes the edit root, keeping band blocks out
   * of the body's block list (which indexes remount focus).
   */
  headerFooter?: boolean;
  /** Enable the editor-owned block drag handle. Default false (the ribbon defaults it to true). */
  blockDrag?: boolean;
  /** How editor mutations are recorded. RenderInline enables native Word revisions. */
  trackedChanges?: TrackedChangeMode;
  /**
   * Whether the document's tracked revisions render inline (`ins`/`del`) or as if every change
   * were accepted, independently of how `trackedChanges` records edits. Unset, it follows
   * `trackedChanges`: shown under RenderInline, hidden otherwise.
   */
  showRevisions?: boolean;
  /** Author stamped on native Word revisions. Default "docxodus". */
  revisionAuthor?: string;
  /** Account identifiers for ownership; absent, null or empty retains display-name ownership. */
  revisionIdentities?: readonly RevisionIdentity[] | null;
  /**
   * Keep the document as it was opened so the session can report what changed since
   * (`GetDiff`, `GetSemanticChanges`, delivery evidence). Default false: the editor never asks,
   * and the snapshot is a whole-document projection taken while the document opens (most of
   * that call on a long document).
   */
  sessionDiff?: boolean;
  /**
   * Render comments Word-style: the commented range highlighted inline and each thread as a
   * bubble in a gutter beside the page. Default true. With it off the document renders without
   * comment markup at all (the pre-gutter behaviour).
   */
  comments?: boolean;
  /** Author stamped on comments posted from the gutter. Defaults to `revisionAuthor`. */
  commentAuthor?: string;
  /**
   * How typing becomes undo steps. `"block"` (the default): a block's typing commits when the
   * block loses focus or a command runs, so one Undo takes back everything typed in it since.
   * `"word"`, as Word does: the typing also commits as each word ends (a space typed after it) and
   * after a pause of a second, so Undo takes it back a word at a time. Each commit is one session
   * edit, so `"word"` suits an engine that answers in a few milliseconds.
   */
  typingUndo?: "block" | "word";
  /**
   * The levels every NEW list starts from (Word's "set as default" for a multilevel list): when
   * the Numbering button or a numbering format makes paragraphs a list, these are written into
   * it. A numbered list (`decimal`) takes them whole; any other format (bullets, letters) takes
   * only their positions. Unset, a new list has the engine's own levels. `setListDefaults`
   * changes them later.
   */
  listDefaults?: ListLevelSpec[];
  /**
   * Headline Case's word lists (small words, always lower case, always as written); unset, the
   * built-in ones ({@link DEFAULT_HEADLINE_CASE_LISTS}). A host that keeps them in a file reads
   * it with {@link parseHeadlineCaseLists}. `setHeadlineCaseLists` changes them later.
   */
  headlineCaseLists?: HeadlineCaseLists;
  /**
   * Word's Show/Hide ¶: a ¶ at the end of every paragraph and an arrow in every tab, drawn over
   * the text (nothing moves, and nothing is saved). `setShowFormattingMarks` changes it later.
   */
  showFormattingMarks?: boolean;
  /**
   * Initials stamped on `commentAuthor`'s comments and replies (`w:initials`, shown in Word's
   * balloons). Defaults to the first letter of each word of the author's name, as Word makes them.
   */
  commentInitials?: string;
  /** Called after a block edit commits (with the affected anchor). */
  onEdit?: (info: { anchorId: string; unid: string }) => void;
  /**
   * Called when the engine rejects an edit. The editor has already put the affected block back
   * to the session's content, so the screen never shows text the document does not hold. When no
   * handler is set, the editor logs the rejection with `console.warn` instead.
   */
  onEditFailed?: (info: EditFailure) => void;
  /**
   * What Ctrl+V does with the source's formatting: `"merge"` (the default, Word's Merge Formatting:
   * paragraphs, headings, lists, tables, links and emphasis come along, fonts, sizes and colors are
   * the document's), `"keep"` (Keep Source Formatting) or `"text"` (Keep Text Only).
   * Ctrl+Alt+Shift+V always pastes the text only (Ctrl+Shift+V pastes copied formatting, as in Word).
   */
  pasteFormatting?: PasteFormatting;
  /** Called when Format Painter turns on (`"once"`, `"sticky"`) or off, so a button can show it. */
  onFormatPainterChange?: (state: FormatPainterState) => void;
  /** Called when Show/Hide ¶ turns on or off, so a button can show it. */
  onFormattingMarksChange?: (on: boolean) => void;
  /** Called when a picture is selected or deselected, and after the selected picture changes. */
  onPictureChange?: (picture: PictureInfo | null) => void;
  /** Called when the caret goes into a text box or leaves it, when a box is selected or deselected,
   *  and after the box changes (Word's Shape Format tab). */
  onTextBoxChange?: (box: TextBoxInfo | null) => void;
  /**
   * Find the bytes of a pasted picture the page cannot fetch itself, such as Word's
   * `file:///…/clip_image001.png`: a `data:` URL, or null to leave the picture out. Pictures on
   * the web are fetched by the page; without this, local ones are left out.
   */
  resolvePasteImage?: (src: string) => Promise<string | null>;
  /**
   * (dAHKxodus fork) Ctrl+click on a link to a web or mail address, as Word follows one: the host opens `href` (its
   * browser, its mail program). Only http, https and mailto addresses are handed on. Without it, the page opens the
   * address in a new window. A link to a place in the document is followed by the editor itself.
   */
  onOpenLink?: (href: string) => void;
  /** (dAHKxodus fork) The line a link's tooltip ends in, under its address; default "Ctrl+Click to follow link". */
  followLinkText?: string;
  /** Called after a successful block move. */
  onMove?: (info: { sourceAnchorId: string; destinationAnchorId: string }) => void;
  /** Called when the caret enters or leaves a header/footer story (`null` = back in the body). */
  onStoryChange?: (which: BandWhich | null) => void;
  /** Called after every comment-gutter layout with thread counts and the active thread. */
  onCommentsChange?: (info: { threads: number; open: number; active: string | null }) => void;
}

/** Options for {@link DocxEditor.openAsync}: the mount's window size and a progress callback. */
export interface DocxEditorOpenAsyncOptions extends DocxEditorOptions {
  /**
   * Body units (top-level paragraphs and tables) mounted per task before yielding to the event
   * loop. Default 24 — on the reference 17-page document that is a ~50 ms task. A window is
   * extended past the size so it never ends inside a border box the renderer groups adjacent
   * paragraphs into.
   */
  windowSize?: number;
  /** Body units in the FIRST window only (default: `windowSize`): a small first window puts the
   *  document's start in front of the reader sooner, larger ones after it keep the total down. */
  firstWindowSize?: number;
  /** Called after each window lands with the count of body units mounted so far. */
  onProgress?: (mounted: number, total: number) => void;
  /**
   * Page view only. Given, page view mounts window by window too (without it, it renders the
   * document in one go): after the first window this is called once with the document so far —
   * head content and the body's first units, in the form {@link DocxEditor.mountPreview} takes —
   * so a host can show its first pages while the rest renders and the whole is laid out.
   * In the continuous view it is called with null instead: the container itself already holds
   * the first window, laid out at the section's width, and a host may show it while the rest lands.
   */
  onPreview?: (html: string | null) => void;
}

/** Options of {@link DocxEditor.mountPreview}. */
/**
 * The pages {@link DocxEditor.pageMap} and {@link DocxEditor.updateFields} take page numbers from, laid out off
 * screen instead of read from the page view: `splitParagraphs` lays the pages out as a print of the document does
 * (a paragraph in one element per page, the baselines Word's); `trackedChanges` says whether the tracked
 * changes are drawn (absent: as the editor shows them).
 */
export interface PageMapLayout {
  splitParagraphs?: boolean;
  trackedChanges?: boolean;
}

export interface DocxEditorPreviewOptions {
  /** The pages' scale, as the editor's own `scale` option. Default 1. */
  scale?: number;
  fitToWidth?: boolean;
  /** An editor whose zoom the preview takes (Page Width, One Page or its zoom), e.g. the
   *  document the new one is about to replace. */
  zoomLike?: DocxEditor | null;
  /** Page Width or One Page, when there is no `zoomLike` (see the editor's `fit` option). */
  fit?: "width" | "page";
  /** As the editor's own `splitParagraphs` option. Default true. */
  splitParagraphs?: boolean;
}

/**
 * Word's Page Setup, as {@link DocxEditor.setPageSetup} takes it — the session's own
 * {@link PageSetupOp} (all twips; omit = unchanged), so the two cannot drift.
 */
export type EditorPageSetup = PageSetupOp;

/**
 * What a ruler shows for the caret's paragraph ({@link DocxEditor.rulerState}). Positions are
 * client pixels (as `getBoundingClientRect` gives them); lengths are twips.
 */
export interface EditorRulerState {
  /** The page's edges: the page box in page view, the section's sheet in continuous view. */
  pageLeft: number;
  pageRight: number;
  /** The section's text column (inside the left and right margins). */
  textLeft: number;
  textRight: number;
  /** Where the paragraph's indent 0 lies, left and right: the text column, a table cell's text
   *  area or a newspaper column. Tab positions count from `originLeft` too. */
  originLeft: number;
  originRight: number;
  /** How far the paragraph's indents may reach: a table cell's edges, else the page's. */
  boundsLeft: number;
  boundsRight: number;
  /** In a table cell: the caret row's column boundaries (client x of each cell's left edge after
   *  the first, then the last cell's right edge), each with the grid column it starts (the last:
   *  the grid's column count), and the table grid's widths in twips. */
  table?: { boundaries: { x: number; grid: number }[]; widthsTwips: number[] };
  /** Screen pixels per twip at the current zoom. */
  pxPerTwip: number;
  /** True when the paragraph's origin is the section's text column, so dragging a margin edge
   *  changes the section's page margins. */
  inSectionColumn: boolean;
  marginLeftTwips: number;
  marginRightTwips: number;
  leftIndent: number;
  rightIndent: number;
  /** The first line's indent from `leftIndent`: positive for a first-line indent, negative for a
   *  hanging one. */
  firstLine: number;
  /** The tab stops in effect (from the active paragraph), and the default interval after them. */
  tabs: Required<TabStop>[];
  defaultTabStopTwips: number;
}

/** One hit from {@link DocxEditor.find}: a content-offset span inside an editable block. */
export interface EditorMatch {
  block: HTMLElement;
  start: number;
  /** Length in `block` (to the block's end when the hit runs on into `endBlock`). */
  length: number;
  /** A hit over paragraph marks ends in this later block of the same story... */
  endBlock?: HTMLElement;
  /** ...at this content offset. */
  endOffset?: number;
  /** The blocks wholly inside a hit that runs over paragraph marks. */
  between?: HTMLElement[];
  /** The text found, in stream characters (a paragraph mark is a carriage return). */
  text?: string;
  /** The replacement text for this hit, read as the find that made it reads one (^p, ^&, $1...). */
  expand?: (replacement: string) => string;
}

/** (dAHKxodus fork) A hit as {@link DocxEditor.findMatches} reports it (plain data, for a host). */
export interface FoundMatch {
  /** Its number in `find`'s order (what `formatMatches`' `indexes` name). */
  index: number;
  /** Its paragraph (null when the paragraph has none). */
  anchorId: string | null;
  /** Where it starts in that paragraph's text, and how long it is there (the session's offsets). */
  start: number;
  length: number;
  /** The text found, in stream characters (a paragraph mark is a carriage return). */
  text: string;
  /** The paragraph's style id (null when it can't be read). */
  styleId: string | null;
  /** A hit over a paragraph mark: the paragraph it ends in. */
  endAnchorId?: string | null;
  /** A hit inside a field's result (a SEQ field's number, say): the field's kind ("SEQ", "REF", "MERGEFIELD"…) and
   *  target (a SEQ field's identifier, a bookmark's name, a merge field's name), as the page marks them. */
  field?: { kind: string; target: string };
}

/** (dAHKxodus fork) One find {@link DocxEditor.formatMatches} formats the hits of. */
export interface FormatMatchesItem {
  query: string;
  options?: FindOptions;
  /** The run formatting to apply (italic, underline, highlight…). */
  format: FormatOp;
  /** Only these hits (findMatches' numbers); all of them when absent. */
  indexes?: number[];
}

/** (dAHKxodus fork) One find {@link DocxEditor.fieldMatches} replaces hits of with fields. */
export interface FieldMatchesItem {
  query: string;
  options?: FindOptions;
  /** The hits to replace (findMatches' numbers), each with its field's code (as `insertField` takes it: `SEQ Exhibit
   *  \r 3`, nested fields in braces) and the result it shows until fields are updated. */
  fields: Array<{ index: number; code: string; result?: string }>;
}

/** (dAHKxodus fork) One paragraph {@link DocxEditor.insertParagraphs} puts in. */
export interface InsertedParagraph {
  /** Its text: no line breaks ("" for an empty paragraph). */
  text: string;
  /** Its paragraph style id (the document's Normal when absent). */
  style?: string;
  /** Run formatting for its whole text (bold, underline…). */
  run?: FormatOp;
  /** Paragraph formatting, as `setParagraphFormat` takes it (lengths in twips). */
  format?: EditorParagraphFormat;
}

/** (dAHKxodus fork) Where {@link DocxEditor.insertParagraphs} puts paragraphs: before or after a body paragraph. */
export interface InsertParagraphsItem {
  /** The paragraph's anchor id (as findMatches and selections name one). */
  anchorId: string;
  /** "after" (the default) or "before" it. */
  position?: "before" | "after";
  /** The paragraphs, in order. */
  paragraphs: InsertedParagraph[];
}

/** (dAHKxodus fork) How {@link DocxEditor.fieldMatches} works. */
export interface FieldMatchesOptions {
  /** Update the fields afterwards in the same undo step, as Update Fields does (SEQ numbers again, then the REF fields
   *  that show them): the numbers of fields given a new code, and the cross-references to them, show at once. */
  updateFields?: boolean;
}

interface AnchorTargetLite {
  unid: string;
  kind: string;
  scope: string;
  textPreview?: string;
}

const EDITABLE_TAGS = new Set(["P", "H1", "H2", "H3", "H4", "H5", "H6"]);

/** Set contenteditable only when it changes (a staged copy already has it; no attribute write, no restyle). */
function setContentEditable(el: HTMLElement, value: "true" | "false"): void {
  if (el.getAttribute("contenteditable") !== value) el.setAttribute("contenteditable", value);
}

const BLOCK_DRAG_TYPE = "docxodus-block";
const blockDragStyledDocuments = new WeakSet<Document>();

/** One-line description of a block, for the handle's label and the drag preview chip. */
function blockPreviewText(unit: HTMLElement): string {
  if (unit.tagName === "TABLE") return "Table";
  const text = (unit.textContent ?? "").trim().replace(/\s+/g, " ");
  return text.length > 48 ? `${text.slice(0, 48)}…` : text;
}

/**
 * A capture-time snapshot of one movable block's box, in viewport coordinates.
 *
 * Taken once per drag: nothing reflows while a drag is in flight, so re-measuring every block on
 * every `dragover` would buy nothing. Scrolling (including drag autoscroll) moves the whole flow
 * rigidly, which `dropZoneShift` corrects for with one subtraction.
 */
interface BlockDropZone {
  unit: HTMLElement;
  anchorId: string;
  /** Position in `dropZones`, so a neighbour is one index away — see `dropEdgeY`. */
  index: number;
  top: number;
  bottom: number;
  left: number;
  width: number;
  /** Own outer margin, read only for the first/last zone — see `dropEdgeY`. */
  marginBefore: number;
  marginAfter: number;
}

/** The floating handle's own box and its gap to the block, as `ensureBlockDragStyles` sizes it. */
const BLOCK_HANDLE_WIDTH = 26;
const BLOCK_HANDLE_HEIGHT = 28;
const BLOCK_HANDLE_GAP = 6;

/** `value` pulled into [`low`, `high`]; `low` wins when the range is narrower than the box. */
function clampToRange(value: number, low: number, high: number): number {
  return Math.max(low, Math.min(value, high));
}

function ensureBlockDragStyles(doc: Document): void {
  if (blockDragStyledDocuments.has(doc)) return;
  blockDragStyledDocuments.add(doc);
  const style = doc.createElement("style");
  style.dataset.docxodusBlockDrag = "true";
  style.textContent = `
.docx-block-handle {
  position: fixed; z-index: 2147483000; display: none; width: 26px; height: 28px;
  align-items: center; justify-content: center; padding: 0; border: 1px solid #d0d5dd;
  border-radius: 6px; background: #fff; color: #667085; box-shadow: 0 1px 3px rgba(16,24,40,.12);
  cursor: grab; font: 700 17px/1 system-ui, sans-serif; user-select: none; touch-action: none;
}
.docx-block-handle:hover, .docx-block-handle:focus-visible { color: #344054; border-color: #98a2b3; outline: none; }
.docx-block-handle[aria-pressed="true"] { color: #175cd3; border-color: #84adff; background: #eff8ff; }
.docx-block-handle.docx-block-dragging { cursor: grabbing; opacity: .35; }
/* The block being carried. Dimming it is the "a drag is happening" signal that survives the
   pointer being anywhere on screen — the drop line only says where, not what. */
.docx-block-drag-source { opacity: .38; transition: opacity 120ms ease-out; }
/* Positioned by transform so tracking the pointer costs no layout. Flipping display none→block
   restarts the fade — one cheap entry animation per appearance, none while it tracks. */
.docx-block-drop-indicator {
  position: fixed; top: 0; left: 0; z-index: 2147482999; display: none; height: 0;
  pointer-events: none; border-top: 2px solid #2e90fa;
  filter: drop-shadow(0 1px 2px rgba(46,144,250,.5));
  animation: docx-block-drop-in 110ms ease-out;
}
.docx-block-drop-indicator::before {
  content: ""; position: absolute; top: -5px; left: -2px; width: 8px; height: 8px;
  border-radius: 50%; background: #2e90fa;
}
@keyframes docx-block-drop-in { from { opacity: 0; } to { opacity: 1; } }
.docx-block-drag-preview {
  max-width: 320px; padding: 6px 10px; border: 1px solid #b2ddff; border-radius: 6px;
  background: #eff8ff; color: #175cd3; box-shadow: 0 6px 16px rgba(16,24,40,.18);
  font: 500 13px/1.35 system-ui, sans-serif; white-space: nowrap; overflow: hidden;
  text-overflow: ellipsis;
}
.docx-block-move-menu {
  position: fixed; z-index: 2147483001; display: none; min-width: 150px; padding: 5px;
  border: 1px solid #d0d5dd; border-radius: 8px; background: #fff;
  box-shadow: 0 8px 24px rgba(16,24,40,.18); font: 13px/1.35 system-ui, sans-serif;
}
.docx-block-move-menu button { display: block; width: 100%; padding: 7px 9px; border: 0; border-radius: 5px; background: transparent; color: #344054; text-align: left; }
.docx-block-move-menu button:hover, .docx-block-move-menu button:focus-visible { background: #f2f4f7; outline: none; }
.docx-block-move-menu button:disabled { color: #98a2b3; background: transparent; }
.docx-block-move-flash { animation: docx-block-move-flash 800ms ease-out; }
@keyframes docx-block-move-flash { from { box-shadow: 0 0 0 3px rgba(46,144,250,.55); } to { box-shadow: none; } }
.docx-block-live-region { position: fixed; width: 1px; height: 1px; overflow: hidden; clip-path: inset(50%); white-space: nowrap; }
`;
  (doc.head ?? doc.documentElement).appendChild(style);
}

/**
 * Let the event loop run — input, rendering, and any other task — before the next window
 * of a mount. `scheduler.yield` where the browser has it (it keeps the continuation ahead of
 * other tasks), otherwise a frame followed by a macrotask.
 */
/**
 * Give the page a turn between mount windows: a frame, so a paint and any input handling
 * happen, then a macrotask, so the host's own timers run too. `scheduler.yield()` is not used
 * on purpose — its continuation is scheduled ahead of timer tasks, so a progress spinner or a
 * poll the host drives with `setInterval` would not tick until the whole mount was done.
 */
/** The anchor of the empty paragraphs a chrome render leaves where body content was
 *  (`HtmlConversionOps.ChromeCarrierAnchor`); a windowed mount removes them before it fills
 *  the sections. */
const CHROME_CARRIER_ANCHOR = "chrome-carrier";
/** The comment mountWindowed puts after each rendered node of a window, to parse the window at once. */
const WINDOW_NODE_MARK_DATA = "docx-window-node";
const WINDOW_NODE_MARK = `<!--${WINDOW_NODE_MARK_DATA}-->`;

/**
 * A windowed page-view mount's document so far, for a preview: the section wrappers no unit has
 * reached yet would lay out as blank pages, and the endnotes come at the end of the whole, so
 * both are left out of the copy. (The first wrapper always stays.)
 */
function previewFlowHtml(flow: HTMLElement): string {
  const copy = flow.cloneNode(true) as HTMLElement;
  copy.querySelectorAll("section.endnotes").forEach((el) => el.remove());
  const wrappers = Array.from(copy.querySelectorAll<HTMLElement>("[data-section-index]"))
    .filter((el) => !el.parentElement?.closest("[data-section-index]"));
  wrappers.slice(1).forEach((el) => {
    if (!el.querySelector(":scope > :not(section)")) el.remove();
  });
  return copy.innerHTML;
}

function yieldToEventLoop(): Promise<void> {
  return new Promise((resolve) => {
    const settle = (): void => { setTimeout(resolve, 0); };
    if (typeof requestAnimationFrame === "function") requestAnimationFrame(settle);
    else settle();
  });
}

function trackedChangeWireName(mode: TrackedChangeMode): "accept" | "render_inline" | "strip_deletions" {
  if (mode === TrackedChangeMode.RenderInline) return "render_inline";
  if (mode === TrackedChangeMode.StripDeletions) return "strip_deletions";
  return "accept";
}

// ─── M1: inline HTML → markdown (preserve formatting on edit) ───────────────

interface InlineSeg {
  text: string;
  bold: boolean;
  italic: boolean;
  href: string | null;
}

function fontWeightIsBold(w: string): boolean {
  if (w === "bold" || w === "bolder") return true;
  const n = parseInt(w, 10);
  return !Number.isNaN(n) && n >= 600;
}

function escapeInlineMarkdown(text: string, outsideLink = false): string {
  // Escape the markdown the projector subset is sensitive to; keep it minimal. Outside a link, its brackets too: after a
  // link, the subset reads one as the link's address when it could close a bracket the address left open (#1933). Text in
  // a link is its own: the subset takes it as written.
  return text.replace(outsideLink ? /([\\`*_[\]()])/g : /([\\`*_[\]])/g, "\\$1");
}

/**
 * Escape block-construct markers at the start of every line of the assembled
 * payload (#571). The projector escapes literal markers on the way out
 * (`\#\# x`) and the parser unescapes `\X` generically, so this is the
 * serializer's half of that contract: a typed leading `## `, `> `, `- `,
 * `+ `, `1. `, or `|` must commit as literal text, not be consumed as a
 * heading/quote/list marker — and a list marker after a soft break must not
 * be split into a second block the session then discards. Line starts only:
 * the parser detects block constructs at line start, and `*` needs no rule
 * here because a literal `*` is already inline-escaped, so an unescaped
 * leading `*` can only be our own emphasis emission.
 */
function escapeLeadingBlockMarkers(md: string): string {
  return md
    .split("\n")
    .map((line) => {
      if (/^[#>|]/.test(line) || /^[-+] /.test(line)) return "\\" + line;
      if (/^\d+\. /.test(line)) return line.replace(".", "\\.");
      return line;
    })
    .join("\n");
}

function collectInlineSegments(node: Node, out: InlineSeg[]): void {
  node.childNodes.forEach((child) => {
    // Skip converter-generated chrome (list markers, note citation markers, note backrefs) —
    // it isn't part of the paragraph's content and must never be committed as text.
    if (isGeneratedChrome(child)) return;
    if (isField(child)) {
      // A field serializes as its cached result (the session's own text for it).
      const text = fieldText(child);
      if (text) out.push({ text, bold: false, italic: false, href: null });
      return;
    }
    const atom = atomText(child);
    if (atom !== null) {
      if (atom) out.push(styledSegment(atom, child.parentElement));
      return;
    }
    if (child.nodeType === 3 /* TEXT_NODE */) {
      // The direction mark that holds the caret on a line a Shift+Enter starts is the page's, not the paragraph's, wherever
      // text typed on that line put it (#1933).
      const raw = child.textContent ?? "";
      const mark = caretHolders.get(child as Text);
      const text = mark ? raw.replace(mark, "") : raw;
      if (!text) return;
      out.push(styledSegment(text, child.parentElement));
    } else if (child.nodeType === 1 /* ELEMENT_NODE */) {
      const el = child as HTMLElement;
      collectInlineSegments(el, out);
    }
  });
}

/** `text` with the bold, italic and link the page shows it in, inside `parent`. */
function styledSegment(text: string, parent: HTMLElement | null): InlineSeg {
  let bold = false;
  let italic = false;
  let href: string | null = null;
  if (parent && typeof getComputedStyle === "function") {
    const cs = getComputedStyle(parent);
    bold = fontWeightIsBold(cs.fontWeight);
    italic = cs.fontStyle === "italic" || cs.fontStyle === "oblique";
    // Only a paragraph that holds no link of the document's is serialized (`rewritesFromStart`, #1933): a link here is a
    // paste's, a drop's or a host's insertHTML. It is written only to a web or mail address, as the paste step reads it:
    // that step makes a link to the host page's own address with a fragment (a bookmark of the document, as the browser
    // writes one it copies) a link to the bookmark, and reports one to another address of its site
    // (`commitInsertedMarkup`, #1911).
    const written = parent.closest("a")?.getAttribute("href") ?? null;
    const target = written === null ? null : pastedLinkTarget(written, parent.ownerDocument);
    href = target?.kind === "external" ? target.target : null;
  }
  return { text, bold, italic, href };
}

/** Whether two link addresses name the same place, as a browser reads them: `a b` and `a%20b` are one. An address no URL
 *  parses (a bookmark's name) is compared as it is. */
function sameAddress(one: string | null | undefined, other: string | null | undefined): boolean {
  const read = (address: string): string => {
    try {
      return decodeURI(new URL(address).href);
    } catch {
      return address;
    }
  };
  return one != null && other != null && read(one) === read(other);
}

/**
 * Trim placeholder padding, retaining native tabs and line breaks in the session's text.
 */
const LEADING_SPACES = /^[^\S\t\n]+/;
const TRAILING_SPACES = /[^\S\t\n]+$/;
function trimSpaces(s: string): string {
  return s.replace(LEADING_SPACES, "").replace(TRAILING_SPACES, "");
}

function segToMarkdown(seg: InlineSeg): string {
  // A <br> segment is a hard line break → the canonical GFM "  \n", which the
  // DocxSession markdown parser turns into a real w:br (Word's intra-paragraph
  // line break) instead of a literal newline in w:t.
  if (seg.text === "\n") return "  \n";
  let md = escapeInlineMarkdown(seg.text, !seg.href).replace(/[ \t]*\n/g, "  \n");
  if (/\S/.test(seg.text)) {
    // Don't wrap pure whitespace — `** **` is not valid emphasis.
    if (seg.bold && seg.italic) md = `***${md}***`;
    else if (seg.bold) md = `**${md}**`;
    else if (seg.italic) md = `*${md}*`;
  }
  if (seg.href) md = `[${md}](${seg.href})`;
  return md;
}

/**
 * Serialize a block's inline content to the projector's markdown subset, preserving
 * bold / italic / links (emphasis detected via computed style). Used so an edit keeps
 * the block's formatting instead of flattening it to plain text. Formatting the markdown
 * subset cannot express (font size/color) is still dropped on an edited block.
 */
export function serializeInlineMarkdown(block: HTMLElement): string {
  const segs: InlineSeg[] = [];
  collectInlineSegments(block, segs);
  // Merge adjacent segments with identical formatting to avoid `**a****b**`.
  const merged: InlineSeg[] = [];
  for (const s of segs) {
    const prev = merged[merged.length - 1];
    if (
      prev &&
      prev.text !== "\n" &&
      s.text !== "\n" &&
      prev.bold === s.bold &&
      prev.italic === s.italic &&
      prev.href === s.href
    ) {
      prev.text += s.text;
    } else {
      merged.push({ ...s });
    }
  }
  // Leading whitespace is never content (a rendered empty paragraph carries a placeholder
  // space, and typing lands after it). Trailing whitespace usually is not either — the
  // browser's bogus trailing <br> serializes as a hard break — EXCEPT the single space a user
  // types before a page-number field goes in: "Page " + PAGE must not commit as "Page". The
  // engine writes it with xml:space="preserve"; `trimBounds` counts it the same way.
  trimEdgeSpaces(merged, keepsTrailingSpace(block));
  return escapeLeadingBlockMarkers(merged.map(segToMarkdown).join(""));
}

/**
 * Trim, in place, the spaces the text of `segs` starts and ends with (as far as a line break), and with `keep` end it in
 * one space. The text is trimmed, not its markdown, so emphasis keeps the spaces inside it (issue #1940): a bold empty
 * paragraph's placeholder space, which typed text lands after, is not saved as the bold text's first character; a space
 * before a line break stays in the emphasis it ends, where the markdown parser keeps it (it drops the plain spaces before a
 * break); and the space kept at the end takes the formatting of the text it ends.
 */
function trimEdgeSpaces(segs: InlineSeg[], keep: boolean): void {
  for (const seg of segs) if (seg.text === "\n" || (seg.text = seg.text.replace(LEADING_SPACES, ""))) break;
  for (const seg of [...segs].reverse()) if (seg.text === "\n" || (seg.text = seg.text.replace(TRAILING_SPACES, ""))) break;
  const last = segs[segs.length - 1];
  if (keep && last && last.text !== "\n") last.text += " ";
  else if (keep) segs.push({ text: " ", bold: false, italic: false, href: null });
}

/**
 * Whether a block's content text ends in a space the commit should keep: a plain or no-break
 * space (contenteditable turns a typed trailing space into U+00A0) after some non-whitespace
 * text. A whitespace-only block (the placeholder an empty paragraph renders as) keeps nothing.
 */
function keepsTrailingSpace(block: HTMLElement): boolean {
  const text = blockContentText(block);
  if (trimSpaces(text).length === 0) return false;
  // An ordinary trailing space can only have come from the document (the converter renders
  // it from a preserved w:t), so it is content. A trailing NBSP is ambiguous: the browser
  // writes one for a typed space, but the placeholder an empty paragraph renders as is one
  // too, and typing at the start of such a paragraph leaves it dangling at the end. Only the
  // typed one counts, which `wireBlock` records from the input event.
  if (/ $/.test(text)) return true;
  return /\u00a0$/.test(text) && block.dataset.typedTrailingSpace === "1";
}

/** `text` without the copies of `unit` it ends with. A scan, not a regular expression: one anchored only at the end tries
 *  again from every start, which takes long on text holding many copies. */
function trimTrailing(text: string, unit: string): string {
  let end = text.length;
  while (end >= unit.length && text.startsWith(unit, end - unit.length)) end -= unit.length;
  return text.slice(0, end);
}

/** Record whether the last input left a typed space at the end of the block \u2014 see
 *  {@link keepsTrailingSpace}. */
function noteTypedSpace(block: HTMLElement, event: Event): void {
  const input = event as InputEvent;
  const typedSpace =
    input.inputType === "insertText" && typeof input.data === "string" && /[ \u00a0]$/.test(input.data);
  // At the end, or before nothing but whitespace: the placeholder an empty paragraph renders as
  // stays after the caret when the caret was put at the paragraph's start, and is not content.
  const caret = typedSpace ? caretOffsetIn(block) : null;
  const atEnd = caret !== null && trimSpaces(blockContentText(block).slice(caret)).length === 0;
  if (atEnd) block.dataset.typedTrailingSpace = "1";
  else delete block.dataset.typedTrailingSpace;
  // A U+00A0 the user entered as one (Word's Ctrl+Shift+Space; a typed space's data is " ") is a no-break space in the
  // document too, even while it ends the block: see commitTextChange.
  if (atEnd && input.data!.endsWith(" ")) block.dataset.enteredTrailingNbsp = "1";
  else delete block.dataset.enteredTrailingNbsp;
}

// ─── M2: structural editing (split / merge) ─────────────────────────────────

interface AnchorRef {
  id: string;
  kind: string;
  scope: string;
  unid: string;
}

/**
 * An `EditResult` as the editor reads it straight off the bridge. It is derived from the public
 * type the typed session wrapper (`session.ts`) returns, so a change to the wire shape surfaces
 * in both at compile time; the lists are optional because a malformed reply may omit them.
 */
type EditResultLite = Pick<EditResult, "success">
  & Partial<Pick<EditResult, "created" | "removed" | "modified" | "error" | "caret" | "imageId" | "bookmarkName">>;

/**
 * How text flows around a picture, as Word's Wrap Text names it: in line with the text, or
 * floating with square, tight, through or top-and-bottom wrapping, or behind or in front of the
 * text (no wrapping).
 */
export type PictureWrap = "inline" | "square" | "tight" | "through" | "topAndBottom" | "behind" | "inFront";

/** The selected picture, as the Picture Format tab and dialog show it. */
export interface PictureInfo {
  /** The engine's image id. */
  id: string;
  /** How text wraps it; null when the document says something the editor cannot change. */
  wrap: PictureWrap | null;
  /** Its size on the page, in points (null when the document gives none). */
  widthPoints: number | null;
  heightPoints: number | null;
  /** Its picture's own size at 96 dpi, in points (Reset), when known. */
  originalWidthPoints: number | null;
  originalHeightPoints: number | null;
  altText: string;
  title: string;
  /** Where a floating picture sits and how text wraps round it; null for an inline one. */
  layout: FloatingImageLayout | null;
  /** What can be changed. */
  can: { size: boolean; wrap: boolean; layout: boolean; altText: boolean; replace: boolean; remove: boolean };
}

/** What a picture can be selected as: a rendered picture (an inline SVG for a vector one). */
const PICTURE_SELECTOR = "img, [data-docx-vector-frame]";

/** Word's clearance at the sides of a picture newly made to float (0.125"). */
const FLOAT_SIDE_DISTANCE_EMU = 114300;

function wrapOf(occurrence: ImageOccurrence): PictureWrap | null {
  if (occurrence.placement === "inline") return "inline";
  const layout = occurrence.floatingLayout;
  if (occurrence.placement !== "floating" || !layout) return null;
  switch (layout.wrapMode) {
    case "none": return layout.behindDocument ? "behind" : "inFront";
    case "square": return "square";
    case "tight": return "tight";
    case "through": return "through";
    case "top_and_bottom": return "topAndBottom";
    default: return null;
  }
}

function pictureInfoOf(occurrence: ImageOccurrence): PictureInfo {
  const can = (name: string): boolean =>
    !!occurrence.operations?.find((op) => op.operation === name)?.canMutate;
  const floating = occurrence.placement === "floating";
  const layoutWritable = floating && occurrence.floatingLayoutSupported && can("set_floating_layout");
  const px = (n: number | undefined): number | null => (n && n > 0 ? n * 0.75 : null);
  return {
    id: occurrence.id,
    wrap: wrapOf(occurrence),
    widthPoints: occurrence.renderedWidthPoints ?? null,
    heightPoints: occurrence.renderedHeightPoints ?? null,
    originalWidthPoints: px(occurrence.intrinsicWidthPixels),
    originalHeightPoints: px(occurrence.intrinsicHeightPixels),
    altText: occurrence.altText ?? "",
    title: occurrence.title ?? "",
    layout: floating ? occurrence.floatingLayout ?? null : null,
    can: {
      size: can("set_dimensions"),
      wrap: can("set_placement") || layoutWritable,
      layout: layoutWritable,
      altText: can("set_metadata"),
      replace: can("replace"),
      remove: can("remove"),
    },
  };
}

/** The text box the caret is in, or the selected one, as the Shape Format tab shows it. */
export interface TextBoxInfo {
  /** The engine's text box id. */
  id: string;
  /** The box itself is selected (Esc, or a click on its border); false while the caret is in its text. */
  selected: boolean;
  /** How text wraps it; null for an inline box or a wrapping the editor cannot change. */
  wrap: PictureWrap | null;
  /** Its size in points (the height as drawn when the box fits its text). */
  widthPoints: number | null;
  heightPoints: number | null;
  /** Word's "Resize shape to fit text". */
  autoFit: boolean;
  /** Where a floating box sits and how text wraps round it; null for an inline one. */
  layout: FloatingImageLayout | null;
  /** `RRGGBB`, `none`, or null where the shape's style decides. */
  fillColor: string | null;
  lineColor: string | null;
  lineWidthPoints: number | null;
  /** Inner margins, in points. */
  insets: { left: number; top: number; right: number; bottom: number };
  verticalAnchor: TextBoxVerticalAnchor;
  /** What can be changed. */
  can: { format: boolean; layout: boolean; remove: boolean };
}

function textBoxInfoOf(box: TextBoxOccurrence, selected: boolean, drawnHeight: number | null): TextBoxInfo {
  const floating = box.placement === "floating";
  return {
    id: box.id,
    selected,
    wrap: floating ? wrapOf({ placement: box.placement, floatingLayout: box.floatingLayout } as ImageOccurrence) : null,
    widthPoints: box.widthPoints ?? null,
    heightPoints: box.autoFit && drawnHeight ? drawnHeight : box.heightPoints ?? null,
    autoFit: box.autoFit,
    layout: floating ? box.floatingLayout ?? null : null,
    fillColor: box.fillColor ?? null,
    lineColor: box.lineColor ?? null,
    lineWidthPoints: box.lineWidthPoints ?? null,
    insets: { left: box.leftInsetPoints, top: box.topInsetPoints, right: box.rightInsetPoints, bottom: box.bottomInsetPoints },
    verticalAnchor: box.verticalAnchor,
    can: {
      format: box.canMutate,
      layout: box.canMutate && floating && box.floatingLayoutSupported,
      // (a linked box can be deleted, though not formatted)
      remove: box.canMutate || (box.unsupportedReason ?? "").startsWith("linked"),
    },
  };
}

/**
 * Where a floating drawing (a picture, a text box) dragged `dxPixels`, `dyPixels` from `rect` goes: across
 * from the page's edge, and down from its own paragraph (so it still travels with its text), as Word keeps it.
 */
function draggedLayout(rect: DOMRect, where: { page: HTMLElement; paragraph: HTMLElement }, base: FloatingImageLayout,
  pixelsPerPoint: number, dxPixels: number, dyPixels: number): FloatingImageLayout {
  // Across from the page's edge; down from the same paragraph box page view measures from.
  const left = (rect.left + dxPixels - where.page.getBoundingClientRect().left) / pixelsPerPoint;
  const top = (rect.top + dyPixels - where.paragraph.getBoundingClientRect().top) / pixelsPerPoint;
  const emu = (points: number): number => Math.round(points * 12700);
  // Text wraps round a square, tight or through drawing as round a float at a column edge,
  // so across the page it goes to whichever edge it was dropped nearer; down, it goes where it was dropped.
  const pageRect = where.page.getBoundingClientRect();
  const across: Partial<FloatingImageLayout> = base.wrapMode === "square" || base.wrapMode === "tight" || base.wrapMode === "through"
    ? { horizontalRelativeFrom: "column", horizontalOffsetEmu: null,
        horizontalAlignment: rect.left + dxPixels + rect.width / 2 <= pageRect.left + pageRect.width / 2 ? "left" : "right" }
    : { horizontalRelativeFrom: "page", horizontalOffsetEmu: emu(left), horizontalAlignment: null };
  return {
    ...base, ...across,
    verticalRelativeFrom: "paragraph", verticalOffsetEmu: emu(top), verticalAlignment: null,
  };
}

/** A layout as the engine takes it back: the read-only raw tokens left out. */
function writableLayout(layout: FloatingImageLayout): FloatingImageLayout {
  const copy: Record<string, unknown> = { ...layout };
  for (const key of Object.keys(copy)) if (key.startsWith("raw")) delete copy[key];
  return copy as FloatingImageLayout;
}

/** What {@link DocxEditorOptions.onEditFailed} receives when the engine rejects an edit. */
export interface EditFailure {
  /** The engine's error code, when it sent one. */
  code?: EditErrorCode;
  /** The engine's error message. */
  message: string;
  /** The anchor the engine named in its error, else the block being edited, when there is one. */
  anchorId: string | null;
}

interface DomSelectionPoint {
  node: Node;
  offset: number;
}

interface CrossBlockSelectionBookmark {
  startUnid: string;
  startOffset: number;
  endUnid: string;
  endOffset: number;
}

interface CrossBlockDragSelection {
  anchor: DomSelectionPoint;
  origin: HTMLElement;
  crossedBlockBoundary: boolean;
  focus: DomSelectionPoint | null;
  frame: number | null;
}

/** True if `block` renders as a list item (has a generated marker as its first child). */
function isListBlock(block: HTMLElement): boolean {
  return !!listMarkerOf(block);
}

/** A list item's number: the marker the converter opens the block with, or, with tracked changes shown inline, the one
 *  inside the chrome of the tracked insertion or deletion of the item's paragraph mark, as a new item made with Enter
 *  shows it (#1940). Null for a block that is no list item. */
function listMarkerOf(block: Element): HTMLElement | null {
  return block.querySelector<HTMLElement>(":scope > [data-list-marker], :scope > ins > [data-list-marker], :scope > del > [data-list-marker]");
}

/** The children of list item `block` that draw its number and the tab after it, in order: the marker the converter opens
 *  the block with, or, with tracked changes shown inline, each tracked insertion or deletion of the item's paragraph mark
 *  that holds a piece of it, as the number and its tab of a new item made with Enter (#1940, #1961). Empty for a block
 *  that is no list item. */
function listNumberParts(block: Element): HTMLElement[] {
  const marker = listMarkerOf(block);
  const parts: HTMLElement[] = [];
  for (let part = marker && marker.parentElement !== block ? marker.parentElement : marker; part; part = part.nextElementSibling as HTMLElement | null) {
    if (part.hasAttribute("data-editor-list-separator")) break;
    if (!part.matches("[data-list-marker]") && !(part.matches("ins, del") && part.children.length > 0
      && Array.from(part.children).every((child) => child.matches("[data-list-marker]")))) break;
    parts.push(part);
  }
  return parts;
}

/**
 * The converter's tab box must stay text-empty because any child changes its inline baseline.
 * Editable list items still need a textContent separator between generated marker chrome and an
 * empty body so typing produces "2. BB", not "2.BB". Keep that editor-only separator hidden and
 * generated, outside the converter-owned marker wrapper.
 */
function ensureListMarkerSeparator(block: HTMLElement): void {
  // After every piece of the number: a tracked item's number and its tab are in tracked changes of their own (#1961),
  // which hold no caret either, as the number's own marker holds none: else the browser put the caret, and the text typed
  // into a new item, before them.
  const parts = listNumberParts(block);
  for (const part of parts) part.setAttribute("contenteditable", "false");
  const marker = parts.pop();
  if (!marker) return;
  const next = marker.nextElementSibling as HTMLElement | null;
  if (next?.hasAttribute("data-editor-list-separator")) return;

  const separator = block.ownerDocument.createElement("span");
  separator.setAttribute("data-editor-list-separator", "");
  separator.setAttribute("data-list-marker", "true");
  separator.setAttribute("aria-hidden", "true");
  separator.style.display = "none";
  separator.textContent = " ";
  marker.after(separator);
}

/**
 * Inline chrome the CONVERTER generates that is not part of a paragraph's run text: list
 * number/bullet markers, footnote/endnote citation markers
 * (`<a class="footnote-ref"><sup>1</sup></a>`), the paginated notes' own numbers, and the note
 * backrefs (`↩`).
 *
 * The session's run text contains none of it. A citation is a zero-width
 * `w:footnoteReference` — the displayed number is computed by the renderer from document order —
 * so every character of chrome the editor fails to exclude shifts its content-offset space away
 * from the session's. Each omission has its own failure mode: excluded from offsets but not from
 * serialization and the display number gets COMMITTED as literal text (destroying the citation
 * run); left editable and the user can delete a marker outright, orphaning the note.
 */
/**
 * The paginated view's note numbers open their note's first paragraph, as Word's reference mark
 * run does (issue #1130); the session holds that mark as a zero-width w:footnoteRef/w:endnoteRef.
 */
const NOTE_NUMBER_SELECTOR = ".footnote-number, .endnote-number";

/**
 * A tracked deletion rendered inline (`<del>`) and the pilcrow shown for a deleted paragraph mark
 * are not run text either: the session reads only live `w:t`, so counting them put every offset to
 * their right past the session's (issue #1278). A move source (`<del class="rev-move-from">`) is
 * removed text too. One directly in the paragraph makes the block read-only (see `wireBlock`); the
 * session leaves one nested in a hyperlink or other inline container out of its text whether its
 * runs hold `w:t`, as Word writes it, or `w:delText` (issue #1282), so the editor does as well.
 */
const RENDERED_TEXT_DELETION_SELECTOR = 'del[class*="-del"], del[class*="move-from"]';
/** A note citation as the page draws it: the number of a footnote or an endnote. */
const NOTE_CITATION_SELECTOR = "a.footnote-ref, a.endnote-ref";
/** The pilcrow the renderer draws at the end of a paragraph whose mark is a pending deletion. */
const DELETED_PARAGRAPH_MARK_SELECTOR = 'span[class*="para-mark-del"]';
const RENDERED_DELETION_SELECTOR = RENDERED_TEXT_DELETION_SELECTOR + ", " + DELETED_PARAGRAPH_MARK_SELECTOR;

/**
 * A text box the renderer draws (WmlToHtmlConverter's ProcessTextBox): a story of its own, as in
 * Word. Each of its paragraphs is a block-level span with its own anchor, edited as a block of the
 * box; to the paragraph that anchors it the box is no text at all (the session counts none for it),
 * so it is chrome there, like a list marker. In page view the box is lifted out into the page box.
 */
const TEXT_BOX_SELECTOR = "[data-docx-textbox]";

/** True for a text box's own element: a block's text walk does not go into it (it is another story). */
function isTextBox(node: Node): boolean {
  return node.nodeType === 1 && (node as Element).matches(TEXT_BOX_SELECTOR);
}

/** The text box `block` is a paragraph of, or null for a block of the text. */
function textBoxOf(block: Element): HTMLElement | null {
  return block.parentElement?.closest<HTMLElement>(TEXT_BOX_SELECTOR) ?? null;
}

const GENERATED_CHROME_SELECTOR =
  '[data-list-marker], a.footnote-ref, a.endnote-ref, a[class$="-backref"], a.comment-marker, '
  + NOTE_NUMBER_SELECTOR + ", " + RENDERED_DELETION_SELECTOR + ", " + TEXT_BOX_SELECTOR;

function isGeneratedChrome(node: Node | null | undefined): boolean {
  return node?.nodeType === 1 && !!(node as Element).matches?.(GENERATED_CHROME_SELECTOR);
}

/**
 * A paginated note's number is chrome inside an editable paragraph, and the browser deletes a
 * non-editable island as a unit when a caret deletion reaches it: Backspace just after it, Delete
 * just before it, a word deletion that spans it. Nothing in the session re-creates the number (it
 * is the renderer's, not run text), so refuse those deletions, as Word refuses to backspace over a
 * reference mark. A deletion that replaces a selection is allowed; the repaint that commits it
 * restores the number (see `DocxEditor.replaceNode`). A rendered deletion is not removed either
 * (the session already holds it as deleted, so that would only drop it from view); as in Word, a
 * character Backspace or Delete steps over it and removes the live character beyond it instead,
 * where that is safe (see `deleteLiveCharacterBeyond`). A word or line deletion that reaches one
 * is refused; one that stops at a note citation before it does not reach it (`shortOfCitation`).
 */
function guardChromeDeletion(block: HTMLElement, ev: InputEvent): void {
  if (!ev.inputType.startsWith("delete")) return;
  const islands = block.querySelectorAll(NOTE_NUMBER_SELECTOR + ", " + RENDERED_DELETION_SELECTOR);
  if (islands.length === 0) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (selection && !selection.isCollapsed) return;
  const targets = typeof ev.getTargetRanges === "function" ? ev.getTargetRanges() : [];
  for (const target of targets) {
    const range = shortOfCitation(block, ev) ?? liveRange(block, target);
    const reached = Array.from(islands).filter((island) => range.intersectsNode(island));
    if (reached.length > 0) {
      ev.preventDefault();
      if (!reached.some((island) => island.matches(NOTE_NUMBER_SELECTOR))) {
        deleteLiveCharacterBeyond(block, ev.inputType);
      }
      return;
    }
  }
}

/** The range `target`, what the browser would take for a deletion, names in `block`'s document. */
function liveRange(block: HTMLElement, target: StaticRange): Range {
  const range = block.ownerDocument.createRange();
  range.setStart(target.startContainer, target.startOffset);
  range.setEnd(target.endContainer, target.endOffset);
  return range;
}

/**
 * (dAHKxodus fork) What a word or line deletion at the collapsed caret takes when the browser's would run over a note
 * citation: what lies between the caret and the first citation on its way, which can be nothing; null when it meets
 * none. Word's Ctrl+Backspace and Ctrl+Delete stop at a note's number and never take it, however often they are pressed.
 * To the browser the number is part of the word it follows, or a word of its own before the space after it, so Ctrl+Delete
 * at the start of a cited word, or Ctrl+Backspace at the start of the word after a citation, took the citation, and the
 * note went with it (`citationsTakenOut`). A deleted selection holding a citation does delete the note, as in Word. A
 * citation in a shown deletion is part of that deletion (see `guardChromeDeletion`).
 */
function shortOfCitation(block: HTMLElement, ev: InputEvent): Range | null {
  const direction = /^delete(?:Word|SoftLine|HardLine)(Backward|Forward)$/.exec(ev.inputType)?.[1];
  const selection = block.ownerDocument.defaultView?.getSelection();
  const target = direction && typeof ev.getTargetRanges === "function" ? ev.getTargetRanges()[0] : undefined;
  if (!target || !selection?.isCollapsed || !selection.rangeCount) return null;
  const backward = direction === "Backward";
  const caret = selection.getRangeAt(0), reach = liveRange(block, target);
  const met = Array.from(block.querySelectorAll<HTMLElement>(NOTE_CITATION_SELECTOR)).filter((citation) =>
    reach.intersectsNode(citation) && (caret.comparePoint(citation, 0) < 0) === backward
      && !citation.parentElement?.closest(RENDERED_TEXT_DELETION_SELECTOR));
  const citation = backward ? met[met.length - 1] : met[0];
  if (!citation) return null;
  const short = caret.cloneRange();
  if (backward) short.setStartAfter(citation);
  else short.setEndBefore(citation);
  return short;
}

/** (dAHKxodus fork) Have a word or line deletion that would run over a note citation stop at it (`shortOfCitation`). With
 *  nothing before it that shows, the key does nothing, as right beside the citation (`deleteAdjacentFieldAtom`). What does
 *  show goes by script, as an atom's box does: beside a citation in a link's text, the browser's own deletion of the text
 *  after it took the tab or the link that followed, and the rest of the paragraph, too. */
function stopAtCitation(block: HTMLElement, ev: InputEvent): void {
  const short = ev.defaultPrevented ? null : shortOfCitation(block, ev);
  if (!short) return;
  ev.preventDefault();
  if (!showsAnything(short.cloneContents())) return;
  // Forward, the caret can be left between a line break and the citation, where it needs holding (`restoreCaretHolder`).
  if (ev.inputType.endsWith("Forward")) deletionStarts.set(block, contentOffsetOf(block, short.startContainer, short.startOffset));
  else deletionStarts.delete(block);
  short.deleteContents();
  collapseTo(block, short);
  block.dispatchEvent(new InputEvent("input", { inputType: ev.inputType, bubbles: true, composed: true }));
}

/**
 * Content that is not plain text and not chrome either (a tab is one character of the content
 * offsets, the rest take none): stepping over a deletion must not also cross one of these to
 * reach a character on its far side.
 */
const STEP_BLOCKER_SELECTOR =
  'br, img, svg, picture, canvas, video, object, [data-docx-tab], [data-field], [contenteditable="false"]';

/** Embedded media: a picture or drawing. Unlike a tab, field or line break it takes no offset in the
 *  block's text, so a check on the text beside the caret cannot see one. */
const EMBEDDED_OBJECT_SELECTOR = "img, svg, picture, canvas, video, object";

/** True when embedded media lies before (`"before"`) or after (`"after"`) the caret in `block`.
 *  Backspace and Delete join paragraphs only at the edge of the block's text; beside a picture
 *  they must delete it, as the browser does, not join and leave it behind. */
function objectBesideCaret(block: HTMLElement, side: "before" | "after"): boolean {
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection || selection.rangeCount === 0) return false;
  const caret = selection.getRangeAt(0);
  return Array.from(block.querySelectorAll(EMBEDDED_OBJECT_SELECTOR)).some((object) => {
    if (isInMarker(object)) return false;
    // -1: the object starts before the caret; 0 or 1: at it, or after it.
    const order = caret.comparePoint(object, 0);
    return side === "after" ? order >= 0 : order < 0;
  });
}

/** The block's own Word horizontal lines (`[data-docx-hr]`), in document order, without those already deleted
 *  (tracked) or moved away, or inside a text box's paragraph: the engine's index for RemoveHorizontalLine. */
function liveHorizontalLines(block: HTMLElement): HTMLElement[] {
  return Array.from(block.querySelectorAll<HTMLElement>("[data-docx-hr]")).filter((line) => {
    const deleted = line.closest("del");
    return !(deleted && block.contains(deleted)) && line.parentElement?.closest("[data-anchor]") === block;
  });
}

/** The horizontal line just before (`"before"`, Backspace) or just after (`"after"`, Delete) the collapsed caret,
 *  with no text or other object between them; null when there is none. A line already deleted (tracked) between
 *  is passed over, so the key deletes the lines one after another. */
function horizontalLineBesideCaret(block: HTMLElement, side: "before" | "after"): HTMLElement | null {
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection || selection.rangeCount === 0 || !selection.isCollapsed) return null;
  const caret = selection.getRangeAt(0);
  if (!block.contains(caret.startContainer)) return null;
  const lines = liveHorizontalLines(block);
  for (const line of side === "before" ? lines.reverse() : lines) {
    // -1: the line starts before the caret; 0 or 1: at it, or after it.
    const order = caret.comparePoint(line, 0);
    if (side === "before" ? order >= 0 : order < 0) continue;
    const gap = block.ownerDocument.createRange();
    if (side === "before") {
      gap.setStartAfter(line);
      gap.setEnd(caret.startContainer, caret.startOffset);
    } else {
      gap.setStart(caret.startContainer, caret.startOffset);
      gap.setEndBefore(line);
    }
    const between = gap.cloneContents();
    if ((between.textContent ?? "").replace(/[​-‏⁠﻿]/g, "") !== "") return null;
    if (between.querySelector(EMBEDDED_OBJECT_SELECTOR)) return null;
    return line;
  }
  return null;
}

/**
 * Remove the live character before (Backspace) or after (Delete) the collapsed caret, measured in
 * content offsets, which rendered deletions do not occupy, so the step skips over them. Only a
 * single-character deletion is stepped, and only across chrome: when a line break, tab, image,
 * field or note citation (see `citationBesideCaret`) also lies between the caret and that
 * character, or there is no character beyond the deletion, nothing is removed. The caret stays where the removed character was.
 */
function deleteLiveCharacterBeyond(block: HTMLElement, inputType: string): void {
  const backward = inputType === "deleteContentBackward";
  if (!backward && inputType !== "deleteContentForward") return;
  const caret = caretOffsetIn(block);
  if (caret === null) return;
  const end = backward ? caret : caret + 1;
  if (end < 1 || end > blockContentText(block).length) return;
  // contentPositionIn resolves an offset to the earliest text node reaching it, so the
  // character just before `end` is the one before this position in this node.
  const { node, offset } = contentPositionIn(block, end);
  if (node.nodeType !== 3 /* TEXT_NODE */ || offset < 1) return;
  const text = node.textContent ?? "";
  let from = offset - 1;
  let to = offset;
  if (/[\uDC00-\uDFFF]/.test(text[from]) && /[\uD800-\uDBFF]/.test(text[from - 1] ?? "")) from--;
  else if (/[\uD800-\uDBFF]/.test(text[from]) && /[\uDC00-\uDFFF]/.test(text[to] ?? "")) to++;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection || selection.rangeCount === 0) return;
  const at = selection.getRangeAt(0);
  const gap = block.ownerDocument.createRange();
  if (backward) {
    gap.setStart(node, to);
    gap.setEnd(at.startContainer, at.startOffset);
  } else {
    gap.setStart(at.startContainer, at.startOffset);
    gap.setEnd(node, from);
  }
  const between = gap.cloneContents();
  if (between.querySelector("a.footnote-ref, a.endnote-ref")) return;
  between.querySelectorAll(GENERATED_CHROME_SELECTOR).forEach((chrome) => chrome.remove());
  if (between.querySelector(STEP_BLOCKER_SELECTOR)) return;
  node.textContent = text.slice(0, from) + text.slice(to);
  selection.collapse(node, from);
  block.dispatchEvent(new InputEvent("input", { inputType, bubbles: true, composed: true }));
}

/** Whether the character of `block` just after (`forward`) or just before the collapsed `caret` is a direction mark. */
function markBesideCaret(block: HTMLElement, caret: Range, forward: boolean): boolean {
  const side = block.ownerDocument.createRange();
  side.selectNodeContents(block);
  if (forward) side.setStart(caret.startContainer, caret.startOffset);
  else side.setEnd(caret.startContainer, caret.startOffset);
  const text = side.toString();
  return BIDI_MARK_RE.test(forward ? text.slice(0, 1) : text.slice(-1));
}

/** Move the collapsed caret of `selection` past the direction marks next to it in `direction` (see `modify`), up to the
 *  first step that would cross anything else, or leave `block`. Whether it moved. */
function stepPastDirectionMarks(block: HTMLElement, selection: Selection, direction: "forward" | "backward" | "left" | "right"):
  boolean {
  const crossed = block.ownerDocument.createRange();
  let moved = false;
  for (let steps = 0; steps < 8; steps++) {
    const before = selection.getRangeAt(0).cloneRange();
    selection.modify("move", direction, "character");
    const after = selection.rangeCount ? selection.getRangeAt(0) : null;
    const order = after && block.contains(after.startContainer) ? before.compareBoundaryPoints(Range.START_TO_START, after) : 0;
    if (order !== 0) {
      crossed.setStart(order < 0 ? before.startContainer : after!.startContainer, order < 0 ? before.startOffset : after!.startOffset);
      crossed.setEnd(order < 0 ? after!.startContainer : before.startContainer, order < 0 ? after!.startOffset : before.startOffset);
    }
    if (order === 0 || stripBidi(crossed.toString()) || crossed.cloneContents().querySelector(STEP_BLOCKER_SELECTOR)) {
      selection.removeAllRanges();
      selection.addRange(before);
      return moved;
    }
    moved = true;
  }
  return moved;
}

/** An arrow key moves the caret as the browser moves it, but past the direction marks it crosses on the way: they show as
 *  nothing (the converter writes them, and one holds the caret on the line a Shift+Enter starts before a field atom or a
 *  shown deletion), so with a mark next in the key's direction, the editor steps past the marks and then once more. A step
 *  that would leave the block is the browser's. */
function moveAcrossDirectionMarks(block: HTMLElement, ev: KeyboardEvent): void {
  if (ev.defaultPrevented || ev.shiftKey || ev.ctrlKey || ev.metaKey || ev.altKey || ev.isComposing
    || (ev.key !== "ArrowLeft" && ev.key !== "ArrowRight")) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.isCollapsed || !selection.rangeCount) return;
  const start = selection.getRangeAt(0).cloneRange();
  const host = start.startContainer.nodeType === 1 ? start.startContainer as Element : start.startContainer.parentElement;
  const rtl = !!host && block.ownerDocument.defaultView!.getComputedStyle(host).direction === "rtl";
  const direction = ev.key === "ArrowRight" ? "right" : "left";
  if (!markBesideCaret(block, start, (ev.key === "ArrowRight") !== rtl) || !stepPastDirectionMarks(block, selection, direction)) return;
  selection.modify("move", direction, "character");
  const after = selection.rangeCount ? selection.getRangeAt(0) : null;
  if (after && block.contains(after.startContainer)) {
    ev.preventDefault();
    // A step into a tab's empty box or the box's layout wrapper, from the mark that holds the caret after the tab, is at
    // the tab's start: there, where text before it shows it, or the next step would only move the caret into that text
    // (#1928).
    const landed = after.startContainer.nodeType === 1 ? after.startContainer as Element : after.startContainer.parentElement;
    const inTab = !!landed && (!!landed.closest("[data-docx-tab]")
      || (landed.childElementCount === 1 && landed.firstElementChild!.hasAttribute("data-docx-tab")));
    const at = inTab ? caretOffsetIn(block) : null;
    if (at !== null) collapseAtContentOffset(block, selection, at);
    return;
  }
  selection.removeAllRanges();
  selection.addRange(start);
}

/** Backspace and Delete act on what lies beyond the direction marks next to the caret (see `moveAcrossDirectionMarks`):
 *  the caret steps past them first, and the key then takes the character, break or field there as it would without them. */
function deleteAcrossDirectionMarks(block: HTMLElement, ev: KeyboardEvent): void {
  if (ev.defaultPrevented || ev.shiftKey || ev.ctrlKey || ev.metaKey || ev.altKey || ev.isComposing
    || (ev.key !== "Backspace" && ev.key !== "Delete")) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.isCollapsed || !selection.rangeCount) return;
  const forward = ev.key === "Delete";
  if (markBesideCaret(block, selection.getRangeAt(0), forward)) stepPastDirectionMarks(block, selection, forward ? "forward" : "backward");
}

/** The text nodes the editor made to hold the caret on a line before content that holds no place for it, each with the
 *  direction mark that does (see `insertLineBreakAtCaret`). Text typed on that line joins the node, before the mark or
 *  after it. The mark stays in the page, which the browser's own typing and undo record (#1933); it is the page's, and a
 *  commit that serializes the paragraph leaves it out wherever it is, as a copy or a cut of it does
 *  (`withoutCaretHolderMarks`), where a mark the user entered stays. */
const caretHolders = new WeakMap<Text, string>();

/** Whether `el` holds a link it held at its last commit (`markCommitted`): one of the document's, not a paste's. A note
 *  citation's link to its note is the page's chrome, not a link of the document's (issue #1958). */
function holdsDocumentLink(el: HTMLElement): boolean {
  const kept = committedElements.get(el);
  return !!kept && Array.from(el.querySelectorAll("a[href]")).some((link) => kept.has(link) && !isGeneratedChrome(link));
}

/** Whether `range` holds the mark of a caret holder (see `caretHolders`). */
function holdsCaretHolderMark(range: Range): boolean {
  return textNodesIn(range).some((node) => {
    const mark = caretHolders.get(node);
    if (!mark) return false;
    const from = node === range.startContainer ? range.startOffset : 0;
    const to = node === range.endContainer ? range.endOffset : node.data.length;
    return node.data.slice(from, to).includes(mark);
  });
}

/** The text nodes `range` reaches, in document order, as `Range.cloneContents` copies them. */
function textNodesIn(range: Range): Text[] {
  const common = range.commonAncestorContainer;
  if (common.nodeType === 3) return [common as Text];
  const walker = (common.ownerDocument ?? document).createTreeWalker(common, NodeFilter.SHOW_TEXT,
    { acceptNode: (node) => range.intersectsNode(node) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT });
  const nodes: Text[] = [];
  for (let node = walker.nextNode(); node; node = walker.nextNode()) nodes.push(node as Text);
  return nodes;
}

/** Take the caret holders' marks out of `clone`, a copy of `range`'s contents (#1933): the page's own, never the text's. */
function withoutCaretHolderMarks(range: Range, clone: Node): void {
  const originals = textNodesIn(range);
  const walker = (clone.ownerDocument ?? document).createTreeWalker(clone, NodeFilter.SHOW_TEXT);
  const copies: Text[] = [];
  for (let node = walker.nextNode(); node; node = walker.nextNode()) copies.push(node as Text);
  if (copies.length !== originals.length) return;
  originals.forEach((original, at) => {
    const mark = caretHolders.get(original);
    if (mark) copies[at].data = copies[at].data.replace(mark, "");
  });
}

/** Where each block's last deletion started, in its text (see `restoreCaretHolder`). */
const deletionStarts = new WeakMap<HTMLElement, number>();

/** Note where a deletion in `block` starts, before the browser makes it; not one another handler made instead. */
function noteDeletionStart(block: HTMLElement, ev: InputEvent): void {
  const target = !ev.defaultPrevented && ev.inputType.startsWith("delete") && typeof ev.getTargetRanges === "function"
    ? ev.getTargetRanges()[0] : undefined;
  if (target && block.contains(target.startContainer)) deletionStarts.set(block, contentOffsetOf(block, target.startContainer, target.startOffset));
  else deletionStarts.delete(block);
}

/** A deletion that leaves a line break right before content that holds no place for the caret (a field atom, a shown
 *  deletion, a note or comment mark) took the direction mark that held the caret there, or the text that did: the browser
 *  then puts the caret at the end of the line before, and text typed next lands before the break (issues #1912, #1914).
 *  A direction mark holds the caret after the break again, as Shift+Enter leaves it. */
function restoreCaretHolder(block: HTMLElement, ev: InputEvent): void {
  const start = deletionStarts.get(block);
  deletionStarts.delete(block);
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (start === undefined || !ev.inputType.startsWith("delete") || !selection?.isCollapsed || !selection.rangeCount) return;
  if (blockContentText(block)[start - 1] !== "\n") return;
  const { node, offset } = contentPositionIn(block, start);
  if (node.nodeType === 3) {
    // A mark still after the break holds the caret: it goes after it.
    const data = (node as Text).data;
    let past = offset;
    while (past < data.length && BIDI_MARK_RE.test(data[past])) past++;
    if (past > offset) {
      selection.collapse(node, past);
      return;
    }
  }
  holdCaretBeforeIsland(block, selection, node, offset);
}

/** The first node of `block` after (`node`, `offset`), past text that holds nothing but direction marks, or null. A link
 *  is looked into: what comes next is what it starts with, such as a tracked deletion (issue #1926). */
function nodeAfter(block: HTMLElement, node: Node, offset: number): Node | null {
  const tail = block.ownerDocument.createRange();
  tail.selectNodeContents(block);
  tail.setStart(node, offset);
  const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_ALL);
  for (let n: Node | null = walker.nextNode(); n; n = walker.nextNode()) {
    if (!tail.intersectsNode(n) || n.contains(node)) continue;
    if (n.nodeType === 3 && !stripBidi((n as Text).data.slice(n === tail.startContainer ? tail.startOffset : 0))) continue;
    if (n.nodeName === "A" && n.firstChild) continue;
    return n;
  }
  return null;
}

/** Put the caret at (`node`, `offset`) of `block` in a direction mark that holds it there, when what comes next is
 *  content that holds no place for the caret (a field atom, a shown deletion, a note or comment mark), with nothing
 *  editable before it. Chromium would put a caret right there elsewhere, and text typed next would land on the line
 *  before a break, before a tab just typed, or after the deletion (issues #1912, #1914, #1926, #1928). Returns whether
 *  it did. */
function holdCaretBeforeIsland(block: HTMLElement, selection: Selection, node: Node, offset: number): boolean {
  // What follows: nothing editable before an island.
  const next = nodeAfter(block, node, offset);
  const island = next?.nodeType === 1 ? next as Element : next?.parentElement ?? null;
  if (!island?.closest('[contenteditable="false"]') || !block.contains(island)) return false;
  if (node.nodeType === 3 && stripBidi((node as Text).data.slice(offset))) return false;
  // One already there holds it (the caret came back to it, before the mark or after it).
  for (const kept of node.nodeType === 1 ? [node.childNodes[offset], node.childNodes[offset - 1]] : []) {
    if (kept instanceof Text && caretHolders.has(kept)) {
      selection.collapse(kept, kept.length);
      return true;
    }
  }
  const rtl = block.ownerDocument.defaultView!.getComputedStyle(node.nodeType === 1 ? node as Element : node.parentElement!).direction === "rtl";
  const mark = rtl ? "\u200F" : "\u200E";
  const holder = block.ownerDocument.createTextNode(mark);
  caretHolders.set(holder, mark);
  if (node.nodeType === 3) (node as Text).splitText(offset).before(holder);
  else node.insertBefore(holder, node.childNodes[offset] ?? null);
  selection.collapse(holder, 1);
  return true;
}

/** An arrow key beside a field atom puts the caret on the atom's other side, and no further. The browser's own step over
 *  the non-editable atom has no caret stop between it and a tab's empty box beside it, so it took the tab too: Left from
 *  after a page number that follows a tab (a footer's "text, tab, tab, PAGE") landed before the tab, where Delete then
 *  deleted the tab and the number moved. */
function moveAcrossFieldAtom(block: HTMLElement, ev: KeyboardEvent): void {
  if (ev.defaultPrevented || ev.shiftKey || ev.ctrlKey || ev.metaKey || ev.altKey || ev.isComposing
    || (ev.key !== "ArrowLeft" && ev.key !== "ArrowRight")) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.isCollapsed || !selection.rangeCount) return;
  const start = selection.getRangeAt(0).startContainer;
  const host = start.nodeType === 1 ? start as Element : start.parentElement;
  const rtl = !!host && block.ownerDocument.defaultView!.getComputedStyle(host).direction === "rtl";
  const backward = (ev.key === "ArrowLeft") !== rtl;
  const field = fieldBesideCaret(block, backward);
  // (only with a tab beyond the atom, where the browser's step goes too far; a link around the atom has its own steps)
  if (!field || field.closest("a")) return;
  const from = elementOffset(block, field), to = from + stripBidi(fieldText(field)).length;
  if (blockContentText(block)[backward ? from - 1 : to] !== "\t") return;
  ev.preventDefault();
  collapseAtContentOffset(block, selection, backward ? from : to);
}

/** End and Shift+End (`forward`), Home and Shift+Home, in a paragraph holding tabs: the visual line's end or start from
 *  `point`, found from where the text is drawn, not by the browser's line boundary. A tab to a centre or right stop is
 *  laid out in a flex box holding the text before it too, whose parts the browser takes for lines of their own: End in
 *  "text, tab, tab, PAGE" stopped after the text, so Shift+End selected the text alone and a font size left the number
 *  as it was; Home stopped at the tab, and typing landed after the text. Null when the paragraph has no tab (the
 *  browser's own boundary is right) or the point is not in it. */
function lineBoundaryAcrossTabs(block: HTMLElement, point: DomSelectionPoint, forward: boolean): DomSelectionPoint | null {
  // (a list's number is followed by a tab of its own, in its marker: not the paragraph's text)
  const tabs = Array.from(block.querySelectorAll("[data-docx-tab]")).some((tab) => !isInMarker(tab));
  if (!tabs || !block.contains(point.node)) return null;
  const at = contentOffsetOf(block, point.node, point.offset);
  const length = blockContentText(block).length;
  // a character's drawn box, null for one that shows none (a tab's box has no height)
  const boxOf = (offset: number): DOMRect | null => {
    if (offset < 0 || offset >= length) return null;
    const range = contentRangeIn(block, offset, 1);
    return (range ? Array.from(range.getClientRects()) : []).find((r) => r.width > 0 && r.height > 0) ?? null;
  };
  // the caret's line: where the browser draws it, else the character beside it that shows
  const caret = block.ownerDocument.createRange();
  caret.setStart(point.node, point.offset);
  let line: DOMRect | null = Array.from(caret.getClientRects()).find((r) => r.height > 0) ?? null;
  for (let i = 1; !line && i <= length; i++) line = boxOf(at - i) ?? boxOf(at + i - 1);
  if (!line) return null;
  const middle = (r: DOMRect) => (r.top + r.bottom) / 2;
  const sameLine = (r: DOMRect | null) => !r || Math.abs(middle(r) - middle(line!)) <= line!.height / 2;
  let edge = at;
  if (forward) while (edge < length && sameLine(boxOf(edge))) edge++;
  else while (edge > 0 && sameLine(boxOf(edge - 1))) edge--;
  const to = contentPositionIn(block, edge);
  // A picture counts no text: at the paragraph's end (or start) the offset stops short of one past the last text, and
  // the browser's own boundary, beyond it, is right (End then Backspace took the character before the picture).
  if (edge === (forward ? length : 0)) {
    const rest = block.ownerDocument.createRange();
    if (forward) rest.setStart(to.node, to.offset), rest.setEnd(block, block.childNodes.length);
    else rest.setStart(block, 0), rest.setEnd(to.node, to.offset);
    if (rest.cloneContents().querySelector("img, svg, picture, canvas, video, object")) return null;
  }
  return to;
}

/** Let the browser choose visual direction (including bidi), then cross a tab's empty layout
 *  wrapper if that step did not advance in the document's content text. */
function moveAcrossTab(block: HTMLElement, ev: KeyboardEvent): void {
  if (ev.defaultPrevented || ev.shiftKey || ev.ctrlKey || ev.metaKey || ev.altKey || ev.isComposing
    || (ev.key !== "ArrowLeft" && ev.key !== "ArrowRight")) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  const at = caretOffsetIn(block);
  if (!selection?.isCollapsed || !selection.rangeCount || at === null) return;
  const text = blockContentText(block);
  if (text[at] !== "\t" && text[at - 1] !== "\t") return;
  const before = selection.getRangeAt(0).cloneRange();
  selection.modify("move", ev.key === "ArrowRight" ? "right" : "left", "character");
  ev.preventDefault();
  const after = caretOffsetIn(block);
  if (after === null) return; // Native movement may leave this editing host.
  const order = before.compareBoundaryPoints(Range.START_TO_START, selection.getRangeAt(0));
  const source = before.startContainer.nodeType === 1 ? before.startContainer as Element : before.startContainer.parentElement!;
  const rtl = block.ownerDocument.defaultView!.getComputedStyle(source).direction === "rtl";
  const step = order < 0 ? 1 : order > 0 ? -1 : (ev.key === "ArrowRight") !== rtl ? 1 : -1;
  // The step crosses the tab and no more: past it, Chromium's step can take a field atom after it too.
  const crossed = after !== at + step && text[step > 0 ? at : at - 1] === "\t";
  collapseAtContentOffset(block, selection, crossed ? at + step : after);
}

/** Collapse `selection` at content offset `offset` of `block` so that typing lands there, also
 *  just after a tab, whose empty box Chromium would otherwise type before. */
function collapseAtContentOffset(block: HTMLElement, selection: Selection, offset: number): void {
  let { node, offset: at } = contentPositionIn(block, offset);
  // A DOM point after the empty tab still types before it in Chromium while inside the flex
  // wrapper. Lift an end boundary out of its trailing wrappers into the surrounding content.
  while (node !== block && node.nodeType === 1 && at === node.childNodes.length && node.parentNode) {
    at = Array.prototype.indexOf.call(node.parentNode.childNodes, node) + 1;
    node = node.parentNode;
  }
  // Right before content that holds no place for the caret, as a field atom or a shown deletion, a direction mark holds
  // it: Chromium would type before the tab (issue #1928).
  if (holdCaretBeforeIsland(block, selection, node, at)) return;
  // A terminal empty box has no native caret stop after it. The same unstamped BR Chromium
  // uses for an empty line supplies one; atomText excludes this placeholder from saved text.
  if (node === block && at === block.childNodes.length) block.append(block.ownerDocument.createElement("br"));
  selection.collapse(node, at);
}

/**
 * End moves the caret to its line's end as the browser does, and on across the tabs the browser stops before there (issue
 * #1940): the text before a tab is drawn in a layout wrapper with the tab's empty box, End does not leave the wrapper, and
 * the caret stayed before the tab, so text typed then went in before it, even with more text after the tab on that line.
 * While the caret stops right before a tab on its own line, it crosses the tab and the browser ends the line again from
 * there: the line's end is still the browser's own, also at a soft wrap, where the caret stays drawn at the end of the
 * line and not at the start of the next.
 */
function moveToLineEnd(block: HTMLElement, ev: KeyboardEvent): void {
  if (ev.defaultPrevented || ev.key !== "End" || ev.shiftKey || ev.ctrlKey || ev.metaKey || ev.altKey || ev.isComposing) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.isCollapsed || !selection.rangeCount) return;
  ev.preventDefault();
  selection.modify("move", "forward", "lineboundary");
  const text = blockContentText(block);
  // Each character's box, a field atom's own when the character is inside one; a tab's box is drawn with no height.
  const box = (offset: number) => contentRangeIn(block, offset, 1)?.getClientRects()[0] ?? fieldBox(block, offset, false);
  const sameLine = (a: DOMRect | null | undefined, b: DOMRect | null | undefined) => !!a && !!b
    && (a.top + a.bottom) / 2 >= b.top - 1 && (a.top + a.bottom) / 2 <= b.bottom + 1;
  for (let at = caretOffsetIn(block); at !== null && text[at] === "\t";) {
    // The tab is on the caret's line, the line of the character before the caret, unless the caret starts a line.
    if (at > 0 && text[at - 1] !== "\n" && !sameLine(box(at), box(at - 1))) break;
    collapseAtContentOffset(block, selection, at + 1);
    const crossed = selection.getRangeAt(0).cloneRange();
    selection.modify("move", "forward", "lineboundary");
    const next = caretOffsetIn(block);
    // Past a tab that ends the block there is no line end to go to, and the browser's step goes back before the tab.
    if (next === null || next <= at) {
      selection.removeAllRanges();
      selection.addRange(crossed);
      break;
    }
    at = next;
  }
}

/**
 * Backspace just after, or Delete just before, a rendered tab/break removes that atom, and so does a word
 * deletion (Ctrl+Backspace, Ctrl+Delete) that starts there: a tab is the whitespace between words.
 * The browser does not: the tab is an empty box inside the converter's tab-layout wrapper, and
 * Chromium moves the text after it into the wrapper instead, or, for Ctrl+Delete, deletes the word
 * BEFORE the caret, so the commit would move the tab or remove the wrong text. The tab is one
 * character of the session's text (issue #1387), so removing its box is exactly the edit the commit
 * then sends. Breaks need the same treatment: the converter's bidi mark after a BR can otherwise
 * consume Backspace while leaving the break in the document.
 */
function deleteAdjacentWhitespaceAtom(block: HTMLElement, ev: InputEvent): void {
  const backward = ev.inputType === "deleteContentBackward" || ev.inputType === "deleteWordBackward";
  const forward = ev.inputType === "deleteContentForward" || ev.inputType === "deleteWordForward";
  if (ev.defaultPrevented || (!backward && !forward)) return;
  if (!block.ownerDocument.defaultView?.getSelection()?.isCollapsed) return;
  // A note citation beside the caret takes the key (`deleteAdjacentFieldAtom`): the tab past it is not the key's.
  if (citationBesideCaret(block, backward)) return;
  const caret = caretOffsetIn(block);
  if (caret === null) return;
  const at = backward ? caret - 1 : caret;
  const text = blockContentText(block)[at];
  if (text !== "\t" && text !== "\n") return;
  const atom = Array.from(block.querySelectorAll<HTMLElement>(
    "[data-docx-tab], br, [data-page-break], [data-column-break]",
  )).find((box) => !isInMarker(box) && box.parentNode && atomText(box) === text
    && contentOffsetOf(block, box.parentNode, Array.prototype.indexOf.call(box.parentNode.childNodes, box)) === at);
  // With pre-wrap, Chromium writes a typed line break as an LF in the text. A direction mark beside it (one holds the
  // caret on the line a Shift+Enter starts before a field atom or a shown deletion) would take the key and leave the
  // break.
  const { node: lf, offset: past } = contentPositionIn(block, at + 1);
  const inText = !atom && text === "\n" && lf.nodeType === 3 && !isInMarker(lf) && lf.textContent?.[past - 1] === "\n";
  if (!atom && !inText) return;
  ev.preventDefault();
  if (atom) atom.remove();
  else (lf as Text).deleteData(past - 1, 1);
  placeCaretAtOffset(block, at);
  block.dispatchEvent(new InputEvent("input", { inputType: ev.inputType, bubbles: true, composed: true }));
}

/** The box a field atom occupies: the atom, or a link holding nothing else (a `w:hyperlink` around the field). */
function atomBox(block: HTMLElement, atom: HTMLElement): HTMLElement {
  const link = atom.parentElement?.closest<HTMLElement>("a[href]");
  if (!link || !block.contains(link) || link.textContent !== atom.textContent) return atom;
  // Text alone does not tell: another field showing nothing, or a picture, in the link is not the atom's to take.
  const other = Array.from(link.querySelectorAll(STEP_BLOCKER_SELECTOR)).some((e) => e !== atom && !atom.contains(e));
  return other ? atom : link;
}

/** A hidden code marker: what the code of a field shown as no atom holds that the session counts, a link's merged address
 *  (issue #1899). It shows nothing and is not deleted on its own: removed alone, it would take the address from the code. */
function isCodeMarker(field: Element): boolean {
  return (field as HTMLElement).dataset.field === "code";
}

/** The link in `block` whose field's code `marker` holds, or null: the anchor around it, also one the page shows with no
 *  target, as a link to a merged script address. */
function linkOfCode(block: HTMLElement, marker: HTMLElement): HTMLElement | null {
  const link = marker.parentElement?.closest<HTMLElement>("a");
  return link && block.contains(link) ? link : null;
}

/** Whether `content` shows anything: text, or content that is no text but shows (a tab, a picture, an atom), code markers
 *  aside. Generated chrome is not counted. */
function showsAnything(content: DocumentFragment): boolean {
  content.querySelectorAll(GENERATED_CHROME_SELECTOR + ', [data-field="code"]').forEach((node) => node.remove());
  return !!stripBidi(content.textContent ?? "") || !!content.querySelector(STEP_BLOCKER_SELECTOR);
}

/** Whether `content` shows nothing, not even a note citation or a comment marker, which `showsAnything` passes, as a
 *  link's result holds them, not its code: two code markers outside any link with such content between them are parts of
 *  one link's address. A tracked deletion can be in it: a part of the address deleted. */
function showsNothingAtAll(content: DocumentFragment): boolean {
  return !content.querySelector("a.footnote-ref, a.endnote-ref, a.comment-marker") && !showsAnything(content);
}

/** The links of `el` whose field's code its code markers hold, each as the pieces the page shows it in (`linkPieces`),
 *  with its markers in order and whether it showed text, as recorded at the block's last commit (`markCommitted`). */
const committedCodeLinks = new WeakMap<HTMLElement, [HTMLElement[], HTMLElement[], boolean][]>();

/** The pieces the page shows `link` of `el` in, in order. The converter splits a link around the anchor a note citation,
 *  a comment marker or a picture's own link in its text renders as, each piece a link to its target (issue #1878), and
 *  marks them `data-link-piece`, `first` and then `next`, so separate links to one target are not taken for one. */
function linkPieces(el: HTMLElement, link: HTMLElement): HTMLElement[] {
  const pieces = [link];
  if (link.dataset.linkPiece !== "first") return pieces;
  const anchors = Array.from(el.querySelectorAll<HTMLElement>("a"));
  for (const next of anchors.slice(anchors.indexOf(link) + 1)) {
    if (next.dataset.linkPiece === "first") break;
    if (next.dataset.linkPiece === "next") pieces.push(next);
  }
  return pieces;
}

/** The code markers `keepCodeMarkers` last dropped from a block, a list for each link whose shown text the edit took all
 *  of; the session can keep them (`keepAddressesTheSessionKept`). */
const droppedCodeMarkers = new WeakMap<HTMLElement, HTMLElement[][]>();

/** The content between `first` and `second`, a node after it. */
function contentBetween(first: Node, second: Node): DocumentFragment {
  const range = first.ownerDocument!.createRange();
  range.setStartAfter(first);
  range.setEndBefore(second);
  return range.cloneContents();
}

/** What `link` shows: whether it holds any text or content that shows, its code markers aside. */
function linkShows(link: HTMLElement): boolean {
  const content = link.ownerDocument.createRange();
  content.selectNodeContents(link);
  return showsAnything(content.cloneContents());
}

/**
 * Keep the code markers of a link that still shows text, whatever took them (issue #1899): removed alone, a marker takes
 * the link's merged address from its field's code. A key, a word or line deletion, a selection from before the link into
 * its display text or a drag can each take the hidden marker with the text beside it, so the markers a link lost are put
 * back at its start, in their order, before the edit is read. So are markers with text typed before or between them,
 * which shows in the link and so goes at the start of its display text. A link the page shows in pieces, split around a
 * note citation or a comment marker in its text (`linkPieces`), keeps them while any piece shows text, at the start of
 * its first piece left. A link whose shown text the edit took, all it had, or which the edit took itself, loses its
 * markers too, and the edit takes its address with its text: the session takes the field whole, as any link's, or keeps
 * the address with the field when the field stays, holding a citation or a tracked change the edit leaves. Markers the
 * session kept that way stand outside any link, together, text typed between them going after them; an edit taking some
 * of them drops the rest, and the session keeps the address again.
 */
function keepCodeMarkers(el: HTMLElement): void {
  const records = committedCodeLinks.get(el) ?? [];
  // Chromium can put an equal copy in a marker's place as it edits around it (issue #1887): the copy is the marker then,
  // and the original, put back too, would count the address twice. A copy is a marker the last commit did not record.
  const fields = committedFields.get(el) ?? [];
  const recorded = new Set(fields.map(([field]) => field));
  // A copy a link took at an earlier edit, still unrecorded, is that link's marker now, no other's to take.
  const held = new Set(records.flatMap(([, markers]) => markers));
  const copies = liveFields(el).filter((field) => isCodeMarker(field) && !recorded.has(field) && !held.has(field));
  const dropped: HTMLElement[][] = [];
  droppedCodeMarkers.set(el, dropped);
  for (const [pieces, markers, showed] of records) {
    markers.forEach((marker, i) => {
      const copy = el.contains(marker) ? -1 : copies.findIndex((other) => fieldKey(other) === fieldKey(marker));
      if (copy < 0) return;
      markers[i] = copies.splice(copy, 1)[0];
      // At the marker's recorded place, as the addresses put back are ordered (`keepAddressesTheSessionKept`).
      const entry = fields.find(([field]) => field === marker);
      if (entry) entry[0] = markers[i];
    });
    // Markers outside a link stay while the edit leaves them all, together: text typed between them goes after them, as
    // the session puts it after the address. Taken in part, the rest go with them.
    if (!pieces.length && markers.every((marker) => el.contains(marker))) {
      const apart = markers.some((marker, i) => i && showsAnything(contentBetween(markers[i - 1], marker)));
      if (apart) markers[0].after(...markers.slice(1));
      continue;
    }
    // (in the block, whether or not the page still holds it: a command over several blocks flushes one the page showed
    // again before it, as a whole story or with its pages laid out again, from the element it had)
    const live = pieces.filter((piece) => el.contains(piece));
    const link = live[0];
    if (link && (live.some(linkShows) || !showed)) {
      if (markers.every((marker) => link.contains(marker))) {
        const head = link.ownerDocument.createRange();
        head.setStart(link, 0);
        head.setEndAfter(markers[markers.length - 1]);
        if (!showsAnything(head.cloneContents())) continue;
      }
      for (const marker of markers) marker.remove();
      link.prepend(...markers);
    } else {
      for (const marker of markers) if (el.contains(marker)) marker.remove();
      for (const piece of live) if (!piece.textContent) piece.remove();
      dropped.push(markers);
    }
  }
}

/**
 * Backspace (`backward`), Enter or Delete with the caret beside a link's code markers, nothing between that shows, not
 * even a note citation, as a link before them can show, but a hidden comment marker can be, acts past
 * them (issue #1899), as at any link's edge: the markers show nothing, the browser would delete one as a character, and
 * a split between the address and the display text would cut the field, so Enter at the start of the display text
 * splits before the link. The caret moves on the key press, before the browser reads the selection for its deletion
 * (and its target ranges, which a tracked deletion beside the link is guarded by).
 */
function stepOverCodeMarkers(block: HTMLElement, backward: boolean): void {
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.rangeCount || !selection.isCollapsed) return;
  const at = selection.getRangeAt(0);
  const passed = liveFields(block).filter(isCodeMarker).filter((marker) => {
    if ((at.comparePoint(marker, 0) < 0) !== backward) return false;
    const gap = block.ownerDocument.createRange();
    if (backward) gap.setStartAfter(marker), gap.setEnd(at.startContainer, at.startOffset);
    else gap.setStart(at.startContainer, at.startOffset), gap.setEndBefore(marker);
    const between = gap.cloneContents();
    return !between.querySelector("a.footnote-ref, a.endnote-ref") && !showsAnything(between);
  });
  if (passed.length === 0) return;
  const past = block.ownerDocument.createRange();
  if (backward) past.setStartBefore(passed[0]);
  else past.setStartAfter(passed[passed.length - 1]);
  collapseTo(block, past);
}

/** The links of `block` whose field's code its code markers hold, by offsets in its text: where their markers start
 *  (`from`) and end (`to`), and where the link ends, at the end of its last piece (`linkPieces`). */
function codeLinkSpans(block: HTMLElement): { from: number; to: number; end: number }[] {
  const links = new Set(liveFields(block).filter(isCodeMarker).map((marker) => linkOfCode(block, marker)));
  return Array.from(links).flatMap((link) => {
    if (!link) return [];
    const markers = liveFields(link).filter(isCodeMarker);
    const last = markers[markers.length - 1];
    const piece = linkPieces(block, link).pop()!;
    return [{ from: elementOffset(block, markers[0]), to: elementOffset(block, last) + stripBidi(fieldText(last)).length,
      end: elementOffset(block, piece) + blockContentText(piece).length }];
  });
}

/**
 * The parts of `[start, end)` of `block`'s text that an edit across blocks replaces: all of it but the code markers of a
 * link whose shown text is not all in it (issue #1899), which stay with the text the link keeps. Ascending; a part can be
 * empty, so what lies between two parts is always kept text.
 */
function partsOutsideKeptCode(block: HTMLElement, start: number, end: number): [number, number][] {
  const parts: [number, number][] = [[start, end]];
  for (const { from, to, end: linkEnd } of codeLinkSpans(block)) {
    if (to <= start || from >= end || (start <= from && end >= linkEnd)) continue;
    const [first, last] = [Math.max(start, from), Math.min(end, to)];
    const k = parts.findIndex(([a, b]) => a <= first && last <= b);
    if (k >= 0) parts.splice(k, 1, [parts[k][0], first], [last, parts[k][1]]);
  }
  return parts;
}

/** Where an edit of `[start, end)` of `block`'s text starts: at a link's code markers when it starts among them or just
 *  after them, at the start of the display text, and holds all the link shows (issue #1899), so the field goes whole, as
 *  when the edit starts before the link; else at `start`. */
function startTakingWholeLinks(block: HTMLElement, start: number, end: number): number {
  return codeLinkSpans(block).reduce((at, { from, to, end: linkEnd }) => (from < at && at <= to && end >= linkEnd ? from : at), start);
}

/**
 * Backspace just after, or Delete just before, a field atom takes that box and nothing else (issue #1886); beside a note
 * citation they do nothing, as beside a note's number (see `guardChromeDeletion`), for the session keeps the citation
 * (issue #1899). The browser's own deletion beside a non-editable box can take the boxes after it and the text beyond
 * them, even with the box alone selected, or, in a right-to-left paragraph, only the invisible direction mark the
 * converter writes beside a field: a citation between two links' code markers went with the second link and the rest of
 * the paragraph. So an atom's box goes as a tab's does (see `deleteAdjacentWhitespaceAtom`): removed, the caret where it
 * was. A citation's box taken from the page alone hid a citation the saved document holds, and the citations after it
 * then took the notes before theirs once another block was shown again, as `renumberNoteChrome` pairs the page's
 * citations with the session's notes in order.
 */
function deleteAdjacentFieldAtom(block: HTMLElement, ev: InputEvent): void {
  const backward = ev.inputType === "deleteContentBackward" || ev.inputType === "deleteWordBackward";
  const forward = ev.inputType === "deleteContentForward" || ev.inputType === "deleteWordForward";
  if (ev.defaultPrevented || (!backward && !forward)) return;
  const atom = fieldBesideCaret(block, backward);
  if (!atom) {
    if (citationBesideCaret(block, backward)) ev.preventDefault();
    return;
  }
  ev.preventDefault();
  const box = atomBox(block, atom);
  // The caret goes where the box was: an image beside it takes no offset, so an offset could put the caret past it.
  const where = block.ownerDocument.createRange();
  where.setStartBefore(box);
  box.remove();
  collapseTo(block, where);
  block.dispatchEvent(new InputEvent("input", { inputType: ev.inputType, bubbles: true, composed: true }));
}

/** Put the caret at `range`'s start; the selection gets a copy, so `range` does not follow the caret. */
function collapseTo(block: HTMLElement, range: Range): void {
  const selection = block.ownerDocument.defaultView?.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(range.cloneRange());
  selection?.collapseToStart();
}

/** The field atom just before (`backward`) or just after the collapsed caret, with nothing between them that shows or
 *  takes the key: an image beside an atom takes no offset, so the offsets alone would name the atom past it. */
function fieldBesideCaret(block: HTMLElement, backward: boolean): HTMLElement | undefined {
  const selection = block.ownerDocument.defaultView?.getSelection();
  const caret = caretOffsetIn(block);
  if (!selection?.isCollapsed || !selection.rangeCount || caret === null) return undefined;
  const at = selection.getRangeAt(0);
  return liveFields(block).find((field) => {
    const from = elementOffset(block, field), n = stripBidi(fieldText(field)).length;
    if (n === 0 || (backward ? from + n !== caret : from !== caret)) return false;
    const box = atomBox(block, field), gap = block.ownerDocument.createRange();
    if (backward) {
      if (at.comparePoint(box, 0) >= 0) return false;
      gap.setStartAfter(box);
      gap.setEnd(at.startContainer, at.startOffset);
    } else {
      if (at.comparePoint(box, 0) < 0) return false;
      gap.setStart(at.startContainer, at.startOffset);
      gap.setEndBefore(box);
    }
    const between = gap.cloneContents();
    // A note's citation is chrome that shows: like an image, it stands between the caret and the atom.
    if (between.querySelector("a.footnote-ref, a.endnote-ref, " + NOTE_NUMBER_SELECTOR)) return false;
    between.querySelectorAll(GENERATED_CHROME_SELECTOR).forEach((chrome) => chrome.remove());
    return !stripBidi(between.textContent ?? "") && !between.querySelector(STEP_BLOCKER_SELECTOR);
  });
}

/** The note citation just before (`backward`) or just after the collapsed caret, nothing between them that shows: a
 *  comment marker, which the editor hides, is stepped over, as by `stepOverCodeMarkers`. */
function citationBesideCaret(block: HTMLElement, backward: boolean): HTMLElement | undefined {
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.isCollapsed || !selection.rangeCount) return undefined;
  const at = selection.getRangeAt(0);
  return Array.from(block.querySelectorAll<HTMLElement>("a.footnote-ref, a.endnote-ref")).find((citation) => {
    if ((at.comparePoint(citation, 0) < 0) !== backward) return false;
    const gap = block.ownerDocument.createRange();
    if (backward) gap.setStartAfter(citation), gap.setEnd(at.startContainer, at.startOffset);
    else gap.setStart(at.startContainer, at.startOffset), gap.setEndBefore(citation);
    const between = gap.cloneContents();
    between.querySelectorAll("a.comment-marker").forEach((marker) => marker.remove());
    return !stripBidi(between.textContent ?? "") && !between.querySelector(STEP_BLOCKER_SELECTOR + ", " + GENERATED_CHROME_SELECTOR);
  });
}

/** A click inside a field atom puts the caret beside it, on the side clicked, and a double click selects it (issue
 *  #1886). With the caret inside the non-editable atom, typing went nowhere. */
function keepCaretBesideFields(ev: MouseEvent): void {
  const block = ev.currentTarget as HTMLElement;
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (!selection?.rangeCount) return;
  const outermost = (node: Node | null): HTMLElement | null => {
    let field = fieldOf(node);
    while (field?.parentElement?.closest("[data-field]")) field = fieldOf(field.parentElement);
    return field && block.contains(field) ? field : null;
  };
  // A double click goes by the atom clicked: the browser's word selection may begin in a tab before it (a page number
  // after a tab), and sizing that selection sized the tab too.
  const clicked = ev.detail >= 2 ? outermost(ev.target as Node) : null;
  const atom = clicked ?? outermost(selection.anchorNode);
  if (!atom || (!clicked && !atom.contains(selection.focusNode))) return;
  const box = atomBox(block, atom);
  if (ev.detail >= 2) {
    const range = block.ownerDocument.createRange();
    range.selectNode(box);
    selection.removeAllRanges();
    selection.addRange(range);
    return;
  }
  const rect = box.getBoundingClientRect();
  const rtl = block.ownerDocument.defaultView!.getComputedStyle(box).direction === "rtl";
  const after = (ev.clientX > rect.left + rect.width / 2) !== rtl;
  const parent = box.parentNode!;
  selection.collapse(parent, Array.prototype.indexOf.call(parent.childNodes, box) + (after ? 1 : 0));
}

/** Take a selection holding a field atom by script, each atom's whole box with it, and put the caret where the
 *  selection began, as `deleteAdjacentFieldAtom` takes an atom: what was taken and where, or null, changing nothing, when
 *  the selection is collapsed or holds no atom. */
function takeSelectionHoldingFields(block: HTMLElement): TakenSelection | null {
  const selection = block.ownerDocument.defaultView?.getSelection();
  const range = selection?.rangeCount ? selection.getRangeAt(0).cloneRange() : null;
  // Only a selection within the block: one reaching other paragraphs is theirs too, and only this block commits.
  const boxes = range && !range.collapsed && block.contains(range.startContainer) && block.contains(range.endContainer)
    ? liveFields(block).filter((field) => range.intersectsNode(field)).map((field) => atomBox(block, field)) : [];
  if (!range || boxes.length === 0) return null;
  // An end inside an atom's box takes the whole box.
  for (const box of boxes) {
    if (box.contains(range.startContainer)) range.setStartBefore(box);
    if (box.contains(range.endContainer)) range.setEndAfter(box);
  }
  // Taking it cuts in two each element the selection starts or ends in below what holds both, a link among them: the
  // element ancestors of each end up to there, outermost first, unless the end is inside the other end's node.
  const cuts = (end: Node, other: Node): Element[] => {
    const elements: Element[] = [];
    for (let node: Node | null = end; !end.contains(other) && node && node !== range.commonAncestorContainer;
      node = node.parentNode) if (node.nodeType === 1) elements.unshift(node as Element);
    return elements;
  };
  const cut: [Element[], Element[]] = [cuts(range.startContainer, range.endContainer),
    cuts(range.endContainer, range.startContainer)];
  const taken = range.extractContents();
  // A link built around an atom goes with it.
  for (const box of boxes) if (box.isConnected && !box.textContent) box.remove();
  // The caret goes where the selection began, on its side of a shown deletion or an image there.
  collapseTo(block, range);
  return { taken, at: range, cut };
}

/** A selection `takeSelectionHoldingFields` took: its content, where it was, and the elements taking it cut in two where
 *  it started and where it ended, outermost first, each keeping its part outside the selection: their copies, holding
 *  the rest, go along the content's first and last edges. */
type TakenSelection = { taken: DocumentFragment; at: Range; cut: [Element[], Element[]] };

/**
 * ArrowRight over a link built around an atom stops inside the link, past the atom, where the page shows the caret just
 * after the link, and Shift+ArrowRight from there selects nothing but the link's edge; the browser's own typing over
 * that selection inserted nothing (issue #1886). A selection that holds nothing, with one end inside such a link, is
 * collapsed to its other end, outside the link; false, changing nothing, for any other selection.
 */
function collapseEmptySelectionAtAtomLink(block: HTMLElement): boolean {
  const selection = block.ownerDocument.defaultView?.getSelection();
  const range = selection?.rangeCount ? selection.getRangeAt(0) : null;
  if (!selection || !range || range.collapsed || !block.contains(range.startContainer) || !block.contains(range.endContainer)) {
    return false;
  }
  const contents = range.cloneContents();
  contents.querySelectorAll(GENERATED_CHROME_SELECTOR).forEach((chrome) => chrome.remove());
  if (stripBidi(contents.textContent ?? "") || contents.querySelector(STEP_BLOCKER_SELECTOR)) return false;
  const atomLink = (node: Node): boolean => {
    const link = (node.nodeType === 1 ? (node as Element) : node.parentElement)?.closest<HTMLElement>("a[href]");
    const atom = link && block.contains(link) ? link.querySelector<HTMLElement>("[data-field]") : null;
    return !!atom && atomBox(block, atom) === link;
  };
  const endInLink = atomLink(range.endContainer);
  if (!endInLink && !atomLink(range.startContainer)) return false;
  if (endInLink) selection.collapse(range.startContainer, range.startOffset);
  else selection.collapse(range.endContainer, range.endOffset);
  return true;
}

/** What a composition over a selection holding field atoms took, until the composition ends. */
const composedOver = new WeakMap<HTMLElement, TakenSelection>();

/** An IME composition over a selection holding a field atom composed nothing (issue #1886): the browser does not
 *  compose over a non-editable box. The selection goes first, so the composition starts at a caret; a composition
 *  cancelled, committing no text, puts it back (`restoreCancelledComposition`). */
function composeBesideFields(ev: CompositionEvent): void {
  const block = ev.currentTarget as HTMLElement;
  composedOver.delete(block);
  if (collapseEmptySelectionAtAtomLink(block)) return;
  const taken = takeSelectionHoldingFields(block);
  if (taken) composedOver.set(block, taken);
}

/** A composition that ends committing no text leaves what `composeBesideFields` took where it was, selected. Each
 *  element taking it cut in two is one again, as a link whose display text it took some of: its copy joins it, so the
 *  link keeps all of its text, its code marker too. */
function restoreCancelledComposition(ev: CompositionEvent): void {
  const block = ev.currentTarget as HTMLElement;
  const taken = composedOver.get(block);
  composedOver.delete(block);
  if (!taken || ev.data) return;
  const { taken: content, at, cut: [before, after] } = taken;
  // The copies along each edge, outermost first. An empty text in the innermost marks the selection's edge, and goes with
  // that copy's content, also from a copy holding nothing, as one taken from the end of the element it was cut from.
  const along = (depth: number, child: "firstChild" | "lastChild") => {
    const copies: (Node | null)[] = [];
    for (let node = content[child]; copies.length < depth; node = node?.[child] ?? null) copies.push(node);
    return copies;
  };
  const [head, tail] = [along(before.length, "firstChild"), along(after.length, "lastChild")];
  const [start, end] = ([[head, "prepend"], [tail, "append"]] as const).map(([copies, how]) => {
    const mark = block.ownerDocument.createTextNode("");
    (copies.filter((copy): copy is Element => copy instanceof Element).pop() ?? content)[how](mark);
    return mark;
  });
  at.collapse(true);
  at.insertNode(content);
  rejoin(head, before, "append");
  rejoin(tail, after, "prepend");
  const placed = start.isConnected && end.isConnected;
  if (placed) at.setStartBefore(start), at.setEndAfter(end);
  start.remove();
  end.remove();
  if (!placed) return;
  const selection = block.ownerDocument.defaultView?.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(at);
}

/** Join each copy a taken range made of an element it cut in two back into that element, `originals[i]` for `copies[i]`,
 *  its content after the element's (`append`, where the range started) or before it (`prepend`, where it ended). An
 *  element no longer in the page leaves its copy, and those within it, as they are. */
function rejoin(copies: (Node | null)[], originals: Element[], how: "append" | "prepend"): void {
  for (const [i, copy] of copies.entries()) {
    const original = originals[i];
    if (!(copy instanceof Element) || !original.isConnected || original.localName !== copy.localName) return;
    original[how](...Array.from(copy.childNodes));
    copy.remove();
  }
}

/** Typing, pasting, cutting or deleting over a selection holding a field atom is done by script (issue #1886): with a
 *  link built around an atom on each side of the selection, the browser's own edit took everything after the selection
 *  in the paragraph and inserted nothing. The selection is taken, then the typed or pasted text, the clipboard's plain
 *  text as `pasteFieldsAsShown` inserts it, goes in at the caret. */
function editSelectionHoldingFields(block: HTMLElement, ev: InputEvent): void {
  // An edit the browser makes whatever a script does (a spelling correction) is left to it: done by script too, it
  // would be made twice.
  if (ev.defaultPrevented || ev.isComposing || !ev.cancelable) return;
  const typed = ev.inputType === "insertText" || ev.inputType === "insertReplacementText"
    || ev.inputType === "insertFromPaste";
  if (!typed && !ev.inputType.startsWith("delete")) return;
  const text = typed ? ev.data ?? ev.dataTransfer?.getData("text/plain") ?? "" : "";
  if (typed && !text) return;
  if (!(typed && collapseEmptySelectionAtAtomLink(block)) && !takeSelectionHoldingFields(block)) return;
  ev.preventDefault();
  if (typed) block.ownerDocument.execCommand("insertText", false, text);
  else block.dispatchEvent(new InputEvent("input", { inputType: ev.inputType, bubbles: true, composed: true }));
}

/**
 * A rendered field — PAGE / NUMPAGES in a running story, stamped `[data-field]` by the editor
 * render profile. Fields are ATOMIC for editing (`contenteditable=false`, the caret lands on
 * either side), and their content length is the field's CACHED result — the text the session
 * holds in the result run — even after the page view substituted the per-page number into the
 * DOM. Counting the substituted text instead would shift every offset after the field and make
 * the commit diff rewrite the field runs.
 */
function fieldOf(node: Node | null): HTMLElement | null {
  const el = node && node.nodeType === 1 ? (node as Element) : node?.parentElement ?? null;
  return (el?.closest?.("[data-field]") as HTMLElement | null) ?? null;
}

function isField(node: Node): node is HTMLElement {
  return node.nodeType === 1 && (node as HTMLElement).hasAttribute("data-field");
}

/** A rendered tab: an empty box in the DOM, but one character, `"\t"`, of the session's text
 *  (issue #1387). Like a field it is atomic to the offset helpers, which place the caret on either
 *  side of it, never inside. Arrow movement also skips empty tab-layout wrappers. */
function isTab(node: Node): node is HTMLElement {
  return node.nodeType === 1 && (node as HTMLElement).hasAttribute("data-docx-tab");
}

/** Range.cloneContents keeps the selected descendants in document order, including partial ancestors: `visit` gets
 *  each element of `clone` with its live counterpart, for what the clone loses with its editing host. */
function eachClonedElement(range: Range, clone: ParentNode,
  visit: (copy: HTMLElement, original: HTMLElement) => void): void {
  const common = range.commonAncestorContainer;
  const source = (common.ownerDocument ?? document).createTreeWalker(common, NodeFilter.SHOW_ELEMENT,
    { acceptNode: node => range.intersectsNode(node) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT });
  clone.querySelectorAll<HTMLElement>("*").forEach(copy => visit(copy, source.nextNode() as HTMLElement));
}

/** Attributes that hold text the page does not show, or a key to it: a field's counted text, its hidden code text
 *  included (a merged address, a nested result), which a field the editor has not adopted still holds, the key an
 *  adopted one holds instead (see `FieldTexts`), and a heading's whole text, which a running STYLEREF reads. They
 *  stay out of the clipboard (issue #1886): an editor receiving the HTML that keeps `data-*` attributes would get the
 *  hidden merge values, or the part of a heading the selection left out. */
const HIDDEN_TEXT_ATTRIBUTES = ["data-field-cached", "data-field-text", "data-styleref-text"] as const;

/** What Word's Next Citation looks for (a regex, case ignored): the words and signs citations use. */
const CITATION_TERMS = String.raw`\bv\.(?=\s)|\bvs\.(?=\s)|\bIn re\b|\bId\.|\bIbid\b|\bsupra\b|\binfra\b|\bet seq\.|§|\bU\.S\.C\.|\bC\.F\.R\.`;

/** What the editor's field-text keeper watches: every element added under the container, and a `data-field-cached` set. */
const FIELD_TEXT_KEEPER_SCOPE: MutationObserverInit = { childList: true, subtree: true, attributes: true, attributeFilter: ["data-field-cached"] };

/** A list marker's text, its tab a tab character. */
function listNumberText(marker: HTMLElement): string {
  const copy = marker.cloneNode(true) as HTMLElement;
  copy.querySelectorAll("[data-docx-tab]").forEach((tab) => { tab.textContent = "\t"; });
  return stripBidi(copy.textContent ?? "");
}

/** `root` and its descendants without {@link HIDDEN_TEXT_ATTRIBUTES}. */
function withoutHiddenText<T extends ParentNode>(root: T): T {
  for (const name of HIDDEN_TEXT_ATTRIBUTES) {
    if (root instanceof Element) root.removeAttribute(name);
    root.querySelectorAll(`[${name}]`).forEach((el) => el.removeAttribute(name));
  }
  return root;
}

/** Chromium's final, unstamped BR holds the caret on an empty line; it is not another break. */
function isPlaceholderBreak(node: HTMLElement): boolean {
  if (node.tagName !== "BR" || node.hasAttribute("data-docx-break")) return false;
  let current: Node = node;
  while (current.parentElement) {
    if (current.nextSibling) return false;
    if (current.parentElement.getAttribute("contenteditable") === "true") return true;
    current = current.parentElement;
  }
  return false;
}

/**
 * A deletion that leaves a paragraph showing nothing but fields that show nothing makes Chromium hold the caret with a BR
 * before them, as when Backspace takes the only character shown beside such a field; counted, it was a line break the
 * session gained, then or once text was typed beside it (issue #1886). Right after such a deletion the BR goes to the
 * paragraph's end, where it is the caret's placeholder break, the caret staying where it was in the text. Only a lone
 * break moves: a line break the paragraph keeps comes with another.
 */
function keepPlaceholderBreakLast(block: HTMLElement, ev: Event): void {
  if (!(ev as InputEvent).inputType?.startsWith("delete") || liveFields(block).length === 0) return;
  const breaks = block.querySelectorAll("br");
  const placeholder = breaks.length === 1 ? breaks[0] : null;
  if (!placeholder || placeholder.hasAttribute("data-docx-break") || isPlaceholderBreak(placeholder)) return;
  const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT);
  for (let text = walker.nextNode(); text; text = walker.nextNode()) {
    if (!isInMarker(text) && stripBidi(text.textContent ?? "").trim()) return;
  }
  const caret = caretOffsetIn(block);
  block.append(placeholder);
  if (caret !== null) placeCaretAtOffset(block, caret);
}

/** Native text of an atomic node, else null. Every offset and commit helper reads this rule. */
function atomText(node: Node): string | null {
  if (isField(node)) return fieldText(node);
  if (isTab(node)) return "\t";
  if (node.nodeType === 1) {
    const el = node as HTMLElement;
    if (el.tagName === "BR") return isPlaceholderBreak(el) ? "" : "\n";
    if (el.hasAttribute("data-page-break") || el.hasAttribute("data-column-break")) return "\n";
    // A symbol-font glyph the converter mapped to Unicode (#1707) stands for the characters the run
    // stores, which the session counts and which an edit beside it must keep.
    const symbol = el.getAttribute("data-docx-symbol-text");
    if (symbol !== null) return symbol;
  }
  return null;
}

/** The text a field counts for: the cached result the session holds, else what it shows. */
const fieldText = countedText;

/** Freeze a field's rendered result as its cached text (once), off the DOM in `fieldTexts`, and keep the caret out of it. */
function adoptFields(block: HTMLElement, fieldTexts: FieldTexts): void {
  for (const field of Array.from(block.querySelectorAll<HTMLElement>("[data-field]"))) {
    fieldTexts.keep(field);
    field.setAttribute("contenteditable", "false");
    // Right after an empty non-editable box, as a link's code marker is (issue #1899), the browser composed an IME's
    // first text twice; after one holding an element, even an empty one, it composes as anywhere else.
    if (!field.firstChild) field.append(block.ownerDocument.createElement("span"));
  }
}

/** A link in a field, now a non-editable island, would follow a click, which a link in the editable flow does not
 *  (issue #1875). Listening on the block rather than on each link keeps this true of a field the browser replaces with a
 *  copy of itself, and listening while the event goes down to the link, not on its way back up, keeps it true of a page
 *  handler that stops the event at the link (issue #1887). A keyboard activation of the link is a click too. */
const stopFieldLink = (ev: Event): void => {
  if ((ev.target as Element | null)?.closest?.("[data-field] a[href]")) ev.preventDefault();
};

/** A field copied in the editor keeps its marker, whose cached text (a field's hidden code text included) the editor
 *  counts, and would commit as typed text. Such a paste is the clipboard's plain text, what the field shows; its HTML
 *  is never inserted (issue #1875). */
function pasteFieldsAsShown(ev: InputEvent): void {
  const data = ev.inputType === "insertFromPaste" ? ev.dataTransfer : null;
  if (ev.defaultPrevented || !data?.getData("text/html").includes("data-field")) return;
  ev.preventDefault();
  document.execCommand("insertText", false, data.getData("text/plain"));
}

/** Whether `bridge` can make one undo step of several edits, and undo a step: telling which picture an edit removed tries
 *  each candidate in a step of its own and undoes it (issue #1906), so a bridge that cannot would keep every one tried. */
const undoesSteps = (bridge: DocxEditorExports["DocxSessionBridge"]): boolean =>
  !!(bridge.BeginTransaction && bridge.CommitTransaction && bridge.RollbackTransaction);

/** A selection holding a field atom or a picture is not dragged (issues #1886, #1906). The browser would drop the atom
 *  as the text it shows, a copy that is no field, and the field would be left where it was or rewritten as text. It
 *  would drop a picture as a copy the session never receives, while the picture's removal from where it was is saved.
 *  Cut and paste moves the text a field shows. */
function keepAtomsFromDrag(ev: DragEvent): void {
  const selection = window.getSelection();
  const range = selection?.rangeCount ? selection.getRangeAt(0) : null;
  const block = ev.currentTarget as HTMLElement;
  // A link holding a field (an atom or a merged address's code marker) or a picture is dragged by itself, selected or not.
  const source = ev.target instanceof Element ? ev.target : (ev.target as Node | null)?.parentElement ?? null;
  // A selection can reach past the block the drag starts in.
  const common = range?.commonAncestorContainer;
  const reach = common?.nodeType === 1 ? common as Element : common?.parentElement;
  if (source?.closest("[data-field]") || source?.closest(EMBEDDED_OBJECT_SELECTOR)
    || source?.closest("a[href]")?.querySelector(`[data-field], ${EMBEDDED_OBJECT_SELECTOR}`)
    || (range && !range.collapsed && (liveFields(block).some((field) => range.intersectsNode(field))
      || Array.from(reach?.querySelectorAll(EMBEDDED_OBJECT_SELECTOR) ?? []).some((picture) => range.intersectsNode(picture))))) {
    ev.preventDefault();
  }
}

/** Each field atom of a block, with where its counted text lies in the block's committed text, as [atom, offset,
 *  length]. Kept off the DOM, so the block's markup is only the render's (an in-place image repaint compares it). */
const committedFields = new WeakMap<HTMLElement, [HTMLElement, number, number][]>();

/** The outermost fields of `el` that are part of its text. A field inside generated chrome, such as a rendered tracked
 *  deletion, is not: the committed text leaves it out. */
function liveFields(el: HTMLElement): HTMLElement[] {
  return Array.from(el.querySelectorAll<HTMLElement>("[data-field]"))
    .filter((field) => !field.parentElement!.closest("[data-field]") && !isInMarker(field));
}

/** Where `element` (a field's counted text, or a picture) starts in `el`'s text, without the converter's direction marks. */
function elementOffset(el: HTMLElement, element: Element): number {
  return contentOffsetOf(el, element.parentNode!, Array.prototype.indexOf.call(element.parentNode!.childNodes, element));
}

/** Each picture of a block that is part of its text, with where it stands in the block's committed text, as [picture,
 *  offset]. A picture takes no offset in the text, so a commit that compares the text alone cannot see one go (issue
 *  #1906). */
const committedPictures = new WeakMap<HTMLElement, [Element, number][]>();

/** The outermost embedded objects of `el` that are part of its text. One inside generated chrome, such as a rendered
 *  tracked deletion, is not. */
function livePictures(el: HTMLElement): Element[] {
  return Array.from(el.querySelectorAll(EMBEDDED_OBJECT_SELECTOR))
    .filter((object) => !object.parentElement!.closest(EMBEDDED_OBJECT_SELECTOR) && !isInMarker(object));
}

const pictureSize = (picture: Element) => [picture.getAttribute("width"), picture.getAttribute("height"),
  (picture as HTMLElement).style?.width ?? null, (picture as HTMLElement).style?.height ?? null];
const pastedPictureSizes = new WeakMap<Element, ReturnType<typeof pictureSize>>();

/** What a picture shows, to tell it from another: its element, image, size and text alternative. Not the rest of its
 *  style, which can follow what is beside it: a paragraph showing only pictures aligns the last of them. */
const pictureKey = (picture: Element): string => JSON.stringify([picture.localName,
  ...["src", "data", "alt", "aria-label"].map((name) => picture.getAttribute(name)),
  ...(pastedPictureSizes.get(picture) ?? pictureSize(picture))]);

/** A floating picture the paginator moved out of its paragraph into the page (see `DRAWING_HOST_ATTRIBUTE`). */
const PROMOTED_DRAWING_SELECTOR = '[data-docx-drawing-anchor="true"]';

/**
 * The recorded pictures (`committed`) the edit took out of `el`. An element can be swapped for a copy of itself during an
 * edit, as Chromium does a field atom's (issue #1887), so a recorded picture whose element is gone is still there when a
 * new element equal to it stands in the block; each such element stands for one, the first.
 */
function removedPictures(el: HTMLElement, committed: [Element, number][]): [Element, number][] {
  const now = livePictures(el);
  const copies = now.filter((picture) => !committed.some(([recorded]) => recorded === picture));
  return committed.filter(([picture]) => {
    if (now.includes(picture)) return false;
    const copy = copies.findIndex((other) => other.isEqualNode(picture));
    if (copy >= 0) copies.splice(copy, 1);
    return copy < 0;
  });
}

/** The elements a block held at its last commit (`markCommitted`). An element since is the browser's: a paste's, a drop's or
 *  a host's `insertHTML` markup, or a copy the browser made of one it held. */
const committedElements = new WeakMap<HTMLElement, WeakSet<Element>>();

/** A stretch of a block's text that an element new since its last commit holds (see `insertedMarkup`): where it is in
 *  the block's text, as [start, end), and the bold, italic and link the page shows it in. */
interface InsertedText { start: number; end: number; bold: boolean; italic: boolean; href: string | null }

/** The text within [from, to) of `el`'s text that sits in an element new since the block's last commit, with the
 *  formatting the page shows it in (issue #1911). A link counts only when it is new too: text typed into a link the
 *  document has is the session's to place. */
function insertedMarkup(el: HTMLElement, from: number, to: number): InsertedText[] {
  const kept = committedElements.get(el);
  const view = el.ownerDocument.defaultView;
  const out: InsertedText[] = [];
  if (!kept || !view || from >= to) return out;
  const isNew = (node: Element | null): boolean => {
    for (let at = node; at && at !== el; at = at.parentElement) if (!kept.has(at)) return true;
    return false;
  };
  let at = 0;
  const walk = (node: Node): void => {
    if (at >= to) return;
    const atom = atomText(node);
    if (atom !== null && !isInMarker(node)) {
      at += stripBidi(atom).length;
      return;
    }
    if (node.nodeType === 3 /* TEXT_NODE */) {
      if (isInMarker(node)) return;
      const start = at;
      at += stripBidi(typedText(node)).length;
      const parent = node.parentElement;
      if (at <= from || !parent || !isNew(parent)) return;
      const style = view.getComputedStyle(parent);
      const link = parent.closest("a[href]");
      out.push({
        start: Math.max(start, from), end: Math.min(at, to), bold: fontWeightIsBold(style.fontWeight),
        italic: style.fontStyle === "italic" || style.fontStyle === "oblique",
        href: link && el.contains(link) && !kept.has(link) ? link.getAttribute("href") : null,
      });
      return;
    }
    node.childNodes.forEach(walk);
  };
  walk(el);
  return out;
}

/** Where the text inserted between `old` and `next` is in `next`, as [from, to): where the two differ, widened over the
 *  text the insertion repeats (a word pasted beside the same word could be either), and never inside a character written
 *  as two UTF-16 units, so an edit made from it cannot split one. */
function insertedRange(old: string, next: string): [number, number] {
  let head = 0;
  while (head < old.length && head < next.length && old[head] === next[head]) head++;
  let tail = 0;
  while (tail < old.length && tail < next.length && old[old.length - 1 - tail] === next[next.length - 1 - tail]) tail++;
  const grown = Math.max(0, next.length - old.length);
  let from = Math.max(0, Math.min(head, next.length - tail - grown));
  let to = Math.min(next.length, Math.max(next.length - tail, head + grown));
  const splits = (at: number) => at > 0 && at < next.length && /[\uD800-\uDBFF]/.test(next[at - 1]) && /[\uDC00-\uDFFF]/.test(next[at]);
  if (splits(from)) from--;
  if (splits(to)) to++;
  return [from, to];
}

/** Blocks whose last commit took markup a paste, a drop or a host's `insertHTML` put there (see `commitTextChange`). */
const pastedInto = new WeakSet<HTMLElement>();

/** The base64 image of a picture the session can insert (a `data:` PNG, JPEG, GIF, BMP, TIFF or WebP image), else null. */
function insertableImage(picture: Element): string | null {
  const image = /^data:image\/(?:png|jpe?g|gif|bmp|tiff?|webp)(?:;[^,;]*)*;base64,([\w+/=\s]+)$/i.exec(picture.getAttribute("src") ?? "");
  return image ? image[1].replace(/\s/g, "") : null;
}

/** What a pasted link points at, as the session can take it: a web or mail address, or a bookmark of the document. The
 *  browser resolves every address against the page the editor runs in (its base address, else its own), so a link to a
 *  bookmark it copies, or a relative address, arrives as that page's address: one with a fragment is a link to the bookmark
 *  the fragment names, and any other address of that page's site is the host's, not one the clipboard gave. Null for
 *  anything else. */
function pastedLinkTarget(href: string, page: Document): { kind: "external" | "internal"; target: string } | null {
  try {
    const pages = [page.baseURI, page.location?.href ?? page.baseURI].map((address) => new URL(address));
    const url = new URL(href.trim(), pages[0]);
    const bare = (address: URL) => address.href.slice(0, address.href.length - address.hash.length);
    if (url.hash.length > 1 && pages.some((address) => bare(address) === bare(url))) {
      return { kind: "internal", target: decodeURIComponent(url.hash.slice(1)) };
    }
    if (pages.some((address) => address.origin !== "null" && address.origin === url.origin)) return null;
    return /^(https?|mailto):$/.test(url.protocol) ? { kind: "external", target: href.trim() } : null;
  } catch {
    return null;
  }
}

/** The pictures of `el` that are new since its last commit (`committed`, as `markCommitted` recorded them), with where
 *  each stands in its text: what a paste, a drop or a host's `insertHTML` put there. A copy the browser made of a recorded
 *  picture that is gone is that picture (see `removedPictures`). */
function addedPictures(el: HTMLElement, committed: [Element, number][]): [Element, number][] {
  const recorded = committed.map(([picture]) => picture);
  const gone = recorded.filter((picture) => !el.contains(picture));
  return livePictures(el).filter((picture) => {
    if (recorded.includes(picture)) return false;
    const copy = gone.findIndex((other) => other.isEqualNode(picture));
    if (copy >= 0) gone.splice(copy, 1);
    return copy < 0;
  }).map((picture) => [picture, elementOffset(el, picture)]);
}

/** A block's committed text (`markCommitted`), off the DOM, where a copy the browser makes would carry the hidden code
 *  text in it (issue #1898). */
const committedTexts = new WeakMap<HTMLElement, string>();

/** How many note citations each block showed at its last commit (`markCommitted`). */
const committedCitations = new WeakMap<HTMLElement, number>();

/** The note citations `el` shows. */
const citationsIn = (el: HTMLElement) => el.querySelectorAll("a.footnote-ref, a.endnote-ref").length;

/** Whether an edit since `el`'s last commit took a note citation off the page, as a word deletion takes the citation
 *  inside the word with it. The session keeps the citation, so the page shows fewer than the session holds (#1924). The
 *  count tells, not the elements: the editor's own deletion of a selection holding a citation shows it again anew. */
function lostCitation(el: HTMLElement): boolean {
  return citationsIn(el) < (committedCitations.get(el) ?? 0);
}

/** (dAHKxodus fork) The note citations `el` shows, in order, each as `fn:<w:id>` or `en:<w:id>`. */
function citationIdsIn(el: HTMLElement): string[] {
  return Array.from(el.querySelectorAll<HTMLElement>("a.footnote-ref, a.endnote-ref")).map((a) => {
    const kind = a.classList.contains("endnote-ref") ? "en" : "fn";
    return `${kind}:${a.getAttribute("data-footnote-id") ?? /^(?:fn|en)-ref-(.+)$/.exec(a.id)?.[1] ?? ""}`;
  });
}

/** (dAHKxodus fork) The citations `el` showed when it was last committed (`markCommitted`). */
const committedCitationIds = new WeakMap<HTMLElement, string[]>();

/** (dAHKxodus fork) The notes whose citations an edit since `el`'s last commit took off the page: a selection holding a
 *  citation, deleted, deletes its note, as Word does (the session would keep the citation, and the page draw it again).
 *  A word deletion takes none: it stops at a citation, as Word's does (`stopAtCitation`). */
function citationsTakenOut(el: HTMLElement): string[] {
  const left = citationIdsIn(el);
  return (committedCitationIds.get(el) ?? []).filter((id) => {
    const at = left.indexOf(id);
    if (at < 0) return !id.endsWith(":");
    left.splice(at, 1);
    return false;
  });
}

/** (dAHKxodus fork) Whether block `el` shows an edit its committed baseline (`markCommitted`) does not: text other than
 *  the baseline's (typing the session does not hold yet, or text it refused), or a picture taken out. False for a block
 *  never committed. */
function holdsUncommittedEdit(el: HTMLElement): boolean {
  const was = committedTexts.get(el);
  if (was === undefined) return false;
  return was !== blockContentText(el) || removedPictures(el, committedPictures.get(el) ?? []).length > 0;
}

/** Record `el`'s text as committed, with where each field atom's counted text and each picture lies in it. */
function markCommitted(el: HTMLElement): void {
  committedElements.set(el, new WeakSet(Array.from(el.querySelectorAll("*"))));
  committedCitations.set(el, citationsIn(el));
  committedCitationIds.set(el, citationIdsIn(el));
  const text = blockContentText(el);
  committedTexts.set(el, text);
  const fields = liveFields(el);
  committedFields.set(el, fields.map((field) => [field, elementOffset(el, field), stripBidi(fieldText(field)).length]));
  const links = new Map<HTMLElement, HTMLElement[]>();
  // Markers outside any link, of a link the session kept showing nothing (`keepAddressesTheSessionKept`): each run of
  // them with nothing between (`showsNothingAtAll`) is one link's, the parts of its address; a citation between them
  // starts another's.
  const bare: HTMLElement[][] = [];
  let last: HTMLElement | null = null;
  for (const marker of fields.filter(isCodeMarker)) {
    const link = linkOfCode(el, marker);
    if (link) links.set(link, [...(links.get(link) ?? []), marker]);
    else if (last && showsNothingAtAll(contentBetween(last, marker))) bare[bare.length - 1].push(marker);
    else bare.push([marker]);
    last = link ? null : marker;
  }
  committedCodeLinks.set(el, [...Array.from(links, ([link, markers]): [HTMLElement[], HTMLElement[], boolean] => {
    const pieces = linkPieces(el, link);
    return [pieces, markers, pieces.some(linkShows)];
  }), ...bare.map((markers): [HTMLElement[], HTMLElement[], boolean] => [[], markers, false])]);
  // Removal compares both the removed picture and its surviving neighbours with the session's offsets.
  // Convert them here, while the padding and the recorded text still describe the same commit.
  const { leading, trailing } = paddedEdges(el, text);
  committedPictures.set(el, livePictures(el).map((picture) =>
    [picture, Math.max(0, Math.min(elementOffset(el, picture), text.length - trailing) - leading)]));
}

/** What a field is apart from its element: its kind, type and counted text. */
const fieldKey = (field: HTMLElement): string =>
  JSON.stringify([field.dataset.field, field.dataset.fieldType, stripBidi(fieldText(field))]);

/**
 * The recorded fields (`committed`, with `old` the text they were recorded in) that the edit left in `el`, whose text is
 * now `next`. Chromium sometimes swaps an atom's element for a copy of it during a key press that changes nothing, so an
 * atom is not told by its element alone (issue #1887). A recorded field is still there when its element is, else when an
 * element no recorded field accounts for has its kind, type and counted text. Nothing in the editor makes a field (a
 * paste is the clipboard's text), so such an element is a copy of a recorded one: of the only recorded field alike it
 * that is gone, when it is the only such copy. Of several, the position picks the one a copy is, where the text before
 * it or after it is as it was, and the others are the ones the edit removed. With edits on both sides of each, alike
 * copies are not told apart, and those fields count as removed.
 */
function survivingFields(el: HTMLElement, committed: [HTMLElement, number, number][], old: string, next: string):
  Map<HTMLElement, HTMLElement> {
  const alive = new Map(committed.map(([field]) => [field, field] as const).filter(([field]) => el.contains(field)));
  const copies = liveFields(el).filter((field) => !alive.has(field));
  for (const [field, at, n] of committed) {
    if (alive.has(field)) continue;
    const key = fieldKey(field);
    const asItWas = (copy: HTMLElement) => {
      const to = elementOffset(el, copy);
      return old.slice(0, at) === next.slice(0, to) || old.slice(at + n) === next.slice(to + n);
    };
    const alike = copies.filter((candidate) => fieldKey(candidate) === key);
    const gone = committed.filter(([other]) => !alive.has(other) && fieldKey(other) === key);
    const copy = alike.length === 1 && gone.length === 1 ? alike[0] : alike.find(asItWas);
    if (!copy) continue;
    alive.set(field, copy);
    copies.splice(copies.indexOf(copy), 1);
  }
  return alive;
}

/**
 * The edit that turned `old`, the committed text of `el`, into `next`, as [start, length, text] spans of `old` in
 * ascending order (issue #1886). Each field atom the edit left (`alive`, recorded field to its element now) divides both
 * texts, and each part between atoms that changed is one span, from its first changed character to its last, covering
 * whole every atom the edit took out of it. Diffed as one span, edits on both sides of an atom would cover it and
 * rewrite the field as plain text, its hidden code with it, and literal text alike an atom's counted text could be
 * matched with the atom instead of itself. Null when no atom is left, or the atoms left are not where their recorded
 * order and text put them in `next`.
 */
function editSpans(el: HTMLElement, old: string, next: string, committed: [HTMLElement, number, number][],
  alive: Map<HTMLElement, HTMLElement>, lead = 0): [number, number, string][] | null {
  const kept = committed.filter(([field]) => alive.has(field)).sort((a, b) => a[1] - b[1]);
  if (!kept.length) return null;
  const spans: [number, number, string][] = [];
  let from = 0, to = 0;
  // `lead`: the page characters before the session's text (`paddedEdges`), which `old` and `next` leave out.
  for (const part of [...kept.map(([field, at, n]) => [at, elementOffset(el, alive.get(field)!) - lead, n]), [old.length, next.length, 0]]) {
    const [at, now, n] = part;
    if (at < from || now < to || old.slice(at, at + n) !== next.slice(now, now + n)) return null;
    const was = old.slice(from, at), is = next.slice(to, now);
    const gone = committed.filter(([field, start, length]) => !alive.has(field) && start >= from && start + length <= at);
    const first = Math.min(was.length, ...gone.map(([, start]) => start - from));
    const last = Math.max(0, ...gone.map(([, start, length]) => start + length - from));
    let p = 0;
    while (p < Math.min(was.length, is.length) && p < first && was[p] === is[p]) p++;
    let s = 0;
    while (s < Math.min(was.length, is.length) - p && s < was.length - last
      && was[was.length - 1 - s] === is[is.length - 1 - s]) s++;
    [p, s] = wholeCharacters(was, is, p, s);
    if (gone.length || p + s < Math.max(was.length, is.length)) spans.push([from + p, was.length - p - s, is.slice(p, is.length - s)]);
    from = at + n;
    to = now + n;
  }
  return spans;
}

/** A common prefix of `p` and suffix of `s` characters of two texts, shortened so neither cuts a character written as two
 *  UTF-16 units (an emoji): the engine takes no edit that starts or ends inside one. */
function wholeCharacters(was: string, is: string, p: number, s: number): [number, number] {
  const splits = (text: string, at: number) => at > 0 && at < text.length
    && /[\uD800-\uDBFF]/.test(text[at - 1]) && /[\uDC00-\uDFFF]/.test(text[at]);
  while (p > 0 && (splits(was, p) || splits(is, p))) p--;
  while (s > 0 && (splits(was, was.length - s) || splits(is, is.length - s))) s--;
  return [p, s];
}

/** True if `node` is, or is inside, generated chrome (not editable content). */
function isInMarker(node: Node | null): boolean {
  let el: Element | null = node && node.nodeType === 1 ? (node as Element) : node?.parentElement ?? null;
  while (el) {
    if (isGeneratedChrome(el)) return true;
    // A text box's paragraph is a story's block: the box around it is chrome only to the
    // paragraph that anchors the box.
    if (el.hasAttribute("data-anchor") && textBoxOf(el)) return false;
    el = el.parentElement;
  }
  return false;
}

/**
 * `isInMarker` for the nodes of one block, the same answers: each node climbs only up to the
 * block; what lies above it is read once. (Every text node climbing to the document's root made
 * reading all of a long document's paragraphs, as Undo does to place the caret, cost ~0.2 s on a
 * slow PC.)
 */
function markerTestWithin(block: Node): (node: Node) => boolean {
  let above: boolean | undefined;
  return (node) => {
    let el: Element | null = node.nodeType === 1 ? (node as Element) : node.parentElement;
    while (el) {
      if (isGeneratedChrome(el)) return true;
      if (el.hasAttribute("data-anchor") && textBoxOf(el)) return false;
      if (el === block) break;
      el = el.parentElement;
    }
    if (!el) return false;    // (the node is not inside the block: climbed to the root)
    return above ??= isInMarker(block.parentElement);
  };
}

/**
 * Unicode bidi formatting marks the HTML converter injects to preserve visual order: LRM/RLM/ALM,
 * the embedding/override controls, and the isolates (see WmlToHtmlConverter — a paragraph/run gets
 * a leading U+200E or U+200F). They are presentation-only — NOT part of the paragraph's run text the
 * session holds — so the editor must exclude them from its content-offset space, the same way it
 * excludes generated list markers. Otherwise every caret offset is shifted by the leading mark and a
 * caret at end-of-line overshoots the session's text length, so SplitParagraph/ApplyFormat reject the
 * offset (symptom: Enter at the end of a Google-Docs-exported paragraph is silently dropped).
 */
// LRM, RLM, ALM; the embedding/override controls (LRE RLE PDF LRO RLO); the isolates (LRI RLI FSI PDI).
const BIDI_MARK_CLASS = "\u200E\u200F\u061C\u202A-\u202E\u2066-\u2069";
const BIDI_MARKS_RE_G = new RegExp(`[${BIDI_MARK_CLASS}]`, "g");
const BIDI_MARK_RE = new RegExp(`[${BIDI_MARK_CLASS}]`);
function stripBidi(s: string): string {
  return s.replace(BIDI_MARKS_RE_G, "");
}

/** Raw string index in `s` for content offset `n` (content = chars excluding bidi marks). */
function domOffsetForContentOffset(s: string, n: number): number {
  let content = 0;
  for (let i = 0; i < s.length; i++) {
    if (content >= n) return i;
    if (!BIDI_MARK_RE.test(s[i])) content++;
  }
  return s.length;
}

/**
 * Content-text offset of (container, offset) within `block`, EXCLUDING generated list-marker
 * text and injected bidi marks. This is the offset DocxSession ops expect (the paragraph's run
 * text, not the rendered number/bullet or bidi marks the converter injects).
 */
function contentOffsetOf(block: HTMLElement, container: Node, offset: number): number {
  let count = 0;
  let done = false;
  const walk = (node: Node): void => {
    if (done) return;
    if (node !== block && isTextBox(node)) return;
    // A field or tab inside a rendered deletion is deleted text: the walk below skips it like any other.
    const atom = atomText(node);
    if (atom !== null && !isInMarker(node)) {
      // Atomic: a point inside a field or tab resolves to its end; it counts its text either way.
      const inside = node === container || node.contains(container);
      if (!inside || offset > 0 || node !== container) count += stripBidi(atom).length;
      if (inside) done = true;
      return;
    }
    if (node.nodeType === 3 /* TEXT_NODE */) {
      if (node === container) {
        if (!isInMarker(node)) count += stripBidi((node.textContent ?? "").slice(0, offset)).length;
        done = true; return;
      }
      if (!isInMarker(node)) count += stripBidi(node.textContent ?? "").length;
    } else {
      if (node === container) {
        // Element container: `offset` is a child index — count content up to that child.
        const kids = Array.from(node.childNodes);
        for (let i = 0; i < offset && i < kids.length; i++) walk(kids[i]);
        done = true;
        return;
      }
      node.childNodes.forEach(walk);
    }
  };
  walk(block);
  return count;
}

/** Content-text offset of the collapsed caret within `block` (excludes markers), or null. */
function caretOffsetIn(block: HTMLElement): number | null {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  if (!sel || sel.rangeCount === 0) return null;
  const range = sel.getRangeAt(0);
  if (!block.contains(range.startContainer)) return null;
  return contentOffsetOf(block, range.startContainer, range.startOffset);
}

/**
 * The content of `block` that takes no room in its text and holds no caret, in document order: a tracked deletion shown
 * inline, a picture, a field that shows no text, a note citation. One offset in the text names every side of such
 * content, so the side the caret is on is told by these elements (`deletedTextSideOf`, `islandsAt`).
 */
function islandsIn(block: HTMLElement): Element[] {
  const pictures = new Set(livePictures(block));
  const blankFields = new Set<Element>(liveFields(block).filter((field) => !stripBidi(fieldText(field)).length));
  return Array.from(block.querySelectorAll(
    `${RENDERED_TEXT_DELETION_SELECTOR}, ${NOTE_CITATION_SELECTOR}, ${EMBEDDED_OBJECT_SELECTOR}, [data-field]`,
  )).filter((island) => island.matches(RENDERED_TEXT_DELETION_SELECTOR) || pictures.has(island) || blankFields.has(island)
    // A deleted citation is part of its deletion.
    || (island.matches(NOTE_CITATION_SELECTOR) && !island.parentElement?.closest(RENDERED_TEXT_DELETION_SELECTOR)));
}

/**
 * Which side of content that takes no room in the content offsets the text the user typed sits on, for an insertion of
 * `length` characters at content offset `start` of the block's current text: a rendered tracked deletion (issue #1290),
 * a picture or a field that counts no text (issue #1898), a note citation (issue #1940), each of which the session's
 * `deletedTextSide` places beside.
 * The offset alone names both sides of such content, and the commit runs on blur, when the caret is gone; where the
 * typed characters landed in the DOM still says. Undefined when none touches the insertion, or one touches each side.
 */
function deletedTextSideOf(block: HTMLElement, start: number, length: number): "before" | "after" | undefined {
  // A note citation shows its number, and the session passes one only as the first thing at an offset: it decides only
  // where nothing else that takes no room touches the typed text (issue #1940).
  const islands = islandsIn(block);
  const citations = islands.filter((island) => island.matches(NOTE_CITATION_SELECTOR));
  return sideOf(block, islands.filter((island) => !citations.includes(island)), start, length)
    ?? sideOf(block, citations, start, length) ?? promotedPictureSide(block);
}

/** In page view, the side of the picture that a paragraph showing nothing else holds and the page draws outside it
 *  (`HOSTS_PROMOTED_DRAWING_ATTRIBUTE`): text typed into the paragraph, and a split of it, goes after the picture, as the
 *  caret is after a paragraph's only picture where the paragraph shows it (#1961). */
function promotedPictureSide(block: HTMLElement): "after" | undefined {
  return block.hasAttribute(HOSTS_PROMOTED_DRAWING_ATTRIBUTE) ? "after" : undefined;
}

/** The side `deletedTextSideOf` reads from the content `noRoom`. */
function sideOf(block: HTMLElement, noRoom: Element[], start: number, length: number): "before" | "after" | undefined {
  let before = false;
  let after = false;
  // Content at the typed text's edge decides. Failing that, whitespace may separate the content from the typed text: an
  // empty paragraph's placeholder space can sit between them, on either side. A space of the document's can too, so
  // content a space away does not outweigh content at the edge, as a second picture past a space does not.
  let atEdgeBefore = false;
  let atEdgeAfter = false;
  const text = blockContentText(block);
  const blank = (from: number, to: number) => from <= to && trimSpaces(text.slice(from, to)).length === 0;
  for (const node of noRoom) {
    const parent = node.parentNode;
    if (!parent) continue;
    const at = contentOffsetOf(block, parent, Array.prototype.indexOf.call(parent.childNodes, node));
    if (at === start) atEdgeAfter = true;
    else if (at === start + length) atEdgeBefore = true;
    if (blank(at, start)) after = true;
    else if (blank(start + length, at)) before = true;
  }
  if (atEdgeBefore !== atEdgeAfter) return atEdgeBefore ? "before" : "after";
  return before === after ? undefined : before ? "before" : "after";
}

/** True when nothing in `block` would serialize as inline markdown: no bold, italic, link or
 *  line break, so its text can go in as a plain span insertion without losing anything. */
function holdsOnlyPlainText(block: HTMLElement, allowBreaks = false): boolean {
  const segs: InlineSeg[] = [];
  collectInlineSegments(block, segs);
  return segs.every((seg) => !seg.bold && !seg.italic && seg.href === null && (allowBreaks || seg.text !== "\n"));
}

/** The text `part` of `block` shows, as a copy gives it (issue #1886): each field the text it shows, a symbol the glyph
 *  it shows and capitals as shown, read from the page, so nothing it hides (hidden text, a field's hidden code), no
 *  generated chrome and no placeholder break. */
function shownTextIn(block: HTMLElement, part: Range): string {
  const view = block.ownerDocument.defaultView!;
  let out = "";
  const walk = (node: Node): void => {
    if (!part.intersectsNode(node) || isInMarker(node)) return;
    if (node.nodeType === 3 /* TEXT_NODE */) {
      const text = node.textContent ?? "";
      const shown = text.slice(node === part.startContainer ? part.startOffset : 0,
        node === part.endContainer ? part.endOffset : text.length);
      // Capitals the page shows (`w:caps` is `text-transform: uppercase`) are the text a copy gives, in the run's language
      // (a Turkish i is İ).
      const parent = node.parentElement;
      const transform = parent ? view.getComputedStyle(parent).textTransform : "none";
      const lang = parent?.closest("[lang]")?.getAttribute("lang") || undefined;
      out += stripBidi(transform === "uppercase" ? inLanguage(lang, (l) => shown.toLocaleUpperCase(l))
        : transform === "lowercase" ? inLanguage(lang, (l) => shown.toLocaleLowerCase(l)) : shown);
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as HTMLElement;
    const style = view.getComputedStyle(el);
    if (isPlaceholderBreak(el) || style.display === "none" || style.visibility === "hidden") return;
    if (el.hasAttribute("data-docx-tab")) out += "\t";
    else if (el.tagName === "BR" || el.hasAttribute("data-page-break") || el.hasAttribute("data-column-break")) out += "\n";
    else el.childNodes.forEach(walk);
  };
  block.childNodes.forEach(walk);
  return out;
}

/** `convert` in `lang`, or with no language when the browser takes no such tag (Word's `x-none`). */
function inLanguage(lang: string | undefined, convert: (lang: string | undefined) => string): string {
  try {
    return convert(lang);
  } catch {
    return convert(undefined);
  }
}

/** Visible content text of `block`, excluding generated list-marker text (the same content
 *  caretOffsetIn/contentOffsetOf count). */
function blockContentText(block: Node, shown = false): string {
  let out = "";
  const inMarker = markerTestWithin(block);
  const walk = (node: Node): void => {
    if (node !== block && isTextBox(node)) return;
    // `shown`: a field is the text it shows (its children), as a copy gives it, not the text it counts (issue #1875).
    const atom = shown && isField(node) ? null : atomText(node);
    if (atom !== null && !inMarker(node)) {
      out += stripBidi(atom);
    } else if (node.nodeType === 3 /* TEXT_NODE */) {
      if (!inMarker(node)) out += stripBidi(typedText(node));
    } else {
      node.childNodes.forEach(walk);
    }
  };
  walk(block);
  return out;
}

/**
 * `blockContentText` as Find searches it: the same characters at the same offsets, but a manual
 * line break is Word's "\v", a page break "\f" and a column break "\x0E", so ^l, ^m and ^n can
 * tell them apart (see find-query.ts).
 */
function blockStreamText(block: HTMLElement): string {
  let out = "";
  const walk = (node: Node): void => {
    if (node !== block && isTextBox(node)) return;
    const atom = atomText(node);
    if (atom !== null && !isInMarker(node)) {
      if (atom === "\n" && node.nodeType === 1) {
        const el = node as HTMLElement;
        out += el.hasAttribute("data-page-break") ? "\f" : el.hasAttribute("data-column-break") ? "\x0E" : "\v";
      } else {
        out += stripBidi(atom);
      }
    } else if (node.nodeType === 3 /* TEXT_NODE */) {
      if (!isInMarker(node)) out += stripBidi(typedText(node));
    } else {
      node.childNodes.forEach(walk);
    }
  };
  walk(block);
  return out;
}

/** Replacement text in stream characters as a run takes it: a line break is the engine's "\n";
 *  page and column breaks cannot be typed into a run, so they go. */
function streamToRunText(text: string): string {
  return text.replace(/\v/g, "\n").replace(/[\f\x0E]/g, "");
}

/** A block's text as a reader sees it: no-break spaces as spaces, an empty paragraph's
 *  placeholder as nothing. */
function plainBlockText(block: HTMLElement): string {
  const text = blockContentText(block).replace(/\u00a0/g, " ");
  return trimSpaces(text).length === 0 ? "" : text;
}

/** For each text node the user typed or pasted a U+00A0 into, its text and where in it those U+00A0s are. */
const enteredNbsp = new WeakMap<Text, { text: string; at: number[] }>();

/** The text of an input whose `beforeinput` carried a U+00A0: older Chromium builds give a paste's `input` event no data. */
let enteringNbsp = "";

/** Where in `node` the U+00A0s the user entered are. An edit since they were recorded keeps those before and after the
 *  text it changed, moved with it. */
function enteredNbspIn(node: Text): number[] {
  const entry = enteredNbsp.get(node);
  if (!entry || entry.text === node.data) return entry?.at ?? [];
  const [was, now] = [entry.text, node.data];
  let head = 0;
  while (head < was.length && head < now.length && was[head] === now[head]) head++;
  let tail = 0;
  while (tail < was.length - head && tail < now.length - head && was[was.length - 1 - tail] === now[now.length - 1 - tail]) tail++;
  entry.at = entry.at.filter(i => i < head || i >= was.length - tail).map(i => i < head ? i : i + now.length - was.length);
  entry.text = now;
  return entry.at;
}

/** Record the U+00A0s the user enters, typed or pasted: see {@link typedText}. Called on `beforeinput`, whose paste data
 *  every Chromium gives, and on `input`, when the entered text sits just before the caret. Every edit of a text node
 *  holding one moves the record along at once, so edits on both its sides are each read against the text before them. */
function noteEnteredNbsp(block: HTMLElement, event: Event): void {
  const input = event as InputEvent;
  const data = input.data || input.dataTransfer?.getData("text/plain") || "";
  if (event.type === "beforeinput") {
    enteringNbsp = data.includes("\u00a0") ? data : "";
    return;
  }
  const entered = data || enteringNbsp;
  enteringNbsp = "";
  const selection = window.getSelection();
  if (!selection?.rangeCount) return;
  const range = selection.getRangeAt(0);
  const holder = range.endContainer.nodeType === 3 ? range.endContainer : range.endContainer.childNodes[range.endOffset - 1];
  if (!(holder instanceof Text) || !block.contains(holder) || !(entered.includes("\u00a0") || enteredNbsp.has(holder))) return;
  const end = holder === range.endContainer ? range.endOffset : holder.length;
  const at = new Set(enteredNbspIn(holder));
  for (let i = Math.max(0, end - entered.length); i < end; i++)
    if (holder.data[i] === "\u00a0" && entered[entered.length - end + i] === "\u00a0") at.add(i);
  enteredNbsp.set(holder, { text: holder.data, at: [...at].sort((a, b) => a - b) });
}

/**
 * A text node's text, its typed spaces as spaces. The document's text is all in runs' spans, which keep spaces as they
 * are; text typed outside them, as after a field at the paragraph's end, is in the paragraph's own context, which
 * collapses spaces, so Chromium writes U+00A0 for a typed space there to show it (issue #1898). The two are the same
 * length, so offsets hold. A U+00A0 the user typed or pasted stays one.
 */
function typedText(node: Node): string {
  const text = node.textContent ?? "";
  if (!text.includes("\u00a0")) return text;
  const holder = node.parentElement?.closest('span, [contenteditable="true"]');
  if (!holder || holder.tagName === "SPAN") return text;
  const kept = node instanceof Text ? enteredNbspIn(node) : [];
  return text.replace(/\u00a0/g, (nbsp, at: number) => kept.includes(at) ? nbsp : " ");
}

/**
 * Map a DOM caret offset (from caretOffsetIn) into the run-text offset the session holds after a
 * commit. A paragraph the session holds empty renders a placeholder space, typing lands after it,
 * and its commit writes `serializeInlineMarkdown(el)`, which `.trim()`s leading and trailing
 * whitespace, so the session's text is shorter than the DOM text (see `trimBounds`). Without this
 * adjustment the caret offset overshoots the committed length, SplitParagraph returns
 * OffsetOutOfRange, and splitAtCaret silently drops the Enter (no new paragraph). Subtracting the
 * leading whitespace before the caret and clamping to the trimmed length keeps the split offset
 * consistent with what was committed.
 */
function trimmedSplitOffset(block: HTMLElement, domOffset: number): number {
  const { leading, trimmedLen } = trimBounds(block);
  return Math.max(0, Math.min(domOffset - Math.min(domOffset, leading), trimmedLen));
}

/**
 * How many characters at each end of a block's committed text (`markCommitted`) the session does not hold, where a commit
 * that rewrote the paragraph from its start (`commitText`) dropped them: the spaces its text started and ended with, but
 * one it kept at the end. A block drawn since has none recorded (`paddingOf`).
 */
const committedPadding = new WeakMap<HTMLElement, { start: number; end: number }>();

/** `block`'s padding, for `holdsNoText`: as a commit recorded it (`committedPadding`), else as the block is drawn. A
 *  paragraph the session holds empty is drawn as one placeholder no-break space; any other text, spaces included, is the
 *  session's, the document's spaces or spaces typed since (issue #1940). */
function paddingOf(block: HTMLElement): { start: number; end: number } {
  return committedPadding.get(block) ?? { start: committedTexts.get(block) === "\u00a0" ? 1 : 0, end: 0 };
}

/** How many spaces `text` starts with: tabs and line breaks are text, not padding. */
function leadingSpaceCount(text: string): number {
  return text.length - text.replace(LEADING_SPACES, "").length;
}

/** Whether the session holds none of `block`'s committed text `old`: it is empty, or all of it padding (`paddingOf`),
 *  as the placeholder an empty paragraph is drawn with. */
function holdsNoText(block: HTMLElement, old: string): boolean {
  return trimSpaces(old).length === 0 && old.length <= paddingOf(block).start;
}

/**
 * Whether the next commit of block `el`, whose committed text is `old`, rewrites the paragraph from its start, rather than
 * replacing spans of its text (`commitText`): the session holds none of its text (`holdsNoText`), and the paragraph holds
 * nothing a rewrite would lose: a field (even one whose cached result is empty), a picture once its placeholder became the
 * caret's break (`placeholderSpaceToBreak`), the head of a paragraph the page view split, or a link of the document's whose
 * text is only white space (#1933). Every offset a command sends before that commit is measured the same way
 * (`trimBounds`, issue #1940).
 */
function rewritesFromStart(el: HTMLElement, old: string): boolean {
  const pictured = livePictures(el).length > 0 || el.hasAttribute(HOSTS_PROMOTED_DRAWING_ATTRIBUTE);
  // A plain, empty paragraph can take literal text and breaks through the span API.
  // Markdown would trim spaces at the edges and before line breaks (#1961).
  // Keep the markdown path for authored direction marks, which offsets ignore.
  if (!old && !BIDI_MARK_RE.test(el.textContent ?? "") && holdsOnlyPlainText(el, true)) return false;
  return holdsNoText(el, old) && !liveFields(el).length && (!pictured || old.length > 0)
    && el.dataset.docxSplitParagraph !== "true" && !holdsDocumentLink(el);
}

/** How many of the spaces `text`, `block`'s text as committed or as the page shows it, starts and ends with were dropped by
 *  a commit that rewrote the paragraph from its start (`committedPadding`): the session's text is `text` without them. Only
 *  what such a commit recorded: a lone no-break space a paragraph is drawn with is its placeholder only where its commit
 *  rewrites it from its start (`rewritesFromStart`); in a paragraph whose commits go by spans it is the document's own, as
 *  a link's text or a note reference's place in the text. */
function paddedEdges(block: HTMLElement, text: string): { leading: number; trailing: number } {
  const padding = committedPadding.get(block);
  if (!padding) return { leading: 0, trailing: 0 };
  const leading = Math.min(padding.start, leadingSpaceCount(text));
  const rest = text.slice(leading);
  return { leading, trailing: Math.min(padding.end, rest.length - rest.replace(TRAILING_SPACES, "").length) };
}

/**
 * How far `block`'s DOM content text is offset from, and longer than, the text the session holds once it is committed.
 * A block whose next commit rewrites it from its start (`rewritesFromStart`) loses the spaces its text starts and ends
 * with, but one it keeps at the end. Any other block's commit goes by spans, and leaves out only its padding (`paddedEdges`):
 * every other space it shows is the session's, as the space after a footnote's number (issue #1925), a paragraph of the
 * document's spaces, spaces typed at the start of a list item, or spaces typed after a paragraph's only picture or field
 * (issue #1940).
 */
function trimBounds(block: HTMLElement): { leading: number; trimmedLen: number } {
  const content = blockContentText(block);
  if (rewritesFromStart(block, committedTexts.get(block) ?? "")) {
    const leading = leadingSpaceCount(content);
    // Mirrors serializeInlineMarkdown: trailing whitespace dropped, plus the one trailing space a commit keeps.
    return { leading, trimmedLen: content.slice(leading).replace(TRAILING_SPACES, "").length + (keepsTrailingSpace(block) ? 1 : 0) };
  }
  const { leading, trailing } = paddedEdges(block, content);
  return { leading, trimmedLen: content.length - leading - trailing };
}

/**
 * Map a DOM content SPAN into the run-text space the session holds after a commit — the span
 * analogue of {@link trimmedSplitOffset}, and for the same reason.
 *
 * A block rendered with edge whitespace produces a span longer than the text the commit stores:
 * an empty header/footer story renders as a lone NBSP placeholder, so typing into it leaves a
 * trailing NBSP that `serializeInlineMarkdown(...).trim()` removes (JS `trim()` treats U+00A0 as
 * whitespace). "Select all, then Bold" then asks `ApplyFormat` for [0, len+1) — one past the
 * committed end — and the op is REJECTED with OffsetOutOfRange, so the format silently does
 * nothing. The demo's format buttons preventDefault on mousedown to keep the selection alive,
 * which is exactly the path that computes the span before `syncBlock` commits, so this is the
 * ordinary case rather than an edge one.
 */
function trimmedSpan(
  block: HTMLElement,
  span: { start: number; length: number },
): { start: number; length: number } {
  const { leading, trimmedLen } = trimBounds(block);
  const start = Math.max(0, Math.min(span.start - Math.min(span.start, leading), trimmedLen));
  const end = Math.max(start, Math.min(span.start + span.length - leading, trimmedLen));
  return { start, length: end - start };
}

/** (dAHKxodus fork) A block's own fields (not one inside another field or in a text box), each with where it starts in
 *  the block's text (find's offsets, as `contentOffsetOf` counts) and how long its result is there. */
function fieldSpansIn(block: HTMLElement): Array<{ el: HTMLElement; start: number; length: number }> {
  const out: Array<{ el: HTMLElement; start: number; length: number }> = [];
  for (const el of Array.from(block.querySelectorAll<HTMLElement>("[data-field]"))) {
    if (el.parentElement?.closest("[data-field]")) continue;
    let boxed = false;
    for (let n: Node | null = el.parentNode; n && n !== block; n = n.parentNode) if (isTextBox(n)) { boxed = true; break; }
    if (boxed || !el.parentNode) continue;
    const start = contentOffsetOf(block, el.parentNode, Array.prototype.indexOf.call(el.parentNode.childNodes, el));
    out.push({ el, start, length: stripBidi(atomText(el) ?? "").length });
  }
  return out;
}

/**
 * DOM (node, offset) for content offset `offset` within `el` — the same content-offset
 * space as contentOffsetOf (marker text and injected bidi marks excluded). Clamps past-end
 * offsets to the end of the last text node (or the element itself when it has none), so a
 * caller can always build a Range from the result.
 */
function contentPositionIn(el: HTMLElement, offset: number): { node: Node; offset: number } {
  let remaining = offset;
  let result: { node: Node; offset: number } | null = null;
  let lastText: Node | null = null;
  const walk = (node: Node): void => {
    if (result) return;
    if (node !== el && isTextBox(node)) return;
    const atom = atomText(node);
    if (atom !== null && !isInMarker(node)) {
      // Never land inside a field or tab: an offset at its start sits before it, anything up to
      // its length sits after it.
      const len = stripBidi(atom).length;
      const parent = node.parentNode;
      if (parent && remaining <= len) {
        const index = Array.prototype.indexOf.call(parent.childNodes, node);
        result = { node: parent, offset: index + (remaining > 0 ? 1 : 0) };
        return;
      }
      remaining -= len;
      return;
    }
    if (node.nodeType === 3 /* TEXT_NODE */) {
      if (isInMarker(node)) return;
      const raw = node.textContent ?? "";
      const len = stripBidi(raw).length;
      lastText = node;
      if (remaining <= len) {
        result = { node, offset: domOffsetForContentOffset(raw, remaining) };
        return;
      }
      remaining -= len;
    } else {
      node.childNodes.forEach(walk);
    }
  };
  walk(el);
  if (result) return result;
  if (lastText) return { node: lastText, offset: ((lastText as Node).textContent ?? "").length };
  return { node: el, offset: el.childNodes.length };
}

/**
 * Resolve a viewport coordinate to a DOM caret. Firefox exposes the standards-track
 * caretPositionFromPoint; Chromium/WebKit expose caretRangeFromPoint. Keeping the compatibility
 * shim here lets the editor bridge native mouse selection across its intentionally-independent
 * per-paragraph editing hosts without changing their commit boundaries.
 */
function caretPointFromClient(
  doc: Document,
  clientX: number,
  clientY: number,
): DomSelectionPoint | null {
  const caretDoc = doc as Document & {
    caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null;
    caretRangeFromPoint?: (x: number, y: number) => Range | null;
  };
  const position = caretDoc.caretPositionFromPoint?.(clientX, clientY);
  if (position) return { node: position.offsetNode, offset: position.offset };
  const range = caretDoc.caretRangeFromPoint?.(clientX, clientY);
  return range ? { node: range.startContainer, offset: range.startOffset } : null;
}

/**
 * Set a possibly-backward pair of points as one normalized DOM Range. Chromium's
 * Selection.setBaseAndExtent() exposes cross-contenteditable endpoints but clips toString() and
 * the effective contents to the originating host; addRange() carries the complete cross-block
 * contents. Direction is immaterial to editor commands, which consume normalized start/end.
 */
function setSelectionBetween(anchor: DomSelectionPoint, focus: DomSelectionPoint): boolean {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  if (!sel || !anchor.node.isConnected || !focus.node.isConnected) return false;
  try {
    const probe = document.createRange();
    probe.setStart(anchor.node, anchor.offset);
    probe.collapse(true);
    const focusIsBefore = probe.comparePoint(focus.node, focus.offset) < 0;
    const range = document.createRange();
    const start = focusIsBefore ? focus : anchor;
    const end = focusIsBefore ? anchor : focus;
    range.setStart(start.node, start.offset);
    range.setEnd(end.node, end.offset);
    sel.removeAllRanges();
    sel.addRange(range);
    return true;
  } catch {
    return false;
  }
}

/** Word's initials for a user name: the first letter of each word ("Ada Lovelace" → "AL"). */
function nameInitials(name: string): string {
  return name.trim().split(/\s+/).filter(Boolean).map((word) => Array.from(word)[0]!.toUpperCase()).join("");
}

/** Now, as Word writes `w:date`: the clock time here, to the second, with the Z suffix Word adds
 *  but does not honour ("2026-11-13T13:10:45Z" at 1:10:45 PM, whatever the time zone). */
function commentTimestamp(): string {
  const now = new Date();
  const two = (n: number): string => String(n).padStart(2, "0");
  return `${now.getFullYear()}-${two(now.getMonth() + 1)}-${two(now.getDate())}T${two(now.getHours())}:${two(now.getMinutes())}:${two(now.getSeconds())}Z`;
}

/** The viewport box of a caret at `p` (an empty element's own box when it draws no caret). */
function caretRect(p: DomSelectionPoint): DOMRect | null {
  try {
    const range = document.createRange();
    range.setStart(p.node, p.offset);
    range.collapse(true);
    const rect = range.getClientRects()[0];
    if (rect) return rect;
    const el = p.node.nodeType === 1 ? (p.node as Element) : p.node.parentElement;
    return el?.getBoundingClientRect() ?? null;
  } catch {
    return null;
  }
}

/**
 * Whether the collapsed caret in `block` is on the block's first line (`down` false) or its last (`down` true), read from
 * the characters' boxes, not the caret's: at a soft line wrap one point both ends a line and starts the next, and its box
 * is the line before's. Going up, the character after the caret tells its line, and going down the one before it, or the
 * other one at the block's edge or after a line break; the empty line after a break the text ends with is the last. A
 * block without characters is one line. Without layout it is no edge, and the browser's own step stands.
 * The page does not say which of the two lines a caret right at a soft wrap shows on, so it is taken for the one that
 * makes the browser take the step: at worst one more press reaches the next paragraph, and no line is skipped.
 */
function caretOnEdgeLine(block: HTMLElement, down: boolean): boolean {
  const caret = caretOffsetIn(block);
  if (caret === null) return false;
  const text = blockContentText(block);
  if (!text.length) return true;
  if (text.endsWith("\n") && caret === text.length) return down;
  if (down && text.endsWith("\n")) return false;
  const at = down ? (caret > 0 && text[caret - 1] !== "\n" ? caret - 1 : caret) : Math.min(caret, text.length - 1);
  const box = (offset: number, last: boolean) => contentRangeIn(block, offset, 1)?.getClientRects()[0] ?? fieldBox(block, offset, last);
  // In a field atom the caret's line is the field's last when the caret is after it and its first when before it; the
  // block's edge line is its last going down and its first going up.
  const [mine, edge] = [box(at, at < caret), box(down ? text.length - 1 : 0, down)];
  if (!mine || !edge) return false;
  return Math.min(mine.bottom, edge.bottom) - Math.max(mine.top, edge.top) > Math.min(mine.height, edge.height) / 2;
}

/** The box of the field shown as one atom whose counted text holds content `offset` of `block`, on the line its text
 *  ends on (`last`) or starts on. The range helpers map every offset inside such a field to one of its edges, so the
 *  one-character range at its last character has no box of its own. */
function fieldBox(block: HTMLElement, offset: number, last: boolean): DOMRect | null {
  const field = liveFields(block).find((candidate) => {
    const at = elementOffset(block, candidate);
    return offset >= at && offset < at + stripBidi(fieldText(candidate)).length;
  });
  const boxes = field?.getClientRects();
  return boxes?.length ? boxes[last ? boxes.length - 1 : 0] : null;
}

/** True when carets at `a` and `b` sit on the same line (their boxes overlap vertically). */
function sameLine(a: DomSelectionPoint, b: DomSelectionPoint): boolean {
  const ra = caretRect(a), rb = caretRect(b);
  if (!ra || !rb) return false;
  return Math.min(ra.bottom, rb.bottom) - Math.max(ra.top, rb.top) > Math.min(ra.height, rb.height) / 2;
}

/** Place the caret at content offset `offset` within `el`, skipping marker text. */
/** The first place two lists of paragraph texts differ: the paragraph (in `after`) and the
 *  character offset in it; null when they are the same. */
/**
 * Where a step changed the text, as Word puts the caret after Undo: the first block whose text
 * differs, at the first character that differs (past the last block: its end). Over the blocks
 * shown before the step and after it, reading only the text of
 * blocks that are not the same element on both sides: a block a repaint kept shows the text it
 * showed (a repaint replaces the element of every block it changes). On a long document that is a
 * few blocks, where reading every one of them, twice, was most of an Undo's own cost.
 */
/** (dAHKxodus fork) `href` as an address Ctrl+click may open: an absolute http, https or mailto URL; null otherwise. */
function followableAddress(href: string): string | null {
  try {
    const url = new URL(href.trim());
    return /^(https?|mailto):$/.test(url.protocol) ? url.href : null;
  } catch {
    return null;
  }
}

function firstBlockChange(before: HTMLElement[], after: HTMLElement[]): { index: number; offset: number } | null {
  const n = Math.min(before.length, after.length);
  let i = 0;
  while (i < n && (before[i] === after[i] || blockContentText(before[i]!) === blockContentText(after[i]!))) i++;
  if (i === before.length && i === after.length) return null;
  if (i >= after.length) return after.length ? { index: after.length - 1, offset: blockContentText(after[after.length - 1]!).length } : null;
  // Paragraphs the step took away whole (an undone Enter at a paragraph's end): the caret goes where they began, at the
  // end of the paragraph before them, as Word puts it back where the Enter was.
  const gone = before.length - after.length;
  if (gone > 0 && i > 0 && (after[i] === before[i + gone] || blockContentText(after[i]!) === blockContentText(before[i + gone]!)))
    return { index: i - 1, offset: blockContentText(after[i - 1]!).length };
  const a = i < before.length ? blockContentText(before[i]!) : "", b = blockContentText(after[i]!);
  let k = 0;
  while (k < a.length && k < b.length && a[k] === b[k]) k++;
  return { index: i, offset: k };
}

function placeCaretAtOffset(el: HTMLElement, offset: number): void {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  // A remount can detach the block between a caller's lookup and this call; addRange on a
  // detached node throws "the given range isn't in document".
  if (!sel || !el.isConnected) return;
  const refocused = focusBlock(el);
  const range = document.createRange();
  // contentPositionIn clamps a past-end offset to the end of the last text node, and never
  // lands inside marker chrome or a field — the same rules every other offset helper uses.
  const pos = contentPositionIn(el, offset);
  try {
    range.setStart(pos.node, pos.offset);
  } catch {
    range.selectNodeContents(el);
    range.collapse(false);
  }
  range.collapse(true);
  sel.removeAllRanges();
  sel.addRange(range);
  if (refocused) scrollPageSplit(el, caretRect({ node: range.startContainer, offset: range.startOffset }), "nearest");
}

/** Focus a block, which brings it into view; one that runs on across pages can be taller than the view, so the caller
 *  scrolls to the caret instead. True when the focus was elsewhere. */
function focusBlock(el: HTMLElement): boolean {
  const moves = el.ownerDocument.activeElement !== el;
  el.focus({ preventScroll: el.hasAttribute(PAGE_SPLIT_ATTRIBUTE) });
  return moves;
}

/** `scrollIntoView` for a block, or for the place `at` in it when it runs on across pages. */
function scrollToBlock(el: HTMLElement, at: DomSelectionPoint | null, block: "nearest" | "center", smooth = false): void {
  if (at && scrollPageSplit(el, caretRect(at), block, smooth)) return;
  el.scrollIntoView({ block, ...(smooth ? { behavior: "smooth" as const } : {}) });
}

/** What Enter just before it moves into the new paragraph with the text after it, and what the caret goes before at the
 *  start of a block that starts with it (`placeCaretAtStart`): a tracked deletion shown inline, a note citation. */
const LEADING_ISLAND_SELECTOR = `${RENDERED_TEXT_DELETION_SELECTOR}, ${NOTE_CITATION_SELECTOR}`;

/**
 * The side of the content at the collapsed caret's offset in `block` that takes no room in the text and holds no caret
 * (`islandsAt`: a tracked deletion shown inline, a picture, a field that shows nothing, a note citation) a split there
 * keeps it on. The offset names every side of that content (issue #1958). With the caret before all of it, "before" takes
 * it into the new paragraph with the text after it, as Enter before a deletion does (issue #1926); with any of it before
 * the caret, "after" keeps it all at the end of the paragraph, as Enter after a footnote's citation keeps the citation in
 * Word: a paragraph mark cannot go between two of them, and each stays with the text it follows. With none of it at the
 * caret, the side of a picture page view draws outside the paragraph (`promotedPictureSide`), else undefined.
 */
function splitSideAt(block: HTMLElement): "before" | "after" | undefined {
  const selection = block.ownerDocument.defaultView?.getSelection();
  const caret = selection?.isCollapsed && selection.rangeCount ? selection.getRangeAt(0) : null;
  if (!caret || !block.contains(caret.startContainer)) return undefined;
  const { here, before } = islandsAt(block, caret);
  return !here.length ? promotedPictureSide(block) : before ? "after" : "before";
}

/**
 * Place the caret at the start of `block`'s text before the tracked deletion or the note citation it starts with, as
 * Word does after Enter just before it (issues #1926, #1940): offset 0 alone does not tell that side from the other, and
 * in a block whose text is all deleted it named the block's end. A list item's number stays before it. Where something
 * that takes no place in the text comes first (a picture, a field that shows nothing), or the deletion or citation is
 * inside an insertion, whose start the session cannot put text before, the caret goes to offset 0 as before.
 */
function placeCaretAtStart(block: HTMLElement): void {
  const island = block.querySelector(LEADING_ISLAND_SELECTOR);
  const parent = island?.parentNode;
  const selection = block.ownerDocument.defaultView?.getSelection();
  const before = (other: Element) => !!(other.compareDocumentPosition(island!) & Node.DOCUMENT_POSITION_FOLLOWING);
  if (!island || !parent || !selection || !block.isConnected || island.closest("ins")
    || contentOffsetOf(block, parent, Array.prototype.indexOf.call(parent.childNodes, island)) !== 0
    || livePictures(block).some(before) || liveFields(block).some(before)) return placeCaretAtOffset(block, 0);
  const refocused = focusBlock(block);
  if (!holdCaretBeforeIsland(block, selection, parent, Array.prototype.indexOf.call(parent.childNodes, island)))
    placeCaretAtOffset(block, 0);
  if (refocused && selection.focusNode)
    scrollPageSplit(block, caretRect({ node: selection.focusNode, offset: selection.focusOffset }), "nearest");
}

// ─── M5: formatting controls ────────────────────────────────────────────────

/** The nine levels of legal numbering (1., 1.1, 1.1.1 …): decimal at every level, each level's
 *  number the levels above it and its own, joined by periods; `periods` says where a trailing
 *  period goes (`"top"`: the top level only, `"all"`: every level, `"none"`: none). The
 *  positions are Word's own legal list's: the number room grows with the number (1. to 1.1.1.1). */
export function legalLevels(periods: "top" | "all" | "none" = "top"): ListLevelSpec[] {
  const textAt = [360, 792, 1224, 1728, 2232, 2736, 3240, 3744, 4320];
  const hanging = [360, 432, 504, 648, 792, 936, 1080, 1224, 1440];
  return Array.from({ length: 9 }, (_, level) => {
    const number = Array.from({ length: level + 1 }, (_, i) => `%${i + 1}`).join(".");
    const trail = periods === "all" || (periods === "top" && level === 0) ? "." : "";
    return {
      level, format: "decimal", text: number + trail, legal: level > 0,
      numberPositionTwips: textAt[level] - hanging[level], textPositionTwips: textAt[level],
    };
  });
}

export type FormatKey = "bold" | "italic" | "underline" | "strike" | "code" | "superscript" | "subscript";

/** Paragraph alignment passed to DocxEditor.setAlignment. */
export type EditorAlignment = "left" | "center" | "right" | "justify";

/**
 * What {@link DocxEditor.setParagraphFormat} sets — Word's Paragraph dialog. Every field is
 * optional (left out = unchanged). Lengths are twips: 1440 an inch, 567 a centimetre, 20 a point.
 */
export interface EditorParagraphFormat {
  alignment?: EditorAlignment;
  /** Left indent, absolute; may be negative (into the margin). */
  leftIndent?: number;
  /** Right indent, absolute; may be negative. */
  rightIndent?: number;
  /** First-line indent (0 = none); removes a hanging indent. Not with `hangingIndent`. */
  firstLineIndent?: number;
  /** Hanging indent; removes a first-line indent. Not with `firstLineIndent`. */
  hangingIndent?: number;
  spacingBefore?: number;
  spacingAfter?: number;
  /** Under `"auto"` (the default) 240ths of a line (240 single, 360 one and a half, 480
   *  double); under `"exact"` and `"atLeast"` twips. */
  lineSpacing?: number;
  lineSpacingRule?: "auto" | "exact" | "atLeast";
  /** Don't add space between paragraphs of the same style. */
  contextualSpacing?: boolean;
  widowControl?: boolean;
  keepNext?: boolean;
  keepLines?: boolean;
  pageBreakBefore?: boolean;
}

/** An engine paragraph snapshot in {@link EditorParagraphFormat}'s names (what the dialog and
 *  `paragraphFormat` take), so a read can be handed straight back. */
function asEditorParagraphFormat(f: ParagraphFormatting): EditorParagraphFormat {
  const out: EditorParagraphFormat = {
    alignment: f.alignment,
    leftIndent: f.leftIndentTwips,
    rightIndent: f.rightIndentTwips,
    spacingBefore: f.spacingBeforeTwips,
    spacingAfter: f.spacingAfterTwips,
    lineSpacing: f.lineSpacing,
    lineSpacingRule: f.lineSpacingRule,
    contextualSpacing: f.contextualSpacing,
    widowControl: f.widowControl,
    keepNext: f.keepNext,
    keepLines: f.keepLines,
    pageBreakBefore: f.pageBreakBefore,
  };
  // w:ind holds one of the two; a hanging indent wins when a document has both, as in Word.
  if (f.hangingIndentTwips) out.hangingIndent = f.hangingIndentTwips;
  else out.firstLineIndent = f.firstLineIndentTwips ?? 0;
  return out;
}

/** What a paste does with the source's formatting: Word's Merge Formatting (`"merge"`), Keep
 *  Source Formatting (`"keep"`) or Keep Text Only (`"text"`). */
export type PasteFormatting = "merge" | "keep" | "text";

/** Format Painter: off, on for one paint (`"once"`), or on until turned off (`"sticky"`). */
export type FormatPainterState = "off" | "once" | "sticky";

/** What Format Painter copied: the run formatting, and the paragraph's when the copy took it. */
interface CopiedFormatting {
  run: Record<string, unknown>;
  paragraph: {
    styleId: string | null;
    format: EditorParagraphFormat;
    list: { numId: number; level: number } | null;
  } | null;
}

/** Show/Hide ¶: the marks are pseudo-elements placed where they would stand but taking no room
 *  (absolutely positioned at their static position), so no line wraps differently and page view
 *  lays out the same pages. */
const FORMATTING_MARKS_CSS = `
.docx-show-marks [data-anchor][contenteditable="true"]::after {
  content: "¶"; position: absolute; color: #4a7fc1; font-weight: normal; font-style: normal;
  text-decoration: none; pointer-events: none; user-select: none; padding-left: 1px;
  /* (an absolute box indents its own first line by the paragraph's text-indent: without this a
     first-line indent pushed the mark that far past its place, out to the cell's edge) */
  text-indent: 0;
}
.docx-show-marks .page-box [data-section-break][contenteditable="true"]::after {
  content: ":::::: " var(--docx-section-break-nextPage, "Section break (Next page)") " ::::::";
  white-space: nowrap; font: 11px/1.4 system-ui, sans-serif; padding-left: 6px;
}
.docx-show-marks .page-box [data-section-break="continuous"][contenteditable="true"]::after {
  content: ":::::: " var(--docx-section-break-continuous, "Section break (Continuous)") " ::::::";
}
.docx-show-marks .page-box [data-section-break="evenPage"][contenteditable="true"]::after {
  content: ":::::: " var(--docx-section-break-evenPage, "Section break (Even page)") " ::::::";
}
.docx-show-marks .page-box [data-section-break="oddPage"][contenteditable="true"]::after {
  content: ":::::: " var(--docx-section-break-oddPage, "Section break (Odd page)") " ::::::";
}
.docx-show-marks .page-box [data-section-break="nextColumn"][contenteditable="true"]::after {
  content: ":::::: " var(--docx-section-break-nextColumn, "Section break (Next column)") " ::::::";
}
.docx-show-marks .page-box [data-section-break-moved][contenteditable="true"]::after { content: none; }
.docx-show-marks .page-box [data-section-break-after][contenteditable="true"]::after {
  content: "¶ :::::: " var(--docx-section-break-nextPage, "Section break (Next page)") " ::::::";
  white-space: nowrap; font: 11px/1.4 system-ui, sans-serif;
}
.docx-show-marks .page-box [data-section-break-after="continuous"][contenteditable="true"]::after {
  content: "¶ :::::: " var(--docx-section-break-continuous, "Section break (Continuous)") " ::::::";
}
.docx-show-marks .page-box [data-section-break-after="evenPage"][contenteditable="true"]::after {
  content: "¶ :::::: " var(--docx-section-break-evenPage, "Section break (Even page)") " ::::::";
}
.docx-show-marks .page-box [data-section-break-after="oddPage"][contenteditable="true"]::after {
  content: "¶ :::::: " var(--docx-section-break-oddPage, "Section break (Odd page)") " ::::::";
}
.docx-show-marks .page-box [data-section-break-after="nextColumn"][contenteditable="true"]::after {
  content: "¶ :::::: " var(--docx-section-break-nextColumn, "Section break (Next column)") " ::::::";
}
/* A page break, in page view (where the converter splits its paragraph at the break): Word's label
   at the end of the line before it, followed by the paragraph mark when the mark stays on that line
   (Word 2013+); an older document's mark (splitPgBreakAndParaMark) starts the next page instead,
   on the paragraph's last line (data-docx-paragraph-mark), which is not editable on its own. */
.docx-show-marks .page-box [data-docx-page-break-after]::after,
.docx-show-marks .page-box [data-docx-paragraph-mark="true"]::after,
.docx-show-marks .page-box [data-docx-paragraph-mark="empty"]::before {
  content: "¶"; position: absolute; color: #4a7fc1; font-weight: normal; font-style: normal;
  text-decoration: none; pointer-events: none; user-select: none; padding-left: 1px; text-indent: 0;
}
.docx-show-marks .page-box [data-docx-page-break-after]::after {
  content: "······ " var(--docx-page-break, "Page Break") " ······";
  white-space: nowrap; font: 11px/1.4 system-ui, sans-serif; padding-left: 6px;
}
.docx-show-marks .page-box [data-docx-page-break-after="mark"]::after {
  content: "······ " var(--docx-page-break, "Page Break") " ······ ¶";
}
/* A break label measured against its line (fitBreakLabels): its exact text, filling the rest of the
   line to the right margin and never past it, except Word's short stub when the line has no room. */
.docx-show-marks .page-box [data-docx-mark-fit]::after {
  content: var(--docx-mark-label) !important; padding-left: var(--docx-mark-pad, 0px) !important;
  max-width: var(--docx-mark-max, none); overflow: hidden;
}
/* (a drop cap's mark, at its 60pt size, covered the text beside it; Word draws none) */
.docx-show-marks [data-docx-drop-cap][contenteditable="true"]::after { content: none; }
.docx-show-marks [data-docx-tab] { position: relative; }
/* (the tab box is heightless on the baseline: from its top the arrow hung below the line) */
.docx-show-marks [data-docx-tab]::after {
  content: "→"; position: absolute; left: 0; right: 0; bottom: -0.2em; line-height: 1; text-align: center;
  text-indent: 0; color: #4a7fc1;
  font-weight: normal; font-style: normal; text-decoration: none; pointer-events: none; user-select: none;
}
`;
/** The continuous view's section-break line, as Word's Draft view draws it: a double dotted rule
 *  across the top of every section after the first, naming how that section starts. A host can
 *  translate the labels through the `--docx-section-break-*` custom properties (quoted strings).
 *  Page view lays sections out on their own pages and draws no line. */
const SECTION_BREAK_CSS = `
[data-section-index]:not([data-section-index="0"])::before {
  content: var(--docx-section-break-nextPage, "Section break (Next page)");
  display: block; margin: 8px 0 10px; padding-top: 2px; border-top: 3px double #8fa9cc;
  color: #4a7fc1; font: 11px/1.4 system-ui, sans-serif; font-style: normal; font-weight: normal;
  text-align: center; text-indent: 0; letter-spacing: normal; text-transform: none;
  pointer-events: none; user-select: none;
}
[data-section-index][data-section-type="continuous"]:not([data-section-index="0"])::before {
  content: var(--docx-section-break-continuous, "Section break (Continuous)");
}
[data-section-index][data-section-type="evenPage"]:not([data-section-index="0"])::before {
  content: var(--docx-section-break-evenPage, "Section break (Even page)");
}
[data-section-index][data-section-type="oddPage"]:not([data-section-index="0"])::before {
  content: var(--docx-section-break-oddPage, "Section break (Odd page)");
}
[data-section-index][data-section-type="nextColumn"]:not([data-section-index="0"])::before {
  content: var(--docx-section-break-nextColumn, "Section break (Next column)");
}
.page-box [data-section-index]::before, .docx-paginated [data-section-index]::before { content: none !important; }
[data-field-target][data-field-shaded] { background: #d9d9d9; }
[data-highlight-merge-fields] :is([data-field="MERGEFIELD"], [data-field="IF"], [data-field="="], [data-field="FILLIN"], [data-field="ASK"], [data-field="NEXT"], [data-field="NEXTIF"], [data-field="SKIPIF"], [data-field="MERGEREC"], [data-field="MERGESEQ"]) { background: #d9d9d9; }
[data-field-hyperlink]:hover { text-decoration: underline dotted; }
`;
const sectionBreakStyledDocuments = new WeakSet<Document>();
function ensureSectionBreakStyles(doc: Document): void {
  if (sectionBreakStyledDocuments.has(doc)) return;
  sectionBreakStyledDocuments.add(doc);
  const style = doc.createElement("style");
  style.dataset.docxodusSectionBreaks = "true";
  style.textContent = SECTION_BREAK_CSS;
  (doc.head ?? doc.documentElement).appendChild(style);
}

const formattingMarksStyledDocuments = new WeakSet<Document>();
function ensureFormattingMarksStyles(doc: Document): void {
  if (formattingMarksStyledDocuments.has(doc)) return;
  formattingMarksStyledDocuments.add(doc);
  const style = doc.createElement("style");
  style.dataset.docxodusFormattingMarks = "true";
  style.textContent = FORMATTING_MARKS_CSS;
  (doc.head ?? doc.documentElement).appendChild(style);
}

/** Show ¶'s break labels: the custom property a host translates each name through, and its default. */
const BREAK_LABEL_NAMES: Record<string, [property: string, fallback: string]> = {
  nextPage: ["--docx-section-break-nextPage", "Section break (Next page)"],
  continuous: ["--docx-section-break-continuous", "Section break (Continuous)"],
  evenPage: ["--docx-section-break-evenPage", "Section break (Even page)"],
  oddPage: ["--docx-section-break-oddPage", "Section break (Odd page)"],
  nextColumn: ["--docx-section-break-nextColumn", "Section break (Next column)"],
  page: ["--docx-page-break", "Page Break"],
};
/** The labels' font, as FORMATTING_MARKS_CSS sets it. */
const BREAK_LABEL_FONT = "11px system-ui, sans-serif";
/** Word's stub after a line that already reaches the margin: about 21pt, whatever the label. */
const BREAK_LABEL_STUB_PX = 28;

/** A CSS string token holding `text`. */
function cssString(text: string): string {
  return `"${text.replace(/["\\]/g, "\\$&").replace(/\n/g, "\\a ")}"`;
}

/** The text of a CSS string token as getPropertyValue returns a custom property; null if none. */
function readCssString(raw: string): string | null {
  const match = /^\s*(["'])([\s\S]*)\1\s*$/.exec(raw);
  return match ? match[2].replace(/\\([0-9a-fA-F]{1,6}\s?|[\s\S])/g, (_, esc: string) =>
    /^[0-9a-fA-F]/.test(esc) ? String.fromCodePoint(parseInt(esc, 16)) : esc) : null;
}

/** Drops a measured break label (fitBreakLabels) from `el`. */
function clearBreakLabelFit(el: HTMLElement): void {
  el.removeAttribute("data-docx-mark-fit");
  for (const property of ["--docx-mark-label", "--docx-mark-pad", "--docx-mark-max"]) el.style.removeProperty(property);
  if (el.getAttribute("style") === "") el.removeAttribute("style");
}

/** A break label as Word draws it in `room` px after the text (Word-measured): the fill runs to the
 *  margin with the name centred; dots alone where the name does not fit; and where the line already
 *  reaches the margin, a short stub past it. `width` measures a string in the label's font. */
function fitBreakLabel(room: number, name: string, fill: string, prefix: string, suffix: string,
  width: (text: string) => number): { text: string; overflows: boolean } {
  const dot = Math.max(width(fill), 0.5);
  const named = ` ${name} `;
  const avail = room - width(prefix) - width(suffix);
  if (avail >= width(named) + 6 * dot) {
    const n = Math.floor((avail - width(named)) / (2 * dot));
    return { text: prefix + fill.repeat(n) + named + fill.repeat(n) + suffix, overflows: false };
  }
  if (avail >= 3 * dot) return { text: prefix + fill.repeat(Math.floor(avail / dot)) + suffix, overflows: false };
  return { text: prefix + fill.repeat(Math.ceil(BREAK_LABEL_STUB_PX / dot)) + suffix, overflows: true };
}

const formatPainterStyledDocuments = new WeakSet<Document>();

function ensureFormatPainterStyles(doc: Document): void {
  if (formatPainterStyledDocuments.has(doc)) return;
  formatPainterStyledDocuments.add(doc);
  const style = doc.createElement("style");
  style.dataset.docxodusFormatPainter = "true";
  style.textContent = FORMAT_PAINTER_CSS;
  (doc.head ?? doc.documentElement).appendChild(style);
}

/** What there is to paste: the clipboard's HTML, its plain text, and a picture it holds. */
export interface PasteContent {
  html?: string;
  text?: string;
  image?: Blob;
}

/** Where a paste lands, measured (and the block's typing committed) when it began. */
interface PasteTarget {
  block: HTMLElement;
  unid: string;
  fullId: string;
  start: number;
  length: number;
  text: string;
  /** (dAHKxodus fork) How many pictures at a collapsed caret's offset stand before it (`picturesBefore`). */
  pictures?: number;
}

async function blobToDataUrl(blob: Blob): Promise<string> {
  return await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(blob);
  });
}

/** The selection's content-text {start,length} within `block` (excludes markers), or null. */
function selectionSpanIn(block: HTMLElement): { start: number; length: number } | null {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  if (!sel || sel.rangeCount === 0) return null;
  const range = sel.getRangeAt(0);
  if (range.collapsed) return null;
  if (!block.contains(range.startContainer) || !block.contains(range.endContainer)) return null;
  const start = contentOffsetOf(block, range.startContainer, range.startOffset);
  const end = contentOffsetOf(block, range.endContainer, range.endOffset);
  // Normalized into the committed run-text space: every consumer feeds this straight to a
  // DocxSession op, which rejects a span that overshoots the committed length.
  const span = trimmedSpan(block, { start: Math.min(start, end), length: Math.abs(end - start) });
  return span.length > 0 ? span : null;
}

/**
 * A DOM Range over the content text spanning [start, start+length) within `el` (skips markers),
 * or null when the block is detached or the offsets do not resolve. Building the range is kept
 * separate from selecting it so a caller that only wants to PAINT a span (find preview) does not
 * have to touch the selection — and therefore focus — at all.
 */
function contentRangeIn(el: HTMLElement, start: number, length: number): Range | null {
  // The block may have been swapped out of the document by a re-render before this runs
  // (e.g. a focus-stealing toolbar control firing twice). addRange on a detached range
  // throws "the given range isn't in document" — skip rather than warn.
  if (!el.isConnected) return null;
  const doc = el.ownerDocument;
  const range = doc.createRange();
  const from = contentPositionIn(el, start);
  const to = contentPositionIn(el, start + length);
  try {
    range.setStart(from.node, from.offset);
    range.setEnd(to.node, to.offset);
  } catch {
    return null;
  }
  return range;
}

/** The islands of `block` (`islandsIn`: shown deletions, pictures, fields that show no text, note citations) at the
 *  collapsed `caret`'s offset, and how many of them stand before it. They take no place in the text, so that offset
 *  alone does not tell which side of one the caret is on. The offsets are the session's: the spaces the page shows
 *  before the text that the session does not hold (`trimBounds`) are left out. */
function islandsAt(block: HTMLElement, caret: Range): { here: Element[]; before: number } {
  const { leading } = trimBounds(block);
  const unpadded = (offset: number) => Math.max(0, offset - leading);
  const at = unpadded(contentOffsetOf(block, caret.startContainer, caret.startOffset));
  const here = islandsIn(block).filter((island) => unpadded(elementOffset(block, island)) === at);
  return { here, before: here.filter((island) => caret.comparePoint(island, 0) < 0).length };
}

/** How many of `block`'s islands at the collapsed `caret`'s offset stand before it (`islandsAt`). */
function islandsBefore(block: HTMLElement, caret: Range): number {
  return islandsAt(block, caret).before;
}

/** (dAHKxodus fork) How many of `block`'s pictures at the content offset of the collapsed `caret` stand before it: the
 *  paste's `picturesBefore` (pictures only, as the engine counts them there). */
function picturesBefore(block: HTMLElement, caret: Range): number {
  const at = contentOffsetOf(block, caret.startContainer, caret.startOffset);
  return livePictures(block).filter((picture) => elementOffset(block, picture) === at && caret.comparePoint(picture, 0) < 0).length;
}

/** Put the collapsed caret of `block` at content offset `at`; given `islands` (`islandsBefore`), with that many of the
 *  islands there before it. The offset names every side of the islands at it, and offset 0 lands after a picture the
 *  paragraph starts with: a caret that lands with another count moves just after the last of its islands, or before
 *  the first when it had none. One that lands right stays, so nothing else at the offset is crossed. */
function placeCaretPast(block: HTMLElement, at: number, islands?: number): void {
  selectRange(block, at, 0);
  const selection = block.ownerDocument.defaultView?.getSelection();
  if (islands === undefined || !selection?.rangeCount) return;
  const { here, before } = islandsAt(block, selection.getRangeAt(0));
  const island = before === islands ? undefined : islands ? here[islands - 1] : here[0];
  if (island) selection.collapse(island.parentNode!, Array.prototype.indexOf.call(island.parentNode!.childNodes, island) + (islands ? 1 : 0));
}

/** Restore a content-text selection spanning [start, start+length) within `el` (skips markers). */
/** The unid of a full `kind:scope:unid` anchor id (its last part), or null. */
function unidOfAnchor(id: string): string | null {
  const i = id.lastIndexOf(":");
  return i >= 0 ? id.slice(i + 1) : null;
}

function selectRange(el: HTMLElement, start: number, length: number): void {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  if (!sel || !el.isConnected) return;
  const refocused = focusBlock(el);
  const range = contentRangeIn(el, start, length);
  if (!range) return;
  sel.removeAllRanges();
  sel.addRange(range);
  if (refocused) scrollPageSplit(el, range.getClientRects()[0], "nearest");
}

// ─── Find painting ──────────────────────────────────────────────────────────
//
// A find box has to show WHERE the hits are while the user is still typing into it, so it cannot
// express "the current match" as a selection: putting a caret in a contenteditable block focuses
// that block, and the next keystroke lands in the document instead of the search field. These
// highlights paint the same information with no focus and no DOM mutation — the CSS Custom
// Highlight API takes plain Ranges over the live text and styles them from the stylesheet.

/** Every match currently on screen. */
const FIND_HIGHLIGHT = "docxodus-find";
/** The one the find bar's counter is pointing at. */
const FIND_HIGHLIGHT_ACTIVE = "docxodus-find-active";
/** Ranges are cheap, but a pathological query ("e" in a book) is not worth painting in full. */
const FIND_PAINT_LIMIT = 500;
/** A find stops counting here: a pattern that matches every character of a book is a mistake. */
const FIND_HIT_LIMIT = 20000;

const findHighlightStyledDocuments = new WeakSet<Document>();
/**
 * Which editor last painted into the shared registry. Only that instance may clear it, so a
 * second surface on the page cannot wipe the first one's find painting when its own find bar
 * closes. Two live searches still share one painting — the newer one wins, which is what a
 * single visible "current match" should mean.
 */
let findPaintOwner: object | null = null;

function ensureFindHighlightStyles(doc: Document): void {
  if (findHighlightStyledDocuments.has(doc)) return;
  findHighlightStyledDocuments.add(doc);
  const style = doc.createElement("style");
  style.dataset.docxodusFindHighlight = "true";
  style.textContent = `
::highlight(${FIND_HIGHLIGHT}) { background-color: rgba(15, 118, 110, .16); }
::highlight(${FIND_HIGHLIGHT_ACTIVE}) { background-color: rgba(15, 118, 110, .38); }
`;
  (doc.head ?? doc.documentElement).appendChild(style);
}

/** The highlight registry is global to the document, so two editors on one page share it. */
interface HighlightRegistry {
  set(name: string, highlight: unknown): void;
  delete(name: string): void;
}

function highlightRegistry(): HighlightRegistry | null {
  if (typeof CSS === "undefined") return null;
  const registry = (CSS as unknown as { highlights?: HighlightRegistry }).highlights;
  const ctor = (globalThis as unknown as { Highlight?: unknown }).Highlight;
  return registry && typeof ctor === "function" ? registry : null;
}

function makeHighlight(ranges: Range[]): unknown {
  const ctor = (globalThis as unknown as {
    Highlight: new (...ranges: Range[]) => unknown;
  }).Highlight;
  return new ctor(...ranges);
}

/**
 * True when `el`'s immediate parent is a paragraph-border `<div>` the full render wrapped it in
 * (CreateBorderDivs groups visibly-bordered paragraphs into a div). The body wrapper div has no
 * border. Splitting/merging such a block must re-render the whole document so the converter can
 * re-group the border boxes — an in-place node swap would leave the new (often borderless)
 * paragraph stranded inside the stale border div, drawing the rule's line under its text.
 */
function inBorderWrapper(el: HTMLElement): boolean {
  const style = el.parentElement?.getAttribute("style") ?? "";
  return /border-(top|bottom|left|right):\s*(?!none)[^;]+/i.test(style);
}

/**
 * Where a selection's format is read: the first character it covers. A range that starts at the
 * end of a text node (as the selection the editor restores after formatting part of a paragraph
 * does: "Hello from |" .. "world|"), or between elements, begins in the next text node, not the
 * one before. A collapsed caret stays where it is: it takes the format of the text before it.
 */
function selectionFormatNode(range: Range): Node {
  if (range.collapsed) return range.startContainer;
  const root = range.commonAncestorContainer;
  const scope = root.nodeType === 3 ? root.parentNode : root;
  if (!scope) return range.startContainer;
  const walker = (scope.ownerDocument ?? document).createTreeWalker(scope, NodeFilter.SHOW_TEXT);
  for (let t = walker.nextNode(); t; t = walker.nextNode()) {
    if (!range.intersectsNode(t)) continue;
    const from = t === range.startContainer ? range.startOffset : 0;
    const to = t === range.endContainer ? range.endOffset : (t.textContent ?? "").length;
    if (to > from) return t;
  }
  return range.startContainer;
}

/** Whether the current selection's start already carries `key`, read from computed style. */
function selectionHasFormat(key: FormatKey, fallback: HTMLElement): boolean {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  let el: HTMLElement | null = fallback;
  if (sel && sel.rangeCount > 0) {
    const n = selectionFormatNode(sel.getRangeAt(0));
    el = n.nodeType === 3 ? n.parentElement : (n as HTMLElement);
  }
  if (!el || typeof getComputedStyle !== "function") return false;
  const cs = getComputedStyle(el);
  switch (key) {
    case "bold": return fontWeightIsBold(cs.fontWeight);
    case "italic": return cs.fontStyle === "italic" || cs.fontStyle === "oblique";
    case "underline":
    case "strike": {
      // Decorations propagate through inline descendants without being CSS-inherited. A run
      // can carry its underline on an outer span and its independent strike on an inner one.
      const line = key === "underline" ? "underline" : "line-through";
      for (let node: HTMLElement | null = el; node; node = node.parentElement) {
        if (getComputedStyle(node).textDecorationLine.includes(line)) return true;
        if (node === fallback) break;
      }
      return false;
    }
    case "code": return /mono|courier|consolas/i.test(cs.fontFamily);
    case "superscript": return cs.verticalAlign === "super" || !!el.closest("sup");
    case "subscript": return cs.verticalAlign === "sub" || !!el.closest("sub");
    default: return false;
  }
}

/** Build the full ConvertDocxToHtmlComplete arg list (revisionPresentation = last arg). */
function completeArgs(
  bytes: Uint8Array,
  cssPrefix: string,
  fabricate: boolean,
  paginated: boolean,
  scale: number,
  renderTrackedChanges: boolean,
  comments: boolean,
): any[] {
  return [
    // Comment mode 1 = Inline: the commented runs are wrapped in highlight spans and the
    // reference becomes an (editor-hidden) marker, which is what the comment gutter positions
    // its bubbles against. -1 renders no comment markup at all.
    bytes, "Document", cssPrefix, fabricate, "", comments ? 1 : -1, "comment-",
    /* paginationMode */ paginated ? 1 : 0, /* paginationScale */ scale, "page-",
    false, 0, "annot-",
    // Footnotes/endnotes ON: they are document content, and the editor makes the rendered note
    // paragraphs editable. Must stay in step with DocxSessionOps.RenderHtml (the remount path),
    // whose output has to match this first paint byte-for-byte.
    /* renderFootnotesAndEndnotes */ true, /* renderHeadersAndFooters */ paginated,
    renderTrackedChanges, true, true, false, null, /* stampAnchors */ true,
    /* revisionPresentation: Docxodus (block renders keep it) */ 0,
  ];
}

export class DocxEditor {
  private readonly exports: DocxEditorExports;
  private container: HTMLElement;
  private readonly handle: number;
  private readonly options: Required<
    Omit<DocxEditorOptions, "onEdit" | "onEditFailed" | "onMove" | "onStoryChange" | "onCommentsChange" | "showRevisions" | "resolvePasteImage" | "onOpenLink" | "listDefaults" | "onFormatPainterChange" | "headlineCaseLists" | "showFormattingMarks" | "onFormattingMarksChange" | "onPictureChange" | "onTextBoxChange" | "fit">
  > &
    Pick<DocxEditorOptions, "onEdit" | "onEditFailed" | "onMove" | "onStoryChange" | "onCommentsChange" | "showRevisions" | "resolvePasteImage" | "onOpenLink" | "listDefaults" | "onFormatPainterChange" | "headlineCaseLists" | "showFormattingMarks" | "onFormattingMarksChange" | "onPictureChange" | "onTextBoxChange" | "fit">;
  /** Map a block's current bare unid → its full kind:scope:unid (DocxSession anchor). */
  private readonly unidToFullId = new Map<string, string>();
  /** The element whose [data-anchor] descendants are the editable blocks (container or page container). */
  private editRoot: HTMLElement;
  /** The most recently focused editable block — the target for ribbon/format commands. */
  private activeBlock: HTMLElement | null = null;
  /** Redraws Word's line numbers in the page view after the text under them changes. */
  private lineNumberWatch: { observer: MutationObserver; timer: number } | null = null;
  /** Measures Show ¶'s break labels (fitBreakLabels). */
  private breakLabelCanvas: HTMLCanvasElement | null = null;
  /** Failures a multi-span commit holds until its batch is rolled back (see `commitTextChange`). */
  private heldFailures: EditResultLite["error"][] | null = null;
  private closed = false;
  /** The anchor of the paragraph the ruler last showed (see rulerBlock). */
  private rulerAnchor: string | null = null;
  /** The pause after which `typingUndo: "word"` commits the typing so far (see onTypingInput). */
  private typingPause: ReturnType<typeof setTimeout> | null = null;
  /**
   * Re-entrancy guard for node replacement. Replacing a contenteditable block that still holds
   * focus removes the focused node, which fires a SYNCHRONOUS `blur` → re-enters commitBlock; the
   * interleaved second replaceWith then throws NotFoundError ("node ... no longer a child") and the
   * structural edit (split/merge/format) is lost. While this flag is set, commitBlock no-ops.
   */
  private replacing = false;
  /**
   * A pristine copy of the paginated note number each wired block opened with, keyed by the block.
   * The number is chrome the converter derives from the whole note, so a single-block repaint
   * cannot re-create it, and a selection replaced across it removes it from the live block; the
   * swap in {@link replaceNode} restores it from here.
   */
  private readonly noteNumbers = new WeakMap<HTMLElement, HTMLElement>();

  /** Editor-owned block-move chrome. It is deliberately outside the rendered unit tree. */
  private blockDragHandle: HTMLElement | null = null;
  private blockDropIndicator: HTMLElement | null = null;
  private blockMoveMenu: HTMLElement | null = null;
  private blockMoveLive: HTMLElement | null = null;
  private blockDragSource: HTMLElement | null = null;
  /** Whether hover or focus currently wants a handle for `blockDragSource`.
   *  Tracked apart from the handle's `display`, which the viewport clip also drives: a handle
   *  withdrawn because its block scrolled out of view has to come back when it scrolls in. */
  private blockHandleWanted = false;
  private blockDragCleanup: Array<() => void> = [];
  /** Block boxes measured at drag start — see `BlockDropZone`. Empty when no drag is in flight. */
  private dropZones: BlockDropZone[] = [];
  /** Combined scroll offset when `dropZones` was measured, and the scroller measured against. */
  private dropZoneOrigin = 0;
  private dropZoneScroller: HTMLElement | null = null;
  private blockDragging = false;
  private blockDragPointerDown = false;
  /** Anchors the current drag source may legally move next to, per the engine's own rules.
   *  Null when the bridge predates ValidMoveTargets — then every block is offered, as before. */
  private blockMoveTargets: Map<string, { before: boolean; after: boolean }> | null = null;
  /** Memoized `ValidMoveTargets` answers, keyed by source anchor and dropped whenever an edit
   *  lands. The legal-target set is a property of the document, so hovering back and forth over
   *  the same blocks between edits must not re-ask the engine. */
  private blockMoveTargetCache = new Map<string, Map<string, { before: boolean; after: boolean }> | null>();
  /** Cancels the pending idle prefetch of the hovered block's targets — see `showBlockHandle`. */
  private blockMoveTargetPrefetch: (() => void) | null = null;
  /** Why the last move was refused, verbatim from the engine — diagnostics, not announcement copy. */
  lastMoveError: string | null = null;

  /**
   * The last real (non-collapsed) text selection inside an editable block. A toolbar control that
   * must take focus to be used — the font-size combobox — blurs the block and collapses the live
   * selection, so without this an operation triggered from such a control could only target the
   * whole paragraph (S-1 smoke-test finding 3). Refreshed whenever a non-empty selection sits in a
   * block, and cleared when a caret is collapsed inside a block (so it never goes stale).
   */
  private lastSelection: { unid: string; span: { start: number; length: number } } | null = null;
  /** (dAHKxodus fork) The last collapsed caret in a block is also what {@link selectionDocumentRange} reads once the
   *  focus has gone to a dialog that stays open beside the document (Cross-reference).
   *
   *  Where a collapsed caret last sat in an editable block, its content offset in that block as the page showed it then
   *  and the islands at that offset it was after (`islandsBefore`), for the same controls: a format they apply to the
   *  whole paragraph puts the caret back there (`showFormatted`), read through that block, which a commit on blur may
   *  have drawn again since. */
  private lastCaret: { unid: string; offset: number; islands: number; block: HTMLElement } | null = null;

  /** The column a run of ArrowUp/ArrowDown steps keeps (issue #1940): the caret's x where the run began, the point the last
   *  step left the caret at, and that point's x then (`left`), so a caret moved since, or a page laid out anew (a zoom, a
   *  resize), starts a new run (`verticalColumn`). `node` is null just after a step the browser takes itself, between the
   *  lines of one paragraph, until the point it lands at is read (`followVerticalGoal`, or the next step). Keep the
   *  key event until then because a host can still cancel the step as the event bubbles. */
  private verticalGoal: { x: number; node: Node; offset: number; left: number }
    | { x: number; node: null; key: KeyboardEvent } | null = null;

  /**
   * Stable bookmark for a selection spanning independent editable blocks. Native controls such as
   * a font-size combobox can take focus and collapse the live DOM selection; block ids + content
   * offsets let the command restore that same range before applying. This is the multi-block
   * counterpart to lastSelection above.
   */
  private lastCrossBlockSelection: CrossBlockSelectionBookmark | null = null;

  /** State for the mouse-selection bridge between independent contenteditable block hosts. */
  private dragSelection: CrossBlockDragSelection | null = null;

  /**
   * Word's cell selection (cell-selection.ts): a rectangle of one table's cells, shaded, while the
   * browser's own selection sits collapsed in the anchor cell (hidden). The anchor cell is where it
   * began, the focus cell where Shift+click, Shift+arrows or the drag took it.
   */
  private cellSel: {
    grid: TableGrid; anchor: HTMLTableCellElement; focus: HTMLTableCellElement; rect: CellRect;
    cells: HTMLTableCellElement[];
  } | null = null;

  /** Word's ⊞ at the top-left of the table under the mouse, or the caret's (made when first needed). */
  private tableHandle: TableHandle | null = null;
  /** The innermost table under the mouse, if any. */
  private hoverTable: HTMLTableElement | null = null;
  private tableHandleFrame = 0;

  /**
   * Which end of a selection the editor made across blocks (drag, Shift+click, Shift+arrows,
   * Ctrl+A) is fixed and which moves. Such a selection is set with addRange, which forgets its
   * direction, so Shift+arrow keys would otherwise always move its end. Valid only while the live
   * range still spans exactly these two points (see {@link selectionEnds}).
   */
  private extendedSelection: { anchor: DomSelectionPoint; focus: DomSelectionPoint } | null = null;

  /** The docked header/footer bands, when `options.headerFooter` is on. */
  private region: HeaderFooterRegion | null = null;

  /** The comment gutter, when `options.comments` is on. */
  private gutter: CommentGutter | null = null;

  /** Story host the caret is in (page view / band), published for chrome via `onStoryChange`. */
  private activeStory: BandWhich | null = null;

  /** Page geometry + fit-to-width zoom for the mounted document. Re-attached on every mount. */
  private readonly viewport: DocumentViewport;

  /** Why the last reconcile() fell back to a full remount (null = it patched). For
   *  diagnostics/specs; not part of the public API. */
  private lastReconcileFallback: string | null = null;

  private constructor(
    container: HTMLElement,
    exports: DocxEditorExports,
    handle: number,
    options: DocxEditor["options"],
  ) {
    this.container = container;
    this.exports = exports;
    this.handle = handle;
    this.options = options;
    this.editRoot = container;
    container.addEventListener("copy", this.onCopy);
    container.addEventListener("cut", this.onCut);
    container.addEventListener("paste", this.onPaste);
    this.fieldTextKeeper?.observe(container, FIELD_TEXT_KEEPER_SCOPE);
    this.viewport = new DocumentViewport(container, {
      columnWidth: options.columnWidth,
      fitToWidth: options.fitToWidth,
      scale: options.scale,
      onZoom: () => this.queueSplitSync(),
    });
    // (before any mount: the pages are attached at the fitted zoom)
    if (options.fit === "width") this.viewport.fitPageWidth();
    else if (options.fit === "page") this.viewport.fitOnePage();
    if (typeof document !== "undefined") {
      document.addEventListener("selectionchange", this.onSelectionChange);
      // (selectionchange comes later than the focus does: a dialog beside the document must find the
      // selection the text had when the focus left it)
      document.addEventListener("focusout", this.onFocusLeaving, true);
      // A copy or cut of a selection that starts outside every block (dragged from the page margin) is fired at the
      // document, not the container; the handlers take only a selection in the editor, and one event once.
      document.addEventListener("copy", this.onCopy);
      document.addEventListener("cut", this.onCut);
      document.addEventListener("mousedown", this.onMouseDown, true);
      document.addEventListener("click", this.onLinkClick, true);
      document.addEventListener("mouseover", this.onLinkHover, true);
      document.addEventListener("mouseout", this.onLinkLeave, true);
      document.addEventListener("mousemove", this.onMouseMove, true);
      document.addEventListener("mousemove", this.onTableHover, true);
      document.addEventListener("mouseup", this.onMouseUp, true);
      document.addEventListener("keydown", this.onPictureKey, true);
      document.addEventListener("keydown", this.onTextBoxKey, true);
    }
  }

  /** The counted text of this editor's field markers, off the DOM (issue #1898). */
  private readonly fieldTexts = new FieldTexts();

  /** Every field marker that lands in the container, in a block the editor wires or not (a read-only editor's, a header or
   *  footer a page shows, a move's source), keeps its counted text off the DOM from the first task it is there (issue
   *  #1898). A copy, which is an event, comes after that. */
  private readonly fieldTextKeeper = typeof MutationObserver === "undefined" ? null
    : new MutationObserver((records) => this.keepFieldTextsOf(records));

  private keepFieldTextsOf(records: MutationRecord[]): void {
    for (const record of records) {
      for (const node of record.type === "attributes" ? [record.target] : Array.from(record.addedNodes)) {
        if (node.nodeType === 1) this.fieldTexts.keepIn(node as Element);
      }
    }
  }

  /** Keep what landed in the container this task off the page now, not in the keeper's callback after it: a host can
   *  read the page in the task that rendered it, and a closing editor's keeper runs no more. */
  private keepFieldTextsNow(): void {
    if (this.fieldTextKeeper) this.keepFieldTextsOf(this.fieldTextKeeper.takeRecords());
  }

  /** Native copy treats flex tab-layout wrappers as line boundaries and omits their empty tab.
   *  Normalize only the clipboard clone; retain inline formatting in the rich representation. */
  private readonly onCopy = (ev: ClipboardEvent): void => {
    if (this.closed || ev.defaultPrevented || !ev.clipboardData) return;
    // (a copy the document hears from elsewhere on the page, a dialog's box, leaves a cell selection alone)
    const cells = this.copyIsOurs(ev) ? this.serializeCellSelection() : null;
    if (cells) {
      ev.clipboardData.setData("text/plain", cells.text);
      ev.clipboardData.setData("text/html", cells.html);
      ev.preventDefault();
      return;
    }
    const range = this.selectedRange();
    if (!range) return;
    // The editor writes the clipboard where the browser's own copy would be wrong: a tab is a layout box to it; across
    // paragraphs it puts a blank line between them; beside a field it writes the text the page hides (a field's
    // counted text, a paragraph's committed text) into the HTML's attributes (issue #1886); it copies the mark that
    // holds the caret after a Shift+Enter (#1933); and (dAHKxodus fork) a paragraph with tab stops of its own copies
    // them too, as Word's copy does.
    const blocks = this.blocksInRange(range);
    if (this.reachesUneditedParagraphs(range)) return;
    if (blocks.length < 2 && !blocks.some((block) => liveFields(block).length > 0)
      && !range.cloneContents().querySelector("[data-docx-tab]") && !holdsCaretHolderMark(range)
      && !this.rangeHasOwnTabStops(range)) return;
    const { text, html } = this.clipboardPayload(range, blocks, true);
    ev.clipboardData.setData("text/plain", text);
    ev.clipboardData.setData("text/html", html);
    ev.preventDefault();
  };

  /** Whether a copy or cut event is the editor's: heard on its container, or on the document with no element of the
   *  page's own as its target (a selection dragged from the page margin). */
  private copyIsOurs(ev: ClipboardEvent): boolean {
    if (ev.currentTarget === this.container) return true;
    const target = ev.target instanceof Node ? ev.target : null;
    const doc = this.container.ownerDocument;
    return !target || target === doc || target === doc.body || target === doc.documentElement || this.container.contains(target);
  }

  /** The window's selection when it is a non-empty range inside this editor, else null. */
  private selectedRange(): Range | null {
    const selection = this.container.ownerDocument.defaultView?.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed) return null;
    const range = selection.getRangeAt(0);
    if (!this.container.contains(range.startContainer) || !this.container.contains(range.endContainer)) return null;
    return range;
  }

  /**
   * The selection as copy puts it on the clipboard: its HTML, each element carrying its text
   * styles inline (so it keeps its look away from the document's stylesheet), and its text.
   * Null when nothing is selected in the document. Unlike a native copy it leaves the system
   * clipboard alone, so a host can keep a selection for later (as a snippet) and paste it back
   * with `pasteHtml`.
   */
  selectionHtml(): { html: string; text: string } | null {
    if (this.closed) return null;
    const cells = this.serializeCellSelection();
    if (cells) return cells;
    const range = this.selectedRange();
    return range ? this.serializeRange(range) : null;
  }

  /**
   * The cell selection as copy puts it on the clipboard (Word's): a table of the selected cells
   * alone, merged cells kept, each cell's borders, shading, padding and width inline and its
   * contents as a copy of them gives them; the text a line for each row, a tab between cells.
   * Null when no cells are selected.
   */
  private serializeCellSelection(): { html: string; text: string } | null {
    const sel = this.cellSel;
    if (!sel || !sel.anchor.isConnected) return null;
    const doc = this.container.ownerDocument, view = doc.defaultView!;
    const table = doc.createElement("table");
    const tableStyle = view.getComputedStyle(sel.grid.table);
    table.style.borderCollapse = tableStyle.borderCollapse;
    table.style.borderSpacing = tableStyle.borderSpacing;
    const body = doc.createElement("tbody");
    table.append(body);
    const rows: HTMLTableRowElement[] = [];
    const lines: string[][] = [];
    for (let r = sel.rect.r0; r <= sel.rect.r1; r++) { rows.push(body.insertRow()); lines.push([]); }
    for (const g of sel.grid.cellsOf(sel.rect)) {
      const at = g.row - sel.rect.r0;
      const td = doc.createElement(g.cell.tagName === "TH" ? "th" : "td");
      if (g.rowSpan > 1) td.rowSpan = g.rowSpan;
      if (g.colSpan > 1) td.colSpan = g.colSpan;
      const style = view.getComputedStyle(g.cell);
      for (const key of ["border-top", "border-right", "border-bottom", "border-left", "background-color",
        "vertical-align", "padding-top", "padding-right", "padding-bottom", "padding-left", "text-align"])
        td.style.setProperty(key, style.getPropertyValue(key));
      td.style.width = `${Math.round(g.cell.getBoundingClientRect().width)}px`;
      const range = doc.createRange();
      range.selectNodeContents(g.cell);
      const copied = this.serializeRange(range);
      td.innerHTML = copied.html;
      rows[at].append(td);
      lines[at].push(copied.text.replace(/\n+$/, ""));
    }
    return { html: table.outerHTML, text: lines.map((cells) => cells.join("\t")).join("\n") };
  }

  /** The tab stops a rendered paragraph has of its own (not only its styles'), as Word's HTML writes them
   *  (`tab-stops: right dotted 432pt`): all those in effect, so the paste lays its tabs out as here. */
  private ownTabStopsCss(block: HTMLElement): string | null {
    const bridge = this.exports.DocxSessionBridge;
    const fullId = typeof bridge.GetTabStops === "function" ? this.anchorIdOf(block) : undefined;
    if (!fullId) return null;
    let info: TabStopsInfo | null;
    try { info = JSON.parse(bridge.GetTabStops!(this.handle, fullId)) as TabStopsInfo | null; } catch { return null; }
    if (!info?.stops.length) return null;
    const key = (stops: TabStopsInfo["stops"]) => stops.map((s) => `${s.alignment} ${s.leader} ${s.positionTwips}`).join(",");
    if (key(info.stops) === key(info.styleStops)) return null;
    const leaders: Record<string, string> = { dot: "dotted", hyphen: "dashed", underscore: "lined", heavy: "heavy", middleDot: "middot" };
    return info.stops.map((s) => [s.alignment, leaders[s.leader], `${s.positionTwips / 20}pt`].filter(Boolean).join(" ")).join(" ");
  }

  /** Whether a paragraph `range` touches has tab stops of its own. */
  private rangeHasOwnTabStops(range: Range): boolean {
    const common = range.commonAncestorContainer;
    const root = common.nodeType === 1 ? common as Element : common.parentElement!;
    const blocks = [root.closest<HTMLElement>("[data-anchor], [data-hf-anchor]"),
      ...Array.from(root.querySelectorAll<HTMLElement>("[data-anchor], [data-hf-anchor]"))];
    return blocks.some((b) => !!b && range.intersectsNode(b) && !!this.ownTabStopsCss(b));
  }

  /** The selection as copy puts it on the clipboard: {@link clipboardPayload} with its list numbers. */
  private serializeRange(range: Range): { html: string; text: string } {
    return this.clipboardPayload(range, this.blocksInRange(range), true);
  }

  /** Whether `range` reaches a paragraph the editor does not edit, a page's continuation of a paragraph or a moved
   *  paragraph's source, whose text its own copy would leave out: the browser copies or cuts such a selection, as
   *  before. */
  private reachesUneditedParagraphs(range: Range): boolean {
    const edited = '[data-anchor][contenteditable="true"]';
    return Array.from(this.container.querySelectorAll<HTMLElement>("p, h1, h2, h3, h4, h5, h6"))
      .some((p) => range.intersectsNode(p) && !p.closest(edited));
  }

  /** The editable blocks `range` reaches, in document order. */
  private blocksInRange(range: Range): HTMLElement[] {
    return Array.from(this.container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .filter((block) => range.intersectsNode(block));
  }

  /**
   * What a copy or cut of `range`, reaching `blocks`, puts on the clipboard. The HTML is the selection with its
   * formatting written into each element's style (the copy leaves the stylesheet behind), a tab as a tab character,
   * without the caret's placeholder breaks or the text the page hides. The text is a line for each block when the
   * selection spans several, each field the text it shows, with its list number when `numbers` (a copy, not a cut,
   * whose text pasted back would repeat it); in one block, the selection's own text, or as `crossBlockText` gives it
   * for a cut.
   */
  private clipboardPayload(range: Range, blocks: HTMLElement[], numbers: boolean): { text: string; html: string } {
    const clone = this.container.ownerDocument.createElement("div");
    clone.append(range.cloneContents());
    withoutCaretHolderMarks(range, clone);
    // Range.cloneContents keeps selected descendants in document order, including partial
    // ancestors. Read styles and placeholder status from their live counterparts before the
    // clone loses its editing host and the document's class-based stylesheet.
    // Text in the document's automatic color shows in the editor's own text color: that color is
    // not the text's, so it is left out (Keep Source Formatting would otherwise make it a color).
    const view = this.container.ownerDocument.defaultView!;
    // (the paper's color where the range is: the page keeps print colors, apart from the chrome's ink)
    const start = range.startContainer.nodeType === 1 ? range.startContainer as Element : range.startContainer.parentElement;
    const paper = start?.closest(".page-box, .docx-body-flow, .docx-hf-band")
      ?? this.container.querySelector(".page-box, .docx-body-flow") ?? this.container;
    const autoColor = view.getComputedStyle(paper).color;
    const inlineTextStyle = (copy: HTMLElement, original: Element): CSSStyleDeclaration => {
      const style = view.getComputedStyle(original);
      for (const key of ["direction", "unicode-bidi", "white-space", "font-family", "font-size", "font-weight", "font-style", "font-variant", "font-kerning", "letter-spacing", "color", "background-color", "text-decoration", "text-transform", "vertical-align"]) {
        const value = style.getPropertyValue(key);
        if (key === "color" && value === autoColor) continue;
        copy.style.setProperty(key, value);
      }
      return style;
    };
    const common = range.commonAncestorContainer;
    inlineTextStyle(clone, common.nodeType === 1 ? common as Element : common.parentElement!);
    const paragraphs: [HTMLElement, HTMLElement][] = [];
    // A copy within one block is text of one paragraph, and a paste puts it in the paragraph it lands in. Under a block,
    // the paste reads its line breaks (a Shift+Enter's newline, a <br>) as spaces (#1933).
    if (blocks.length < 2) clone.style.display = "inline";
    eachClonedElement(range, clone, (copy, original) => {
      if (isPlaceholderBreak(original)) { copy.remove(); return; }
      const display = inlineTextStyle(copy, original).display;
      if (display.includes("flex") || display === "none") copy.style.display = display;
      if (original.hasAttribute("data-anchor") || original.hasAttribute("data-hf-anchor")) paragraphs.push([copy, original]);
    });
    const context = (common.nodeType === 1 ? common as Element : common.parentElement!)
      .closest<HTMLAnchorElement>("a[href]");
    if (context) {
      const link = context.cloneNode(false) as HTMLAnchorElement;
      inlineTextStyle(link, context);
      link.append(...Array.from(clone.childNodes));
      clone.append(link);
    }
    clone.querySelectorAll<HTMLElement>("span").forEach(span => {
      if (span.style.display.includes("flex")) {
        span.style.display = "inline";
        span.style.removeProperty("width");
      }
    });
    clone.querySelectorAll<HTMLElement>("[data-docx-tab]").forEach(tab => {
      tab.textContent = "\t";
      tab.style.cssText = "display: inline; white-space: pre;";
    });
    clone.querySelectorAll<HTMLElement>("[data-docx-mark-fit]").forEach(clearBreakLabelFit);
    // Each paragraph's own tab stops, written last: the browser does not know the property, so any
    // later change through `.style` would drop it.
    for (const [copy, original] of paragraphs) {
      const stops = this.ownTabStopsCss(original);
      if (!stops) continue;
      const style = (copy.getAttribute("style") ?? "").trim().replace(/;?$/, "");
      copy.setAttribute("style", `${style ? `${style}; ` : ""}tab-stops: ${stops}`);
    }
    withoutHiddenText(clone);
    const html = clone.outerHTML;
    if (blocks.length > 1 || !numbers) return { text: this.crossBlockText(range, blocks, numbers), html };
    clone.style.position = "fixed";
    clone.style.left = "-100000px";
    clone.style.whiteSpace = "pre-wrap";
    clone.setAttribute("aria-hidden", "true");
    this.container.ownerDocument.body.append(clone);
    try {
      return { text: stripBidi(clone.innerText), html };
    } finally { clone.remove(); }
  }

  /** Ctrl+V and Shift+Insert in a block: the editor pastes through the engine (`pasteContent`),
   *  never the browser's own insertion into the block. (Ctrl+Shift+V is Paste Formatting, and
   *  Ctrl+Alt+Shift+V the text only: see onKeydown.) */
  private readonly onPaste = (ev: ClipboardEvent): void => {
    if (this.closed || ev.defaultPrevented || !ev.clipboardData) return;
    const block = ev.target instanceof Node ? this.editableBlockOf(ev.target) : null;
    if (!block) return; // a comment box or other field pastes as the browser does
    // A selection across paragraphs that typing cannot replace (into a table or a band) keeps the
    // browser's own paste, as onPasteOverBlocks leaves it.
    const cross = this.crossBlockSelection();
    if (cross && !this.crossBlockEditable(cross)) return;
    ev.preventDefault();
    const data = ev.clipboardData;
    // A selection across paragraphs: pasteContent replaces it (the deletion and the paste one undo step).
    if (!this.crossBlockSelection()) this.activeBlock = block;
    const image = Array.from(data.files).find((f) => f.type.startsWith("image/"));
    void this.pasteContent({ html: data.getData("text/html"), text: data.getData("text/plain"), image });
  };

  /** Track the last meaningful selection so focus-stealing toolbar controls can still target it. */
  private readonly onSelectionChange = (): void => {
    if (this.closed) return;
    this.scheduleTableHandle();
    this.shadeMixedSelection();
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel || sel.rangeCount === 0) return; // no selection info — keep the cache as-is
    this.followVerticalGoal(sel);
    const range = sel.getRangeAt(0);
    const startBlock = this.editableBlockOf(range.startContainer);
    const endBlock = this.editableBlockOf(range.endContainer);
    const block = startBlock ?? endBlock;
    this.followTextBox(block);
    this.shadeReferenceFields(block ? range : null);
    if (startBlock && endBlock) this.snapshotSelection(range, startBlock, endBlock);
    if (!block) return; // selection is outside the editor (e.g. a toolbar field) — keep the cache
    this.lastCaret = null;
    if (range.collapsed) {
      this.lastSelection = null; // an explicit caret in a block — drop any stale selection
      this.lastCrossBlockSelection = null;
      const unid = block.getAttribute("data-anchor");
      if (unid && block.contains(range.startContainer))
        this.lastCaret = { unid, offset: contentOffsetOf(block, range.startContainer, range.startOffset),
          islands: islandsBefore(block, range), block };
      return;
    }
    if (
      startBlock && endBlock && startBlock !== endBlock &&
      this.ownerRoot(startBlock) === this.ownerRoot(endBlock)
    ) {
      const startUnid = startBlock.getAttribute("data-anchor");
      const endUnid = endBlock.getAttribute("data-anchor");
      if (startUnid && endUnid) {
        this.lastSelection = null;
        this.lastCrossBlockSelection = {
          startUnid,
          startOffset: contentOffsetOf(startBlock, range.startContainer, range.startOffset),
          endUnid,
          endOffset: contentOffsetOf(endBlock, range.endContainer, range.endOffset),
        };
      }
      return;
    }
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    this.lastCrossBlockSelection = null;
    const span = selectionSpanIn(block);
    if (span) this.lastSelection = { unid, span };
  };

  /** The focus leaving the document for something outside it (a dialog beside it): remember the
   *  selection the text has now. A move inside the editor (Ctrl+A, a click in another block) is
   *  left to selectionchange: its selection is still changing. */
  private readonly onFocusLeaving = (event: FocusEvent): void => {
    const from = event.target instanceof Node ? event.target : null;
    const to = event.relatedTarget instanceof Node ? event.relatedTarget : null;
    // (no element to go to: a re-render took the focused block away, not a move to a dialog)
    if (!from || !to || !this.container.contains(from) || this.container.contains(to)) return;
    this.snapshotLiveSelection();
  };

  /** The selection the text last had, for {@link selectionDocumentRange} once the focus is in a
   *  dialog beside the document. Its own record: the editor's other selection caches are untouched. */
  private textSelection: { startUnid: string; startOffset: number; endUnid: string; endOffset: number } | null = null;

  private snapshotSelection(range: Range, startBlock: HTMLElement, endBlock: HTMLElement): void {
    const startUnid = startBlock.getAttribute("data-anchor");
    const endUnid = endBlock.getAttribute("data-anchor");
    if (!startUnid || !endUnid || this.ownerRoot(startBlock) !== this.ownerRoot(endBlock)) return;
    this.textSelection = {
      startUnid, startOffset: contentOffsetOf(startBlock, range.startContainer, range.startOffset),
      endUnid, endOffset: contentOffsetOf(endBlock, range.endContainer, range.endOffset),
    };
  }

  private snapshotLiveSelection(): void {
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel || sel.rangeCount === 0) return;
    const range = sel.getRangeAt(0);
    const startBlock = this.editableBlockOf(range.startContainer);
    const endBlock = this.editableBlockOf(range.endContainer);
    if (startBlock && endBlock) this.snapshotSelection(range, startBlock, endBlock);
  }

  /** Start tracking a normal primary-button text drag inside one editable block. */
  private readonly onMouseDown = (event: MouseEvent): void => {
    this.verticalGoal = null;    // a click ends a run of vertical steps, wherever it puts the caret
    if (this.closed || !this.options.editable) return;
    if (this.textBoxMouseDown(event)) return;
    if (this.pictureMouseDown(event)) return;
    if (event.button !== 0) return;
    // (a click ends a cell selection; Shift+click in the same table takes it to that cell)
    if (this.cellSel && !event.shiftKey) this.clearCellSelection();
    if (this.cellSel && event.shiftKey) {
      const point = caretPointFromClient(document, event.clientX, event.clientY);
      const block = point ? this.editableBlockOf(point.node) : null;
      const cell = block ? ownCell(block, this.cellSel.grid.table) : null;
      if (cell) {
        event.preventDefault();
        this.setCellSelection(this.cellSel.grid.table, this.cellSel.anchor, cell);
        this.clearDragSelection();
        return;
      }
      this.clearCellSelection();
    }
    if (this.followReferenceField(event)) return;
    if (this.followLink(event)) return;
    if (this.extendSelectionByClick(event)) { this.clearDragSelection(); return; }
    const target = event.target instanceof Node ? event.target : null;
    const origin = this.editableBlockOf(target);
    // A list item's number is no place for the caret, and text typed after a click on it went nowhere: the caret goes to
    // the start of the item's text instead (issue #1928).
    if (origin && target instanceof Element && target.closest("[data-list-marker]")) {
      event.preventDefault();
      placeCaretAtStart(origin);
      return;
    }
    if (!origin || isInMarker(target)) return;
    const anchor = caretPointFromClient(document, event.clientX, event.clientY);
    if (!anchor || this.editableBlockOf(anchor.node) !== origin) return;
    this.clearDragSelection();
    this.dragSelection = {
      anchor,
      origin,
      crossedBlockBoundary: false,
      focus: null,
      frame: null,
    };
  };

  /**
   * Apply the latest cross-block endpoint after the browser finishes its native mousemove
   * selection update. Firefox rewrites Selection back into the originating contenteditable after
   * event dispatch even when mousemove is cancelled; writing in requestAnimationFrame wins that
   * race and happens before paint. Coalescing also avoids rebuilding a Range for every raw pointer
   * event when the mouse is moving faster than the display can refresh.
   */
  private queueDragSelection(drag: CrossBlockDragSelection, focus: DomSelectionPoint): void {
    drag.focus = focus;
    if (drag.frame !== null) return;
    const view = this.container.ownerDocument.defaultView;
    if (!view) {
      setSelectionBetween(drag.anchor, focus);
      return;
    }
    drag.frame = view.requestAnimationFrame(() => {
      drag.frame = null;
      if (this.dragSelection !== drag || !drag.focus) return;
      setSelectionBetween(drag.anchor, drag.focus);
    });
  }

  /** Cancel a queued repaint and discard the current gesture. */
  private clearDragSelection(): void {
    const drag = this.dragSelection;
    if (drag && drag.frame !== null) {
      this.container.ownerDocument.defaultView?.cancelAnimationFrame(drag.frame);
    }
    this.dragSelection = null;
  }

  /**
   * Browsers fence native mouse selection at a contenteditable host boundary. Once a drag reaches
   * another block in the same OOXML story, take over just that gesture and create the cross-block
   * Selection the editor's existing multi-block command path consumes. Intra-block selection stays
   * entirely native, and separate hosts remain intact for safe per-anchor commits.
   */
  private readonly onMouseMove = (event: MouseEvent): void => {
    const drag = this.dragSelection;
    if (!drag) return;
    if ((event.buttons & 1) === 0) {
      this.clearDragSelection();
      return;
    }
    const focus = caretPointFromClient(document, event.clientX, event.clientY);
    if (!focus || isInMarker(focus.node)) return;
    const focusBlock = this.editableBlockOf(focus.node);
    if (!focusBlock || this.ownerRoot(focusBlock) !== this.ownerRoot(drag.origin)) return;
    if (focusBlock !== drag.origin) drag.crossedBlockBoundary = true;
    if (!drag.crossedBlockBoundary) return;
    event.preventDefault();
    // From one cell into another of the same table: whole cells from then on.
    const common = commonTableCells(drag.origin, focusBlock);
    if (common) {
      if (this.cellSel?.anchor !== common.a || this.cellSel.focus !== common.b) this.setCellSelection(common.table, common.a, common.b, drag.anchor);
      return;
    }
    if (this.cellSel) this.clearCellSelection();
    this.queueDragSelection(drag, focus);
  };

  /** Commit the final cross-block endpoint before releasing the gesture state. */
  private readonly onMouseUp = (event: MouseEvent): void => {
    // Format Painter paints where the click or drag ends, once the selection has settled.
    if (this.painter !== "off" && event.button === 0
      && this.editableBlockOf(event.target instanceof Node ? event.target : null)) {
      setTimeout(() => this.paintAtSelection(), 0);
    }
    const drag = this.dragSelection;
    if (!drag) return;
    if (drag.crossedBlockBoundary && this.cellSel) {
      event.preventDefault();    // (the cell selection stays as the drag left it, the caret where it began)
      const sel = this.container.ownerDocument.defaultView?.getSelection();
      if (sel && drag.anchor.node.isConnected) sel.collapse(drag.anchor.node, drag.anchor.offset);
    } else if (drag.crossedBlockBoundary) {
      const focus = caretPointFromClient(document, event.clientX, event.clientY);
      const focusBlock = focus ? this.editableBlockOf(focus.node) : null;
      if (focus && focusBlock && this.ownerRoot(focusBlock) === this.ownerRoot(drag.origin)) {
        event.preventDefault();
        setSelectionBetween(drag.anchor, focus);
        this.extendedSelection = { anchor: drag.anchor, focus };
      }
    }
    this.clearDragSelection();
  };

  /** The editable block (contenteditable [data-anchor]) containing `node`, if any, within this editor.
   *  Fenced by `container`, not `editRoot`, so header/footer band blocks — which live outside the
   *  body edit root by design — also register. The fence still rejects other editors on the page. */
  private editableBlockOf(node: Node | null): HTMLElement | null {
    if (!node) return null;
    const start = node.nodeType === 1 ? (node as HTMLElement) : node.parentElement;
    const block = start?.closest<HTMLElement>('[data-anchor][contenteditable="true"]') ?? null;
    return block && this.container.contains(block) ? block : null;
  }

  /**
   * The root owning `el`'s sibling block list: its header/footer band's story container, else the
   * body edit root. Keeps a multi-block selection from spanning a band and the body, whose block
   * lists belong to different OOXML parts.
   */
  private ownerRoot(el: HTMLElement): HTMLElement {
    return this.region?.blockRootOf(el) ?? this.editRoot;
  }

  /** True when `el` is a header/footer band block rather than a body block. */
  private isBandBlock(el: HTMLElement): boolean {
    return !!this.region?.contains(el);
  }

  /**
   * Repaint after an edit to `block` that would otherwise remount the whole document: a band
   * repaints only itself (a story is one to three paragraphs), leaving the body DOM — and the
   * user's place in it — untouched; a body edit reconciles incrementally. `forceRemount` is
   * for ops whose repaint provably needs whole-document context the reconciler cannot see:
   * list membership/level changes (sibling numbering shifts without sibling XML changing)
   * and border-div regrouping (HR insert, clearBorders).
   */
  private refreshAfter(block: HTMLElement, focusIndex: number, caretAtEnd = false, forceRemount = false): void {
    const band = this.region?.bandOf(block);
    if (band) {
      this.region!.refresh(this.region!.whichOf(band));
      return;
    }
    if (forceRemount) this.remount(focusIndex, caretAtEnd);
    else this.reconcile(focusIndex, caretAtEnd);
  }

  /** Open a document, render it into `container`, and wire up editing. */
  static open(
    container: HTMLElement,
    bytes: Uint8Array,
    exports: DocxEditorExports,
    options: DocxEditorOptions = {},
  ): DocxEditor {
    const opts = DocxEditor.resolveOptions(options);
    const editor = DocxEditor.openSession(container, bytes, exports, opts);
    try {
      editor.refreshAnchorMap();
      if (opts.headerFooter) editor.createRegion();
      // First paint goes through the session-attached editor render when the bundle has it, so
      // the comment markup (and everything else in the profile) is exactly what a remount will
      // produce; older bundles take the bytes path with the same profile.
      const fullHtml = editor.renderFullHtml(bytes);
      if (opts.paginated) editor.mountPaginated(fullHtml);
      else editor.mountHtml(fullHtml);
      editor.finishMount();
      return editor;
    } catch (error) {
      editor.close();
      throw error;
    }
  }

  /**
   * Open a document without holding the main thread for the whole mount (issue #776).
   *
   * {@link open} renders and wires the entire document in one synchronous task, which on a
   * long document is the largest single block of a reading-and-editing session. This variant
   * pays only the session open up front, then mounts the document in windows of body units,
   * yielding to the event loop between them: the chrome — stylesheet, section wrappers with
   * their page geometry, footnote and endnote sections — comes from one cheap engine render
   * that sees no body content, and each window from the engine's block renderer, which lays
   * units out exactly as the full render does (the plan's border-box grouping is never split).
   * The DOM that results is the one {@link open} produces; blocks already mounted are editable
   * while later windows are still landing, and edits made meanwhile are honoured because every
   * window renders from the live session.
   *
   * Paginated mounts assemble the windows off-screen and paginate once at the end, since
   * pagination is a one-shot flow over the whole document; the main thread is still free
   * between windows, and `onProgress` lets a host show the fill.
   *
   * A bundle that predates the windowed renders mounts synchronously, exactly like {@link open}.
   */
  static async openAsync(
    container: HTMLElement,
    bytes: Uint8Array,
    exports: DocxEditorExports,
    options: DocxEditorOpenAsyncOptions = {},
  ): Promise<DocxEditor> {
    const bridge = exports.DocxSessionBridge;
    if (
      // Page view lays every page out at once, so without a preview to show there is nothing to
      // gain from windows: the one whole-document render is the faster way there.
      (options.paginated && !options.onPreview)
      || typeof bridge.RenderEditorChromeHtml !== "function"
      || typeof bridge.RenderEditorRangeHtml !== "function"
      || typeof bridge.ListRenderedBlocks !== "function"
    ) {
      return DocxEditor.open(container, bytes, exports, options);
    }
    const opts = DocxEditor.resolveOptions(options);
    const editor = DocxEditor.openSession(container, bytes, exports, opts);
    try {
      editor.refreshAnchorMap();
      if (opts.headerFooter) editor.createRegion();
      await editor.mountWindowed(
        Math.max(1, Math.floor(options.windowSize ?? 24)),
        options.onProgress,
        options.onPreview,
        Math.max(1, Math.floor(options.firstWindowSize ?? options.windowSize ?? 24)),
      );
      editor.finishMount();
      return editor;
    } catch (error) {
      editor.close();
      throw error;
    }
  }

  /**
   * Lay out `html` (from {@link DocxEditorOpenAsyncOptions.onPreview}) as read-only pages in
   * `container`, as page view lays them out, at the zoom of `zoomLike` when given. Nothing in it
   * is wired for editing; the host removes it (the returned function stops its zoom from
   * following the container's size) once the editor itself is mounted.
   */
  static mountPreview(container: HTMLElement, html: string, options: DocxEditorPreviewOptions = {}): () => void {
    container.innerHTML = "";
    const target = document.createElement("div");
    target.className = "docx-body-flow";
    container.appendChild(target);
    // (the same paginator settings as mountPaginated, so the pages match the editor's)
    paginateHtml(html, target, {
      scale: options.scale ?? 1,
      cssPrefix: "page-",
      fragmentParagraphs: false,
      splitParagraphsInPlace: options.splitParagraphs ?? true,
      commentColumnPlacement: "margin",
      alignBaselinesToWord: false,
    });
    container.querySelector("#pagination-staging, .page-staging")?.remove();
    const pageRoot = target.querySelector<HTMLElement>("#pagination-container") ?? target;
    pageRoot.querySelectorAll("[contenteditable]").forEach((el) => el.setAttribute("contenteditable", "false"));
    const viewport = new DocumentViewport(container, { fitToWidth: options.fitToWidth, scale: options.scale });
    viewport.attach(pageRoot, false);
    const like = options.zoomLike;
    if (like && !like.closed) {
      if (like.fitsPageWidth) viewport.fitPageWidth();
      else if (like.fitsOnePage) viewport.fitOnePage();
      else viewport.setScale(like.requestedZoom);
    } else if (options.fit === "width") viewport.fitPageWidth();
    else if (options.fit === "page") viewport.fitOnePage();
    // (at its zoom a line is not as tall, to the last fraction, as where the pages were laid out)
    if (hasPageSplits(pageRoot)) syncPageSplits(pageRoot, null, { keepCaret: (move) => move(), near: () => true });
    return () => viewport.dispose();
  }

  private static resolveOptions(options: DocxEditorOptions): DocxEditor["options"] {
    return {
      cssPrefix: options.cssPrefix ?? "docx-",
      fabricateClasses: options.fabricateClasses ?? false,
      sessionDiff: options.sessionDiff ?? false,
      editable: options.editable ?? true,
      pasteFormatting: options.pasteFormatting ?? "merge",
      resolvePasteImage: options.resolvePasteImage,
      onOpenLink: options.onOpenLink,
      followLinkText: options.followLinkText ?? "Ctrl+Click to follow link",
      paginated: options.paginated ?? false,
      scale: options.scale ?? 1,
      columnWidth: options.columnWidth ?? "section",
      fitToWidth: options.fitToWidth ?? true,
      fit: options.fit,
      splitParagraphs: options.splitParagraphs ?? true,
      headerFooter: options.headerFooter ?? false,
      blockDrag: options.blockDrag ?? false,
      trackedChanges: options.trackedChanges ?? TrackedChangeMode.Accept,
      showRevisions: options.showRevisions,
      revisionAuthor: options.revisionAuthor ?? "docxodus",
      revisionIdentities: options.revisionIdentities?.map(identity => ({...identity})) ?? null,
      comments: options.comments ?? true,
      commentAuthor: options.commentAuthor ?? options.revisionAuthor ?? "Reviewer",
      typingUndo: options.typingUndo ?? "block",
      listDefaults: options.listDefaults?.map((l) => ({ ...l })),
      headlineCaseLists: options.headlineCaseLists,
      showFormattingMarks: options.showFormattingMarks,
      commentInitials: options.commentInitials ?? "",
      onEdit: options.onEdit,
      onEditFailed: options.onEditFailed,
      onMove: options.onMove,
      onStoryChange: options.onStoryChange,
      onCommentsChange: options.onCommentsChange,
      onFormatPainterChange: options.onFormatPainterChange,
      onFormattingMarksChange: options.onFormattingMarksChange,
      onPictureChange: options.onPictureChange,
      onTextBoxChange: options.onTextBoxChange,
    };
  }

  private static openSession(
    container: HTMLElement,
    bytes: Uint8Array,
    exports: DocxEditorExports,
    opts: DocxEditor["options"],
  ): DocxEditor {
    // NOT persistAnchorIds: that setting applies to every Save on the session, so it put the
    // projector's Unid bookkeeping into the bytes the USER downloads — ~6x the file size for
    // attributes no renderer reads. Only the remount's re-render needs id stability across a
    // save/re-render hop, and it asks for that per call via SaveWithAnchorIds.
    // emitMarkdownPatch off: the editor re-renders from HTML, never from markdown patches,
    // so paying a whole-document re-projection per op would be dead weight. The opening
    // projection likewise, unless the host wants the session's diffs (`sessionDiff`).
    requireRevisionIdentitySupport(exports.DocxSessionBridge, opts.revisionIdentities);
    const handle = exports.DocxSessionBridge.OpenSession(bytes, JSON.stringify({
      emitMarkdownPatch: false,
      captureInitialProjection: opts.sessionDiff === true,
      warmAnchorIndex: true,
      trackedChanges: trackedChangeWireName(opts.trackedChanges),
      revisionAuthor: opts.revisionAuthor,
      revisionIdentities: opts.revisionIdentities,
    }));
    return new DocxEditor(container, exports, handle, opts);
  }

  /** The steps every mount ends with once the body is in the DOM. */
  private finishMount(): void {
    this.applyFormattingMarks();
    this.syncRegionToBody();
    this.setupBlockDrag();
    if (this.options.comments) this.createGutter();
  }

  /**
   * The windowed mount behind {@link openAsync}: chrome first, then body units in plan order,
   * a group-aligned window per task. See {@link openAsync} for the contract.
   */
  /** The chrome render (`RenderEditorChromeHtml`) parsed, its section wrappers moved into a fresh
   *  flow `div` (`hosts`, by section index) for the units to land in. */
  private static parseChrome(chrome: string): { parsed: Document; flow: HTMLElement; hosts: Map<number, HTMLElement> } {
    const parsed = new DOMParser().parseFromString(chrome, "text/html");
    // The chrome renders an empty carrier paragraph where each section break and note reference
    // was; those are not units and go before anything lands. Everything else inside a section
    // wrapper is chrome that stays — page view puts the endnotes section in the last one.
    parsed.body.querySelectorAll<HTMLElement>(`[data-section-index] > [data-anchor="${CHROME_CARRIER_ANCHOR}"]`)
      .forEach((el) => el.remove());
    const flow = document.createElement("div");
    flow.className = "docx-body-flow";
    flow.innerHTML = parsed.body.innerHTML;
    const hosts = new Map<number, HTMLElement>();
    flow.querySelectorAll<HTMLElement>("[data-section-index]").forEach((el) =>
      hosts.set(Number(el.getAttribute("data-section-index")), el));
    return { parsed, flow, hosts };
  }

  /**
   * Puts a rendered unit's element into its section's wrapper (the one `sameHostAs` names, else
   * its unit's section by the plan), before the chrome the wrapper already holds; returns the
   * wrapper. `placed` sees each element and the unit it holds ("" when none).
   */
  private static unitPlacer(
    flow: HTMLElement, hosts: Map<number, HTMLElement>, units: readonly RenderUnit[],
    placed?: (el: HTMLElement, unit: string) => void,
  ): (el: HTMLElement, sameHostAs?: HTMLElement) => HTMLElement {
    const sectionOf = new Map(units.map((u) => [unidOf(u.id), u.section ?? 0]));
    // Each host's endnotes section, looked up once: it is chrome, fixed for the whole mount, and a
    // lookup per placed unit would scan everything already placed under the host (quadratic).
    const endnotesOf = new Map<HTMLElement, Element | null>();
    return (el, sameHostAs) => {
      // Per-block converter output carries the XHTML xmlns; a full render only has it on the
      // document root, and open()'s DOM is the contract.
      el.removeAttribute("xmlns");
      const unit = el.hasAttribute("data-anchor") ? el : el.querySelector<HTMLElement>("[data-anchor]");
      const unid = unit?.getAttribute("data-anchor") ?? "";
      const host = sameHostAs ?? hosts.get(sectionOf.get(unid) ?? 0) ?? hosts.values().next().value ?? flow;
      let endnotes = endnotesOf.get(host);
      if (endnotes === undefined) {
        endnotes = Array.from(host.children).find((c) => c.matches("section.endnotes")) ?? null;
        endnotesOf.set(host, endnotes);
      }
      // Units precede the chrome a section wrapper already holds (page view's endnotes section).
      host.insertBefore(el, endnotes);
      placed?.(el, unit ? unid : "");
      return host;
    };
  }

  /**
   * Places rendered nodes (range-render strings) in order, in one parse with a marker comment
   * after each node. One rendered node can parse into several elements: the HTML parser closes a
   * paragraph at a block-level child (page view's page-break marker div), exactly as it does for
   * the full render's string, so every element it produced lands in order in the unit's section.
   * Each node is a complete element, so the marker always lands at body level, between nodes.
   */
  private static placeRendered(
    rendered: readonly string[], place: (el: HTMLElement, sameHostAs?: HTMLElement) => HTMLElement,
  ): void {
    const body = new DOMParser().parseFromString(rendered.map((h) => h + WINDOW_NODE_MARK).join(""), "text/html").body;
    let host: HTMLElement | undefined;
    for (const node of Array.from(body.childNodes)) {
      if (node.nodeType === Node.COMMENT_NODE && (node as Comment).data === WINDOW_NODE_MARK_DATA) host = undefined;
      else if (node.nodeType === Node.ELEMENT_NODE) host = place(node as HTMLElement, host);
    }
  }

  /** The units' rendered HTML from the open and the last rebuild (see editor-unit-cache.ts). */
  private readonly unitCache = new UnitHtmlCache();

  /** What page view's last rebuild after an edit rendered (null before the first): how many body
   *  units the document has, how many were rendered again (the rest kept the HTML rendered for
   *  them before), and whether the whole document was rendered instead (`whole`: no unit cache on
   *  this engine, or it failed). With `globalThis.docxodusVerifyUnitCache === true` the rebuild
   *  also renders every unit afresh and lists the units whose kept HTML differs (`mismatched`). */
  lastPageRebuild: { units: number; rendered: number; whole: boolean; mismatched?: string[]; pages?: number } | null = null;

  /** The unit cache's render context for `profile` and the plan's notes, or null when the engine
   *  cannot give its render context key (then nothing is kept). */
  private unitCacheKey(profile: string, plan: RenderPlan): string | null {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.GetRenderContextKey !== "function") return null;
    let context: string;
    try { context = bridge.GetRenderContextKey(this.handle); } catch { return null; }
    if (!context || context.charCodeAt(0) === 0x7b /* error object */) return null;
    return `${profile}\n${context}\n${DocxEditor.notesKeyOf(plan)}`;
  }

  /** The editor profile with source anchors stamped on every unit, as the windowed mount renders. */
  private unitRenderProfile(): string {
    return JSON.stringify({ ...JSON.parse(this.editorRenderProfile()), stampAnchors: true });
  }

  /**
   * Page view's rebuild after an edit, rendered from the unit cache: the chrome again, and only the
   * units whose kept HTML may no longer hold (see editor-unit-cache.ts), assembled as the windowed
   * mount assembles the windows. `planJson` is the plan just read. Null when the engine cannot
   * (no chrome, range render or context key): the caller renders the whole document.
   */
  private renderPagedHtmlFromCache(planJson: string): string | null {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.RenderEditorChromeHtml !== "function" || typeof bridge.RenderEditorRangeHtml !== "function") return null;
    const plan = JSON.parse(planJson) as RenderPlan & { error?: string };
    if (plan.error) return null;
    const profile = this.unitRenderProfile();
    // (fabricated class names are made per render: kept units could name classes the new chrome's
    // stylesheet does not have)
    if (this.options.fabricateClasses) return null;
    const key = this.unitCacheKey(profile, plan);
    if (key === null) return null;
    this.unitCache.useContext(key);
    // (nothing kept, e.g. the first rebuild in another view: the whole render costs the same)
    if (this.unitCache.size === 0) return null;
    const chrome = timed("remount:chrome", () => bridge.RenderEditorChromeHtml!(this.handle, profile));
    if (chrome.trimStart().startsWith("{")) return null;
    const units = plan.body;
    // Renders units[start, end) as one range; the units it cannot hold, each on its own (as the
    // windowed mount does: they land after the range's nodes).
    const renderRun = (start: number, end: number): CachedUnitNode[] | null => {
      const ids = JSON.stringify(units.slice(start, end).map((u) => u.id));
      const rendered = JSON.parse(bridge.RenderEditorRangeHtml!(this.handle, ids, profile)) as string[] | { error?: string };
      if (!Array.isArray(rendered)) return null;
      const nodes = UnitHtmlCache.nodesOfRun(units, start, end, rendered);
      const held = new Set(nodes.flatMap((n) => n.tokens));
      for (let i = start; i < end; i++) {
        if (held.has(tokenOf(units[i]!))) continue;
        const el = this.renderInto(units[i]!.id);
        if (el) nodes.push(UnitHtmlCache.nodeOfUnit(units, i, el.outerHTML));
      }
      return nodes;
    };
    const nodes: CachedUnitNode[] = [];
    let rendered = 0;
    const ok = timed("remount:units", () => {
      for (const item of this.unitCache.plan(units)) {
        if (item.kind === "cached") { nodes.push(item.node); continue; }
        const run = renderRun(item.start, item.end);
        if (!run) return false;
        nodes.push(...run);
        rendered += item.end - item.start;
      }
      return true;
    });
    if (!ok) return null;
    const rebuild: NonNullable<DocxEditor["lastPageRebuild"]> = { units: units.length, rendered, whole: false };
    if ((globalThis as { docxodusVerifyUnitCache?: boolean }).docxodusVerifyUnitCache === true) {
      // Every unit afresh, in windows as the open renders them: the kept nodes must match.
      const fresh = new Map<string, string>();
      for (let start = 0; start < units.length;) {
        let end = Math.min(start + 400, units.length);
        while (end < units.length && units[end]!.group !== undefined && units[end]!.group === units[end - 1]!.group) end++;
        for (const node of renderRun(start, end) ?? []) fresh.set(node.tokens.join(" "), node.html.join(""));
        start = end;
      }
      rebuild.mismatched = nodes.filter((n) => fresh.get(n.tokens.join(" ")) !== n.html.join(""))
        .map((n) => n.tokens.join(" "));
      if (rebuild.mismatched.length > 0) console.warn("docxodus: unit cache kept HTML that differs from a fresh render", rebuild.mismatched);
    }
    this.lastPageRebuild = rebuild;
    this.unitCache.replaceAll(nodes);
    const { parsed, flow, hosts } = DocxEditor.parseChrome(chrome);
    timed("remount:place", () => DocxEditor.placeRendered(nodes.flatMap((n) => n.html), DocxEditor.unitPlacer(flow, hosts, units)));
    // As the windowed mount hands pagination the assembled document: head content, then the body.
    return parsed.head.innerHTML + flow.innerHTML;
  }

  private async mountWindowed(
    windowSize: number,
    onProgress?: (mounted: number, total: number) => void,
    onPreview?: (html: string | null) => void,
    firstWindowSize = windowSize,
  ): Promise<void> {
    const bridge = this.exports.DocxSessionBridge;
    // The full render stamps source anchor ids on every unit; the windows must too, or the DOM
    // would differ from open()'s by exactly that attribute.
    const profile = this.unitRenderProfile();
    const chrome = timed("open:chrome-render", () => bridge.RenderEditorChromeHtml!(this.handle, profile));
    if (chrome.trimStart().startsWith("{")) {
      throw new Error((JSON.parse(chrome) as { error?: string }).error ?? "chrome render failed");
    }
    let endSpan = startSpan("open:chrome-mount");
    const { parsed, flow, hosts } = DocxEditor.parseChrome(chrome);
    const styles = Array.from(parsed.querySelectorAll("style")).map((s) => s.outerHTML).join("");
    const attachNow = !this.options.paginated;
    // A flow mount wires blocks as they land — the chrome's own (footnote and endnote
    // paragraphs) now, each window's as it arrives — the way open() wires everything under
    // the flow. A paginated mount hands the paginator unwired HTML and wires the page clones
    // afterwards, exactly as open() does; wiring first would leave the paginator's
    // contenteditable="false" stamp on every band paragraph.
    const wireNow = attachNow && this.options.editable;
    if (wireNow) this.wireBlocks(flow);
    if (attachNow) {
      this.region?.detachPages();
      this.container.innerHTML = styles;
      this.readoptGutter();
      this.container.appendChild(flow);
      this.editRoot = flow;
      this.container.classList.toggle("docx-outline", !!this.outlineLayer);
      this.outlineLayer?.attach(flow);
    }

    endSpan();
    const planJson = timed("open:plan", () => this.renderPlanJson());
    // The session version the plan was read at: if nothing has committed by the end of the
    // mount, stampPlanState reuses this plan instead of asking the engine for it again (a
    // second whole-document plan, ~300 ms under WASM on a 9,500-paragraph document).
    const planVersion = bridge.GetVersion?.(this.handle) ?? null;
    const plan = JSON.parse(planJson) as RenderPlan & { error?: string };
    if (plan.error) throw new Error(plan.error);
    const units = plan.body;
    const mounted = new Set<string>();
    let previewShown = false;
    const place = DocxEditor.unitPlacer(flow, hosts, units, (el, unit) => {
      if (wireNow) {
        // wireBlocks wires a root's descendants; the node itself may be the unit.
        if (el.hasAttribute("data-anchor")) this.wireBlock(el);
        this.wireBlocks(el);
      }
      unit && mounted.add(unit);
      el.querySelectorAll("[data-anchor]").forEach((n) => mounted.add(n.getAttribute("data-anchor")!));
    });
    // The nodes as rendered, kept so page view's rebuild after an edit renders only what changed
    // (none when the engine cannot say whether a node still holds: GetRenderContextKey).
    const cacheKey = this.unitCacheKey(profile, plan);
    const cached: CachedUnitNode[] = [];
    // The windows, cut up front so a host can render the later ones ahead (PrefetchEditorRanges).
    const windows: { start: number; end: number; idsJson: string }[] = [];
    for (let start = 0; start < units.length;) {
      let end = Math.min(start + (start === 0 ? firstWindowSize : windowSize), units.length);
      // Never cut through a border box: extend to the end of the group the window stopped in.
      while (end < units.length && units[end].group !== undefined && units[end].group === units[end - 1].group) end++;
      windows.push({ start, end, idsJson: JSON.stringify(units.slice(start, end).map((u) => u.id)) });
      start = end;
    }
    for (const [index, { start: from, end, idsJson }] of windows.entries()) {
      let start = from;
      const window = units.slice(start, end);
      const rendered = JSON.parse(timed("open:window-render", () => bridge.RenderEditorRangeHtml!(this.handle, idsJson, profile))) as string[] | { error?: string };
      // (after the first window, which the page waited for alone: the host renders the rest meanwhile)
      if (index === 0 && windows.length > 1) {
        bridge.PrefetchEditorRanges?.(this.handle, JSON.stringify(windows.slice(1).map((w) => w.idsJson)), profile);
      }
      if (!Array.isArray(rendered)) throw new Error(rendered.error ?? "window render failed");
      endSpan = startSpan("open:window-place");
      DocxEditor.placeRendered(rendered, place);
      if (cacheKey !== null) cached.push(...UnitHtmlCache.nodesOfRun(units, start, end, rendered));
      // A unit the range render could not place (a box that would have straddled the window)
      // still lands, on its own, through the per-block renderer.
      for (const [i, unit] of window.entries()) {
        if (mounted.has(unidOf(unit.id))) continue;
        const el = this.renderInto(unit.id);
        if (!el) continue;
        if (cacheKey !== null) cached.push(UnitHtmlCache.nodeOfUnit(units, start + i, el.outerHTML));
        place(el);
      }
      endSpan();
      start = end;
      onProgress?.(start, units.length);
      if (onPreview && start < units.length) {
        // (once: the first window is the preview; the rest is laid out with the whole)
        const preview = onPreview;
        onPreview = undefined;
        previewShown = true;
        if (attachNow) {
          // (the section geometry for what has landed; attached again for the whole at the end)
          this.viewport.attach(flow, true);
          preview(null);
        } else timed("open:preview", () => preview(parsed.head.innerHTML + previewFlowHtml(flow)));
      }
      if (start < units.length) await yieldToEventLoop();
    }

    if (cacheKey !== null) {
      this.unitCache.useContext(cacheKey);
      this.unitCache.replaceAll(cached);
    } else this.unitCache.clear();

    if (attachNow) {
      const unchanged = planVersion !== null && bridge.GetVersion?.(this.handle) === planVersion;
      this.stampPlanState(unchanged ? planJson : undefined);
      if (this.region) this.dockBands(flow);
      this.viewport.attach(flow, true);
    } else {
      // (with a preview showing, the host's last progress word paints before the layout holds the page)
      if (previewShown) await yieldToEventLoop();
      // Pagination is a one-shot flow over the whole document: hand it the assembled document
      // the way open() hands it the full render — head content (the meta tags, the title and
      // the stylesheet, which the paginator keeps in the flow) followed by the body.
      const whole = timed("open:assemble-html", () => parsed.head.innerHTML + flow.innerHTML);
      // (the plan read at the start, when nothing has committed since: not a second whole-document plan)
      const unchanged = planVersion !== null && bridge.GetVersion?.(this.handle) === planVersion;
      timed("open:mount-paginated", () => this.mountPaginated(whole, unchanged ? planJson : undefined));
    }
  }

  /**
   * Open a fresh, blank document (a "New document" — single empty paragraph, Normal style,
   * US-Letter section) and wire up editing. The seed bytes come from the WASM bridge so the
   * result opens cleanly in Word too.
   */
  static openBlank(
    container: HTMLElement,
    exports: DocxEditorExports,
    options: DocxEditorOptions = {},
  ): DocxEditor {
    return DocxEditor.open(container, exports.DocxSessionBridge.CreateBlankDocx(), exports, options);
  }

  /** Lossless DOCX bytes reflecting all edits, the typing still in the focused block included (`commitTyping`). */
  save(): Uint8Array {
    this.assertOpen();
    this.commitTyping();
    return this.exports.DocxSessionBridge.Save(this.handle);
  }

  /**
   * Commit the typing still in the focused block, as an undo step of its own, keeping the caret
   * where it is. A block commits its typing when it loses focus (with `typingUndo: "word"` also
   * as a word ends or typing pauses), so a save made while the caret stays in the block (Ctrl+S,
   * a host's save on close or an autosave) would otherwise leave out what was typed last.
   * Nothing happens when no block has focus or nothing was typed.
   */
  commitTyping(): void {
    if (this.closed) return;
    if (this.typingPause !== null) clearTimeout(this.typingPause);
    this.typingPause = null;
    const el = this.activeBlock;
    if (!el || !el.isConnected || !el.contains(el.ownerDocument.activeElement)) return;
    this.commitTypingStep(el);
  }

  /** Monotonic committed document version, when supported by the loaded engine. */
  get version(): number | null {
    this.assertOpen();
    const value = this.exports.DocxSessionBridge.GetVersion?.(this.handle);
    return value ? (JSON.parse(value) as { version: number }).version : null;
  }

  /** Release the underlying WASM session. The editor is unusable afterward. */
  close(): void {
    if (this.closed) return;
    this.setPainter("off");
    this.closed = true;
    if (this.typingPause !== null) clearTimeout(this.typingPause);
    this.unwatchLineNumbers();
    this.unwatchPageFit();
    this.container.removeEventListener("copy", this.onCopy);
    this.container.removeEventListener("cut", this.onCut);
    this.container.removeEventListener("paste", this.onPaste);
    if (typeof document !== "undefined") {
      document.removeEventListener("selectionchange", this.onSelectionChange);
      document.removeEventListener("focusout", this.onFocusLeaving, true);
      document.removeEventListener("copy", this.onCopy);
      document.removeEventListener("cut", this.onCut);
      document.removeEventListener("mousedown", this.onMouseDown, true);
      document.removeEventListener("click", this.onLinkClick, true);
      document.removeEventListener("mouseover", this.onLinkHover, true);
      document.removeEventListener("mouseout", this.onLinkLeave, true);
      this.onLinkLeave();
      document.removeEventListener("mousemove", this.onMouseMove, true);
      document.removeEventListener("mousemove", this.onTableHover, true);
      document.removeEventListener("mouseup", this.onMouseUp, true);
      document.removeEventListener("keydown", this.onPictureKey, true);
      document.removeEventListener("keydown", this.onTextBoxKey, true);
    }
    this.pictureOverlay?.destroy();
    this.boxOverlay?.destroy();
    this.boxOverlay = null;
    this.pictureOverlay = null;
    clearTimeout(this.hoverTimer);
    this.tableHandle?.destroy();
    this.tableHandle = null;
    this.selectedPictureId = null;
    this.clearDragSelection();
    this.clearFindMatches();
    this.teardownBlockDrag();
    this.gutter?.dispose();
    this.gutter = null;
    try {
      this.region?.detachPages();
    } finally {
      // Detaching runs the host's story callback; whatever it throws, the editor lets go of what it holds.
      this.viewport.dispose();
      this.keepFieldTextsNow();
      this.fieldTextKeeper?.disconnect();
      this.fieldTexts.release();
      this.exports.DocxSessionBridge.CloseSession(this.handle);
    }
  }

  /**
   * Switch between continuous and paginated rendering WITHOUT losing edits. Re-renders from the
   * LIVE session, so every committed edit (and the undo/redo history) survives the toggle — unlike
   * re-opening the original bytes, which silently discards session edits. No-op if already `value`.
   */
  setPaginated(value: boolean): void {
    this.assertOpen();
    if (this.outlineLayer) {
      // (a view of its own: Page or Continuous view closes it)
      this.outlineWasPaginated = value;
      this.setOutlineView(false);
      return;
    }
    if (this.options.paginated === value) return;
    // The view renders again from the session: the typing still in the focused block goes in
    // first, or it is lost (the View tab's buttons keep the focus in the document).
    this.commitTyping();
    this.options.paginated = value;
    this.remount();
  }

  /** Whether page view lets a paragraph run on across pages (the `splitParagraphs` option). A host that has to print
   *  the page view's own pages turns it off for that: a printer's page takes nothing from the one before it. */
  setSplitParagraphs(value: boolean): void {
    this.assertOpen();
    if (this.options.splitParagraphs === value) return;
    if (this.options.paginated) this.commitTyping();
    this.options.splitParagraphs = value;
    if (this.options.paginated) this.remount();
  }

  /** The editor's current DOM (for inspection/tests). */
  get root(): HTMLElement {
    return this.container;
  }

  /**
   * Move a fully rendered candidate into the host's stable public surface.
   * Internal editor chrome that binds directly to the container is recreated there;
   * document blocks and their listeners move with the DOM nodes.
   */
  adoptContainer(container: HTMLElement): void {
    this.assertOpen();
    if (container === this.container) return;
    this.teardownBlockDrag();
    this.gutter?.dispose();
    this.gutter = null;
    const previous = this.container;
    previous.removeEventListener("copy", this.onCopy);
    previous.removeEventListener("cut", this.onCut);
    previous.removeEventListener("paste", this.onPaste);
    // Disconnecting drops the records of what landed in the old container this task, so what moves is kept here.
    this.fieldTextKeeper?.disconnect();
    container.replaceChildren(...Array.from(previous.childNodes));
    this.fieldTexts.keepIn(container);
    this.container = container;
    this.fieldTextKeeper?.observe(container, FIELD_TEXT_KEEPER_SCOPE);
    container.addEventListener("copy", this.onCopy);
    container.addEventListener("cut", this.onCut);
    container.addEventListener("paste", this.onPaste);
    this.viewport.adoptHost(container);
    previous.classList.remove("docx-show-marks");
    this.applyFormattingMarks();
    this.setupBlockDrag();
    if (this.options.comments) this.createGutter();
  }

  /**
   * The zoom the viewport is currently applying (1 = 100%). Below 1 the page is wider than the
   * host and has been scaled to fit rather than reflowed — the honest thing to show a user who
   * is wondering why a phone shows the whole page.
   */
  get zoom(): number {
    return this.viewport.scale;
  }

  /**
   * The live `DocxSession` handle backing this editor — the model of record.
   *
   * Surfaced because chrome around the editor (the anchor rail) reports it as engine
   * state, and reaching into the private field from a host page only worked because
   * the bundle erases TypeScript's visibility.
   */
  get sessionHandle(): number {
    return this.handle;
  }

  /**
   * Repaint from the live session after it was mutated OUTSIDE the editor's own
   * commands — a host driving {@link sessionHandle} directly (an agent pipeline,
   * `raw.replaceXml`, a batch import). Continuous mode patches incrementally from
   * the render plan (a Unid-preserving single-block mutation repaints just that
   * block); paginated mode — or anything the reconciler cannot prove — remounts.
   * The editor cannot observe external mutations, so the host owns calling this
   * once per mutation batch.
   */
  refresh(): void {
    this.assertOpen();
    this.reconcile();
  }

  /** Move one top-level body block relative to another and repaint from the live session. */
  moveBlock(
    sourceAnchorId: string,
    targetAnchorId: string,
    position: "before" | "after",
  ): boolean {
    this.assertOpen();
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.MoveBlock !== "function") return false;
    const res = this.parseEdit(
      bridge.MoveBlock(this.handle, sourceAnchorId, targetAnchorId, position),
    );
    if (!res.success) {
      // The engine's message names an OOXML construct ("a section-break paragraph"); the live
      // region is read aloud, so announce the outcome and keep the raw reason for debugging.
      this.lastMoveError = res.error?.message ?? null;
      this.announceBlockMove("This block cannot be moved there.");
      return false;
    }
    if (
      (res.created?.length ?? 0) === 0 &&
      (res.modified?.length ?? 0) === 0 &&
      (res.removed?.length ?? 0) === 0
    ) {
      this.announceBlockMove("The block is already in that position.");
      return true;
    }

    // A tracked move creates the moved block; any other created block is a paragraph a table needed.
    const tracked = this.options.trackedChanges === TrackedChangeMode.RenderInline;
    const destination = (tracked && res.created?.[0]) || res.modified?.[0];
    // Both modes reconcile. A direct move relocates the existing element, so the reconciler moves
    // the exact DOM node it already has. Review rendering additionally rewrites the SOURCE in
    // place — it becomes the move-from half — and that is visible to the diff because the plan
    // signs every unit with a content hash, so the source diffs as an in-place substitution.
    // This used to remount, which on a real charter is seconds for a one-block change.
    this.reconcile();

    const moved = destination
      ? this.bodyUnitNodes().find((el) => el.getAttribute("data-anchor") === destination.unid)
      : null;
    if (moved) {
      moved.classList.add("docx-block-move-flash");
      moved.addEventListener("animationend", () => moved.classList.remove("docx-block-move-flash"), {
        once: true,
      });
      const focusTarget = EDITABLE_TAGS.has(moved.tagName)
        ? moved
        : moved.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]');
      if (focusTarget) {
        this.activeBlock = focusTarget;
        focusTarget.focus({ preventScroll: true });
      }
    }
    this.options.onMove?.({
      sourceAnchorId,
      destinationAnchorId: destination?.id ?? sourceAnchorId,
    });
    this.announceBlockMove("Block moved.");
    return true;
  }

  /** Resolve any rendered descendant to its top-level body move unit (tables stay whole). */
  private blockUnitOf(target: EventTarget | Node | null): HTMLElement | null {
    const node = target instanceof Node ? target : null;
    const el = node?.nodeType === Node.ELEMENT_NODE
      ? node as HTMLElement
      : node?.parentElement;
    if (!el || !this.editRoot.contains(el)) return null;
    // Climb rather than scan: this runs on every pointer move over the document, and listing
    // every anchored node to find the one containing the pointer is linear in the document.
    let unit: HTMLElement | null = null;
    for (
      let candidate = el.closest<HTMLElement>("[data-anchor]");
      candidate && this.editRoot.contains(candidate);
      candidate = candidate.parentElement?.closest<HTMLElement>("[data-anchor]") ?? null
    ) {
      unit = candidate;
    }
    if (!unit || unit.closest("section.footnotes, section.endnotes")) return null;
    return unit;
  }

  private isMovableBlockUnit(unit: HTMLElement | null): unit is HTMLElement {
    if (!unit || !this.anchorIdOf(unit)) return false;
    // A source representation of an existing tracked move/deletion is evidence, not a new
    // editable block. Its accepted counterpart remains draggable.
    if (unit.matches("[class$='row-del'], [class*='row-del ']") ||
        unit.querySelector("tr[class$='row-del'], tr[class*='row-del '], del[class$='move-from'], del[class*='move-from ']")
    ) return false;
    return unit.tagName === "TABLE" || EDITABLE_TAGS.has(unit.tagName);
  }

  private currentBlockDragSource(): HTMLElement | null {
    if (this.isMovableBlockUnit(this.blockDragSource) && this.blockDragSource.isConnected)
      return this.blockDragSource;
    const fromActive = this.blockUnitOf(this.activeBlock);
    if (this.isMovableBlockUnit(fromActive)) {
      this.blockDragSource = fromActive;
      return fromActive;
    }
    return null;
  }

  /**
   * The rectangle the floating handle may occupy: the window, narrowed by every ancestor that
   * clips its overflow.
   *
   * The handle is `position: fixed`, so it is placed in viewport coordinates and no ancestor's
   * overflow clips it for us. But the editor is routinely mounted inside a bounded scroller —
   * the ribbon puts its surface in one, inside a clipped card — and a block scrolled out of that
   * scroller has to take its handle with it rather than leave it parked over the host's chrome.
   *
   * Gated on the computed `overflow` rather than on whether an element scrolls right now, so the
   * answer does not depend on how much content happens to be loaded.
   */
  private blockHandleClipRect(): { top: number; right: number; bottom: number; left: number } {
    const view = this.container.ownerDocument.defaultView;
    const clip = {
      top: 0,
      left: 0,
      right: view?.innerWidth ?? Number.MAX_SAFE_INTEGER,
      bottom: view?.innerHeight ?? Number.MAX_SAFE_INTEGER,
    };
    for (let el: HTMLElement | null = this.editRoot; el; el = el.parentElement) {
      const style = view?.getComputedStyle(el);
      if (!style || (style.overflowX === "visible" && style.overflowY === "visible")) continue;
      const box = el.getBoundingClientRect();
      if (style.overflowY !== "visible") {
        clip.top = Math.max(clip.top, box.top);
        clip.bottom = Math.min(clip.bottom, box.bottom);
      }
      if (style.overflowX !== "visible") {
        clip.left = Math.max(clip.left, box.left);
        clip.right = Math.min(clip.right, box.right);
      }
    }
    return clip;
  }

  private showBlockHandle(unit: HTMLElement): void {
    const handle = this.blockDragHandle;
    if (!handle || !this.isMovableBlockUnit(unit)) return;
    const changed = unit !== this.blockDragSource;
    this.blockDragSource = unit;
    this.blockHandleWanted = true;
    // A block the engine will not move anywhere — one owning a section break, or already carrying
    // revision markup a tracked move would have to re-wrap — gets no handle rather than a handle
    // that always fails. Asking costs an engine round trip, so hovering only ever CONSUMES a
    // cached answer and schedules the ask for idle time; the drag start and the menu ask for
    // real. Merely moving the pointer across the document must not run document-scale work.
    const known = this.blockMoveTargetsFor(unit, { cachedOnly: true });
    if (known?.size === 0) {
      handle.style.display = "none";
      return;
    }
    if (changed && known === undefined) this.prefetchBlockMoveTargets(unit);
    const rect = unit.getBoundingClientRect();
    // The handle belongs to the editor's viewport, not the window's. A block scrolled out of that
    // viewport gets no handle at all: clamping one back into view would leave a grip sitting next
    // to a block that is not there — and clamping to the WINDOW, as this used to, parked it on
    // whatever chrome the host draws above the editor.
    const clip = this.blockHandleClipRect();
    if (
      rect.bottom <= clip.top || rect.top >= clip.bottom
      || rect.right <= clip.left || rect.left >= clip.right
    ) {
      // A gesture in flight owns the handle: it is the drag's own source element, and an open
      // move menu is anchored to it and hands focus back to it on Escape. Withdrawing it
      // mid-gesture is the same mistake as leaving it behind — mirror `hideBlockHandle`'s guard
      // and leave it where the gesture put it.
      if (!this.blockDragging && this.blockMoveMenu?.style.display !== "block")
        handle.style.display = "none";
      return;
    }
    handle.style.display = "flex";
    // A block only partly in view keeps its handle, pulled to the edge it is disappearing past.
    const top = rect.top
      + (unit.tagName === "TABLE" ? 6 : Math.max(0, (rect.height - BLOCK_HANDLE_HEIGHT) / 2));
    // A list item's number hangs left of its paragraph's box: the handle goes left of the number, which a click puts the
    // caret beside (#1928), rather than over it, where a click on the number opened the move menu (issue #1940). A hidden
    // number (w:vanish) is drawn with no height and moves nothing.
    const number = listMarkerOf(unit)?.getBoundingClientRect();
    const left = number && number.width > 0 && number.height > 0 ? Math.min(rect.left, number.left) : rect.left;
    handle.style.left = `${clampToRange(
      left - (BLOCK_HANDLE_WIDTH + BLOCK_HANDLE_GAP),
      clip.left,
      clip.right - BLOCK_HANDLE_WIDTH,
    )}px`;
    handle.style.top = `${clampToRange(top, clip.top, clip.bottom - BLOCK_HANDLE_HEIGHT)}px`;
    const preview = blockPreviewText(unit);
    handle.setAttribute("aria-label", preview ? `Move block: ${preview}` : "Move block");
  }

  private hideBlockHandle(): void {
    if (this.blockDragging || this.blockMoveMenu?.style.display === "block") return;
    this.blockHandleWanted = false;
    if (this.blockDragHandle) this.blockDragHandle.style.display = "none";
  }

  private positionBlockHandle(): void {
    const source = this.currentBlockDragSource();
    if (source && this.blockHandleWanted) this.showBlockHandle(source);
  }

  /** Draw the drop line on `zone`'s requested edge, or take it away when there is no target. */
  private paintDropIndicator(data: Record<string | symbol, unknown>): void {
    const indicator = this.blockDropIndicator;
    const zone = data.zone as BlockDropZone | undefined;
    if (!indicator) return;
    if (!zone) {
      this.hideDropIndicator();
      return;
    }
    const y = Math.round(this.dropEdgeY(zone, data.position === "after" ? "after" : "before")
      + this.dropZoneShift()) - 1;
    // Position before revealing, so the entry fade never plays at a stale spot.
    indicator.style.transform = `translate3d(${Math.round(zone.left)}px, ${y}px, 0)`;
    indicator.style.width = `${Math.max(24, Math.round(zone.width))}px`;
    indicator.style.display = "block";
  }

  /**
   * Where to draw the line for an insertion on `position` of `zone` — the MIDDLE of the gap to
   * the neighbour on that side, not the zone's own border-box edge. A paragraph's `w:spacing`
   * becomes a CSS margin, which sits outside the box, so drawing on the edge underlines the
   * block's last line instead of reading as a gap between two blocks. Falls back to the raw edge
   * at the ends of the flow, and degrades to the same value when blocks are contiguous.
   */
  private dropEdgeY(zone: BlockDropZone, position: "before" | "after"): number {
    const neighbour = this.dropZones[zone.index + (position === "after" ? 1 : -1)];
    // At the ends of the flow there is nothing to bisect against, so half the block's own
    // margin stands in for half the gap — the same position, one contributor instead of two.
    if (!neighbour) {
      return position === "after"
        ? zone.bottom + zone.marginAfter / 2
        : zone.top - zone.marginBefore / 2;
    }
    return position === "after"
      ? (zone.bottom + neighbour.top) / 2
      : (neighbour.bottom + zone.top) / 2;
  }

  private hideDropIndicator(): void {
    if (this.blockDropIndicator) this.blockDropIndicator.style.display = "none";
  }

  private announceBlockMove(message: string): void {
    const live = this.blockMoveLive;
    if (!live) return;
    live.textContent = "";
    this.container.ownerDocument.defaultView?.setTimeout(() => { live.textContent = message; }, 0);
  }

  /**
   * Ask the engine which anchors the current source may move next to. One call per drag source,
   * so the UI offers only drops MoveBlock will accept — a document with section breaks is
   * partitioned into regions, and drawing an indicator across one only to fail the drop was the
   * behaviour this replaces. Null (no bridge support) keeps the previous offer-everything path.
   */
  private refreshBlockMoveTargets(source: HTMLElement | null): void {
    this.blockMoveTargets = source ? this.blockMoveTargetsFor(source) ?? null : null;
  }

  /**
   * This block's legal destinations, from the memo when it is there. Returns `undefined` — not
   * `null` — for "not asked yet", so a caller can tell an unknown answer from the engine's
   * "no bridge support, offer everything" one.
   */
  private blockMoveTargetsFor(
    source: HTMLElement,
    options: { cachedOnly?: boolean } = {},
  ): Map<string, { before: boolean; after: boolean }> | null | undefined {
    const bridge = this.exports.DocxSessionBridge;
    const sourceId = this.anchorIdOf(source);
    if (!sourceId || typeof bridge.ValidMoveTargets !== "function") return null;
    if (this.blockMoveTargetCache.has(sourceId)) return this.blockMoveTargetCache.get(sourceId);
    if (options.cachedOnly) return undefined;

    let targets: Map<string, { before: boolean; after: boolean }> | null;
    try {
      const parsed = JSON.parse(bridge.ValidMoveTargets(this.handle, sourceId)) as Array<
        { anchorId: string; before: boolean; after: boolean }
      >;
      targets = new Map(parsed.map((t) => [t.anchorId, { before: t.before, after: t.after }]));
    } catch {
      targets = null;
    }
    this.blockMoveTargetCache.set(sourceId, targets);
    return targets;
  }

  /**
   * Ask for the hovered block's destinations off the interaction path, and hide the handle if
   * the answer comes back empty and that block is still the one under the pointer. The handle
   * therefore appears immediately on hover and withdraws a beat later on the rare immovable
   * block, instead of every hover paying for the query up front.
   */
  private prefetchBlockMoveTargets(source: HTMLElement): void {
    const view = this.container.ownerDocument.defaultView;
    if (!view) return;
    this.blockMoveTargetPrefetch?.();
    const run = (): void => {
      this.blockMoveTargetPrefetch = null;
      // The pointer has moved on (or the DOM was repainted) — the answer is no longer wanted.
      if (this.closed || !source.isConnected || this.blockDragSource !== source) return;
      if (this.blockMoveTargetsFor(source)?.size === 0 && this.blockDragHandle)
        this.blockDragHandle.style.display = "none";
    };
    const idle = (view as unknown as {
      requestIdleCallback?: (cb: () => void, opts?: { timeout: number }) => number;
      cancelIdleCallback?: (id: number) => void;
    });
    if (idle.requestIdleCallback && idle.cancelIdleCallback) {
      const id = idle.requestIdleCallback(run, { timeout: 500 });
      this.blockMoveTargetPrefetch = () => idle.cancelIdleCallback!(id);
    } else {
      const id = view.setTimeout(run, 0);
      this.blockMoveTargetPrefetch = () => view.clearTimeout(id);
    }
  }

  /**
   * Whether `unit` is a legal destination for the current drag source — for a SPECIFIC side when
   * one is given. A cross-block range or a section break between the blocks can make one side
   * legal and the other not, so "this target is reachable" is not enough to pick a position.
   */
  private isValidMoveTarget(unit: HTMLElement, position?: "before" | "after"): boolean {
    if (!this.blockMoveTargets) return true; // no bridge support: engine stays the only gate
    const id = this.anchorIdOf(unit);
    const sides = id ? this.blockMoveTargets.get(id) : undefined;
    if (!sides) return false;
    return position ? sides[position] : sides.before || sides.after;
  }

  /** Measure every movable block once, at drag start. See `BlockDropZone`. */
  private captureDropZones(): void {
    const view = this.container.ownerDocument.defaultView;
    this.dropZoneScroller = this.scrollContainer();
    this.dropZoneOrigin = this.scrollOffsetSum();
    this.dropZones = [];
    const boxes: HTMLElement[] = [];
    for (const unit of this.bodyUnitNodes()) {
      const anchorId = this.isMovableBlockUnit(unit) ? this.anchorIdOf(unit) : null;
      if (!anchorId) continue;
      const box = this.unitWrapperOf(unit);
      const rect = box.getBoundingClientRect();
      boxes.push(box);
      this.dropZones.push({
        unit, anchorId, index: this.dropZones.length,
        top: rect.top, bottom: rect.bottom, left: rect.left, width: rect.width,
        marginBefore: 0, marginAfter: 0,
      });
    }
    // Only the flow's two ends ever consult a margin, so only they are worth a style read.
    const ends = new Set([0, this.dropZones.length - 1].filter((i) => i >= 0 && i < boxes.length));
    for (const i of ends) {
      const style = view?.getComputedStyle(boxes[i]);
      this.dropZones[i].marginBefore = parseFloat(style?.marginTop ?? "0") || 0;
      this.dropZones[i].marginAfter = parseFloat(style?.marginBottom ?? "0") || 0;
    }
  }

  private scrollOffsetSum(): number {
    const view = this.container.ownerDocument.defaultView;
    return (view?.scrollY ?? 0) + (this.dropZoneScroller?.scrollTop ?? 0);
  }

  /** How far the measured boxes have travelled since capture, from scrolling (drag autoscroll). */
  private dropZoneShift(): number {
    return this.dropZoneOrigin - this.scrollOffsetSum();
  }

  /**
   * Where a drop at `clientY` lands, or null when nothing there is legal.
   *
   * Resolution is by VERTICAL GEOMETRY over the measured blocks, not by which element the pointer
   * is over: the drag handle floats in the page margin, so a drag straight down the gutter — the
   * natural gesture — never crosses a paragraph box, and element hit testing gave those drags no
   * indicator and no drop at all. The nearest block by vertical distance is the target; the half
   * the pointer is in picks the side, snapped to the other side when only that one is legal
   * (a section break or a cross-block range usually makes exactly one side illegal). When neither
   * side is legal — the pointer is in a region this block cannot reach — there is no drop, and
   * nothing is drawn.
   */
  private resolveDropAt(clientY: number): { zone: BlockDropZone; position: "before" | "after" } | null {
    const y = clientY - this.dropZoneShift();
    let best: BlockDropZone | null = null;
    let bestGap = Infinity;
    for (const zone of this.dropZones) {
      const gap = y < zone.top ? zone.top - y : y > zone.bottom ? y - zone.bottom : 0;
      if (gap < bestGap) {
        best = zone;
        bestGap = gap;
      }
      if (gap === 0) break; // inside this block; zones are in document order and never overlap
    }
    if (!best || best.unit === this.blockDragSource) return null;
    const preferred = y < (best.top + best.bottom) / 2 ? "before" : "after";
    if (this.isValidMoveTarget(best.unit, preferred)) return { zone: best, position: preferred };
    const other = preferred === "before" ? "after" : "before";
    return this.isValidMoveTarget(best.unit, other) ? { zone: best, position: other } : null;
  }

  private closeBlockMoveMenu(restoreFocus = false): void {
    if (!this.blockMoveMenu || !this.blockDragHandle) return;
    this.blockMoveMenu.style.display = "none";
    this.blockDragHandle.setAttribute("aria-expanded", "false");
    this.blockDragHandle.setAttribute("aria-pressed", "false");
    if (restoreFocus) this.blockDragHandle.focus({ preventScroll: true });
  }

  private openBlockMoveMenu(): void {
    const menu = this.blockMoveMenu;
    const handle = this.blockDragHandle;
    const source = this.currentBlockDragSource();
    if (!menu || !handle || !source) return;
    this.refreshBlockMoveTargets(source);
    menu.querySelectorAll<HTMLButtonElement>("button[data-move]").forEach((button) => {
      button.disabled = !this.blockMoveDestination(source, button.dataset.move ?? "");
    });
    const rect = handle.getBoundingClientRect();
    menu.style.display = "block";
    menu.style.left = `${Math.max(4, rect.right + 6)}px`;
    menu.style.top = `${Math.max(4, rect.top)}px`;
    handle.setAttribute("aria-expanded", "true");
    handle.setAttribute("aria-pressed", "true");
    menu.querySelector<HTMLButtonElement>("button:not(:disabled)")?.focus({ preventScroll: true });
  }

  /**
   * Resolve a move-menu action to the block it should land against, considering only destinations
   * the engine accepts. "Top"/"bottom" therefore mean the ends of the source's own movable region
   * — on a document with section breaks that is the section, not the document, which is what makes
   * the commands work at all there instead of always failing.
   */
  private blockMoveDestination(
    source: HTMLElement,
    action: string,
  ): { target: HTMLElement; position: "before" | "after" } | null {
    const units = this.bodyUnitNodes().filter((el) => this.isMovableBlockUnit(el));
    const index = units.indexOf(source);
    if (index < 0) return null;

    // Only pairs the engine accepts: a target can be reachable on one side and refused on the
    // other, so the SIDE is part of what makes a candidate valid.
    const position: "before" | "after" = action === "up" || action === "top" ? "before" : "after";
    const side = position === "before" ? units.slice(0, index) : units.slice(index + 1);
    const candidates = side.filter((el) => this.isValidMoveTarget(el, position));
    if (candidates.length === 0) return null;

    if (action === "up") return { target: candidates[candidates.length - 1], position };
    if (action === "down") return { target: candidates[0], position };
    if (action === "top") return { target: candidates[0], position };
    if (action === "bottom") return { target: candidates[candidates.length - 1], position };
    return null;
  }

  private runBlockMoveMenuAction(action: string): void {
    const source = this.currentBlockDragSource();
    if (!source) return;
    const destination = this.blockMoveDestination(source, action);
    this.closeBlockMoveMenu();
    if (!destination) return;
    const sourceId = this.anchorIdOf(source);
    const targetId = this.anchorIdOf(destination.target);
    if (sourceId && targetId) this.moveBlock(sourceId, targetId, destination.position);
  }

  /** The nearest ancestor that actually scrolls the document flow, for drag autoscroll. */
  private scrollContainer(): HTMLElement | null {
    const view = this.container.ownerDocument.defaultView;
    for (let el: HTMLElement | null = this.editRoot; el; el = el.parentElement) {
      const overflowY = view?.getComputedStyle(el).overflowY ?? "visible";
      if ((overflowY === "auto" || overflowY === "scroll") && el.scrollHeight > el.clientHeight)
        return el;
    }
    return null;
  }

  /** Mount one floating handle; PDD owns pointer dragging while the menu owns keyboard moves. */
  private setupBlockDrag(): void {
    // (Outline View moves paragraphs with its own symbols and keys: the handle would cover them)
    if (!this.options.blockDrag || this.options.paginated || this.outlineLayer || this.closed || this.blockDragHandle)
      return;
    const doc = this.container.ownerDocument;
    ensureBlockDragStyles(doc);

    const handle = doc.createElement("div");
    handle.className = "docx-block-handle";
    handle.textContent = "⠿";
    handle.tabIndex = 0;
    handle.setAttribute("role", "button");
    handle.setAttribute("contenteditable", "false");
    handle.setAttribute("aria-haspopup", "menu");
    handle.setAttribute("aria-expanded", "false");
    handle.setAttribute("aria-pressed", "false");

    const indicator = doc.createElement("div");
    indicator.className = "docx-block-drop-indicator";
    const menu = doc.createElement("div");
    menu.className = "docx-block-move-menu";
    menu.setAttribute("role", "menu");
    menu.innerHTML = `
      <button type="button" role="menuitem" data-move="up">Move up</button>
      <button type="button" role="menuitem" data-move="down">Move down</button>
      <button type="button" role="menuitem" data-move="top">Move to top</button>
      <button type="button" role="menuitem" data-move="bottom">Move to bottom</button>`;
    const live = doc.createElement("div");
    live.className = "docx-block-live-region";
    live.setAttribute("role", "status");
    live.setAttribute("aria-live", "polite");
    this.container.append(handle, indicator, menu, live);
    this.blockDragHandle = handle;
    this.blockDropIndicator = indicator;
    this.blockMoveMenu = menu;
    this.blockMoveLive = live;

    const onPointerMove = (event: PointerEvent): void => {
      // Keep the floating draggable stationary between pointerdown and native dragstart.
      // Repositioning it under the pointer during the browser's drag threshold cancels
      // drag initiation before PDD can receive dragstart.
      if (this.blockDragging || this.blockDragPointerDown) return;
      const unit = this.blockUnitOf(event.target);
      if (this.isMovableBlockUnit(unit)) this.showBlockHandle(unit);
    };
    const onFocusIn = (event: FocusEvent): void => {
      const unit = this.blockUnitOf(event.target);
      if (this.isMovableBlockUnit(unit)) this.showBlockHandle(unit);
    };
    const onPointerLeave = (event: PointerEvent): void => {
      const next = event.relatedTarget instanceof Node ? event.relatedTarget : null;
      if (next && (handle.contains(next) || menu.contains(next))) return;
      this.hideBlockHandle();
    };
    const onViewportChange = (): void => this.positionBlockHandle();
    this.container.addEventListener("pointermove", onPointerMove);
    this.container.addEventListener("focusin", onFocusIn);
    this.container.addEventListener("pointerleave", onPointerLeave);
    doc.addEventListener("scroll", onViewportChange, true);
    doc.defaultView?.addEventListener("resize", onViewportChange);
    this.blockDragCleanup.push(
      () => this.container.removeEventListener("pointermove", onPointerMove),
      () => this.container.removeEventListener("focusin", onFocusIn),
      () => this.container.removeEventListener("pointerleave", onPointerLeave),
      () => doc.removeEventListener("scroll", onViewportChange, true),
      () => doc.defaultView?.removeEventListener("resize", onViewportChange),
    );

    const onHandleClick = (): void => {
      if (menu.style.display === "block") this.closeBlockMoveMenu();
      else this.openBlockMoveMenu();
    };
    const onHandlePointerDown = (): void => { this.blockDragPointerDown = true; };
    const onPointerUp = (): void => { this.blockDragPointerDown = false; };
    const onHandleKeydown = (event: KeyboardEvent): void => {
      if (event.key !== "Enter" && event.key !== " ") return;
      event.preventDefault();
      onHandleClick();
    };
    const onMenuClick = (event: MouseEvent): void => {
      const button = (event.target as Element | null)?.closest<HTMLButtonElement>("button[data-move]");
      if (button && !button.disabled) this.runBlockMoveMenuAction(button.dataset.move ?? "");
    };
    const onMenuKeydown = (event: KeyboardEvent): void => {
      if (event.key === "Escape") { event.preventDefault(); this.closeBlockMoveMenu(true); }
    };
    // A click anywhere else, or Escape wherever the focus is, closes the menu, as menus do.
    const onOutsidePointerDown = (event: PointerEvent): void => {
      if (menu.style.display !== "block") return;
      const target = event.target as Node | null;
      if (target && (menu.contains(target) || handle.contains(target))) return;
      this.closeBlockMoveMenu();
    };
    const onDocumentKeydown = (event: KeyboardEvent): void => {
      if (event.key === "Escape" && menu.style.display === "block") this.closeBlockMoveMenu();
    };
    doc.addEventListener("pointerdown", onOutsidePointerDown, true);
    doc.addEventListener("keydown", onDocumentKeydown, true);
    this.blockDragCleanup.push(
      () => doc.removeEventListener("pointerdown", onOutsidePointerDown, true),
      () => doc.removeEventListener("keydown", onDocumentKeydown, true),
    );
    handle.addEventListener("click", onHandleClick);
    handle.addEventListener("pointerdown", onHandlePointerDown);
    handle.addEventListener("keydown", onHandleKeydown);
    menu.addEventListener("click", onMenuClick);
    menu.addEventListener("keydown", onMenuKeydown);
    doc.addEventListener("pointerup", onPointerUp, true);
    doc.addEventListener("pointercancel", onPointerUp, true);
    this.blockDragCleanup.push(
      () => handle.removeEventListener("click", onHandleClick),
      () => handle.removeEventListener("pointerdown", onHandlePointerDown),
      () => handle.removeEventListener("keydown", onHandleKeydown),
      () => menu.removeEventListener("click", onMenuClick),
      () => menu.removeEventListener("keydown", onMenuKeydown),
      () => doc.removeEventListener("pointerup", onPointerUp, true),
      () => doc.removeEventListener("pointercancel", onPointerUp, true),
    );

    this.blockDragCleanup.push(draggable({
      element: handle,
      canDrag: () => !!this.currentBlockDragSource(),
      getInitialData: () => {
        const source = this.currentBlockDragSource();
        return { type: BLOCK_DRAG_TYPE, sourceAnchorId: source ? this.anchorIdOf(source) : undefined };
      },
      // The browser would otherwise ghost the 26px grip, which says nothing about what is moving.
      onGenerateDragPreview: ({ nativeSetDragImage }) => {
        const source = this.currentBlockDragSource();
        setCustomNativeDragPreview({
          nativeSetDragImage,
          getOffset: pointerOutsideOfPreview({ x: "14px", y: "10px" }),
          render: ({ container }) => {
            const chip = doc.createElement("div");
            chip.className = "docx-block-drag-preview";
            chip.textContent = (source && blockPreviewText(source)) || "Move block";
            container.appendChild(chip);
            return () => chip.remove();
          },
        });
      },
      onDragStart: () => {
        const source = this.currentBlockDragSource();
        this.blockDragging = true;
        handle.classList.add("docx-block-dragging");
        // After the preview snapshot, so the chip is not dimmed too.
        source?.classList.add("docx-block-drag-source");
        this.closeBlockMoveMenu();
        this.refreshBlockMoveTargets(source);
        this.captureDropZones();
      },
      onDrop: () => {
        this.blockDragging = false;
        this.blockDragPointerDown = false;
        this.dropZones = [];
        handle.classList.remove("docx-block-dragging");
        // Cleared by selector rather than from a captured reference: a completed move may have
        // re-rendered the block, and the node that carries the class outlives either handle on it.
        doc.querySelectorAll(".docx-block-drag-source")
          .forEach((el) => el.classList.remove("docx-block-drag-source"));
        this.hideDropIndicator();
      },
    }));
    // ONE drop target for the whole flow. Which block a drop belongs to is decided by
    // `resolveDropAt` from the pointer's vertical position, so the gutter the handle is dragged
    // down counts as being over the document — see that method.
    this.blockDragCleanup.push(dropTargetForElements({
      element: this.editRoot,
      canDrop: ({ source }) => source.data.type === BLOCK_DRAG_TYPE,
      getData: ({ input }) => {
        const hit = this.resolveDropAt(input.clientY);
        return hit
          ? { type: BLOCK_DRAG_TYPE, targetAnchorId: hit.zone.anchorId, position: hit.position, zone: hit.zone }
          : { type: BLOCK_DRAG_TYPE };
      },
      onDragEnter: ({ self }) => this.paintDropIndicator(self.data),
      onDrag: ({ self }) => this.paintDropIndicator(self.data),
      onDragLeave: () => this.hideDropIndicator(),
    }));
    this.blockDragCleanup.push(monitorForElements({
      canMonitor: ({ source }) => source.data.type === BLOCK_DRAG_TYPE,
      onDrop: ({ source, location }) => {
        this.hideDropIndicator();
        const drop = location.current.dropTargets[0]?.data;
        const sourceId = source.data.sourceAnchorId;
        const targetId = drop?.targetAnchorId;
        const position = drop?.position === "after" ? "after" : "before";
        if (typeof sourceId === "string" && typeof targetId === "string")
          this.moveBlock(sourceId, targetId, position);
        else
          // Released outside any valid target. Say so — a silent no-op reads as a broken drag.
          this.announceBlockMove("Move cancelled — the block was not dropped on a valid position.");
      },
    }));
    // Register on the element that actually scrolls. editRoot is the document flow — in the
    // ribbon surface the scroller is an ancestor of it, and registering the flow made Pragmatic
    // log "attached to an element that appears not to be scrollable" on every document open
    // while doing nothing.
    const scroller = this.scrollContainer();
    if (scroller) {
      this.blockDragCleanup.push(autoScrollForElements({
        element: scroller,
        canScroll: ({ source }) => source.data.type === BLOCK_DRAG_TYPE,
        getAllowedAxis: () => "vertical",
      }));
    }
    this.blockDragCleanup.push(autoScrollWindowForElements({
      canScroll: ({ source }) => source.data.type === BLOCK_DRAG_TYPE,
      getAllowedAxis: () => "vertical",
    }));
  }

  private teardownBlockDrag(): void {
    this.blockMoveTargetPrefetch?.();
    this.blockMoveTargetPrefetch = null;
    this.blockMoveTargetCache.clear();
    this.dropZones = [];
    this.dropZoneScroller = null;
    for (const cleanup of this.blockDragCleanup.splice(0)) cleanup();
    this.blockDragHandle?.remove();
    this.blockDropIndicator?.remove();
    this.blockMoveMenu?.remove();
    this.blockMoveLive?.remove();
    this.blockDragHandle = null;
    this.blockDropIndicator = null;
    this.blockMoveMenu = null;
    this.blockMoveLive = null;
    this.blockDragSource = null;
    this.blockHandleWanted = false;
    this.blockDragging = false;
    this.blockDragPointerDown = false;
  }

  // ─── internals ───────────────────────────────────────────────────────

  private assertOpen(): void {
    if (this.closed) throw new Error("DocxEditor is closed");
  }

  /**
   * Rebuild unid → full-anchor-id from the live session projection.
   *
   * Unids are CONTENT-ADDRESSED, so blocks with identical content in DIFFERENT parts collide —
   * e.g. a document with empty default/first/even header stories has one unid for several
   * header parts. A collision must resolve to the BODY entry: body blocks carry only
   * `data-anchor` (the bare unid) and have nothing else to resolve through, whereas a
   * header/footer band block carries its full anchor in `data-hf-anchor` and is resolved from
   * that (see `anchorIdOf`). Letting a non-body scope win here would silently redirect a body
   * edit into a header part.
   */
  private refreshAnchorMap(): void {
    const bridge = this.exports.DocxSessionBridge;
    // ListAnchorIds is the same map in a third of the bytes (this refresh runs after every Undo):
    // every anchor id, those outside the body first, so setting each under its unid in order
    // leaves the body's anchor for a unid the body shares, and otherwise the last part's — the
    // rule below. Null when the ids are not kind:scope:unid: then the index itself is read.
    if (typeof bridge.ListAnchorIds === "function") {
      const ids = JSON.parse(bridge.ListAnchorIds(this.handle)) as string[] | null;
      if (ids) {
        this.unidToFullId.clear();
        for (const id of ids) this.unidToFullId.set(id.slice(id.indexOf(":", id.indexOf(":") + 1) + 1), id);
        return;
      }
    }
    // ListAnchors returns the same {anchorIndex} object WITHOUT the markdown payload —
    // marshaling the full projection (a couple hundred KB on a real document) made
    // this refresh the single biggest term of every incremental repaint.
    const raw =
      typeof bridge.ListAnchors === "function"
        ? bridge.ListAnchors(this.handle)
        : bridge.Project(this.handle);
    const proj = JSON.parse(raw) as {
      anchorIndex: Record<string, AnchorTargetLite>;
    };
    this.unidToFullId.clear();
    const bodyOwned = new Set<string>();
    for (const [fullId, target] of Object.entries(proj.anchorIndex)) {
      const isBody = target.scope === "body";
      if (!isBody && bodyOwned.has(target.unid)) continue;
      this.unidToFullId.set(target.unid, fullId);
      if (isBody) bodyOwned.add(target.unid);
    }
  }

  /**
   * The full `kind:scope:unid` anchor for a rendered block. A header/footer band block carries
   * its own — the unid map cannot disambiguate one, since several parts' story paragraphs can
   * share a content-addressed unid (a real Word document with empty default/first/even stories
   * does exactly that, and a unid-keyed lookup would land the edit in the wrong header part).
   */
  private anchorIdOf(el: HTMLElement): string | undefined {
    const stamped = el.getAttribute("data-hf-anchor");
    if (stamped) return stamped;
    const unid = el.getAttribute("data-anchor");
    return unid ? this.unidToFullId.get(unid) : undefined;
  }

  /** Build the header/footer region (called once, before the first mount). */
  private createRegion(): void {
    this.region = new HeaderFooterRegion(
      this.exports.DocxSessionBridge,
      this.handle,
      {
        wireBlock: (el) => this.wireBlock(el),
        renderBlock: (anchorId) => this.renderInto(anchorId),
        refreshAnchorMap: () => this.refreshAnchorMap(),
        bodyAnchorIdOf: (unid) => this.unidToFullId.get(unid),
        remount: () => {
          if (!this.closed) this.remount();
        },
        onActiveChange: (_host, which) => {
          this.activeStory = which;
          this.options.onStoryChange?.(which);
        },
        parseEdit: (json) => this.parseEdit(json),
        keepFieldText: this.fieldTexts.keep,
      },
    );
  }

  /** Build the comment gutter over the container (called once, after the first mount). */
  private createGutter(): void {
    ensureCommentGutterStyles(this.container.ownerDocument);
    const options = this.options;
    this.gutter = new CommentGutter(
      {
        container: this.container,
        // Read at each use, so setCommentAuthor reaches the gutter's drafts and replies.
        get commentAuthor() { return options.commentAuthor; },
        listComments: () => this.listComments(),
        addComment: (markdown, author, target) => this.addComment(markdown, author, target),
        addCommentReply: (parent, markdown, author) => this.addCommentReply(parent, markdown, author),
        updateComment: (anchorId, markdown) => this.updateComment(anchorId, markdown),
        removeComment: (anchorId) => this.removeComment(anchorId),
        setCommentResolved: (anchorId, resolved) => this.setCommentResolved(anchorId, resolved),
        commentTarget: () => this.commentTarget(),
      },
      { onChange: (info) => this.options.onCommentsChange?.(info) },
    );
  }

  /**
   * Point the bands at the section governing the current focus (or the first body block).
   * Called after every mount, and on focus of a body block, so a multi-section document shows
   * the stories that actually apply where the caret is.
   */
  private syncRegionToBody(fromBlock?: HTMLElement): void {
    if (!this.region) return;
    const block = fromBlock ?? this.editableList()[0];
    const unid = block?.getAttribute("data-anchor");
    const id = unid ? this.unidToFullId.get(unid) : undefined;
    this.region.syncToBody(id ?? null);
  }

  /**
   * Insert the bands around `bodyRoot` and make `bodyRoot` the edit root. Band blocks must stay
   * OUT of the edit root: `editableList()`/`blockIndex()` enumerate it to compute remount focus
   * indices, and band blocks in that list would shift every index.
   */
  private dockBands(bodyRoot: HTMLElement): void {
    if (!this.region) return;
    bodyRoot.before(this.region.headerBand);
    bodyRoot.after(this.region.footerBand);
    this.region.refreshAll();
  }

  /**
   * Continuous (non-paginated) mount: inject the converter's styles + body, wire blocks.
   *
   * The body always gets its own `.docx-body-flow` wrapper — not only when bands are docked.
   * It is the sheet: the element the viewport gives page geometry to and zooms, and the one
   * the bands dock around. Without it the container would have to be both the scrolling host
   * and the scaled page, which are different boxes.
   */
  private mountHtml(fullHtml: string): void {
    this.unwatchLineNumbers();
    this.unwatchPageFit();
    this.region?.detachPages();
    const parsed = new DOMParser().parseFromString(fullHtml, "text/html");
    const styles = Array.from(parsed.querySelectorAll("style"))
      .map((s) => s.outerHTML)
      .join("");
    this.container.innerHTML = styles;
    this.readoptGutter();
    const flow = document.createElement("div");
    flow.className = "docx-body-flow";
    flow.innerHTML = parsed.body.innerHTML;
    this.container.appendChild(flow);
    this.editRoot = flow;
    if (this.options.editable) this.wireBlocks(flow);
    this.stampPlanState();
    if (this.region) this.dockBands(flow);
    this.viewport.attach(flow, true);
    this.container.classList.toggle("docx-outline", !!this.outlineLayer);
    this.outlineLayer?.attach(flow);
    this.keepFieldTextsNow();
  }

  /** Paginated mount: flow blocks into page boxes via pagination.ts, wire the page clones. */
  private mountPaginated(fullHtml: string, planJson?: string): void {
    this.region?.detachPages();
    // Pagination writes into its own wrapper so the container can also hold the comment gutter
    // (and so pagination's innerHTML reset can never eat it).
    this.container.innerHTML = "";
    this.readoptGutter();
    const target = document.createElement("div");
    target.className = "docx-body-flow";
    this.container.appendChild(target);
    // Fragmented paragraphs intentionally have only one addressable head and
    // are therefore unsuitable for the editor's one-block editing model: here a
    // paragraph runs on across pages in place, as one block (page-split.ts).
    timed("mount:paginate", () => paginateHtml(fullHtml, target, {
      scale: this.options.scale,
      cssPrefix: "page-",
      fragmentParagraphs: false,
      splitParagraphsInPlace: this.options.splitParagraphs,
      // The editor owns a separate comment gutter; keep its physical page substrate unchanged.
      commentColumnPlacement: "margin",
      // Moved glyph boxes would part from text typed into them.
      alignBaselinesToWord: false,
      prepareSource: this.options.editable ? (staging) => this.markStagedEditable(staging) : undefined,
    }));
    // pagination.ts measures the hidden #pagination-staging subtree ONCE, then flows CLONES of its
    // blocks into the visible page boxes. Leaving staging in the live DOM is a trap: every
    // data-anchor exists twice (staging + page-box copy), so document.querySelector('[data-anchor]')
    // is ambiguous (hits the hidden copy first), and the staging copy goes stale because edits land
    // only on the page-box copy — a future reflow-from-staging would silently revert them. Staging
    // is a transient measurement scaffold; drop it so the page-box copies are the single source of
    // truth. A remount (setPaginated, list/undo edits) rebuilds staging fresh from the live session.
    this.container.querySelector("#pagination-staging, .page-staging")?.remove();
    const pageRoot = target.querySelector<HTMLElement>("#pagination-container") ?? target;
    this.editRoot = pageRoot;
    if (this.options.editable) {
      this.linesAlreadyMeasured = true;
      try { timed("mount:wire", () => this.wireBlocks(pageRoot)); }
      finally { this.linesAlreadyMeasured = false; }
    }
    timed("mount:line-numbers", () => this.watchLineNumbers(pageRoot));
    timed("mount:page-fit", () => this.watchPageFit(pageRoot));
    timed("mount:plan-state", () => this.stampPlanState(planJson));
    // The page boxes render their own header/footer margins as inert clones; the region turns
    // the clicked one into the live story in place (Word's edit-in-the-margin), so there is
    // still exactly one addressable node per story paragraph at any time.
    if (this.region) timed("mount:bands", () => this.region!.attachPages(pageRoot));
    // Page boxes already carry the section's dimensions, so the viewport contributes only the
    // fit zoom — a full page is far wider than a phone, and clipping it is not an option.
    timed("mount:viewport", () => this.viewport.attach(pageRoot, false));
    this.keepFieldTextsNow();
  }

  /** Keep the page view's line numbers (drawn by the paginator) in step with edits made in place:
   *  any change to the pages' text redraws them, once, after the typing pauses. */
  private watchLineNumbers(pageRoot: HTMLElement): void {
    this.unwatchLineNumbers();
    this.sectionStarts.clear();
    this.markSectionBreaks();
    // (the break labels' widths depend on the text's font, which may still be loading; asked after the
    // next frame, as reading fonts.ready restyles the document, and the one just mounted is all unstyled)
    const doc = pageRoot.ownerDocument;
    const view = doc.defaultView;
    const fitOnceFontsAreIn = (): void => {
      doc.fonts?.ready.then(() => { if (this.editRoot === pageRoot) this.fitBreakLabels(); });
    };
    if (view) view.requestAnimationFrame(() => view.setTimeout(fitOnceFontsAreIn, 0));
    else fitOnceFontsAreIn();
    if (typeof MutationObserver === "undefined" || (!hasLineNumbers(pageRoot) && !this.hasSectionBreaks()
      && !pageRoot.querySelector("[data-docx-page-break-after]"))) return;
    const isLayer = (node: Node): boolean =>
      node.nodeType === 1 && (node as Element).classList.contains("docx-line-numbers");
    const watch = {
      timer: 0,
      observer: new MutationObserver((records) => {
        const relevant = records.some((r) =>
          !(r.target.nodeType === 1 ? (r.target as Element) : r.target.parentElement)?.closest(".docx-line-numbers")
          && !(r.type === "childList" && [...Array.from(r.addedNodes), ...Array.from(r.removedNodes)].every(isLayer)));
        if (!relevant) return;
        window.clearTimeout(watch.timer);
        watch.timer = window.setTimeout(() => {
          if (this.closed || !pageRoot.isConnected) return;
          this.markSectionBreaks();
          if (hasLineNumbers(pageRoot)) drawLineNumbers(pageRoot);
        }, 120);
      }),
    };
    watch.observer.observe(pageRoot, { childList: true, subtree: true, characterData: true });
    this.lineNumberWatch = watch;
  }

  /** How each section starts (`w:type`), by section key, read once a mount. */
  private readonly sectionStarts = new Map<string, string>();

  /** Whether a block is a paragraph of the body itself, not of a table cell or a text box
   *  (markSectionBreaks), by element. */
  private readonly bodyParagraphs = new WeakMap<HTMLElement, boolean>();

  private hasSectionBreaks(): boolean {
    const keys = new Set(this.editableList().filter((b) => !this.isBandBlock(b) && !textBoxOf(b)).map((b) => this.sectionKeyOf(b)));
    return keys.size > 1;
  }

  /** In page view, mark the last paragraph of each section but the last with how the next section
   *  starts (`data-section-break`): with Show ¶ it shows Word's "Section Break (…)" there. */
  private markSectionBreaks(): void {
    if (!this.options.paginated || this.closed) return;
    // The body's own paragraphs: not a table cell's, nor a text box's (editableList has no band
    // blocks). Which a block is does not change while it lives, so each is asked once: three
    // closest() per block ran after every pause in the typing, over every paragraph.
    const body = this.editableList().filter((b) => {
      let own = this.bodyParagraphs.get(b);
      if (own === undefined) this.bodyParagraphs.set(b, own = !b.closest("td, th") && !textBoxOf(b));
      return own;
    });
    const keys = body.map((b) => this.sectionKeyOf(b));
    // An empty paragraph that only carries the break has no line of its own (Word draws its mark
    // after the paragraph before it): that paragraph shows the label (`data-section-break-after`).
    const after = new Map<HTMLElement, string>();
    const moved = new Set<HTMLElement>();
    for (let i = 0; i < body.length; i++) {
      const block = body[i];
      const next = body[i + 1];
      const nextKey = next ? keys[i + 1] : null;
      if (!next || nextKey === keys[i]) {
        if (block.hasAttribute("data-section-break")) block.removeAttribute("data-section-break");
        continue;
      }
      let start = this.sectionStarts.get(nextKey!);
      if (start === undefined) {
        start = "nextPage";
        const id = this.anchorIdOf(next);
        try {
          const info = id ? JSON.parse(this.exports.DocxSessionBridge.GetSectionInfo(this.handle, id)) as SectionInfo | null : null;
          start = info?.sectionStart ?? "nextPage";
        } catch { /* (an engine without section info) */ }
        this.sectionStarts.set(nextKey!, start);
      }
      if (block.getAttribute("data-section-break") !== start) block.setAttribute("data-section-break", start);
      const previous = body[i - 1];
      if (previous && block.dataset.sectionMark === "true" && !this.hasVisibleText(block) &&
        keys[i - 1] === keys[i]) {
        after.set(previous, start);
        moved.add(block);
      }
    }
    for (const block of body) {
      if (!moved.has(block)) block.removeAttribute("data-section-break-moved");
      else if (!block.hasAttribute("data-section-break-moved")) block.setAttribute("data-section-break-moved", "");
      const start = after.get(block);
      if (start === undefined) block.removeAttribute("data-section-break-after");
      else if (block.getAttribute("data-section-break-after") !== start) block.setAttribute("data-section-break-after", start);
    }
    this.fitBreakLabels();
  }

  /** Measures each section- and page-break label's line in page view, so the label fills the
   *  rest of it as Word draws it (see fitBreakLabel). A pseudo-element cannot size itself to the
   *  rest of a line, so the label's exact text goes on the paragraph (`--docx-mark-label`, with
   *  `data-docx-mark-fit`). Only while Show ¶ is on; turning it on measures again. */
  private fitBreakLabels(): void {
    const root = this.editRoot;
    if (!this.options.paginated || !this.options.showFormattingMarks || this.closed || !root?.isConnected) return;
    const doc = root.ownerDocument;
    const view = doc.defaultView;
    const context = (this.breakLabelCanvas ??= doc.createElement("canvas")).getContext("2d");
    if (!view || !context) return;
    context.font = BREAK_LABEL_FONT;
    const widths = new Map<string, number>();
    const width = (text: string): number => {
      let w = widths.get(text);
      if (w === undefined) widths.set(text, w = context.measureText(text).width);
      return w;
    };
    const names = view.getComputedStyle(root);
    const name = (kind: string): string => {
      const [property, fallback] = BREAK_LABEL_NAMES[kind] ?? BREAK_LABEL_NAMES.nextPage;
      return readCssString(names.getPropertyValue(property)) ?? fallback;
    };
    const fitted = new Set<HTMLElement>();
    const labelled = root.querySelectorAll<HTMLElement>(".page-box :is([data-section-break]:not([data-section-break-moved]), " +
      "[data-section-break-after], [data-docx-page-break-after])");
    // Everything is measured first, then written: a write between two reads would lay the whole
    // document out again at the next read, once per label (~600 ms on a 440-page document on a slow
    // PC). Only horizontal room inside each paragraph is read, which another's label cannot change.
    const fits: Array<{ el: HTMLElement; text: string; pad: number; max: number | null }> = [];
    for (const el of Array.from(labelled)) {
      const after = el.getAttribute("data-section-break-after");
      const pageBreak = el.getAttribute("data-docx-page-break-after");
      const section = after ?? el.getAttribute("data-section-break");
      // (the section rules draw only on a live paragraph; the page-break rule on any fragment)
      if (pageBreak === null && el.getAttribute("contenteditable") !== "true") continue;
      const rect = el.getBoundingClientRect();
      const style = view.getComputedStyle(el);
      if (!rect.width || !el.offsetWidth || style.direction === "rtl") continue;
      const scale = rect.width / el.offsetWidth;
      const right = rect.right - (parseFloat(style.paddingRight) + parseFloat(style.borderRightWidth)) * scale;
      // The label starts where the paragraph's last line of content ends.
      let end = rect.left + (parseFloat(style.paddingLeft) + parseFloat(style.borderLeftWidth)) * scale;
      const range = doc.createRange();
      range.selectNodeContents(el);
      const lines = Array.from(range.getClientRects()).filter((r) => r.height > 0);
      if (lines.length) end = lines[lines.length - 1].right;
      const pad = after !== null ? 1 : 3;
      const room = (right - end) / scale - pad;
      const label = pageBreak !== null
        ? fitBreakLabel(room, name("page"), "·", "", pageBreak === "mark" ? " ¶" : "", width)
        : fitBreakLabel(room, name(section ?? "nextPage"), ":", after !== null ? "¶ " : "", "", width);
      fits.push({ el, text: cssString(label.text), pad, max: label.overflows ? null : Math.max(0, Math.floor(room)) });
    }
    for (const { el, text, pad, max } of fits) {
      if (el.style.getPropertyValue("--docx-mark-label") !== text) el.style.setProperty("--docx-mark-label", text);
      el.style.setProperty("--docx-mark-pad", `${pad}px`);
      if (max === null) el.style.removeProperty("--docx-mark-max");
      else el.style.setProperty("--docx-mark-max", `${max}px`);
      if (!el.hasAttribute("data-docx-mark-fit")) el.setAttribute("data-docx-mark-fit", "");
      fitted.add(el);
    }
    for (const el of Array.from(root.querySelectorAll<HTMLElement>("[data-docx-mark-fit]"))) {
      if (!fitted.has(el)) clearBreakLabelFit(el);
    }
  }

  private hasVisibleText(block: HTMLElement): boolean {
    return !!(block.textContent ?? "").replace(/[\s ​]/g, "");
  }

  private unwatchLineNumbers(): void {
    if (!this.lineNumberWatch) return;
    this.lineNumberWatch.observer.disconnect();
    window.clearTimeout(this.lineNumberWatch.timer);
    this.lineNumberWatch = null;
  }

  // ─── Page view: lay the pages out again when an edit overfills one ─────────

  private pageFitWatch: { observer: MutationObserver; timer: number; pointerDown: boolean;
    onDown: () => void; onUp: () => void; schedule: () => void } | null = null;
  /** The overflow the last re-layout left (a block no page can hold): not laid out again for it. */
  private pageFitLeft: string | null = null;
  /** What the last syncs of the paragraphs that run on across pages left to a re-layout: the first page, by index, one
   *  could not settle, and the first it did not get to (-1: none). */
  private splitUnsettled = -1;
  private splitPending = -1;
  private splitSyncFrame = 0;
  /** Watches the paragraphs that run on across pages: any change of their height, whatever made it (formatting marks
   *  shown, a font that came in), can move their lines to another page. */
  private splitSizes: ResizeObserver | null = null;
  private readonly watchedSplits = new Set<HTMLElement>();

  /**
   * Page view swaps an edited paragraph where it is and does not lay the pages out again, so
   * typing or Enter near a page's foot can push text past the page's text area, where it is cut
   * off. Watch the pages: once the edits pause, when a block that could start the next page
   * reaches past its page's text area, lay the whole document out again, keeping the caret and the
   * scroll position. (An interim for laying out only the pages from the edit on.) The paragraphs that run on
   * across pages, or now do, follow each edit at once, before it is painted (syncSplits).
   */
  private watchPageFit(pageRoot: HTMLElement): void {
    this.unwatchPageFit();
    if (typeof MutationObserver === "undefined" || typeof window === "undefined") return;
    const watch = {
      timer: 0,
      pointerDown: false,
      onDown: () => { watch.pointerDown = true; },
      onUp: () => { watch.pointerDown = false; },
      observer: new MutationObserver((records) => {
        // (the line-number layer and the gray field shading are drawn over the pages, not in them)
        const targets = records.map((r) => r.target.nodeType === 1 ? r.target as Element : r.target.parentElement);
        if (targets.every((el) => el?.closest(".docx-line-numbers"))) return;
        const pages = new Set(targets.map((el) => el?.closest<HTMLElement>(".page-box")).filter((page) => !!page));
        this.syncSplits(pageRoot, pages);
        schedule();
      }),
      schedule: () => schedule(),
    };
    const schedule = (): void => {
      window.clearTimeout(watch.timer);
      watch.timer = window.setTimeout(() => {
        if (this.closed || !pageRoot.isConnected || this.editRoot !== pageRoot) return;
        // (not while the mouse is selecting: once it is let go)
        if (watch.pointerDown) { schedule(); return; }
        timed("refit", () => this.refitPages(pageRoot));
      }, 500);
    };
    this.container.addEventListener("pointerdown", watch.onDown);
    window.addEventListener("pointerup", watch.onUp);
    watch.observer.observe(pageRoot, { childList: true, subtree: true, characterData: true });
    this.pageFitWatch = watch;
    this.splitUnsettled = this.splitPending = -1;
    if (typeof ResizeObserver !== "undefined") this.splitSizes = new ResizeObserver(() => this.queueSplitSync());
    this.watchSplitSizes(pageRoot);
    // (as for the break labels: the fonts can still be coming in, and asking restyles the document)
    window.requestAnimationFrame(() => window.setTimeout(() => {
      pageRoot.ownerDocument.fonts?.ready.then(() => { if (this.editRoot === pageRoot) this.queueSplitSync(); });
    }, 0));
  }

  /**
   * Keep the paragraphs that run on across pages in step with the text on `pages` (null: on every page), before the
   * browser paints: see `syncPageSplits`. What it leaves waits for the re-layout after the typing pauses. `all`: also
   * the pages out of sight.
   */
  private syncSplits(pageRoot: HTMLElement, pages: ReadonlySet<HTMLElement> | null, all = false): void {
    if (!this.options.splitParagraphs || !this.options.paginated || this.closed || !pageRoot.isConnected) return;
    const scroller = this.scroller();
    const isPage = !scroller || scroller === document.scrollingElement;
    const top = isPage ? 0 : scroller.getBoundingClientRect().top;
    const height = isPage ? window.innerHeight : scroller.clientHeight;
    // (a line that goes to the next page while it is typed takes the view along)
    const caret = this.caretPoint();
    const was = caret && pageRoot.contains(caret.node) && document.activeElement?.contains(caret.node) ? caretRect(caret) : null;
    const { unsettled, pending, changed } = timed("refit:sync-splits", () => syncPageSplits(pageRoot, pages, {
      keepCaret: (move) => this.movePageBlocks(move),
      near: (page) => {
        if (all) return true;
        const r = page.getBoundingClientRect();
        return r.bottom > top - height && r.top < top + 2 * height;
      },
    }));
    const first = (a: number, b: number): number => a < 0 ? b : b < 0 ? a : Math.min(a, b);
    this.splitUnsettled = first(this.splitUnsettled, unsettled);
    this.splitPending = first(this.splitPending, pending);
    if (!changed) return;
    this.pageFitWatch?.observer.takeRecords();    // (its own changes are no edit)
    this.watchSplitSizes(pageRoot);
    this.gutter?.schedule();
    if (was && caret!.node.isConnected && was.bottom > top && was.top < top + height
      && caretRect(caret!)?.top !== was.top) this.revealPoint(caret!, 0);
  }

  /** Sync the pages' paragraphs that run on in the next frame: the zoom, a font or the marks shown changed, not the text. */
  private queueSplitSync(): void {
    if (this.splitSyncFrame || this.closed || !this.options.paginated || typeof window === "undefined") return;
    this.splitSyncFrame = window.requestAnimationFrame(() => {
      this.splitSyncFrame = 0;
      const pageRoot = this.editRoot;
      if (this.closed || !this.pageFitWatch || !pageRoot.isConnected) return;
      const pages = pagesWithSplits(pageRoot);
      if (pages.size === 0) return;
      this.syncSplits(pageRoot, pages);
      if (this.splitUnsettled >= 0 || this.splitPending >= 0) this.pageFitWatch.schedule();
    });
  }

  private watchSplitSizes(pageRoot: HTMLElement): void {
    if (!this.splitSizes) return;
    const now = new Set(Array.from(pageRoot.querySelectorAll<HTMLElement>(`[${PAGE_SPLIT_ATTRIBUTE}]`)));
    for (const el of this.watchedSplits) if (!now.has(el)) { this.splitSizes.unobserve(el); this.watchedSplits.delete(el); }
    for (const el of now) if (!this.watchedSplits.has(el)) { this.splitSizes.observe(el); this.watchedSplits.add(el); }
  }

  /** Run `move`, which puts blocks on another page: the block with the caret keeps the focus and its selection, and
   *  leaving its place is not leaving it (nothing is committed). */
  private movePageBlocks(move: () => void): void {
    const selection = window.getSelection();
    const focused = document.activeElement as HTMLElement | null;
    const ends = selection && selection.rangeCount > 0
      ? { anchor: selection.anchorNode, anchorOffset: selection.anchorOffset, focus: selection.focusNode, focusOffset: selection.focusOffset } : null;
    const replacing = this.replacing;
    this.replacing = true;
    try {
      move();
      if (focused && focused !== document.activeElement && focused.isConnected && this.container.contains(focused))
        focused.focus({ preventScroll: true });
      if (ends?.anchor?.isConnected && ends.focus?.isConnected
        && (selection!.anchorNode !== ends.anchor || selection!.anchorOffset !== ends.anchorOffset
          || selection!.focusNode !== ends.focus || selection!.focusOffset !== ends.focusOffset)) {
        if (this.editableBlockOf(ends.anchor) === this.editableBlockOf(ends.focus))
          selection!.setBaseAndExtent(ends.anchor, ends.anchorOffset, ends.focus, ends.focusOffset);
        else setSelectionBetween({ node: ends.anchor, offset: ends.anchorOffset }, { node: ends.focus, offset: ends.focusOffset });
      }
    } finally { this.replacing = replacing; }
  }

  /** The page box `block` is on: for one that runs on across pages, the page its caret is on. */
  private pageBoxOf(block: HTMLElement | null | undefined): HTMLElement | null {
    if (!block?.hasAttribute(PAGE_SPLIT_ATTRIBUTE)) return block?.closest<HTMLElement>(".page-box") ?? null;
    const sel = window.getSelection();
    const caret = sel?.focusNode && block.contains(sel.focusNode) ? caretRect({ node: sel.focusNode, offset: sel.focusOffset }) : null;
    return pageAt(block, caret ? (caret.top + caret.bottom) / 2 : block.getBoundingClientRect().top);
  }

  /** What the pages do not hold as they are now, as one key (see pageOverflow); null when they hold everything. */
  private pageFitProblems(pageRoot: HTMLElement): string | null {
    const over = DocxEditor.pageOverflow(pageRoot, this.options.splitParagraphs);
    return this.splitUnsettled < 0 ? over : `${over ? `${over} ` : ""}${this.splitUnsettled}:split`;
  }

  /** After a layout of the pages: settle the paragraphs that run on across them, and remember what no layout can hold. */
  private notePageFit(): void {
    this.splitUnsettled = this.splitPending = -1;
    this.syncSplits(this.editRoot, null, true);
    this.pageFitLeft = this.pageFitProblems(this.editRoot);
  }

  private unwatchPageFit(): void {
    const watch = this.pageFitWatch;
    if (!watch) return;
    watch.observer.disconnect();
    this.splitSizes?.disconnect();
    this.splitSizes = null;
    this.watchedSplits.clear();
    window.clearTimeout(watch.timer);
    this.container.removeEventListener("pointerdown", watch.onDown);
    window.removeEventListener("pointerup", watch.onUp);
    this.pageFitWatch = null;
  }

  /** Each block reaching past its page's text area that is not the first on that page (so the next
   *  page could take it), or that can run on to the next (`splits`), as one key; null when every page holds its text. */
  private static pageOverflow(pageRoot: HTMLElement, splits: boolean): string | null {
    const over: string[] = [];
    const contents = Array.from(pageRoot.querySelectorAll<HTMLElement>(".page-box .page-content"));
    contents.forEach((content, page) => {
      const area = content.getBoundingClientRect();
      if (area.height === 0) return;
      for (const block of Array.from(content.querySelectorAll<HTMLElement>("[data-anchor]"))) {
        if (block.parentElement?.closest("[data-anchor]")) continue;    // (a cell's paragraph: its table counts)
        if (block.hasAttribute(PAGE_SPLIT_ATTRIBUTE)) continue;    // (it runs on to the next page)
        const r = block.getBoundingClientRect();
        if (r.height > 0 && r.bottom > area.bottom + 2 && (r.top > area.top + 2 || (splits && canSplitParagraph(block))))
          over.push(`${page}:${block.getAttribute("data-anchor") ?? ""}`);
      }
      const rest = content.querySelector<HTMLElement>(`[${PAGE_SPLIT_REST_ATTRIBUTE}]`);
      if (rest && rest.getBoundingClientRect().bottom > area.bottom + 2) over.push(`${page}:${rest.getAttribute(PAGE_SPLIT_OF_ATTRIBUTE)}+`);
    });
    return over.length > 0 ? over.join(" ") : null;
  }

  /** The element the document scrolls in: the nearest scrolling ancestor of the container, else the page's. */
  private scroller(): HTMLElement | null {
    let el: HTMLElement | null = this.container;
    while (el && !(el.scrollHeight > el.clientHeight && /auto|scroll/.test(getComputedStyle(el).overflowY)))
      el = el.parentElement;
    return el ?? (typeof document !== "undefined" ? document.scrollingElement as HTMLElement | null : null);
  }

  /**
   * Scroll `point` (a selection's moving end) into view, with a little room. The browser scrolls
   * only for the caret of the focused block; a selection the editor extends across blocks moves an
   * end that may be in another, so the view has to follow it here.
   */
  private revealPoint(point: DomSelectionPoint, room = 32): void {
    const rect = caretRect(point) ?? (point.node.nodeType === 1 ? (point.node as Element).getBoundingClientRect()
      : point.node.parentElement?.getBoundingClientRect() ?? null);
    const scroller = this.scroller();
    if (!rect || !scroller) return;
    const isPage = scroller === document.scrollingElement;
    const top = isPage ? 0 : scroller.getBoundingClientRect().top;
    const bottom = isPage ? window.innerHeight : scroller.getBoundingClientRect().bottom;
    if (rect.bottom > bottom - room) scroller.scrollTop += rect.bottom - bottom + room;
    else if (rect.top < top + room) scroller.scrollTop -= top + room - rect.top;
  }

  /** Lay the pages out again when an edit has overfilled one (see {@link watchPageFit}). */
  private refitPages(pageRoot: HTMLElement): void {
    // The pages the syncs left, or did not get to, as they are now.
    const left = [this.splitUnsettled, this.splitPending].filter((i) => i >= 0);
    if (left.length > 0) {
      this.splitUnsettled = this.splitPending = -1;
      this.syncSplits(pageRoot, new Set(Array.from(pageRoot.querySelectorAll<HTMLElement>(":scope > .page-box")).slice(Math.min(...left))), true);
    }
    const overflow = this.pageFitProblems(pageRoot);
    if (!overflow || overflow === this.pageFitLeft) return;
    const keep = this.selectionDocumentRange();    // (commits typing in progress)
    const scroller = this.scroller();
    const top = scroller?.scrollTop ?? 0;
    const hadFocus = !!document.activeElement && this.container.contains(document.activeElement);
    // Only the pages from the overfilled one on, when it can (M13); else the whole document.
    let sliced = false;
    try {
      const boxes = Array.from(pageRoot.querySelectorAll<HTMLElement>(":scope > .page-box"));
      const contents = Array.from(pageRoot.querySelectorAll<HTMLElement>(".page-box .page-content"));
      const overfilled = overflow.split(" ").map((k) => boxes.indexOf(contents[parseInt(k, 10)]?.closest<HTMLElement>(".page-box") as HTMLElement));
      sliced = overfilled.some((i) => i < 0) ? this.noSlice("overflow not on a page")
        : timed("refit:slice", () => this.refitSlice(pageRoot, Math.min(...overfilled), Math.max(...overfilled)));
    } catch (err) { this.lastPageSliceSkip = `threw: ${err instanceof Error ? err.message : String(err)}`; }
    if (!sliced) this.remount();
    else this.verifySlice(pageRoot);    // (the whole layout as the oracle, when asked)
    if (scroller) scroller.scrollTop = top;
    if (keep && hadFocus) {
      this.blockOfAnchor(keep.startAnchorId)?.focus({ preventScroll: true });
      this.placeCaretAt(keep);
    }
    this.notePageFit();
    if (keep && hadFocus && this.activeBlock) scrollToBlock(this.activeBlock, this.caretPoint(), "nearest");
  }

  /** The selection's moving end, or null without one. */
  private caretPoint(): DomSelectionPoint | null {
    const sel = window.getSelection();
    return sel?.focusNode ? { node: sel.focusNode, offset: sel.focusOffset } : null;
  }

  /**
   * Page view's re-layout after an edit overfilled a page (M13), without the whole document: the
   * blocks of the pages from the first overfilled one, rendered from the unit cache into the
   * chrome, are laid out off screen as those pages (`pageSlice`); from the first new page that
   * ends with the same block as the old page of its number (and after the last overfilled page),
   * every later page is as it was, so only the pages before it are put in place of the old ones.
   * Without such a page the run doubles, up to the section's end. False when it cannot (the caller
   * lays the whole document out again): no unit cache, footnotes on these pages, a table across
   * two pages, columns, running styles, a page count change the later pages cannot follow by being
   * renumbered (see cannotRenumber). The run of pages is a section's,
   * with the continuous sections after it that share its pages (pagination flows them as one).
   */
  private refitSlice(pageRoot: HTMLElement, p: number, lastOverfilled: number, knownPlan?: RenderPlan): boolean {
    this.lastPageSliceSkip = null;
    const bridge = this.exports.DocxSessionBridge;
    const flowHost = pageRoot.parentElement;
    if (!this.options.editable || this.options.fabricateClasses || !flowHost
      || typeof bridge.RenderEditorChromeHtml !== "function" || typeof bridge.RenderEditorRangeHtml !== "function") return this.noSlice("no unit render");
    const boxes = Array.from(pageRoot.querySelectorAll<HTMLElement>(":scope > .page-box"));
    if (p < 0 || lastOverfilled < p || lastOverfilled >= boxes.length) return this.noSlice("pages out of range");
    const plan = knownPlan ?? JSON.parse(this.renderPlanJson()) as RenderPlan & { error?: string };
    if ((plan as { error?: string }).error) return this.noSlice("no plan");
    const units = plan.body;
    const profile = this.unitRenderProfile();
    const key = this.unitCacheKey(profile, plan);
    if (key === null) return this.noSlice("no render context key");
    this.unitCache.useContext(key);
    if (this.unitCache.size === 0) return this.noSlice("nothing kept");
    const indexOf = new Map(units.map((u, i) => [unidOf(u.id), i]));
    // A page that begins with the rest of a paragraph can be laid out from there on, but not when that paragraph alone
    // fills it, or more: then the page the paragraph begins on is laid out too.
    for (;;) {
      const rest = pageSplitRestOn(boxes[p]!);
      const paragraph = rest ? splitParagraphOf(pageRoot, rest) : null;
      const from = paragraph ? boxes.indexOf(paragraph.closest<HTMLElement>(".page-box")!) : p;
      if (!rest || from < 0 || from >= p) break;
      const fits = rest.getBoundingClientRect().bottom <= rest.closest(".page-content")!.getBoundingClientRect().bottom + 2;
      if (fits && boxes[p]!.querySelector(".page-content [data-anchor]")) break;
      p = from;
    }
    // A page's body units, first and last by plan index (null: one the plan does not have). A page a paragraph begun
    // before it fills whole has none of its own: `first` is past `last`, that paragraph.
    const span = (box: HTMLElement): { first: number; last: number } | null => {
      let first = Infinity, last = -1;
      for (const el of Array.from(box.querySelectorAll<HTMLElement>(".page-content [data-anchor]"))) {
        if (el.closest("section.footnotes, section.endnotes")) continue;
        const outer = el.parentElement?.closest("[data-anchor]");
        if (outer && box.contains(outer)) continue;
        const i = indexOf.get(el.getAttribute("data-anchor") ?? "");
        if (i === undefined) return null;
        first = Math.min(first, i);
        last = Math.max(last, i);
      }
      if (last < 0) {
        const of = indexOf.get(pageSplitRestOn(box)?.getAttribute(PAGE_SPLIT_OF_ATTRIBUTE) ?? "");
        if (of !== undefined) return { first: of + 1, last: of };
      }
      return last < 0 ? null : { first, last };
    };
    const sectionIndex = Number(boxes[p]!.dataset.sectionIndex ?? "0");
    const chrome = bridge.RenderEditorChromeHtml(this.handle, profile);
    if (chrome.trimStart().startsWith("{")) return this.noSlice("chrome render failed");
    // The page run p is in: its section, and the continuous sections after it on the same paper
    // (pagination flows them as one run; a page where one begins belongs to the section before).
    const chromeHosts = DocxEditor.parseChrome(chrome).hosts;
    const run = new Set([sectionIndex]);
    const paper = (i: number) => {
      const host = chromeHosts.get(i);
      if (!host) return null;
      const d = parseSectionDimensions(host);
      return `${d.pageWidth}x${d.pageHeight}`;
    };
    for (let i = sectionIndex + 1; chromeHosts.get(i)?.dataset.sectionType === "continuous"; i++) {
      if (paper(i) !== paper(sectionIndex)) return this.noSlice("continuous section on other paper");
      run.add(i);
    }
    if ([...run].some((i) => parseInt(chromeHosts.get(i)?.dataset.cols || "1", 10) > 1)) return this.noSlice("columns");
    // The pages of the run from p on, as they are now.
    const old: Array<{ first: number; last: number }> = [];
    for (let i = p; i < boxes.length && run.has(Number(boxes[i]!.dataset.sectionIndex ?? "0")); i++) {
      const box = boxes[i]!;
      if (box.dataset.sectionFiller === "true" || box.querySelector(".page-footnotes")) return this.noSlice("footnotes or a filler page");
      const s = span(box);
      if (!s || (old.length > 0 && s.first <= old[old.length - 1]!.last)) return this.noSlice("a block across two pages");    // (a table across two pages)
      old.push(s);
    }
    if (old.length === 0) return this.noSlice("no pages");
    // From the unit after the previous page's last: a unit an Undo brought back (or changed) at the
    // top of page p is not on any page yet.
    let a = 0;
    for (let i = p - 1; i >= 0; i--) {
      const s = span(boxes[i]!);
      if (s) { a = s.last + 1; break; }
    }
    if (a > old[0]!.first) return this.noSlice("a block across two pages");    // (the previous page's last goes on here)
    const sameGroup = (i: number) => i > 0 && i < units.length && units[i]!.group !== undefined && units[i]!.group === units[i - 1]!.group;
    if (sameGroup(a)) return this.noSlice("starts inside a group");
    // The run's units from page p's first on: its own section's first, then only the run's sections,
    // in order (else the plan and the pages disagree).
    const runEnd = old[old.length - 1]!.last + 1;
    if ((units[a]!.section ?? 0) !== sectionIndex) return this.noSlice(`page ${p + 1} of section ${sectionIndex} begins with unit ${a} of section ${units[a]!.section ?? 0}`);
    for (let i = a + 1; i < runEnd; i++) {
      const s = units[i]!.section ?? 0;
      if (!run.has(s) || s < (units[i - 1]!.section ?? 0)) return this.noSlice(`sections disagree: unit ${i} of section ${s} on the pages of sections ${[...run].join(",")}`);
    }
    // (the run's last page is its own: the section after it starts a new page)
    const totalPages = boxes.length;
    const lead = pageSplitRestOn(boxes[p]!);
    const before = p > 0 ? boxes[p - 1]! : null;
    const slice = {
      startPage: Number(boxes[p]!.dataset.pageNumber ?? p + 1),
      pageInSection: Number(boxes[p]!.dataset.pageInSection ?? 1),
      displayedBefore: before ? Number(before.dataset.displayedPageNumber ?? 0) : 0,
      totalPages,
    };
    const items = this.unitCache.plan(units);
    let rendered = 0;
    for (let count = Math.max(3, lastOverfilled - p + 2); ; count *= 2) {
      const pages = Math.min(count, old.length);
      const toEnd = pages === old.length;
      const b = old[pages - 1]!.last + 1;
      if (!toEnd && sameGroup(b)) return this.noSlice("ends inside a group");
      // The units [a, b): kept HTML, or rendered now (and kept for the next time).
      const html: string[] = [];
      for (const item of items) {
        if (item.kind === "cached") {
          const end = item.start + item.node.tokens.length;
          if (end <= a || item.start >= b) continue;
          if (item.start < a || end > b) return this.noSlice("kept node across the edge");
          html.push(...item.node.html);
          continue;
        }
        const s = Math.max(item.start, a), e = Math.min(item.end, b);
        if (s >= e) continue;
        const ids = JSON.stringify(units.slice(s, e).map((u) => u.id));
        const out = JSON.parse(bridge.RenderEditorRangeHtml(this.handle, ids, profile)) as string[] | { error?: string };
        if (!Array.isArray(out)) return this.noSlice("range render failed");
        const nodes = UnitHtmlCache.nodesOfRun(units, s, e, out);
        if (nodes.reduce((n, node) => n + node.tokens.length, 0) !== e - s) return this.noSlice("range render left units out");
        this.unitCache.remember(nodes);
        rendered += e - s;
        html.push(...nodes.flatMap((n) => n.html));
      }
      const { flow, hosts } = DocxEditor.parseChrome(chrome);
      if (!hosts.get(sectionIndex)) return this.noSlice("no section host");
      for (const [i, other] of hosts) if (!run.has(i)) other.remove();
      // (page view's endnotes follow the document's last unit)
      if (b < units.length) flow.querySelectorAll(":scope section.endnotes").forEach((e) => e.remove());
      DocxEditor.placeRendered(html, DocxEditor.unitPlacer(flow, hosts, units));
      // A later section of the run whose units lie past this window: not laid out at all.
      for (const i of run) {
        const host = hosts.get(i);
        if (i !== sectionIndex && host && !host.querySelector("[data-anchor]")) host.remove();
      }
      if (flow.querySelector("[data-footnote-id]")) return this.noSlice("footnotes");
      // Laid out beside the pages, outside the viewport's zoom, hidden.
      const scratch = document.createElement("div");
      scratch.style.cssText = "position:absolute;left:-100000px;top:0;visibility:hidden;";
      flowHost.appendChild(scratch);
      let fresh: HTMLElement[];
      try {
        timed("refit:paginate", () => paginateHtml(flow.innerHTML, scratch, {
          scale: this.options.scale,
          cssPrefix: "page-",
          fragmentParagraphs: false,
          splitParagraphsInPlace: this.options.splitParagraphs,
          commentColumnPlacement: "margin",
          alignBaselinesToWord: false,
          prepareSource: (staging) => {
            this.markStagedEditable(staging);
            // The room for the last lines of the paragraph begun on the page before stands above these units.
            if (lead) staging.querySelector(`[data-section-index="${sectionIndex}"]`)?.prepend(lead.cloneNode(true));
          },
          pageSlice: slice,
        }));
        const container = scratch.querySelector<HTMLElement>("#pagination-container, .page-container");
        fresh = container ? Array.from(container.querySelectorAll<HTMLElement>(":scope > .page-box")) : [];
      } catch (err) {
        scratch.remove();
        throw err;
      }
      // The first new page from the last overfilled one on that ends where the old page of its
      // number did, at the same line of a paragraph that runs on. (Short of the section's end, the run's last page is not final: it may want
      // blocks that follow it.)
      const spans = fresh.map((box) => span(box));
      const final = Math.min(toEnd ? spans.length : spans.length - 1, pages);
      let match = -1;
      for (let j = lastOverfilled - p; j < final; j++) {
        if (spans[j] && spans[j]!.last === old[j]!.last
          && pageSplitKey(fresh[j + 1]) === pageSplitKey(boxes[p + j + 1])) { match = j; break; }
      }
      if (match < 0 && toEnd) {
        // The run has more pages or fewer now: all of its new pages go in, and every later page
        // moves on (or back) by as many: its numbers, its page fields, maybe its header.
        const delta = fresh.length - old.length;
        const later = boxes.slice(p + old.length);
        const why = spans[spans.length - 1]?.last !== old[old.length - 1]!.last ? "the run ends elsewhere"
          : fresh.some((box) => box.querySelector(".page-footnotes")) ? "footnotes"
          : DocxEditor.cannotRenumber(pageRoot, later, delta, chromeHosts);
        if (why) { scratch.remove(); return this.noSlice(`page count changed: ${why}`); }
        this.splicePages(pageRoot, boxes.slice(p, p + old.length), fresh, units, indexOf);
        scratch.remove();
        DocxEditor.renumberPages(pageRoot, later, delta, chromeHosts);
        this.lastPageRebuild = { units: units.length, rendered, whole: false, pages: fresh.length };
        return true;
      }
      if (match < 0) {
        scratch.remove();
        continue;
      }
      if (fresh.slice(0, match + 1).some((box) => box.querySelector(".page-footnotes"))) {
        scratch.remove();
        return this.noSlice("footnotes");
      }
      const adopt = adoptPageSplitRests(pageRoot, boxes[p + match + 1], fresh[match + 1]);
      this.splicePages(pageRoot, boxes.slice(p, p + match + 1), fresh.slice(0, match + 1), units, indexOf);
      adopt();
      scratch.remove();
      this.lastPageRebuild = { units: units.length, rendered, whole: false, pages: match + 1 };
      return true;
    }
  }

  /** Why the last re-layout after an overfilled page laid the whole document out again, not only
   *  the pages from it on (null when it did not). */
  lastPageSliceSkip: string | null = null;

  /** With `globalThis.docxodusVerifyPageSlice === true`, how the last slice's pages differed from a
   *  whole layout made right after it (empty: none; at most 20 lines). */
  lastPageSliceVerify: string[] | null = null;

  /** Per page: physical/displayed number, section, page in section, first and last body anchor,
   *  header and footer text. */
  private static pageMapOf(root: HTMLElement): string[] {
    return Array.from(root.querySelectorAll<HTMLElement>(":scope > .page-box")).map((box) => {
      const anchors = Array.from(box.querySelectorAll<HTMLElement>(".page-content [data-anchor]"))
        .filter((el) => !el.closest("section.footnotes, section.endnotes")
          && !(el.parentElement?.closest("[data-anchor]") && box.contains(el.parentElement.closest("[data-anchor]"))))
        .map((el) => el.getAttribute("data-anchor") ?? "");
      const text = (sel: string) => (box.querySelector(sel)?.textContent ?? "").replace(/\s+/g, " ").trim();
      const d = box.dataset;
      return [d.pageNumber, d.displayedPageNumber, d.sectionIndex, d.pageInSection, pageSplitKey(box),
        anchors[0] ?? "-", anchors[anchors.length - 1] ?? "-", text(".page-header"), text(".page-footer")].join(" | ");
    });
  }

  private static comparePageMaps(slice: string[], whole: string[]): string[] {
    const out: string[] = [];
    if (slice.length !== whole.length) out.push(`pages: slice ${slice.length}, whole ${whole.length}`);
    for (let i = 0; i < Math.max(slice.length, whole.length) && out.length < 20; i++) {
      if (slice[i] !== whole[i]) out.push(`page ${i + 1}: slice [${slice[i] ?? "none"}] whole [${whole[i] ?? "none"}]`);
    }
    return out;
  }

  /**
   * Why the pages after a slice cannot just be renumbered when the slice has `delta` pages more
   * (or fewer), or null when they can. An odd delta turns odd pages even: not where a later
   * section starts on an odd or even page (its blank filler page comes or goes), nor where a page
   * that moves on shows a section's even header or footer, or would.
   */
  private static cannotRenumber(pageRoot: HTMLElement, later: readonly HTMLElement[], delta: number,
    hosts: ReadonlyMap<number, HTMLElement>): string | null {
    if (delta === 0 || later.length === 0 || delta % 2 === 0) return null;
    const sections = new Set(later.map((box) => Number(box.dataset.sectionIndex ?? "0")));
    for (const s of sections) {
      const type = hosts.get(s)?.dataset.sectionType;
      if (type === "oddPage" || type === "evenPage") return `section ${s} starts on an ${type === "oddPage" ? "odd" : "even"} page`;
    }
    // (sections that use an even story show it on some page; a filler page shows none)
    const even = new Set(Array.from(pageRoot.querySelectorAll<HTMLElement>(
      ":scope > .page-box .page-header[data-hf-type='even'], :scope > .page-box .page-footer[data-hf-type='even']"))
      .map((band) => Number(band.closest<HTMLElement>(".page-box")!.dataset.sectionIndex ?? "0")));
    for (const s of sections) if (even.has(s)) return `section ${s} has even headers or footers`;
    return null;
  }

  /**
   * The pages after a slice that has `delta` pages more (or fewer): physical numbers move by
   * delta; displayed numbers too, up to the first section that restarts its numbering (from there
   * on they count from its own start); then every page's PAGE and NUMPAGES fields show the new
   * numbers and the new page count. (Their header and footer stories stay: cannotRenumber said
   * none changes.)
   */
  private static renumberPages(pageRoot: HTMLElement, later: readonly HTMLElement[], delta: number,
    hosts: ReadonlyMap<number, HTMLElement>): void {
    let shifting = delta !== 0;
    for (const box of later) {
      const host = hosts.get(Number(box.dataset.sectionIndex ?? "0"));
      if (box.dataset.pageInSection === "1" && host?.dataset.pageNumStart !== undefined) shifting = false;
      box.dataset.pageNumber = String(Number(box.dataset.pageNumber ?? "0") + delta);
      if (!shifting) continue;
      const displayed = Number(box.dataset.displayedPageNumber ?? "0") + delta;
      box.dataset.displayedPageNumber = String(displayed);
      box.querySelector(".page-comment-margin[aria-label]")?.setAttribute("aria-label", `Comments for page ${displayed}`);
    }
    const all = Array.from(pageRoot.querySelectorAll<HTMLElement>(":scope > .page-box"));
    for (const box of all) {
      const format = hosts.get(Number(box.dataset.sectionIndex ?? "0"))?.dataset.pageNumFmt;
      for (const marker of Array.from(box.querySelectorAll<HTMLElement>(
        ".page-header [data-field], .page-footer [data-field], [data-legacy-page-number='true']"))) {
        const kind = marker.dataset.field;
        if (kind !== "PAGE" && kind !== "NUMPAGES") continue;
        if (marker.dataset.fieldCached === undefined) marker.dataset.fieldCached = marker.textContent ?? "";
        setFieldShownText(marker, formatPageNumber(kind === "PAGE" ? Number(box.dataset.displayedPageNumber ?? "1") : all.length,
          marker.dataset.fieldFormat ?? format));
      }
    }
  }

  private noSlice(reason: string): false {
    this.lastPageSliceSkip = reason;
    return false;
  }

  /** Put the pages `fresh` (laid out off screen) in place of `stale`, wired as a mount wires them. */
  private splicePages(pageRoot: HTMLElement, stale: HTMLElement[], fresh: HTMLElement[],
    units: readonly RenderUnit[], indexOf: ReadonlyMap<string, number>): void {
    this.region?.detachPages();
    const replacing = this.replacing;
    this.replacing = true;    // (a focused block going away must not commit again)
    try {
      for (const box of fresh) pageRoot.insertBefore(box, stale[0]!);
      for (const box of stale) box.remove();
    } finally { this.replacing = replacing; }
    this.linesAlreadyMeasured = true;
    try { for (const box of fresh) this.wireBlocks(box); }
    finally { this.linesAlreadyMeasured = false; }
    // The render signatures a mount stamps (stampPlanState), on the new pages' units.
    for (const box of fresh) {
      for (const el of Array.from(box.querySelectorAll<HTMLElement>(".page-content [data-anchor]"))) {
        const unit = units[indexOf.get(el.getAttribute("data-anchor") ?? "") ?? -1];
        if (unit?.sig) el.setAttribute("data-render-sig", unit.sig);
      }
    }
    if (this.region) this.region.attachPages(pageRoot);
    if (this.activeBlock && !this.activeBlock.isConnected) this.activeBlock = null;
    if (this.selectedPictureId && !this.pictureOverlay?.picture?.isConnected) this.deselectPicture();
    if (this.boxElement && !this.boxElement.isConnected) this.refollowTextBox();
    this.gutter?.schedule();
  }

  /**
   * A paragraph of a text box that can be typed in, as a block of the box's own story. Not a box
   * in a header or footer, a box whose text runs on into another (linked boxes), nor one inside a
   * rendered deletion (its drawing is deleted text).
   */
  /** Box paragraphs already wired (a box comes with its anchoring paragraph's wiring as well as
   *  with a whole-root wiring). */
  private readonly wiredBoxParagraphs = new WeakSet<HTMLElement>();

  private isEditableTextBoxParagraph(el: HTMLElement): boolean {
    const box = textBoxOf(el);
    return !!box && el.tagName === "SPAN" && !el.hasAttribute("data-docx-textbox-paragraph")
      && !box.closest(RENDERED_DELETION_SELECTOR) && !this.region?.contains(el);
  }

  /** Set while the page clones a whole pagination just made are wired: the paginator already gave
   *  their lines the unrounded heights (on the staging tree they were cloned from), so wiring does
   *  not measure each block again. Each block's style reads after the previous block's attribute
   *  writes recalculated styles per block: ~600 ms on a 3,800-paragraph document. */
  private linesAlreadyMeasured = false;

  /** While wireBlocks runs in page view: the page's lifted drawings, read once. Wiring moves no
   *  drawing, and each block searching the whole container for them cost ~450 ms (1.8 s on a
   *  slow PC) on a 3,800-paragraph document. */
  private liftedDrawingsDuringWiring: HTMLElement[] | null = null;

  /**
   * A paragraph that shows nothing but fields renders a placeholder space after them that the session does not hold
   * (issue #1887), as does one that shows nothing but line breaks or a floating picture (issue #1940). It becomes the
   * break Chromium itself holds the caret with on a line that shows nothing, which no offset or commit counts
   * (`isPlaceholderBreak`), so the block's text is the session's from the start (issue #1886): text typed after the
   * fields, the break or the picture is measured right by every command before it is committed, its leading spaces
   * included, and nothing has to take the space out by script later, which put the browser's own undo history out of
   * step with the page. An empty paragraph with inline formatting keeps its placeholder so typing inherits that formatting. Its text goes in from its start
   * (`rewritesFromStart`), which drops it, and every offset a command sends before then is measured without it
   * (`trimBounds`).
   */
  private placeholderSpaceToBreak(el: HTMLElement): void {
    if (!/[\u00a0 ]$/.test(stripBidi(el.textContent ?? ""))) return; // the placeholder is the last thing drawn
    const text = blockContentText(el);
    const before = text.slice(0, -1);
    if (!/[\u00a0 ]$/.test(text) || !(liveFields(el).length > 0 || /^\n+$/.test(before)
      || (before === "" && (livePictures(el).length > 0 || el.hasAttribute(HOSTS_PROMOTED_DRAWING_ATTRIBUTE)
        || holdsOnlyPlainText(el))))) return;
    const fullId = this.anchorIdOf(el);
    if (!fullId) return;
    let space: Text | null = null;
    const walker = el.ownerDocument.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (fieldOf(node) || isInMarker(node) || !stripBidi(node.textContent ?? "")) continue;
      space = node as Text;
    }
    if (!space || !/^[\u00a0 ]$/.test(stripBidi(space.data)) || this.sessionTextOf(fullId) !== text.slice(0, -1)) return;
    const original = space.data;
    const placeholder = el.ownerDocument.createElement("br");
    // Keep the caret in the empty run so typed text inherits its font and
    // the first span remains the run the user can select.
    const inRun = !before && original.length === 1 && space.parentElement?.tagName === "SPAN";
    if (inRun) space.replaceWith(placeholder);
    else {
      space.data = original.replace(/[\u00a0 ]/, "");
      el.append(placeholder);
    }
    if (isPlaceholderBreak(placeholder) && blockContentText(el) === before) return;
    if (inRun) placeholder.replaceWith(space);
    else placeholder.remove();
    space.data = original;
  }

  /**
   * Whether wiring makes this block editable: true, false (shown but locked: a deleted table row,
   * a moved-away paragraph), or null (not a text block, or one the projection does not address).
   */
  private blockEditability(el: HTMLElement): boolean | null {
    if (!EDITABLE_TAGS.has(el.tagName) && !this.isEditableTextBoxParagraph(el)) return null;
    if (
      el.closest("tr[class$='row-del'], tr[class*='row-del ']") ||
      el.querySelector(":scope > del[class$='move-from'], :scope > del[class*='move-from ']")
    ) return false;
    const unid = el.getAttribute("data-anchor");
    // Only blocks the markdown projection addresses are editable via the text path. This INCLUDES
    // table-cell paragraphs (the projection indexes them), so cell text IS editable. Table-aware
    // key handling keeps structural edits safe while still providing Word-style cell navigation
    // (see onKeydown). Anything the projection does not index (unstamped content) stays read-only.
    // A band block is authoritative via its stamped `data-hf-anchor` even when the unid map
    // resolves that unid to a different part (content-addressed unids collide across parts).
    if (!unid || !this.anchorIdOf(el)) return null;
    return true;
  }

  /** An editable block's contenteditable attributes: the block's and its uneditable pieces'. */
  private markEditable(el: HTMLElement): void {
    setContentEditable(el, "true");
    // Generated chrome (list number/bullet, footnote/endnote citation markers, note backrefs) is
    // not editable content — keep the caret out so offsets stay aligned with the run text, and so
    // a citation marker can't be deleted directly (which would orphan its note definition).
    el.querySelectorAll<HTMLElement>(GENERATED_CHROME_SELECTOR)
      .forEach((m) => setContentEditable(m, "false"));
    // A Word horizontal line is an empty box, which a click could otherwise put the caret in: what was then typed
    // went into the 1.5pt line, out of sight. Like a picture, it is an object the caret passes, not text.
    el.querySelectorAll<HTMLElement>("[data-docx-hr]").forEach((m) => setContentEditable(m, "false"));
  }

  /**
   * Page view: give the staged source the contenteditable attributes wiring would give its page
   * copies, before pagination measures it. An editable block wraps its lines differently (the
   * browser's overflow-wrap: break-word and line-break: after-white-space for editable text), so
   * the pages are measured as they are shown, and wiring the copies changes no layout: it was a
   * second layout of the whole document (~0.3 s of a 440-page novel at 4x CPU throttle).
   */
  private markStagedEditable(staging: HTMLElement): void {
    staging.querySelectorAll<HTMLElement>("[data-anchor]").forEach((el) => {
      // Not a note's paragraphs: the paginator splits a long note across pages only where its paragraph has no
      // contenteditable (`canRangeFragmentParagraph`), and the note area's lines are few; wiring marks them.
      if (el.closest("#pagination-footnote-registry")) return;
      const editable = this.blockEditability(el);
      if (editable === true) this.markEditable(el);
      else if (editable === false) setContentEditable(el, "false");
    });
  }

  private wireBlocks(root: HTMLElement): void {
    const outer = this.liftedDrawingsDuringWiring;
    if (this.options.paginated && !outer) {
      this.liftedDrawingsDuringWiring = Array.from(this.container.querySelectorAll<HTMLElement>("[data-docx-drawing-anchor]"))
        .filter((el) => liftedDrawingHomes.has(el));
    }
    try { root.querySelectorAll<HTMLElement>("[data-anchor]").forEach((el) => this.wireBlock(el)); }
    finally { this.liftedDrawingsDuringWiring = outer; }
  }

  private wireBlock(el: HTMLElement): void {
    // The paginator gives every line its font's unrounded height before it lays pages out. A block
    // rendered afresh after an edit has not had that pass; without it, it would advance at
    // Chromium's whole-pixel pitch while the rest of the page does not (issue #1151).
    const boxParagraph = !!textBoxOf(el);
    if (boxParagraph) {
      if (this.wiredBoxParagraphs.has(el)) return;
      this.wiredBoxParagraphs.add(el);
    } else {
      // A repaint swaps the paragraph that anchors a text box, and wires only it: the box's
      // paragraphs come with it (in page view, lifted out of it into the page box).
      const boxes = [...Array.from(el.querySelectorAll<HTMLElement>(TEXT_BOX_SELECTOR)),
        ...(this.options.paginated ? this.liftedDrawingsOf(el) : [])];
      for (const box of boxes)
        box.querySelectorAll<HTMLElement>("[data-anchor]").forEach((b) => { if (textBoxOf(b)) this.wireBlock(b); });
    }
    if (this.options.paginated && el.isConnected && !this.linesAlreadyMeasured)
      timed("wire:line-heights", () => applyUnroundedNormalLineHeights(el));
    const editable = this.blockEditability(el);
    if (editable === false) setContentEditable(el, "false");
    if (editable !== true) return;
    this.markEditable(el);
    ensureListMarkerSeparator(el);
    // (a click on one puts the caret just after it, as Word does: a non-editable box would otherwise take no caret)
    el.addEventListener("mousedown", (e) => {
      const line = e.button === 0 ? (e.target as Element | null)?.closest?.("[data-docx-hr]") : null;
      if (!line || !el.contains(line)) return;
      e.preventDefault();
      el.focus({ preventScroll: true });
      const range = document.createRange();
      range.setStartAfter(line);
      range.collapse(true);
      const selection = window.getSelection();
      selection?.removeAllRanges();
      selection?.addRange(range);
    });
    const noteNumber = el.querySelector<HTMLElement>(NOTE_NUMBER_SELECTOR);
    if (noteNumber) this.noteNumbers.set(el, noteNumber.cloneNode(true) as HTMLElement);
    // Page-number fields are atomic, and remember their cached result so per-page substitution
    // in the page view never shifts the offset space (see `fieldText`).
    adoptFields(el, this.fieldTexts);
    for (const type of ["click", "auxclick"]) el.addEventListener(type, stopFieldLink, true);
    this.placeholderSpaceToBreak(el);
    // Baseline for the commit diff: CONTENT text (list markers + injected bidi marks excluded),
    // matching the session's flat run-text offset space.
    markCommitted(el);
    // A single no-break space can also be the paragraph's entire authored text. Only this ambiguous
    // baseline needs a session lookup. Record zero padding so commands and typing keep that character.
    if (committedTexts.get(el) === "\u00a0" && this.sessionTextOf(this.anchorIdOf(el) ?? "") === "\u00a0") {
      committedPadding.set(el, { start: 0, end: 0 });
    }
    el.addEventListener("focus", () => {
      this.activeBlock = el;
      // Follow the caret's section so a cover-page-plus-body document shows the stories that
      // actually apply. Focusing a BAND block must not re-sync: it has no governing section of
      // its own, and re-resolving would clobber the user's kind selection.
      if (this.region && !this.isBandBlock(el)) this.syncRegionToBody(el);
      this.region?.noteFocus(el);
    });
    el.addEventListener("blur", event => this.commitBlock(el, event.relatedTarget));
    // In continuous view a text box sits inside the paragraph that anchors it: what is typed in
    // the box's paragraphs bubbles up to that paragraph, whose handlers leave it to the box's.
    const own = (ev: Event) => !(ev.target instanceof Node) || this.editableBlockOf(ev.target) === el;
    el.addEventListener("input", (ev) => {
      if (!own(ev)) return;
      this.dropPicturesFromElsewhere(el, ev as InputEvent);
      noteEnteredNbsp(el, ev);
      keepPlaceholderBreakLast(el, ev);
      restoreCaretHolder(el, ev as InputEvent);
      noteTypedSpace(el, ev);
      this.onTypingInput(el, ev as InputEvent);
      // Once the edit is done: a command that fires this event (Shift+Enter's line break, a deletion of its own) goes on.
      if (!(ev as InputEvent).isComposing) queueMicrotask(() => this.settleCodeMarkers(el));
    });
    el.addEventListener("beforeinput", (ev) => {
      if (!own(ev)) return;
      noteEnteredNbsp(el, ev);
      editSelectionHoldingFields(el, ev as InputEvent);
      guardChromeDeletion(el, ev as InputEvent);
      deleteAdjacentWhitespaceAtom(el, ev as InputEvent);
      deleteAdjacentFieldAtom(el, ev as InputEvent);
      stopAtCitation(el, ev as InputEvent);
      pasteFieldsAsShown(ev as InputEvent);
      noteDeletionStart(el, ev as InputEvent);
    });
    el.addEventListener("keydown", (ev) => { if (own(ev)) this.onKeydown(el, ev as KeyboardEvent); });
    el.addEventListener("dragstart", (ev) => { if (own(ev)) keepAtomsFromDrag(ev); });
    el.addEventListener("mouseup", (ev) => { if (own(ev)) keepCaretBesideFields(ev); });
    el.addEventListener("compositionstart", (ev) => { if (own(ev)) composeBesideFields(ev); });
    el.addEventListener("compositionend", (ev) => { if (own(ev)) restoreCancelledComposition(ev); });
    // A composition's last input comes while it composes: its code markers settle as it ends, after what it took is
    // put back.
    el.addEventListener("compositionend", (ev) => { if (own(ev)) queueMicrotask(() => this.settleCodeMarkers(el)); });
    // A band block re-rendered by an incremental swap is a fresh DOM node; re-adopt it (with the
    // anchor its caller already stamped) so the band chrome can still address it.
    const stamped = el.getAttribute("data-hf-anchor");
    if (stamped && this.region?.contains(el)) this.region.adoptBlock(el, stamped);
  }

  /**
   * Replace `oldEl` with `newNodes`, suppressing the re-entrant blur→commit that removing a focused
   * block fires (see `replacing`), AND tolerating the case where a synchronous blur during focus
   * transfer detaches `oldEl` between the caller's checks and here. `replaceWith` then throws
   * NotFoundError ("node … no longer a child … moved in a blur event handler") — `isConnected`
   * alone doesn't catch this race. The session is already updated, so a skipped/failed visual swap
   * leaves correct content (the typed DOM); the next commit or remount reconciles it. This is why
   * the catch is silent rather than rethrowing — there's no lost data, only a deferred re-render.
   * Returns true if the swap happened.
   */
  private replaceNode(oldEl: HTMLElement, ...newNodes: Node[]): boolean {
    const prev = this.replacing;
    this.replacing = true;
    try {
      if (!oldEl.parentNode) return false;
      // The block's table or note keeps its signature through a swap of the block alone, and that signature describes it
      // before the change: an undo would match it and leave the change on screen.
      this.dropStaleSignatures(oldEl);
      // A paginated note's number is chrome inside its first paragraph, drawn from the whole
      // note's context; a single-block render of that paragraph has none. A text edit never
      // changes it, so the paragraph that replaces the numbered one keeps it. The copy kept at
      // wiring covers a block whose selection was replaced across the number.
      const number = oldEl.querySelector(NOTE_NUMBER_SELECTOR) ?? this.noteNumbers.get(oldEl);
      const first = newNodes.find((node): node is HTMLElement => node.nodeType === 1);
      if (number && first && !first.querySelector(NOTE_NUMBER_SELECTOR)) {
        first.prepend(number.cloneNode(true));
      }
      const lifted = this.options.paginated ? this.liftedDrawingsOf(oldEl) : [];
      oldEl.replaceWith(...newNodes);
      if (first && this.options.paginated) carryPageSplit(oldEl, first);
      if (lifted.length > 0) this.reliftDrawings(lifted, newNodes);
      return true;
    } catch {
      return false;
    } finally {
      this.replacing = prev;
    }
  }

  /** Commit a block edit on blur: diff → run-preserving session op → re-render only this block. */
  private commitBlock(el: HTMLElement, focusTarget: EventTarget | null): void {
    try {
      this.commitBlockNow(el, focusTarget);
    } finally {
      this.reportFinishedCommit();
    }
  }

  private commitBlockNow(el: HTMLElement, focusTarget: EventTarget | null): void {
    if (this.closed || this.replacing) return;
    const unid = el.getAttribute("data-anchor");
    if (!unid) return;
    const fullId = this.anchorIdOf(el);
    if (!fullId) return;

    const result = this.commitOrRestore(el, fullId);
    if (!result?.success) return; // no change, or refused and restored
    this.dropStaleSignatures(el);

    const newAnchor = result.modified?.[0]?.id ?? fullId;
    const newUnid = result.modified?.[0]?.unid ?? unid;
    if (this.remountSplitParagraph(el, undefined, focusTarget)) {
      this.options.onEdit?.({ anchorId: newAnchor, unid: newUnid });
      return;
    }

    if (this.keepsListItemAsShown(el)) {
      if (this.keepAddressesTheSessionKept(el, newAnchor)) {
        markCommitted(el);
        this.options.onEdit?.({ anchorId: newAnchor, unid: newUnid });
      } else this.showAgain(el, result.modified?.[0], false, null);
      return;
    }

    // Re-render ONLY this block from the live session for canonical HTML. Swapping the
    // just-blurred node here is safe (verified — focus stays on the newly-clicked block).
    const html = this.renderBlockHtml(newAnchor);
    if (html.charCodeAt(0) !== 0x7b /* not an error object */) {
      const fresh = new DOMParser().parseFromString(html, "text/html").body.firstElementChild as HTMLElement | null;
      if (fresh && this.remountSplitParagraph(el, fresh, focusTarget)) {
        this.options.onEdit?.({ anchorId: newAnchor, unid: newUnid });
        return;
      }
      const inBand = this.isBandBlock(el);
      if (fresh && this.replaceNode(el, fresh)) {
        // Band blocks resolve through `data-hf-anchor`; their unid can collide with another
        // part's, so writing it into the map would corrupt that entry (see anchorIdOf).
        if (inBand) {
          this.region!.adoptBlock(fresh, newAnchor);
        } else {
          this.unidToFullId.delete(unid);
          this.unidToFullId.set(newUnid, newAnchor);
        }
        this.wireBlock(fresh);
        if (this.activeBlock === el) this.activeBlock = fresh; // keep ribbon target valid
        // The throwaway render numbers citation markers from 1 — repair in place.
        this.maybeRenumberNotes(fresh);
        if (inBand) this.region!.afterStoryEdit(fresh);
      }
    }

    this.options.onEdit?.({ anchorId: newAnchor, unid: newUnid });
  }

  // ─── M2: structural editing ──────────────────────────────────────────

  private onKeydown(el: HTMLElement, ev: KeyboardEvent): void {
    if (this.closed) return;
    if (this.cellSel && this.cellSelectionKey(ev)) return;
    // Any key but a vertical step ends a run of steps, so the next one starts from the caret's own column.
    const vertical = (ev.key === "ArrowUp" || ev.key === "ArrowDown")
      && !ev.shiftKey && !ev.ctrlKey && !ev.metaKey && !ev.altKey && !ev.isComposing;
    if (!vertical) this.verticalGoal = null;
    if (this.crossBlockKey(el, ev) || this.moveCaretAcrossBlocks(el, ev)) return;
    if (vertical) this.keepColumnThroughBrowserStep(el, ev);
    moveAcrossDirectionMarks(el, ev);
    deleteAcrossDirectionMarks(el, ev);
    moveAcrossFieldAtom(el, ev);
    moveAcrossTab(el, ev);
    // End and Home past a tab's layout wrapper (Shift+End and Shift+Home: extendSelectionByKey)
    if ((ev.key === "End" || ev.key === "Home") && !ev.shiftKey && !ev.ctrlKey && !ev.metaKey && !ev.altKey && !ev.defaultPrevented) {
      const sel = el.ownerDocument.defaultView?.getSelection();
      const to = sel?.focusNode ? lineBoundaryAcrossTabs(el, { node: sel.focusNode, offset: sel.focusOffset }, ev.key === "End") : null;
      if (sel && to) {
        ev.preventDefault();
        sel.collapse(to.node, to.offset);
        const at = caretOffsetIn(el);
        if (at !== null) collapseAtContentOffset(el, sel, at);
        // End goes past the note citations (and other content that takes no room in the text) that end its line, as in
        // Word: the offset names both their sides, and the caret landed before them.
        if (ev.key === "End" && at !== null && sel.rangeCount) {
          const caret = sel.getRangeAt(0);
          const line = caret.getClientRects()[0] ?? caret.getBoundingClientRect();
          const { here } = islandsAt(el, caret);
          const onLine = here.filter((island) => {
            const r = island.getBoundingClientRect();
            const mid = (r.top + r.bottom) / 2;
            return r.height > 0 && mid >= line.top - 2 && mid <= line.bottom + 2;
          });
          if (onLine.length > 0) placeCaretPast(el, at, here.indexOf(onLine[onLine.length - 1]) + 1);
        }
      }
    }
    moveToLineEnd(el, ev);
    // Common formatting / history shortcuts.
    if ((ev.ctrlKey || ev.metaKey) && !ev.altKey) {
      const k = (ev.key ?? "").toLowerCase();
      const fmt: Record<string, FormatKey> = { b: "bold", i: "italic", u: "underline" };
      if (fmt[k]) { ev.preventDefault(); this.format(fmt[k]); return; }
      if (k === "z") { ev.preventDefault(); ev.shiftKey ? this.redo() : this.undo(); return; }
      if (k === "y") { ev.preventDefault(); this.redo(); return; }
      // Word's Copy Formatting / Paste Formatting (Format Painter from the keyboard).
      if (k === "c" && ev.shiftKey) { ev.preventDefault(); this.copyFormatting(); return; }
      if (k === "v" && ev.shiftKey) { ev.preventDefault(); this.pasteFormatting(); return; }
    }
    // Shift+F3: Word's Change Case cycle.
    if (ev.key === "F3" && ev.shiftKey && !ev.ctrlKey && !ev.metaKey && !ev.altKey) {
      ev.preventDefault();
      this.changeCase("cycle");
      return;
    }
    // Backspace just after a Word horizontal line, or Delete just before one, deletes the line, as in Word: it has
    // no text, so the text path cannot reach it.
    if ((ev.key === "Backspace" || ev.key === "Delete") && !ev.ctrlKey && !ev.metaKey && !ev.altKey && !ev.shiftKey
      && !ev.isComposing) {
      const line = horizontalLineBesideCaret(el, ev.key === "Backspace" ? "before" : "after");
      if (line) {
        ev.preventDefault();
        this.removeHorizontalLine(el, line);
        return;
      }
    }
    // Ctrl+Alt+Shift+V: paste the text only.
    if ((ev.ctrlKey || ev.metaKey) && ev.altKey && ev.shiftKey && (ev.key ?? "").toLowerCase() === "v") {
      ev.preventDefault();
      void this.pasteFromClipboard("text");
      return;
    }
    // Inside a table cell, Backspace at the cell's start does not merge across the cell
    // boundary (mid-text Backspace still deletes normally). Enter splits the cell paragraph
    // WITHIN the same cell — the engine keeps the new w:p in the w:tc, so the grid is unchanged.
    // Tab navigation is handled explicitly below; at the final cell it uses the existing safe
    // whole-table row insertion path to match Word's add-a-row behavior.
    const inTableCell = !!el.closest("table");

    // Plain Tab / Shift+Tab moves between table cells. Outside tables it retains list
    // nest/un-nest behavior. Modified Tab chords remain available to the browser/platform.
    if (ev.key === "Tab" && !ev.ctrlKey && !ev.metaKey && !ev.altKey && !ev.isComposing) {
      if (inTableCell) {
        ev.preventDefault();
        this.navigateTableCell(el, ev.shiftKey);
        return;
      }
      // In a list item, as in Word: Tab at the item's start (or over a selection) and Shift+Tab
      // change the level; Tab with the caret inside the text types a tab.
      const sel = el.ownerDocument.defaultView?.getSelection();
      const caretInText = !!sel?.isCollapsed && (caretOffsetIn(el) ?? 0) > 0;
      if (isListBlock(el) && (ev.shiftKey || !caretInText)) {
        ev.preventDefault();
        this.activeBlock = el;
        this.setListLevel(ev.shiftKey ? -1 : 1);
        return;
      }
      // Anywhere else Tab types a tab character (Word's), instead of moving the focus out of
      // the document. Shift+Tab has nothing to do outside a list and a table.
      ev.preventDefault();
      if (!ev.shiftKey) this.insertTabAtCaret(el);
      return;
    }
    // Shift+Enter inserts an intra-paragraph line break (a real w:br on commit),
    // not a paragraph split. Deterministic across browsers and allowed in cells
    // (a line break changes no table structure).
    if (ev.key === "Enter" && ev.shiftKey && !ev.isComposing) {
      ev.preventDefault();
      this.insertLineBreakAtCaret(el);
      return;
    }
    // Ctrl+Enter is the page break (Word's), which the host's shortcut handles.
    if (ev.key === "Enter" && (ev.ctrlKey || ev.metaKey)) return;
    // Beside a link's code markers the key acts past them: at the start of the display text of a link that opens the
    // paragraph, Backspace is then at the paragraph's start, and Enter at the start of any link's display text splits
    // before the link. (Shift+Enter, above, is a line break in the display text.)
    if ((ev.key === "Backspace" || ev.key === "Delete" || ev.key === "Enter") && !ev.isComposing) {
      stepOverCodeMarkers(el, ev.key !== "Delete");
    }
    if (ev.key === "Enter" && !ev.shiftKey && !ev.isComposing) {
      ev.preventDefault();
      // Outline View: Enter at a collapsed heading's end starts a heading after its hidden part, as
      // in Word; inside its text the heading opens first.
      if (this.outlineLayer && el.hasAttribute("data-outline-collapsed")) {
        const id = this.anchorIdOf(el);
        const sel = window.getSelection();
        const atEnd = !!sel?.isCollapsed && (caretOffsetIn(el) ?? 0) >= trimSpaces(blockContentText(el)).length;
        if (id && atEnd && this.insertHeading(id, "after")) return;
        this.outlineExpand();
      }
      // Splits at the caret — in a cell this stacks a second paragraph within the same
      // w:tc (grid unchanged); in the body it splits the paragraph as before.
      this.splitAtCaret(el);
    } else if (ev.key === "Backspace") {
      const sel = typeof window !== "undefined" ? window.getSelection() : null;
      // An empty paragraph shows a placeholder space the caret can sit after: it is at its start.
      // A tab or a line break is content, not placeholder padding.
      const atStart = (caretOffsetIn(el) === 0 || trimSpaces(blockContentText(el)).length === 0)
        && !objectBesideCaret(el, "before") && !citationBesideCaret(el, true);
      if (sel && sel.isCollapsed && atStart) {
        // A paginated note's first paragraph opens with its number, which is not run text, and
        // the note is its own story: there is nothing before the text to delete or merge into.
        if (el.querySelector(NOTE_NUMBER_SELECTOR)) {
          ev.preventDefault();
          return;
        }
        // In a table cell the paragraph joins the one before it in the same cell; at the cell's
        // first paragraph there is nothing to join (as in Word, the cell boundary stays).
        const prev = this.joinableNeighbour(el, -1);
        // At a section's first paragraph (or in an empty one that only ends its section) Backspace
        // removes the section break, as Word's Backspace over a break mark does.
        const sectionBreak = !inTableCell && !this.isBandBlock(el) ? this.sectionBreakAround(el, -1) : null;
        if (sectionBreak) {
          ev.preventDefault();
          this.removeBreak(sectionBreak, el);
          return;
        }
        if (inTableCell && !prev) {
          ev.preventDefault();
          return;
        }
        if (prev) {
          ev.preventDefault();
          // The previous paragraph's mark is already a pending deletion (a tracked join waiting
          // for review), so the two are joined already. As in Word, Backspace steps over the
          // struck pilcrow and removes the live character before it, instead of joining again.
          if (prev.querySelector(DELETED_PARAGRAPH_MARK_SELECTOR)) {
            placeCaretAtOffset(prev, blockContentText(prev).length);
            deleteLiveCharacterBeyond(prev, "deleteContentBackward");
            return;
          }
          this.mergeWithPrevious(prev, el);
        }
      }
    } else if (ev.key === "Delete" && !ev.ctrlKey && !ev.metaKey && !ev.altKey && !ev.shiftKey) {
      // Delete at a paragraph's end joins the next paragraph to it, as in Word (in a table cell,
      // only the next paragraph of the same cell). Anywhere else the browser deletes as usual.
      const sel = typeof window !== "undefined" ? window.getSelection() : null;
      const at = sel?.isCollapsed ? caretOffsetIn(el) : null;
      // Beside a note citation the browser's own deletion is left to its guard (`deleteAdjacentFieldAtom`), which keeps it.
      // The end of a part the page view splits off is not the paragraph's while the session holds text past it.
      if (at === null || trimSpaces(blockContentText(el).slice(at)).length > 0 || objectBesideCaret(el, "after")
        || citationBesideCaret(el, false) || (el.dataset.docxSplitParagraph === "true"
          && trimSpaces(this.sessionTextOf(this.anchorIdOf(el) ?? "")?.slice(at) ?? "").length > 0)) return;
      // At a section's last paragraph Delete removes the break after it, as Word's Delete on a
      // break mark does.
      const sectionBreak = !inTableCell && !this.isBandBlock(el) ? this.sectionBreakAround(el, 1) : null;
      if (sectionBreak) {
        ev.preventDefault();
        this.removeBreak(sectionBreak, el);
        return;
      }
      const next = this.joinableNeighbour(el, 1);
      if (!next || next.querySelector(NOTE_NUMBER_SELECTOR)) {
        if (inTableCell) ev.preventDefault();
        return;
      }
      // A pending deletion of either paragraph mark (a tracked join) is left to the browser's own
      // editing, as Backspace leaves the struck pilcrow.
      if (el.querySelector(DELETED_PARAGRAPH_MARK_SELECTOR) || next.querySelector(DELETED_PARAGRAPH_MARK_SELECTOR)) return;
      // So is a paragraph with a shown deletion: the caret may sit before deleted text, which is not
      // the paragraph's end.
      if (el.querySelector(RENDERED_TEXT_DELETION_SELECTOR)) return;
      ev.preventDefault();
      this.mergeWithPrevious(el, next);
    }
  }

  /** The section break Backspace (`step` -1, at `el`'s start) or Delete (+1, at its end) would
   *  remove: the one between `el` and the body paragraph before or after it when they are in
   *  different sections, or the one `el` ends when it is an empty paragraph that only holds it. */
  private sectionBreakAround(el: HTMLElement, step: -1 | 1): string | null {
    const body = this.editableList().filter((b) => !this.isBandBlock(b) && !b.closest("td, th") && !textBoxOf(b));
    const i = body.indexOf(el);
    if (i < 0) return null;
    const key = this.sectionKeyOf(el);
    const next = body[i + 1];
    const endsSection = !!next && this.sectionKeyOf(next) !== key;
    if (endsSection && (step === 1 || /^[\s\u00a0]*$/.test(blockContentText(el)))) return this.sectionBreakAfter(el);
    const prev = body[i - 1];
    if (step === -1 && prev && this.sectionKeyOf(prev) !== key) return this.sectionBreakAfter(prev);
    return null;
  }

  /** The editable paragraph before (`step` -1) or after (+1) `el` that Backspace or Delete may join
   *  it with: inside a table cell only one of the same cell, and never a table cell's paragraph
   *  from outside the table; inside a text box only one of the same box. */
  private joinableNeighbour(el: HTMLElement, step: -1 | 1): HTMLElement | null {
    // Among its story's blocks: page view shows a header or footer opened in place among the body's (#1961).
    const all = this.storyBlocks(el);
    const i = all.indexOf(el);
    const other = i < 0 ? null : all[i + step] ?? null;
    if (!other) return null;
    // (Outline View: nothing joins text the view hides)
    if (this.outlineLayer && isOutlineHidden(other)) return null;
    const cell = el.closest("td, th");
    return cell ? (other.closest("td, th") === cell ? other : null) : (other.closest("td, th") ? null : other);
  }

  /** Editable cells in visual document order, excluding cells from any nested table. */
  private tableCellsFor(el: HTMLElement): { cells: HTMLElement[]; index: number } | null {
    const cell = el.closest<HTMLElement>("td, th");
    const table = cell?.closest<HTMLTableElement>("table");
    if (!cell || !table) return null;
    const cells = Array.from(table.querySelectorAll<HTMLElement>("td, th"))
      .filter((candidate) => candidate.closest("table") === table);
    const index = cells.indexOf(cell);
    return index >= 0 ? { cells, index } : null;
  }

  /** First addressable paragraph in a cell, fenced against nested-table descendants. */
  private editableInCell(cell: HTMLElement): HTMLElement | null {
    return Array.from(
      cell.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'),
    ).find((block) => block.closest("td, th") === cell) ?? null;
  }

  /** Word-style cell navigation: Shift+Tab goes back, Tab goes forward, and Tab at the
   *  final cell appends a row before entering its first cell. The first cell is a hard
   *  boundary for Shift+Tab so focus never leaks out of the editor table. */
  private navigateTableCell(el: HTMLElement, backwards: boolean): void {
    const state = this.tableCellsFor(el);
    if (!state) return;
    const adjacent = state.cells[state.index + (backwards ? -1 : 1)];
    if (adjacent) {
      const target = this.editableInCell(adjacent);
      if (target) placeCaretAtOffset(target, 0);
      return;
    }
    if (backwards) return;

    // The current block may contain uncommitted typing. insertTableRow flushes it before the
    // structural edit, then reconcile/remount restores focus by block index. Resolve the new
    // adjacent cell from that fresh DOM rather than retaining a node from the replaced table.
    this.activeBlock = el;
    this.insertTableRow("below");
    const fresh = this.activeBlock ? this.tableCellsFor(this.activeBlock) : null;
    if (!fresh) return;
    const target = fresh.cells[fresh.index + 1];
    const block = target ? this.editableInCell(target) : null;
    if (block) placeCaretAtOffset(block, 0);
  }

  /** Shift+Enter: insert an intra-paragraph line break at the caret. Delegates to the
   *  native `insertLineBreak` command, which inserts a <br> AND positions the caret
   *  after it correctly (handling the browser's bogus trailing-<br> rule) so typing
   *  continues on the new line. Commits (on blur) as a w:br via the "  \n" hard break
   *  the serializer emits for a <br>. */
  private insertLineBreakAtCaret(block: HTMLElement): void {
    if (typeof document !== "undefined" && typeof document.execCommand === "function") {
      const selection = block.ownerDocument.defaultView?.getSelection();
      const range = selection?.rangeCount ? selection.getRangeAt(0) : null;
      const before = blockContentText(block).length;
      const start = range ? contentOffsetOf(block, range.startContainer, range.startOffset) : 0;
      const end = range ? contentOffsetOf(block, range.endContainer, range.endOffset) : 0;
      const breaks = new Set(Array.from(block.querySelectorAll("br")));
      // What follows the caret: the text fields that show nothing count, and whether anything shows.
      const hidden = liveFields(block).filter((field) => !stripBidi(field.textContent ?? "") && elementOffset(block, field) >= end)
        .reduce((n, field) => n + stripBidi(fieldText(field)).length, 0);
      const tail = block.ownerDocument.createRange();
      tail.selectNodeContents(block);
      if (range) tail.setStart(range.endContainer, range.endOffset);
      const showsNothingAfter = !stripBidi(tail.toString()).trim();
      document.execCommand("insertLineBreak");
      // Where the new line would hold no place for the caret, Chromium inserts a second break to hold it: a BR, or with
      // pre-wrap a literal LF. At the paragraph's end that break is the caret's placeholder, which the paragraph's end
      // holds, so a terminal LF becomes a BR. Before fields that show nothing it was counted as another line break (issue
      // #1898), so it goes. Before content that shows but takes no caret, as a field atom or a tracked deletion, it was
      // counted too (issues #1912, #1914): a direction mark holds the caret there instead, a character the page shows as
      // nothing and every offset and commit leaves out, as it leaves out the marks the converter writes.
      if (blockContentText(block).length !== before - (end - start) + 2) return;
      const added = Array.from(block.querySelectorAll("br")).filter((br) => !breaks.has(br) && !br.hasAttribute("data-docx-break"));
      let extra: ChildNode = added[1];
      if (added.length !== 2) {
        const { node, offset } = contentPositionIn(block, start + 2);
        if (node.nodeType !== 3 || node.textContent?.[offset - 1] !== "\n") return;
        extra = (node as Text).splitText(offset - 1).splitText(1).previousSibling!;
      }
      if (showsNothingAfter && end + hidden === before) {
        if (extra.nodeType === 3) extra.replaceWith(extra = block.ownerDocument.createElement("br"));
        if (!isPlaceholderBreak(extra as HTMLElement)) {
          extra.remove();
          if (!Array.from(block.querySelectorAll("br")).some(isPlaceholderBreak)) block.append(block.ownerDocument.createElement("br"));
        }
        placeCaretAtOffset(block, start + 1);
        return;
      }
      const rtl = extra.parentElement && getComputedStyle(extra.parentElement).direction === "rtl";
      const mark = rtl ? "\u200F" : "\u200E";
      const holder = block.ownerDocument.createTextNode(mark);
      caretHolders.set(holder, mark);
      extra.replaceWith(holder);
      selection?.collapse(holder, 1);
    }
  }

  /** Enter: split the block at the caret into two paragraphs. */
  private splitAtCaret(el: HTMLElement): void {
    if (this.refusesText(el)) return;
    const rawOffset = caretOffsetIn(el);
    // Content at the split that holds no caret stays on the side of the caret it was on: after it, at the end of this
    // paragraph (issue #1958); before it, it goes into the new one, and the caret goes back to its side there (issues
    // #1926, #1940).
    const side = splitSideAt(el);
    const placeCaret = (block: HTMLElement) => {
      if (side !== "before") return placeCaretAtOffset(block, 0);
      placeCaretAtStart(block);
      // Before a picture or a field that shows nothing the new paragraph starts with too (#1961): offset 0 is after one.
      const selection = block.ownerDocument.defaultView?.getSelection();
      if (selection?.rangeCount && islandsBefore(block, selection.getRangeAt(0)) > 0) placeCaretPast(block, 0, 0);
    };
    const unid = el.getAttribute("data-anchor");
    if (rawOffset == null || !unid) return;
    let fullId = this.anchorIdOf(el);
    if (!fullId) return;
    const idx = this.blockIndex(el); // capture before the op (for list remount focus)
    // Whether this paragraph is rendered inside a border <div> — captured before the DOM mutates.
    const wrappedInBorder = inBorderWrapper(el);
    fullId = this.syncBlock(el, fullId); // flush any uncommitted typing first
    if (!fullId) return;
    // The session commits trimmed text, so map the DOM caret offset into the trimmed run-text
    // offset (else an overshoot — e.g. a placeholder leading space — is rejected and Enter is lost), measured after the
    // sync.
    const offset = trimmedSplitOffset(el, caretOffsetIn(el) ?? rawOffset);
    const res = this.parseEdit(this.exports.DocxSessionBridge.SplitParagraph(this.handle, fullId, offset, side ?? ""));
    if (!res.success) return;
    const first = res.modified?.[0];
    const second = res.created?.[0];
    if (!first || !second) return;

    // Splitting a list item makes a continuing list item, and splitting a bordered paragraph (e.g.
    // a horizontal rule) yields a new paragraph whose border status differs — both need a whole-
    // document re-render so numbering continues / border <div>s regroup correctly. An in-place node
    // swap would leave the new paragraph inside the old border div (the rule's line under its text).
    if (this.affectsList(res) || wrappedInBorder || this.spansPages(el)) {
      // A header or footer is drawn again whole, which leaves the caret at its end: the new paragraph is found there.
      const band = this.region?.bandOf(el);
      this.refreshAfter(el, idx + 1, false);
      const created = band ? band.querySelector<HTMLElement>(`[data-hf-anchor="${second.id}"]`) : this.activeBlock;
      if (created && (side === "before" || band)) placeCaret(created);
      this.options.onEdit?.({ anchorId: second.id, unid: second.unid });
      return;
    }

    const [firstEl, secondEl] = this.renderTwo(first.id, second.id);
    if (!firstEl || !secondEl) return;

    // el is the focused block — replaceNode guards the re-entrant blur→commit and tolerates a
    // node detached mid-focus-transfer; replacing with both new blocks at once keeps them adjacent.
    const inBand = this.isBandBlock(el);
    if (!this.replaceNode(el, firstEl, secondEl)) return;
    // Band blocks resolve through `data-hf-anchor` (their unids can collide across parts).
    if (inBand) {
      this.region!.adoptBlock(firstEl, first.id);
      this.region!.adoptBlock(secondEl, second.id);
    } else {
      this.unidToFullId.delete(unid);
      this.unidToFullId.set(first.unid, first.id);
      this.unidToFullId.set(second.unid, second.id);
    }
    this.wireBlock(firstEl);
    this.wireBlock(secondEl);
    if (inBand) this.region!.afterStoryEdit(secondEl);
    placeCaret(secondEl);
    this.options.onEdit?.({ anchorId: second.id, unid: second.unid });
  }

  /** Backspace at block start: merge this block into the previous one. */
  private mergeWithPrevious(prev: HTMLElement, el: HTMLElement): void {
    const prevUnid = prev.getAttribute("data-anchor");
    const thisUnid = el.getAttribute("data-anchor");
    if (!prevUnid || !thisUnid) return;
    let prevId = this.anchorIdOf(prev);
    let thisId = this.anchorIdOf(el);
    if (!prevId || !thisId) return;

    const prevIdx = this.blockIndex(prev); // capture before the op
    // Either side rendered inside a border <div> means the merge changes border grouping — captured
    // before the DOM mutates so the post-merge branch can force a full re-render.
    const wrappedInBorder = inBorderWrapper(prev) || inBorderWrapper(el);
    prevId = this.syncBlock(prev, prevId);
    thisId = this.syncBlock(el, thisId);
    if (!prevId || !thisId) return;
    // The merge boundary, where the caret goes: the text the session holds (an empty paragraph shows a placeholder space
    // that is no text of its own).
    const caret = (this.sessionTextOf(prevId) ?? blockContentText(prev)).length;
    const listItem = prevId.startsWith("li:"); // (an empty list item goes with the join: the list renumbers)

    const res = this.parseEdit(this.exports.DocxSessionBridge.MergeParagraphs(this.handle, prevId, thisId));
    if (!res.success) return;
    const merged = res.modified?.[0];
    if (!merged) return;

    // Merging list items renumbers the list, and merging across a border <div> boundary changes the
    // border grouping — both need a whole-document re-render (caret at the merge boundary). So does a
    // tracked merge, which removes nothing: both paragraphs stay until the deleted paragraph mark
    // is accepted, so the second must not be dropped from the page.
    if (this.affectsList(res) || listItem || wrappedInBorder || !res.removed?.length
      || this.spansPages(prev) || this.spansPages(el)) {
      const inBand = this.isBandBlock(prev);
      this.refreshAfter(el, prevIdx, true);
      // (joined, the paragraph runs on past the boundary)
      const joined = this.editableList()[prevIdx];
      if (res.removed?.length && !inBand && joined && this.anchorIdOf(joined) === merged.id) placeCaretAtOffset(joined, caret);
      this.options.onEdit?.({ anchorId: merged.id, unid: merged.unid });
      return;
    }

    const mergedEl = this.renderInto(merged.id);
    if (!mergedEl) return;

    // prev may be focused — replaceNode guards re-entrancy and tolerates a detached node.
    const inBand = this.isBandBlock(prev);
    if (!this.replaceNode(prev, mergedEl)) return;
    el.remove();
    // Band blocks resolve through `data-hf-anchor` (their unids can collide across parts).
    if (inBand) {
      this.region!.adoptBlock(mergedEl, merged.id);
    } else {
      this.unidToFullId.delete(prevUnid);
      this.unidToFullId.delete(thisUnid);
      this.unidToFullId.set(merged.unid, merged.id);
    }
    this.wireBlock(mergedEl);
    if (inBand) this.region!.afterStoryEdit(mergedEl);
    placeCaretAtOffset(mergedEl, caret);
    this.options.onEdit?.({ anchorId: merged.id, unid: merged.unid });
  }

  /** The text the editor keeps off the page for `node` (issue #1898): a field marker's counted text, or a block's
   *  committed text. Tests read it here. */
  private hiddenTextOf(node: HTMLElement): string | undefined {
    return node.matches("[data-field]") ? countedText(node) : committedTexts.get(node);
  }

  /**
   * Apply the block's pending edit to the session with full inline-formatting fidelity: the pictures it took out (issue
   * #1906), then its text.
   * Diffs the committed content text (markers + bidi excluded) against the current content text
   * and rewrites only the changed span via ReplaceTextAtSpan — every untouched run keeps its exact
   * rPr, and typed text inherits the boundary run's formatting. Returns the parsed EditResult, or
   * null when there is no change. Empty/whitespace-only baselines (e.g. the placeholder space the
   * converter renders for an empty paragraph, whose DOM text doesn't line up with the session's
   * empty run text) are rebuilt via ReplaceText — there is no inline formatting to preserve there.
   */
  private commitTextChange(el: HTMLElement, fullId: string): EditResultLite | null {
    // `old` mirrors the session's flat run-text: bidi marks stripped, as blockContentText strips
    // them, so the baseline stays in the session's offset space.
    // contenteditable keeps a typed trailing space as U+00A0 so it stays visible; the document
    // wants an ordinary space there (Word's own), and the two are the same length, so the
    // offset space is unchanged. Both sides are normalized the same way, so an untouched
    // placeholder (the NBSP an empty paragraph renders as) never reads as an edit \u2014 a blur that
    // committed "" over a paragraph another op just filled would wipe that op's work.
    const committed = stripBidi(committedTexts.get(el) ?? "");
    const old = committed.replace(/\u00a0$/, " ");
    keepCodeMarkers(el);
    // (not one the user entered as a no-break space: noteTypedSpace)
    let next = el.dataset.enteredTrailingNbsp === "1" ? blockContentText(el) : blockContentText(el).replace(/\u00a0$/, " ");
    // The no-break space `old` ended in is the same character where `next` still has it with text typed after it, as at
    // the end of a link whose text it is: read apart, the edit would start at it and take it, and the text typed after
    // it would join its run (#1933).
    const last = committed.length - 1;
    if (committed.endsWith("\u00a0") && next.length > committed.length && next[last] === "\u00a0") {
      next = `${next.slice(0, last)} ${next.slice(last + 1)}`;
    }
    // (A field atom typed over with its own counted text leaves the text as it was, but the field goes.)
    const fields = committedFields.get(el) ?? [];
    const alive = survivingFields(el, fields, old, next);
    const gone = fields.filter(([field]) => !alive.has(field));
    const pictures = removedPictures(el, committedPictures.get(el) ?? []);
    // What a paste, a drop or a host's insertHTML put in beyond its text: pictures, and formatting and links on the text
    // it inserted (issue #1911).
    const added = addedPictures(el, committedPictures.get(el) ?? []);
    // (Text pasted over the same text, as bold `Bold` over a plain `Bold`, leaves the text as it was: the range is the
    // whole block, and only its markup the session does not have counts.)
    const marked = insertedMarkup(el, ...insertedRange(old, next));
    if (old === next && !gone.length && !pictures.length && !added.length && !marked.length) return null;
    if (this.refusesText(el)) return { success: false };
    if (!pictures.length && !added.length && !marked.length) return this.commitText(el, fullId, old, next, fields, alive, gone);
    // A list item is not redrawn after a commit while revisions are hidden; one that took a paste is, so the page shows
    // what the session kept of it.
    if (added.length || marked.length) pastedInto.add(el);

    // The pictures the edit took out go first, in one undo step with its text: they take no offset, so the text's
    // offsets still hold after them. A refusal is reported once the step is rolled back, so the host never sees the
    // pictures removed before it. What the text alone does not carry of a paste follows it, in the same step; a part of
    // it the session refuses is reported, and the text stays.
    const bridge = this.exports.DocxSessionBridge;
    const tx = undoesSteps(bridge) ? bridge.BeginTransaction!(this.handle) : undefined;
    const outer = this.heldFailures;
    const refused: EditResultLite["error"][] = [];
    this.heldFailures = refused;
    let made = false;
    try {
      // A paragraph that was empty takes its text from its start: the session's text is the page's without the
      // placeholder space before it.
      const shift = rewritesFromStart(el, old) ? leadingSpaceCount(next) : paddedEdges(el, next).leading;
      let result: EditResultLite | null = null;
      if (pictures.length) {
        result = this.removePictures(el, fullId, pictures);
        if (!result?.success) return result ?? { success: false };
        fullId = result.modified?.[0]?.id ?? fullId;
      }
      result = this.commitText(el, fullId, old, next, fields, alive, gone) ?? result;
      if (result && !result.success) return result;
      fullId = result?.modified?.[0]?.id ?? fullId;
      result = this.commitInsertedMarkup(el, fullId, shift, marked, added) ?? result;
      made = !!result?.success;
      // A paste of which the session took nothing, a picture or a link over the same text refused, leaves nothing to save:
      // the page is shown again without it, and the refusal is reported once.
      return result ?? (added.length || refused.length ? { success: false } : null);
    } finally {
      this.heldFailures = outer;
      if (tx !== undefined) {
        if (made) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
      for (const error of refused) this.reportEditFailure(error);
    }
  }

  /**
   * Remove from the session `removed`, the pictures the edit took out of `el` (block `fullId`) with their committed
   * offsets, first to last; the last removal's result, or null when one could not be told. A picture takes no offset, so
   * its offset says only which of the pictures the session lists there it may be, and the order the session lists them
   * in is not theirs in the paragraph: each is tried, and the one is the one whose removal leaves the paragraph, as the
   * session renders it, showing the pictures the page still shows, in order and each at its offset (issue #1906); a
   * page that shows one elsewhere than the session holds it has none that does. Pictures that look alike side by side
   * can each do: then any one of them is the one only when the session would remove each of them and the edit took out
   * as many of them. Nothing else is guessed: the session's own refusal of one is reported, else that the picture could
   * not be told.
   */
  private removePictures(el: HTMLElement, fullId: string, removed: [Element, number][]): EditResultLite | null {
    const bridge = this.exports.DocxSessionBridge;
    let images: ImageOccurrence[] = [];
    try {
      if (bridge.ListImages && bridge.RemoveImage && undoesSteps(bridge)) {
        images = JSON.parse(bridge.ListImages(this.handle, ProjectionScopes.All));
      }
    } catch { /* none told */ }
    const listed = fullId;
    // A shown deletion is not the paragraph's, and the page view moves a floating picture out of its paragraph into the
    // page: neither the page's paragraph nor the session's render counts one.
    const paged = !!this.options.paginated;
    const counted = (picture: Element) => !picture.closest(RENDERED_TEXT_DELETION_SELECTOR)
      && !(paged && picture.closest(PROMOTED_DRAWING_SELECTOR));
    // A picture as the paragraph shows it: what it shows, and where it stands in the text.
    const placed = (picture: Element, offset: number) => JSON.stringify([pictureKey(picture), offset]);
    // The pictures of block `id` as the session renders it, or null when it cannot.
    const rendered = (id: string) => {
      const html = this.renderBlockHtml(id);
      if (html.charCodeAt(0) === 0x7b /* error object */) return null;
      const box = el.ownerDocument.createElement("template");
      box.innerHTML = `<div>${html}</div>`;
      const root = box.content.firstElementChild as HTMLElement;
      return livePictures(root).filter(counted).map((picture) => placed(picture, elementOffset(root, picture)));
    };
    let shown = (committedPictures.get(el) ?? []).filter(([picture]) => counted(picture));
    // The head of a paragraph the page view splits shows the first of its pictures; the session renders them all. The
    // rest, on later pages, the edit did not touch: they must stay as the session held them, so a picture alike at the
    // same offset on the next page is not taken for one the head lost.
    const rest = el.dataset.docxSplitParagraph === "true" ? (rendered(fullId) ?? []).slice(shown.length) : [];
    const shows = (id: string, want: string[]) => {
      const now = rendered(id);
      return !!now && now.length === want.length + rest.length && [...want, ...rest].every((key, k) => key === now[k]);
    };
    let result: EditResultLite | null = null;
    for (const [k, [picture, at]] of removed.entries()) {
      // The pictures beside it, alike and at its offset, that the page cannot tell it from.
      const key = placed(picture, at);
      const index = shown.findIndex(([other]) => other === picture);
      let first = index, last = index;
      while (first > 0 && placed(...shown[first - 1]) === key) first--;
      while (index >= 0 && last < shown.length - 1 && placed(...shown[last + 1]) === key) last++;
      shown = shown.filter(([other]) => other !== picture);
      const want = shown.map(([other, offset]) => placed(other, offset));
      const candidates = images.filter((image) => image.anchorId === listed && image.span.start === at);
      let refusal: EditResultLite["error"] | undefined;
      let made: EditResultLite | null = null;
      const fit: ImageOccurrence[] = [];
      for (const image of candidates) {
        const attempt = bridge.BeginTransaction!(this.handle);
        const tried = this.parseEdit(bridge.RemoveImage!(this.handle, image.id), { expectRejection: true });
        const fits = tried.success && shows(tried.modified?.[0]?.id ?? fullId, want);
        // A lone candidate that fits stays removed; otherwise each is undone, and the one told is removed again.
        if (fits && candidates.length === 1) {
          bridge.CommitTransaction!(attempt);
          made = tried;
        } else bridge.RollbackTransaction!(attempt);
        if (fits) fit.push(image);
        else if (!tried.success) refusal = tried.error;
      }
      // Pictures the page shows alike can still differ in the document (a link around one, a crop, a title, another
      // author's insertion), so of several that fit, one is removed only when the edit took out as many of them; and one
      // of them the session would not remove, so that fewer fit than look alike, may be the one the edit took.
      const alike = removed.slice(k).filter(([other, offset]) => placed(other, offset) === key).length;
      if (!(fit.length >= last - first + 1 && (fit.length === 1 || (fit.length > 1 && fit.length <= alike)))) {
        this.reportEditFailure((!fit.length && refusal) || { code: "image_not_found", anchorId: listed,
          message: "The editor could not tell which picture the edit removed, so the paragraph keeps it" });
        return null;
      }
      result = made ?? this.parseEdit(bridge.RemoveImage!(this.handle, fit[0].id));
      if (!result.success) return result;
      images = images.filter((other) => other !== fit[0]);
      fullId = result.modified?.[0]?.id ?? fullId;
    }
    return result;
  }

  /** The pictures a paste or drop put in a block that the session cannot insert (one whose image is elsewhere, a web,
   *  `file:` or `blob:` address, or not a PNG, JPEG, GIF, BMP, TIFF or WebP image the clipboard holds itself) are taken out
   *  as the paste lands, before the page shows them, and reported (issue #1911); the rest of the paste stays. They showed
   *  until the paragraph committed, then went without a word. The others are inserted when it commits
   *  (`commitInsertedMarkup`). */
  private dropPicturesFromElsewhere(el: HTMLElement, ev: InputEvent): void {
    if (ev.inputType !== "insertFromPaste" && ev.inputType !== "insertFromDrop") return;
    const away = addedPictures(el, committedPictures.get(el) ?? []).filter(([picture]) => insertableImage(picture) === null);
    if (!away.length) return;
    for (const [picture] of away) picture.remove();
    this.reportEditFailure({ code: "image_insert_not_supported", anchorId: this.anchorIdOf(el) ?? undefined,
      message: `${away.length} pasted picture${away.length > 1 ? "s were" : " was"} not kept: the editor can insert only a picture `
        + "whose image the clipboard holds itself, as a PNG, JPEG, GIF, BMP, TIFF or WebP image" });
  }

  /**
   * Give the session what a paste, a drop or a host's `insertHTML` brought beyond its text, once that text is committed to
   * block `fullId` (issue #1911): the bold and italic the page shows on the inserted text where the session's runs differ
   * (the text took the formatting beside it, as typed text does), its links (see `pastedLinkTarget`), and its pictures, each
   * inserted where it stands at the size the page shows it. `marked` and `added` are in the page's text of block `el`,
   * whose offset `shift` is the session's offset 0. The text stays whatever the session refuses of the rest, which is
   * reported; a picture it refuses leaves the page too. The last edit made, or null when none was.
   */
  private commitInsertedMarkup(el: HTMLElement, fullId: string, shift: number, marked: InsertedText[],
    added: [Element, number][]): EditResultLite | null {
    const bridge = this.exports.DocxSessionBridge;
    let result: EditResultLite | null = null;
    let id = fullId;
    const make = (json: string, what: string): boolean => {
      const made = this.parseEdit(json, { expectRejection: true });
      if (made.success) {
        result = made;
        id = made.modified?.[0]?.id ?? id;
      } else {
        this.reportEditFailure(made.error && { ...made.error, anchorId: made.error.anchorId ?? id,
          message: `The pasted ${what} was not kept: ${made.error.message}` });
      }
      return made.success;
    };
    // The session's runs, to apply only what differs; a bridge that cannot read them gets the bold and italic the page
    // shows applied as such.
    let runs: FormattingInspection["runs"] | null = null;
    try {
      if (marked.length && bridge.GetFormatting) runs = (JSON.parse(bridge.GetFormatting(this.handle, id)) as FormattingInspection).runs ?? [];
    } catch { runs = []; /* none read: the formatting is left as the text took it */ }
    for (const key of ["bold", "italic"] as const) {
      const spans: { start: number; end: number; on: boolean }[] = [];
      for (const piece of marked) {
        for (let at = piece.start - shift; at < piece.end - shift; at++) {
          const run = runs?.find((r) => at >= r.span.start && at < r.span.start + r.span.length);
          const current = runs === null ? false : run ? !!run.effective[key] : null;
          if (current === null || current === piece[key]) continue;
          const last = spans[spans.length - 1];
          if (last && last.end === at && last.on === piece[key]) last.end++;
          else spans.push({ start: at, end: at + 1, on: piece[key] });
        }
      }
      for (const span of spans) {
        make(bridge.ApplyFormat(this.handle, id, JSON.stringify({ start: span.start, length: span.end - span.start }),
          JSON.stringify({ [key]: span.on })), key === "bold" ? "bold" : "italic");
      }
    }
    const links: { start: number; end: number; href: string }[] = [];
    for (const piece of marked) {
      const last = links[links.length - 1];
      if (piece.href === null) continue;
      if (last && last.end === piece.start && last.href === piece.href) last.end = piece.end;
      else links.push({ start: piece.start, end: piece.end, href: piece.href });
    }
    let linked: HyperlinkInfo[] = [];
    try {
      if (links.length && bridge.ListHyperlinks) linked = JSON.parse(bridge.ListHyperlinks(this.handle, 63)) as HyperlinkInfo[];
    } catch { /* none read */ }
    for (const link of links) {
      const start = link.start - shift, length = link.end - link.start;
      const target = pastedLinkTarget(link.href, el.ownerDocument);
      // Text already in a link keeps that link; a pasted link to somewhere else is reported.
      const within = linked.find((other) => other.anchorId === id && other.span.start < start + length && start < other.span.start + other.span.length);
      if (within) {
        if (!sameAddress(target?.target, within.target)) {
          this.reportEditFailure({ code: "invalid_hyperlink_target", anchorId: id, message: `The pasted link to ${link.href} `
            + `was not kept: its text is in a link to ${within.target ?? "another place"}` });
        }
        continue;
      }
      if (!target || !bridge.AddHyperlink) {
        this.reportEditFailure({ code: "invalid_hyperlink_target", anchorId: id, message: `The pasted link to ${link.href} `
          + "was not kept: only links to web and mail addresses, and to bookmarks of the document, are" });
        continue;
      }
      make(bridge.AddHyperlink(this.handle, id, start, length, target.kind, target.target), "link");
    }
    // A picture takes no offset, so each goes in at its offset in the text, first to last; the session puts a picture after
    // the pictures already at its offset, so one pasted just before a picture the paragraph holds would land after it.
    const kept = committedPictures.get(el) ?? [];
    for (const [picture, at] of added) {
      const image = insertableImage(picture);
      const beforeKept = kept.some(([other]) => el.contains(other) && elementOffset(el, other) === at
        && !!(picture.compareDocumentPosition(other) & Node.DOCUMENT_POSITION_FOLLOWING));
      const why = !image || !bridge.InsertImage
        ? "the editor can insert only a picture whose image the clipboard holds itself, as a PNG, JPEG, GIF, BMP, TIFF or WebP image"
        : beforeKept ? "it would go after the picture beside it, not before" : null;
      if (why) {
        picture.remove();
        this.reportEditFailure({ code: "image_insert_not_supported", anchorId: id, message: `The pasted picture was not kept: ${why}` });
        continue;
      }
      // The size the page shows it at (its style's, its attributes', or its image's own), in points.
      const style = el.ownerDocument.defaultView!.getComputedStyle(picture);
      const width = parseFloat(style.width), height = parseFloat(style.height);
      const size = (picture as HTMLImageElement).complete && width > 0 && height > 0
        ? { widthPoints: width * 0.75, heightPoints: height * 0.75, preserveAspect: false } : {};
      if (!make(bridge.InsertImage!(this.handle, id, Math.max(0, at - shift), image!,
        JSON.stringify({ altText: picture.getAttribute("alt") || null, ...size })), "picture")) picture.remove();
    }
    return result;
  }

  /** Commit the text of the block's edit (see `commitTextChange`): `old` and `next` are its committed and current
   *  text, `fields` its recorded field atoms, `alive` those the edit left and `gone` those it took out. */
  private commitText(el: HTMLElement, fullId: string, old: string, next: string,
    fields: [HTMLElement, number, number][], alive: Map<HTMLElement, HTMLElement>,
    gone: [HTMLElement, number, number][]): EditResultLite | null {
    if (old === next && !gone.length) return null;

    // A baseline the session holds none of (`holdsNoText`) means the paragraph was (or rendered as)
    // empty, so the typed text replaces it wholesale — unless it holds a field whose cached result is empty (a PAGE
    // field in a tool-generated footer) or a picture (issue #1906): that is content, and the
    // span path below keeps it while inserting the typed text beside it. A field inside a
    // rendered tracked deletion is not the paragraph's content (issue #1887). An empty split
    // head likewise needs a span insertion so the authored break and the content on later
    // pages survive. A paragraph showing only a floating picture renders the placeholder space,
    // which the session does not hold; where it is still drawn (`placeholderSpaceToBreak` usually makes
    // it the caret's break), the text goes in at its start, and the picture stays.
    const pictured = livePictures(el).length > 0 || this.hostsPromotedDrawing(fullId);
    if (rewritesFromStart(el, old)) {
      // The spaces its text starts and ends with, but one kept at the end, are then not the session's (`committedPadding`),
      // until the block is drawn again.
      const ending = next.length - next.replace(TRAILING_SPACES, "").length;
      committedPadding.set(el, { start: leadingSpaceCount(next), end: ending - (ending && keepsTrailingSpace(el) ? 1 : 0) });
      // A paragraph whose only text is deleted renders that placeholder too, and with the markup
      // hidden nothing on the page shows the deleted text. Tracked mode refuses the rewrite when
      // the paragraph holds a bookmark; an untracked rewrite would discard a shown deletion. The
      // typed text then goes in as a plain insertion at its start, which cannot carry a line
      // break or inline formatting.
      const tracked = this.options.trackedChanges === TrackedChangeMode.RenderInline;
      const typed = trimSpaces(next) + (keepsTrailingSpace(el) ? " " : "");
      // The side of a shown deletion, or of other content that holds no caret (`islandsIn`), the
      // text was typed on. A whole-paragraph rewrite would put it after the deletion whichever side
      // that was, so plain text goes in as a span insertion on its own side; a line break or inline
      // formatting still needs the rewrite.
      const typedText = typed.replace(TRAILING_SPACES, "");
      const side = deletedTextSideOf(el, next.indexOf(typedText), typedText.length);
      const besideIsland = side !== undefined && holdsOnlyPlainText(el);
      // Line breaks alone go in as a span insertion too: as markdown, a paragraph's only break is lost.
      const breaksOnly = /^\n+$/.test(typedText);
      if (!pictured && !besideIsland && !breaksOnly && (tracked || !el.querySelector(RENDERED_TEXT_DELETION_SELECTOR))) {
        // So are the breaks the text ends with (issue #1928): they go in after the rest, in the same undo step. Only those
        // the markdown sent leaves off are added: a space typed on the line after them keeps them in it (issue #1940).
        const markdown = serializeInlineMarkdown(el);
        const sent = trimTrailing(markdown, "  \n");
        const breaks = "\n".repeat((markdown.length - sent.length) / 3);
        const bridge = this.exports.DocxSessionBridge;
        const tx = breaks && undoesSteps(bridge) ? bridge.BeginTransaction!(this.handle) : undefined;
        let whole = this.parseEdit(bridge.ReplaceText(this.handle, fullId, sent), { expectRejection: true });
        const held = whole.success && breaks ? this.sessionTextOf(whole.modified?.[0]?.id ?? fullId) : null;
        if (held !== null) {
          whole = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, whole.modified?.[0]?.id ?? fullId, held.length, 0, breaks),
            { expectRejection: true });
        }
        if (tx !== undefined) {
          if (whole.success) bridge.CommitTransaction!(tx);
          else bridge.RollbackTransaction?.(tx);
        }
        if (whole.success || whole.error?.code !== "tracked_operation_unsupported") {
          if (!whole.success) this.reportEditFailure(whole.error);
          return whole;
        }
      }
      return this.parseEdit(
        this.exports.DocxSessionBridge.ReplaceTextAtSpan(this.handle, fullId, 0, 0, typed, side ?? ""),
      );
    }

    // A paragraph committed from its start and not drawn again since still shows the spaces that commit dropped
    // (`paddedEdges`): the session holds its text without them, so the edit is measured without them too (issue #1940).
    // `lead` is where the session's text starts on the page.
    const was = paddedEdges(el, old), now = paddedEdges(el, next), lead = now.leading;
    if (was.leading || was.trailing || now.leading || now.trailing) {
      old = old.slice(was.leading, old.length - was.trailing);
      next = next.slice(now.leading, next.length - now.trailing);
      fields = fields.map(([field, at, n]) => [field, at - was.leading, n]);
      gone = gone.map(([field, at, n]) => [field, at - was.leading, n]);
      if (old === next && !gone.length) return null;
      committedPadding.set(el, { start: now.leading, end: now.trailing });
    }

    // The edit as spans of the committed text, each to be replaced by text of `next`: one per part between the field
    // atoms the edit left, so no span reaches into an atom still there (issue #1886); or, with no atom left, or atoms not
    // in their recorded order, one span. An atom the edit took out goes whole: the diff is bounded to cover it, so no
    // character of its counted text is matched with the same character beside it or typed in its place.
    let spans = editSpans(el, old, next, fields, alive, lead);
    if (!spans) {
      const first = Math.min(...gone.map(([, at]) => at)), last = Math.max(0, ...gone.map(([, at, n]) => at + n));
      const minLen = Math.min(old.length, next.length);
      let p = 0;
      while (p < minLen && p < first && old[p] === next[p]) p++;
      let s = 0;
      while (s < minLen - p && s < old.length - last && old[old.length - 1 - s] === next[next.length - 1 - s]) s++;
      [p, s] = wholeCharacters(old, next, p, s);
      spans = [[p, old.length - p - s, next.slice(p, next.length - s)]];
    }
    if (!spans.length) return null;

    // One span is the commit. Several go in one undo step, the last first, so the offsets of the others still hold.
    if (spans.length === 1) return this.commitSpan(el, fullId, old, next, old, fields, alive, ...spans[0], spans[0][0] + lead);
    const bridge = this.exports.DocxSessionBridge;
    const tx = bridge.BeginTransaction?.(this.handle);
    let text = old, id = fullId, result: EditResultLite | null = null;
    // The page shows every span made; a span's place in it is its place in `old` moved by the spans before it.
    let moved = 0;
    const live = spans.map(([, len, middle]) => { const at = moved; moved += middle.length - len; return at; });
    // A refused span is reported once the batch is rolled back, so the host never sees the spans made before it; and the
    // batch ends, committed or rolled back, whatever the host's handler does. Within an enclosing step (pictures removed
    // first), the step reports it, once it too is rolled back.
    const outer = this.heldFailures;
    const refused: EditResultLite["error"][] = [];
    this.heldFailures = refused;
    let made = false;
    try {
      for (const [k, [start, len, middle]] of Array.from(spans.entries()).reverse()) {
        result = this.commitSpan(el, id, old, next, text, fields, alive, start, len, middle, start + live[k] + lead);
        if (!result?.success) return result;
        id = result.modified?.[0]?.id ?? id;
        text = text.slice(0, start) + middle + text.slice(start + len);
      }
      made = true;
      return result;
    } finally {
      this.heldFailures = outer;
      if (tx !== undefined) {
        if (made) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
      for (const error of refused) this.reportEditFailure(error);
    }
  }

  /**
   * Commit one span of a block's edit (see `commitTextChange`): replace `len` characters at `start` of the text the
   * session holds, `held`, with `middle`, keeping field atoms whole. `old` and `next` are the block's committed and
   * current text, and `fields`/`alive` its recorded field atoms and those the edit left.
   */
  private commitSpan(el: HTMLElement, fullId: string, old: string, next: string, held: string,
    fields: [HTMLElement, number, number][], alive: Map<HTMLElement, HTMLElement>,
    start: number, len: number, middle: string, shown = start): EditResultLite | null {
    // Where the span's text is on the page, which a shown deletion beside it is measured against.
    const onPage = shown - start;
    // An edit the diff puts partly inside an atom still there (only a one-span diff can) is text typed or deleted beside
    // it: it moves to the atom's edge where it gives the same text, covers every atom taken out and touches no atom still
    // there; else it widens to cover the atom.
    const fits = (from: number) => fields.every(([field, at, n]) => !alive.has(field) ? from <= at && from + len >= at + n
      : len === 0 ? !(from > at && from < at + n) : from + len <= at || from >= at + n);
    for (const [field, at, n] of fields) {
      const partly = len === 0 ? start > at && start < at + n
        : start < at + n && start + len > at && !(start <= at && start + len >= at + n);
      if (!alive.has(field) || !partly) continue;
      const edge = [at - len, at + n].find((edge) => edge >= 0 && fits(edge)
        && old.slice(0, edge) + next.slice(edge, edge + middle.length) + old.slice(edge + len) === next);
      const from = edge ?? Math.min(start, at), to = edge === undefined ? Math.max(start + len, at + n) : edge + len;
      middle = next.slice(from, next.length - (old.length - to));
      start = from;
      len = to - from;
    }

    // A replacement that starts at a field atom or covers one goes in as two edits in one undo step: the text first, a
    // plain insertion beside the field while it stands, then the deletion of the field's text wherever the insertion
    // left it (before the text, or after it when the engine put the text after the field). Replaced as one, the text
    // would go where the span starts: in the field's code, or in the result of a field that shows nothing.
    const bridge = this.exports.DocxSessionBridge;
    if (len > 0 && middle && bridge.BeginTransaction
      && fields.some(([, at, n]) => at === start || (at >= start && at + n <= start + len))) {
      const tx = bridge.BeginTransaction(this.handle);
      const inserted = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, fullId, start, 0, middle,
        deletedTextSideOf(el, start + onPage, middle.length) ?? ""), { expectRejection: true });
      const id = inserted.modified?.[0]?.id ?? fullId;
      const text = inserted.success ? this.sessionTextOf(id) : null;
      const before = held.slice(0, start), cut = held.slice(start, start + len), after = held.slice(start + len);
      const at = text === before + middle + cut + after ? start + middle.length : text === before + cut + middle + after ? start : -1;
      const result = at < 0 ? null
        : this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, id, at, len, ""), { expectRejection: true });
      if (result?.success) {
        bridge.CommitTransaction!(tx);
        return result;
      }
      bridge.RollbackTransaction?.(tx); // and the edit goes in as one replacement, as before
    }

    if (len === 0) {
      // A pure insertion. The engine inserts a NEW run at a run boundary (and steps outside a
      // field's chrome, so typing after "Page X of Y" never lands inside the NUMPAGES result) or
      // inside an ordinary text run, and inside a tracked insertion it splits another author's
      // insertion around the new text or extends the typist's own (issue #1318). It refuses an
      // offset inside a hyperlink, field or other inline container or a mixed-content run, as
      // does an older engine build. Then anchor a neighbour char so the span is non-empty and the
      // inserted text inherits an adjacent run's rPr (the LEFT run when there is one, matching
      // contenteditable; the first run at the very start). Under tracking that records the
      // neighbour as deleted and retyped: the accepted and rejected text are right, but the
      // markup has one extra pair of revisions.
      // Beside a shown deletion, the side the text was typed on decides where it goes (#1290).
      const side = deletedTextSideOf(el, start + onPage, middle.length) ?? "";
      const inserted = this.parseEdit(
        this.exports.DocxSessionBridge.ReplaceTextAtSpan(this.handle, fullId, start, 0, middle, side),
        { expectRejection: true }, // a refusal here only selects the fallback below
      );
      if (inserted.success) return inserted;
      // With no text held there is no neighbour to anchor on: the refusal stands, and is reported (review of #1966).
      if (!held) {
        this.reportEditFailure(inserted.error);
        return inserted;
      }
      if (start > 0) { start -= 1; len = 1; middle = held[start] + middle; }
      else { len = 1; middle = middle + held[0]; }
    }

    return this.parseEdit(
      this.exports.DocxSessionBridge.ReplaceTextAtSpan(this.handle, fullId, start, len, middle),
    );
  }

  /**
   * Flush a block's current (uncommitted) text to the session; returns the live full id, or
   * undefined when the engine rejected the text, or the page could not be given back the addresses the session kept
   * (`keepAddressesTheSessionKept`). The block is then shown again from the session, and the
   * caller must stop: the operation it was about to run would act on text the document does not
   * hold, at offsets measured in the rejected DOM. The host hears of a block shown again, unless the caller collects it in
   * `shownAgain`, as a command in a transaction does: it keeps the flush as it stops and tells the host once the
   * transaction is over. A refused block is not collected, so the command can tell the two apart.
   */
  private syncBlock(el: HTMLElement, fullId: string, shownAgain?: HTMLElement[]): string | undefined {
    try {
      const result = this.commitOrRestore(el, fullId);
      if (!result) return fullId;
      if (!result.success) return undefined;
      this.dropStaleSignatures(el);
      const ref = result.modified?.[0];
      const id = ref?.id ?? fullId;
      if (!this.keepAddressesTheSessionKept(el, id)) {
        shownAgain?.push(el);
        this.showAgain(el, ref, true, caretOffsetIn(el), !shownAgain);
        return undefined;
      }
      const added = pastedInto.has(el) ? addedPictures(el, committedPictures.get(el) ?? []) : [];
      markCommitted(el);
      if (added.length) {
        // A paste left on screen still has clipboard sizing. Remember the session's rendered size
        // for later removal checks, including when a neighbouring picture is the one removed.
        const rendered = this.renderInto(id);
        const shown = committedPictures.get(el)!;
        const held = rendered ? livePictures(rendered) : [];
        if (rendered && shown.length === held.length) {
          for (const [picture] of added) {
            const i = shown.findIndex(([other]) => other === picture);
            const saved = held[i];
            if (saved && elementOffset(rendered, saved) === shown[i][1]
              && saved.getAttribute("src") === picture.getAttribute("src")
              && saved.getAttribute("alt") === picture.getAttribute("alt")) {
              pastedPictureSizes.set(picture, pictureSize(saved));
            }
          }
        }
      }
      return id;
    } finally {
      this.reportFinishedCommit();
    }
  }

  /**
   * Keep the code markers of `el`'s links as an edit takes them (`keepCodeMarkers`), so the block's text counts each
   * merged address wherever a command measures it before the block is committed (#1899). An edit that took all of a
   * link's shown text drops its markers, and the session may keep the address, as of a link holding a note citation: that
   * edit is committed at once, as a command's is, and the block shown again from the session, the caret where it was
   * (`keepAddressesTheSessionKept` counts the address the session kept before it), or, as on blur, a list item's page
   * given the address back. A header or footer band outside page view waits for the blur, as before an undo
   * (`flushActiveBlock`): the repaint after an undo does not reach it.
   */
  private settleCodeMarkers(el: HTMLElement): void {
    try {
      this.settleCodeMarkersNow(el);
    } finally {
      this.reportFinishedCommit();
    }
  }

  /** Whether a commit leaves list item `el` as the page shows it, not drawn again from the session: while revisions are
   *  hidden the page already shows what the user typed, and an item drawn alone can be numbered wrong. With them shown,
   *  the commit's tracked insertions and deletions show only once the item is drawn again (issues #1916, #1933), on blur
   *  (`commitBlock`) as when a link's code markers settle; an item that took a paste is drawn again too, so the page shows
   *  what the session kept of it (#1911), and so is one that lost a note citation the session keeps (#1924): the notes are
   *  numbered by pairing the page's citations with the session's notes in order, so every later citation took the number
   *  and the link of the note before its own. False for a block that is no list item. */
  private keepsListItemAsShown(el: HTMLElement): boolean {
    return isListBlock(el) && !this.renderTrackedChanges && !pastedInto.delete(el) && !lostCitation(el);
  }

  private settleCodeMarkersNow(el: HTMLElement): void {
    if (this.closed || this.replacing || !el.isConnected || !committedCodeLinks.get(el)?.length) return;
    keepCodeMarkers(el);
    if (this.isBandBlock(el) && !this.options.paginated) return;
    const unid = el.getAttribute("data-anchor");
    const fullId = droppedCodeMarkers.get(el)?.length && unid ? this.anchorIdOf(el) : undefined;
    const result = fullId ? this.commitOrRestore(el, fullId) : null;
    if (!unid || !fullId || !result?.success) return;
    this.dropStaleSignatures(el);
    const ref = result.modified?.[0];
    // A list item the page keeps as shown, given the addresses back, is not drawn again, as on blur (`commitBlock`).
    const kept = this.keepAddressesTheSessionKept(el, ref?.id ?? fullId);
    if (this.keepsListItemAsShown(el) && kept) {
      markCommitted(el);
      this.options.onEdit?.({ anchorId: ref?.id ?? fullId, unid: ref?.unid ?? unid });
      return;
    }
    this.showAgain(el, ref, true, caretOffsetIn(el));
  }

  /**
   * Put back the code markers `keepCodeMarkers` dropped from `el` for the edit just committed whose address the session
   * kept: it keeps the address of a link it leaves when an edit takes all of the link's text, as one holding a note
   * citation or a tracked change, which the editor cannot tell (#1899). Each link's markers go where the block as the
   * session renders it has them, so the block's text stays the session's after a commit that keeps the block's markup,
   * as a list item's or one made before a command's own edit (`syncBlock`), and each address is at the session's place
   * for it in the text, also where the text beside the link reads as the address; of the two sides of a note citation
   * there, the first, also at the start of the text. A caret in the block keeps its place in the text, before an
   * address put back where it is. Returns whether the page now holds the session's text: false where it could not be
   * given them, and the caller shows the block again from the session.
   */
  private keepAddressesTheSessionKept(el: HTMLElement, fullId: string): boolean {
    const dropped = droppedCodeMarkers.get(el) ?? [];
    droppedCodeMarkers.delete(el);
    if (!dropped.length) return true;
    const rendered = this.renderInto(fullId);
    if (!rendered) return false;
    let caret = el.contains(el.ownerDocument.activeElement) ? caretOffsetIn(el) : null;
    // In their order in the text.
    const recordedAt = new Map((committedFields.get(el) ?? []).map(([field, at]) => [field, at]));
    dropped.sort((a, b) => (recordedAt.get(a[0]) ?? 0) - (recordedAt.get(b[0]) ?? 0));
    const texts = dropped.map((markers) => markers.map((marker) => stripBidi(fieldText(marker))));
    const addresses = texts.map((parts) => parts.join(""));
    // Each one's place, or null where the session did not keep it. The text alone cannot tell where: an address that starts
    // another's, as `#harbor` does `#harbor/path`, or text before the link that reads as its address, reads the same in
    // more than one place (#1915). So the session's render of the block is read, its code markers in order: each is one the
    // page still shows, at its place past the addresses put back before it, or one of a dropped link's, whose markers follow
    // it there in turn, side by side; the other dropped links the session left out. Every marker the page shows must be one
    // of them. Where a marker the page shows and a dropped link's could each be the next, the one first in the text as last
    // committed, as a link right before another to the same address. A paragraph the page view splits at a break shows
    // only its head, the part holding its anchor, whose markers alone are read; one it splits where the page ends, as a long
    // note's, marked split all the same, shows only the text up to where the next page takes over, so markers past that
    // are the rest's, and so is one right there, unless a dropped link could go there too, which no
    // reading settles. A way leading nowhere is not followed
    // again.
    const markersOf = (block: HTMLElement) => liveFields(block).filter(isCodeMarker)
      .map((marker) => ({ marker, at: elementOffset(block, marker), text: stripBidi(fieldText(marker)) }));
    const head = rendered.hasAttribute("data-docx-break-paragraph")
      ? Array.from(rendered.children).find((part): part is HTMLElement => part.hasAttribute("data-anchor")) ?? rendered
      : rendered;
    const [held, shown] = [markersOf(head), markersOf(el)];
    const end = el.dataset.docxSplitParagraph === "true" && blockContentText(head, true).length > blockContentText(el, true).length
      ? blockContentText(el).length : Infinity;
    const places: (number | null)[] = dropped.map(() => null);
    const deadEnds = new Set<string>();
    const fits = (k: number, h: number) => {
      let from = held[k].at;
      return texts[h].every((part, n) => {
        if (held[k + n]?.text !== part || held[k + n].at !== from) return false;
        from += part.length;
        return true;
      });
    };
    const read = (k: number, i: number, g: number, shift: number): boolean => {
      const atEnd = k < held.length && held[k].at - shift === end;
      const open = atEnd && dropped.some((_, h) => h >= g && fits(k, h));
      const past = k === held.length || held[k].at - shift > end || (atEnd && !open && i === shown.length);
      // The dropped links not put back on the way here are left out.
      if (i === shown.length && past) {
        places.fill(null, g);
        return true;
      }
      const state = `${k},${i},${g}`;
      if (past || open || deadEnds.has(state)) return false;
      const { at, text } = held[k];
      const ways: [number, () => boolean][] = [];
      if (shown[i]?.at + shift === at && shown[i].text === text) {
        ways.push([recordedAt.get(shown[i].marker) ?? Infinity, () => read(k + 1, i + 1, g, shift)]);
      }
      dropped.forEach((markers, h) => {
        if (h < g || !fits(k, h)) return;
        ways.push([recordedAt.get(markers[0]) ?? 0, () => {
          places.fill(null, g);
          places[h] = at;
          return read(k + markers.length, i, h + 1, shift + addresses[h].length);
        }]);
      });
      if (ways.sort((a, b) => a[0] - b[0]).some(([, way]) => way())) return true;
      deadEnds.add(state);
      return false;
    };
    // None makes the page the session's: the block's text already differs from it.
    if (!read(0, 0, 0, 0)) return false;
    dropped.forEach((markers, g) => {
      const at = places[g];
      if (at === null || at === undefined) return;
      const range = el.ownerDocument.createRange();
      // With nothing before it, at the very start, past a list item's number: the text's own first place is past any note
      // citation and markers there, so inside a link starting there.
      const number = listNumberParts(el).pop();
      const { node, offset } = at > 0 ? contentPositionIn(el, at) : number
        ? { node: el, offset: Array.prototype.indexOf.call(el.childNodes, number) + 1 } : { node: el, offset: 0 };
      range.setStart(node, offset);
      // Not into a link ending there: the markers are of a link that shows nothing, which no other holds.
      for (let link = (node instanceof Element ? node : node.parentElement)?.closest("a"); link && el.contains(link);
        link = link.parentElement?.closest("a")) {
        const rest = el.ownerDocument.createRange();
        rest.setStart(range.startContainer, range.startOffset);
        rest.setEnd(link, link.childNodes.length);
        if (showsAnything(rest.cloneContents())) break;
        range.setStartAfter(link);
      }
      const markup = el.ownerDocument.createDocumentFragment();
      markup.append(...markers);
      range.insertNode(markup);
      if (caret !== null && caret > at) caret += addresses[g].length;
    });
    if (caret !== null) placeCaretAtOffset(el, caret);
    return true;
  }

  /**
   * Commit `el`'s pending edit (`commitTextChange`); a refused one restores the block from the session. A refusal is
   * reported once the block is restored, as `onEditFailed` promises, and a host handler that throws cannot keep it from
   * being restored.
   */
  private commitOrRestore(el: HTMLElement, fullId: string): EditResultLite | null {
    const outer = this.heldFailures;
    const refused: EditResultLite["error"][] = [];
    this.heldFailures = refused;
    let result: EditResultLite | null = null;
    // (dAHKxodus fork) Notes whose citations the edit deleted go with them, in the same undo step, as in Word. With
    // changes tracked the citation stays (the session would delete the note outright, untracked).
    const taken = this.options.trackedChanges === TrackedChangeMode.RenderInline ? [] : citationsTakenOut(el);
    const bridge = this.exports.DocxSessionBridge;
    const tx = taken.length > 0 && undoesSteps(bridge) ? bridge.BeginTransaction!(this.handle) : undefined;
    try {
      result = this.commitTextChange(el, fullId);
      if (taken.length > 0 && (result === null || result.success)) {
        const removed = this.deleteNotesOf(taken);
        if (!removed.success || result === null) result = removed;
      }
      if (tx !== undefined) {
        if (result?.success) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
      if (result && !result.success) this.restoreBlock(el, fullId);
      else if (result?.success && taken.length > 0) this.notesDeleted();
      return result;
    } finally {
      this.heldFailures = outer;
      // A commit made with parts of it refused (a paste's link or picture) is reported once the caller has finished it,
      // its baseline and page updated (`reportFinishedCommit`): a host handler that throws must not leave the baseline
      // behind the session, or the next commit would make the edit again (issue #1911).
      if (result?.success) this.refusedInCommit.push(...refused);
      else for (const error of refused) this.reportEditFailure(error);
    }
  }

  /** (dAHKxodus fork) Delete the notes `ids` (`fn:<w:id>`, `en:<w:id>`: `citationsTakenOut`) with every citation of
   *  them. The first refusal is the result. */
  private deleteNotesOf(ids: string[]): EditResultLite {
    const bridge = this.exports.DocxSessionBridge;
    let last: EditResultLite = { success: true } as EditResultLite;
    for (const kind of ["fn", "en"] as const) {
      const mine = ids.filter((id) => id.startsWith(`${kind}:`)).map((id) => id.slice(3));
      if (mine.length === 0) continue;
      const notes = typeof bridge.ListNotes === "function"
        ? JSON.parse(bridge.ListNotes(this.handle, kind === "en")) as { id: string; defAnchorId: string }[] : [];
      for (const id of new Set(mine)) {
        const note = notes.find((n) => n.id === id);
        if (!note) continue;
        last = this.parseEdit(bridge.DeleteBlock(this.handle, note.defAnchorId));
        if (!last.success) return last;
      }
    }
    return last;
  }

  /** (dAHKxodus fork) After a commit deleted notes (`deleteNotesOf`): once its caller has finished, the page shows the
   *  notes left, numbered again, and the citations in other paragraphs with their new numbers. */
  private notesDeletedPending = false;
  private notesDeleted(): void {
    if (this.notesDeletedPending) return;
    this.notesDeletedPending = true;
    setTimeout(() => {
      this.notesDeletedPending = false;
      if (this.closed) return;
      // (typing begun since, in the paragraph the click went to, reaches the session first: the repaint draws again the
      // paragraphs whose citations took new numbers, and would draw them without it)
      this.flushActiveBlock();
      this.reconcile();
      this.renumberNoteChrome("footnote");
      this.renumberNoteChrome("endnote");
    }, 0);
  }

  /** Refusals of parts of a commit that succeeded, waiting for its caller to finish it (see `commitOrRestore`). */
  private refusedInCommit: EditResultLite["error"][] = [];

  /** Report the refusals `commitOrRestore` kept for a commit its caller has now finished. */
  private reportFinishedCommit(): void {
    const refused = this.refusedInCommit;
    this.refusedInCommit = [];
    for (const error of refused) this.reportEditFailure(error);
  }

  /** Whether the page view moved a floating picture of block `fullId` out of it into the page (see `removePictures`). */
  private hostsPromotedDrawing(fullId: string): boolean {
    return !!this.options.paginated && Array.from(this.container.querySelectorAll(`[${DRAWING_HOST_ATTRIBUTE}]`))
      .some((drawing) => drawing.getAttribute(DRAWING_HOST_ATTRIBUTE)!.split(" ").includes(fullId));
  }

  /**
   * The session refused an edit to `el`, so re-render the block from the session to discard the
   * DOM the user typed but the document never accepted.
   */
  private restoreBlock(el: HTMLElement, fullId: string): void {
    const fresh = this.renderInto(fullId);
    if (fresh && this.remountSplitParagraph(el, fresh)) return;
    if (fresh && this.replaceNode(el, fresh)) {
      this.wireBlock(fresh);
      if (this.activeBlock === el) this.activeBlock = fresh;
    }
  }

  /** In page view, whether the page laid out part of block `el` beyond it: a paragraph split over pages, or one whose
   *  floating picture it moved into the page. Replacing such a block alone leaves stale pieces on later pages, or draws
   *  the picture again in the paragraph (issue #1906), so the page is reconciled instead. */
  private spansPages(el: HTMLElement): boolean {
    if (!this.options.paginated) return false;
    const id = this.anchorIdOf(el);
    return el.dataset.docxSplitParagraph === "true" || (!!id && this.hostsPromotedDrawing(id));
  }

  /** Whether `block` is the first part of a paragraph the page view splits across pages whose later part holds text: the
   *  session holds more of the paragraph's text than the block showed when it was last drawn or committed (text typed
   *  since is not the session's yet), or cannot say. A field counts what it shows there, not all the text it counts,
   *  as one whose result runs over the break shows the rest on the next page. A paragraph holding only a page break is
   *  split too, with nothing after it, and one whose picture the page placed outside it is not split. */
  private continuesOnNextPage(block: HTMLElement): boolean {
    if (block.dataset.docxSplitParagraph !== "true") return false;
    const id = this.anchorIdOf(block);
    const held = id ? this.sessionTextOf(id) : null;
    const unshown = liveFields(block).reduce((sum, field) => sum + Math.max(0, stripBidi(fieldText(field)).length - stripBidi(field.textContent ?? "").length), 0);
    return held === null
      || held.trim().length > (committedTexts.get(block) ?? blockContentText(block)).trim().length - unshown;
  }

  /** A block the page laid out beyond itself (see `spansPages`) is remounted, not replaced alone. */
  private remountSplitParagraph(old: HTMLElement, fresh?: HTMLElement, focusTarget: EventTarget | null = old): boolean {
    if (!this.options.paginated || (!this.spansPages(old) && !fresh?.hasAttribute("data-docx-break-paragraph"))) return false;
    const replacing = this.replacing;
    this.replacing = true;
    const target = focusTarget instanceof HTMLElement ? focusTarget.closest<HTMLElement>('[data-anchor]') : null;
    try { this.refreshAfter(old, target ? this.blockIndex(target) : -1); }
    finally { this.replacing = replacing; }
    return true;
  }

  /** Render a block by anchor and parse it into a detached element (null on error). */
  private renderInto(anchorId: string): HTMLElement | null {
    const html = this.renderBlockHtml(anchorId);
    if (html.charCodeAt(0) === 0x7b /* error object */) return null;
    return new DOMParser().parseFromString(html, "text/html").body.firstElementChild as HTMLElement | null;
  }

  private get renderTrackedChanges(): boolean {
    return this.options.showRevisions ?? this.options.trackedChanges === TrackedChangeMode.RenderInline;
  }

  private renderBlockHtml(anchorId: string): string {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.RenderEditorBlockHtml === "function") {
      return bridge.RenderEditorBlockHtml(this.handle, anchorId, this.editorRenderProfile());
    }
    if (typeof bridge.RenderBlockHtmlForReview === "function") {
      return bridge.RenderBlockHtmlForReview(
        this.handle, anchorId, this.options.cssPrefix, this.options.fabricateClasses,
        this.renderTrackedChanges,
      );
    }
    return bridge.RenderBlockHtml(
      this.handle, anchorId, this.options.cssPrefix, this.options.fabricateClasses,
    );
  }

  private renderPlanJson(): string {
    const bridge = this.exports.DocxSessionBridge;
    return typeof bridge.ListRenderedBlocks === "function"
      ? bridge.ListRenderedBlocks(this.handle, this.renderTrackedChanges)
      : bridge.ListBlocks!(this.handle);
  }

  /** Batch-render `idsJson` anchors through the richest endpoint the bundle carries; the JSON
   *  maps each anchor to its HTML (null when it failed to resolve), or carries `error`. */
  private renderBlocksJson(idsJson: string): string {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.RenderEditorBlocksHtml === "function") {
      return bridge.RenderEditorBlocksHtml(this.handle, idsJson, this.editorRenderProfile());
    }
    if (typeof bridge.RenderBlocksHtmlForReview === "function") {
      return bridge.RenderBlocksHtmlForReview(
        this.handle, idsJson, this.options.cssPrefix, this.options.fabricateClasses,
        this.renderTrackedChanges,
      );
    }
    return bridge.RenderBlocksHtml!(
      this.handle, idsJson, this.options.cssPrefix, this.options.fabricateClasses,
    );
  }

  /** Render two blocks in ONE batched bridge call when the bundle carries RenderBlocksHtml —
   *  the per-render shell/converter setup is paid once instead of twice, which matters on the
   *  Enter path (split renders both halves synchronously under the keystroke). Falls back to
   *  two per-block renders on older bundles. Output is renderInto-identical per block (both
   *  routes share the same extraction). */
  private renderTwo(a: string, b: string): [HTMLElement | null, HTMLElement | null] {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.RenderBlocksHtml === "function") {
      try {
        const idsJson = JSON.stringify([a, b]);
        const json = this.renderBlocksJson(idsJson);
        const map = JSON.parse(json) as Record<string, string | null> & { error?: string };
        if (!map.error) {
          const parse = (h: string | null | undefined): HTMLElement | null =>
            h
              ? (new DOMParser().parseFromString(h, "text/html").body
                  .firstElementChild as HTMLElement | null)
              : null;
          const fa = parse(map[a]);
          const fb = parse(map[b]);
          if (fa && fb) return [fa, fb];
        }
      } catch {
        /* fall through to per-block renders */
      }
    }
    return [this.renderInto(a), this.renderInto(b)];
  }

  /** The editable block immediately before `el` within its own root, or null. */
  private previousEditable(el: HTMLElement): HTMLElement | null {
    const all = this.storyBlocks(el);
    const i = all.indexOf(el);
    return i > 0 ? all[i - 1] : null;
  }

  /**
   * Tab: a tab character (a real `w:tab`) at the caret, or in place of the selected text within
   * this block. Typing not yet committed goes first; the block is then re-rendered from the session
   * with the caret after the tab. One edit, one undo step.
   */
  private insertTabAtCaret(el: HTMLElement): void {
    if (this.closed || !el.isConnected || this.refusesText(el)) return;
    const unid = el.getAttribute("data-anchor");
    let fullId = this.anchorIdOf(el);
    if (!unid || !fullId) return;
    const sel = el.ownerDocument.defaultView?.getSelection();
    const range = sel?.rangeCount ? sel.getRangeAt(0) : null;
    if (!range || !el.contains(range.startContainer) || !el.contains(range.endContainer)) return;
    const from = contentOffsetOf(el, range.startContainer, range.startOffset);
    const to = contentOffsetOf(el, range.endContainer, range.endOffset);
    const span = trimmedSpan(el, { start: from, length: to - from });
    fullId = this.syncBlock(el, fullId);
    if (!fullId) return;
    const bridge = this.exports.DocxSessionBridge;
    let res = this.parseEdit(
      bridge.ReplaceTextAtSpan(this.handle, fullId, span.start, span.length, "\t"),
      { expectRejection: true },
    );
    // An empty paragraph has no run to insert into: give it the tab as its whole text.
    if (!res.success && trimSpaces(blockContentText(el)).length === 0) {
      res = this.parseEdit(bridge.ReplaceText(this.handle, fullId, "\t"), { expectRejection: true });
    }
    if (!res.success) {
      this.reportEditFailure(res.error);
      return;
    }
    const fresh = this.swapBlock(el, unid, res.modified?.[0]);
    if (!fresh?.isConnected) return;
    focusBlock(fresh);
    const after = fresh.ownerDocument.defaultView?.getSelection();
    if (after) collapseAtContentOffset(fresh, after, span.start + 1);
  }

  /**
   * Read the result of a session mutation. Every editor mutation's result passes through here, so
   * this is where a rejection is reported (see {@link DocxEditorOptions.onEditFailed}), once, for
   * all of them. A caller probing an op it expects may be refused passes `expectRejection`.
   */
  /**
   * A paragraph wholly in the code of a field begun in an earlier paragraph (the converter marks it) shows nothing, and
   * text put there by typing, Tab, Enter, a picture or a replaced selection went into the field's code (issue #1886).
   * True, after reporting the refusal, when `el` is one. The paragraph stays editable, so joining it with a neighbour or
   * a selection across it acts as for any paragraph.
   */
  private refusesText(el: HTMLElement): boolean {
    if (!el.hasAttribute("data-docx-field-code")) return false;
    this.reportEditFailure({ code: "unsupported_inline_boundary",
      message: "This paragraph holds a field's code, which the editor does not edit", anchorId: this.anchorIdOf(el) ?? undefined });
    return true;
  }

  private parseEdit(json: string, opts?: { expectRejection?: boolean }): EditResultLite {
    let result: EditResultLite;
    try {
      result = JSON.parse(json) as EditResultLite;
    } catch {
      result = { success: false };
    }
    if (result.success) {
      this.invalidateBlockMoveTargets();
      this.gutter?.schedule();
    } else if (!opts?.expectRejection) {
      this.reportEditFailure(result.error);
    }
    return result;
  }

  private reportEditFailure(error: EditResultLite["error"]): void {
    if (this.heldFailures) {
      this.heldFailures.push(error);
      return;
    }
    const active = this.activeBlock;
    const failure: EditFailure = {
      code: error?.code,
      message: error?.message ?? "The engine rejected the edit, or returned an unreadable result",
      anchorId: error?.anchorId ?? (active ? this.anchorIdOf(active) ?? null : null),
    };
    if (this.options.onEditFailed) this.options.onEditFailed(failure);
    else console.warn(`[DocxEditor] the engine rejected an edit${failure.code ? ` (${failure.code})` : ""}: ${failure.message}`);
  }

  /**
   * Drop the memoized `ValidMoveTargets` answers. Which blocks a block may move next to is a
   * fact about the DOCUMENT, so it survives hovering but not editing — and the two places a
   * document changes are `parseEdit` (every mutation that returns an `EditResult`) and
   * undo/redo, which return a bare boolean and so cannot go through it.
   */
  private invalidateBlockMoveTargets(): void {
    this.blockMoveTargetCache.clear();
  }

  // ─── M5: formatting commands (ribbon) ────────────────────────────────

  // ─── Multi-block selection helpers (format a whole stack of paragraphs at once) ──────

  /**
   * Restore a cross-block selection after a native toolbar control took focus. The bookmark uses
   * stable anchor ids and content offsets, so it also survives incremental block swaps.
   */
  private restoreCrossBlockSelection(): boolean {
    const bookmark = this.lastCrossBlockSelection;
    const active = this.activeBlock;
    if (!bookmark || !active) return false;
    const all = Array.from(
      this.ownerRoot(active).querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'),
    );
    const first = all.find((block) => block.getAttribute("data-anchor") === bookmark.startUnid);
    const last = all.find((block) => block.getAttribute("data-anchor") === bookmark.endUnid);
    if (!first || !last || first === last || all.indexOf(first) > all.indexOf(last)) return false;
    const start = contentPositionIn(first, bookmark.startOffset);
    const end = contentPositionIn(last, bookmark.endOffset);
    return setSelectionBetween(start, end);
  }

  // ─── Selections across blocks: made by keyboard and Shift+click, and typed over ────────────
  //
  // Every block is its own editing host, and a browser fences a selection at a host's edge: past
  // the mouse drag (onMouseMove), it cannot extend one into the next paragraph by Shift+click,
  // Shift+arrow keys or Ctrl+A, and typing over one edits only the host that has the focus. Here
  // the editor does those as Word does, and turns typing, Backspace, Delete, Enter, cut and paste
  // over such a selection into one engine edit (one undo step).

  /** The editable blocks a live selection spanning two or more blocks covers, or null. */
  private crossBlockSelection(): HTMLElement[] | null {
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return null;
    const range = sel.getRangeAt(0);
    const a = this.editableBlockOf(range.startContainer);
    const b = this.editableBlockOf(range.endContainer);
    if (!a || !b || a === b || this.ownerRoot(a) !== this.ownerRoot(b) || textBoxOf(a) !== textBoxOf(b)) return null;
    const blocks = this.selectedBlocks();
    return blocks.length > 1 ? blocks : null;
  }

  /** The editable blocks of `el`'s story (the body, one header/footer band, or one text box), in order. */
  private storyBlocks(el: HTMLElement): HTMLElement[] {
    const root = this.ownerRoot(el);
    const box = textBoxOf(el);
    return Array.from(root.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .filter((b) => this.ownerRoot(b) === root && textBoxOf(b) === box && !(this.outlineLayer && isOutlineHidden(b)));
  }

  /** The fixed and the moving end of the live selection. */
  private selectionEnds(): { anchor: DomSelectionPoint; focus: DomSelectionPoint } | null {
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel || sel.rangeCount === 0 || !sel.anchorNode || !sel.focusNode) return null;
    const kept = this.extendedSelection;
    if (kept && kept.anchor.node.isConnected && kept.focus.node.isConnected) {
      const range = sel.getRangeAt(0);
      const same = (p: DomSelectionPoint, node: Node, offset: number) => p.node === node && p.offset === offset;
      if ((same(kept.anchor, range.startContainer, range.startOffset) && same(kept.focus, range.endContainer, range.endOffset))
        || (same(kept.focus, range.startContainer, range.startOffset) && same(kept.anchor, range.endContainer, range.endOffset))) {
        return kept;
      }
    }
    return { anchor: { node: sel.anchorNode, offset: sel.anchorOffset }, focus: { node: sel.focusNode, offset: sel.focusOffset } };
  }

  /**
   * Select from `anchor` to `focus` (in either order, across blocks) and remember which is which.
   * Chromium trims a range that starts outside the focused block back to that block's edge, so
   * the block holding the range's start takes the focus first. Leaving the old block commits its
   * typing and may render it afresh, so both points are held as (block, text offset) across it.
   */
  private selectBetween(anchor: DomSelectionPoint, focus: DomSelectionPoint): void {
    const aBlock = this.editableBlockOf(anchor.node);
    const fBlock = this.editableBlockOf(focus.node);
    // Ends in two cells of one table: whole cells, as Word selects them.
    const common = aBlock && fBlock ? commonTableCells(aBlock, fBlock) : null;
    if (common) {
      this.setCellSelection(common.table, common.a, common.b, anchor);
      return;
    }
    this.clearCellSelection();
    if (aBlock && fBlock && aBlock !== fBlock && typeof document !== "undefined") {
      const story = this.storyBlocks(aBlock);
      const mark = (p: DomSelectionPoint, b: HTMLElement) => ({ index: story.indexOf(b), offset: contentOffsetOf(b, p.node, p.offset) });
      const am = mark(anchor, aBlock), fm = mark(focus, fBlock);
      const start = story[Math.min(am.index, fm.index)];
      if (am.index >= 0 && fm.index >= 0 && start && document.activeElement !== start) {
        start.focus({ preventScroll: true });
        const fresh = this.storyBlocks(start);
        if (fresh[am.index] && fresh[fm.index]) {
          anchor = contentPositionIn(fresh[am.index], am.offset);
          focus = contentPositionIn(fresh[fm.index], fm.offset);
        }
      }
    }
    if (setSelectionBetween(anchor, focus)) this.extendedSelection = { anchor, focus };
  }

  // ─── Cell selection (cell-selection.ts) ────────────────────────────────

  /** Select the cells from `anchor` to `focus` (two cells of `table`), as a rectangle. The browser's
   *  selection is left collapsed in the anchor cell (at `at` when it is there), hidden. */
  private setCellSelection(table: HTMLTableElement, anchor: HTMLTableCellElement, focus: HTMLTableCellElement,
    at?: DomSelectionPoint): boolean {
    const grid = new TableGrid(table);
    const rect = grid.rectFor(anchor, focus);
    if (!rect) return false;
    ensureCellSelectionStyles(this.container.ownerDocument);
    for (const cell of this.cellSel?.cells ?? []) cell.classList.remove(CELL_SELECTED_CLASS);
    const cells = grid.cellsOf(rect).map((g) => g.cell);
    for (const cell of cells) cell.classList.add(CELL_SELECTED_CLASS);
    this.cellSel = { grid, anchor, focus, rect, cells };
    this.container.setAttribute(CELL_SELECTING_ATTR, "");
    this.extendedSelection = null;
    this.lastCrossBlockSelection = null;
    // (the caret, hidden, stays in the anchor cell: keys still reach the editor through its block)
    const sel = this.container.ownerDocument.defaultView?.getSelection();
    if (sel) {
      if (at && anchor.contains(at.node) && this.editableBlockOf(at.node)) {
        if (!sel.isCollapsed || sel.anchorNode !== at.node || sel.anchorOffset !== at.offset) {
          this.editableBlockOf(at.node)!.focus({ preventScroll: true });
          sel.collapse(at.node, at.offset);
        }
      } else if (!sel.anchorNode || !anchor.contains(sel.anchorNode) || !sel.isCollapsed) {
        const block = this.editableInCell(anchor)
          ?? anchor.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]');
        if (block) placeCaretAtOffset(block, 0);
      }
      const block = sel.anchorNode ? this.editableBlockOf(sel.anchorNode) : null;
      if (block) this.activeBlock = block;
    }
    return true;
  }

  /** End the cell selection, if there is one (the caret shows again in the anchor cell). */
  private clearCellSelection(): void {
    if (!this.cellSel) return;
    for (const cell of this.cellSel.cells) cell.classList.remove(CELL_SELECTED_CLASS);
    this.cellSel = null;
    this.container.removeAttribute(CELL_SELECTING_ATTR);
  }

  /**
   * Keys while cells are selected: Shift+arrows move its focus cell on the grid; Escape ends it.
   * Shift, Ctrl and Alt alone keep it (they start a chord). Anything else ends it for now and goes
   * on to the editor at the (anchor cell's) caret.
   */
  private cellSelectionKey(ev: KeyboardEvent): boolean {
    const sel = this.cellSel!;
    if (!sel.anchor.isConnected || !sel.focus.isConnected) { this.clearCellSelection(); return false; }
    if (ev.key === "Shift" || ev.key === "Control" || ev.key === "Alt" || ev.key === "Meta") return true;
    const arrows: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    const step = arrows[ev.key];
    if (step && ev.shiftKey && !ev.ctrlKey && !ev.altKey && !ev.metaKey) {
      ev.preventDefault();
      const to = sel.grid.step(sel.focus, step[0], step[1]);
      if (to) this.setCellSelection(sel.grid.table, sel.anchor, to.cell);
      return true;
    }
    if (ev.key === "Escape") {
      ev.preventDefault();
      this.clearCellSelection();
      return true;
    }
    // Copy (Ctrl+C, Ctrl+Insert) and Cut (Ctrl+X, Shift+Delete) keep it: the browser's copy and
    // cut events, which onCopy and onCut fill with the cells.
    const ctrl = (ev.ctrlKey || ev.metaKey) && !ev.altKey && !ev.shiftKey;
    const key = (ev.key ?? "").toLowerCase();
    if (ctrl && (key === "c" || key === "x" || ev.key === "Insert")) return true;
    if (ev.shiftKey && !ev.ctrlKey && !ev.altKey && !ev.metaKey && ev.key === "Delete") return true;
    const plain = !ev.ctrlKey && !ev.altKey && !ev.metaKey && !ev.isComposing;
    // Delete: the cells' contents go. Backspace: whole rows (or the whole table) go, else as Delete.
    if (plain && !ev.shiftKey && (ev.key === "Delete" || ev.key === "Backspace")) {
      ev.preventDefault();
      if (ev.key === "Backspace") this.deleteSelectedCells();
      else this.clearSelectedCells();
      return true;
    }
    // Typing: the cells' contents go and the character goes in the first cell (one undo step).
    if (plain && ev.key.length === 1) {
      ev.preventDefault();
      this.clearSelectedCells(ev.key);
      return true;
    }
    this.clearCellSelection();
    return false;
  }

  /** A transaction around `run` (its edits one undo step): committed when it returns, rolled back
   *  when it throws. True when it was committed. */
  private cellEdit(run: (step: (json: string) => EditResultLite) => void): boolean {
    const bridge = this.exports.DocxSessionBridge;
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true;
    try {
      run((json) => {
        const res = this.parseEdit(json);
        if (!res.success) throw new Error("the engine refused the edit");
        return res;
      });
    } catch {
      ok = false;
    } finally {
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
    }
    return ok;
  }

  /** After a cell edit: render afresh, the caret in the block at `index` (at `offset`). */
  private afterCellEdit(ok: boolean, index: number, offset: number): void {
    this.clearCellSelection();
    this.remount(Math.max(0, index));
    const list = this.editableList();
    const target = list[Math.max(0, Math.min(index, list.length - 1))];
    if (target) placeCaretAtOffset(target, ok ? offset : 0);
    if (ok && target) this.options.onEdit?.({ anchorId: this.anchorIdOf(target) ?? "", unid: target.getAttribute("data-anchor") ?? "" });
  }

  /**
   * Clear the selected cells' contents (Word's Delete over cells): each cell keeps one empty
   * paragraph, the first cell's taking `text`, with the caret after it. One undo step. False when
   * no cells are selected or the engine refused (the document then as it was).
   */
  clearSelectedCells(text = ""): boolean {
    const sel = this.cellSel;
    if (this.closed || !this.options.editable || !sel || !sel.anchor.isConnected) return false;
    const bridge = this.exports.DocxSessionBridge;
    const ownBlocks = (cell: HTMLTableCellElement) => Array.from(cell.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .filter((b) => b.closest("td, th") === cell);
    const firstBlock = ownBlocks(sel.cells[0])[0];
    const firstIndex = firstBlock ? this.editableList().indexOf(firstBlock) : -1;
    const ok = this.cellEdit((step) => {
      sel.cells.forEach((cell, n) => {
        // (the cell's own paragraphs and tables: a nested table's paragraphs go with it)
        const blocks = ownBlocks(cell);
        const tables = Array.from(cell.querySelectorAll<HTMLElement>("table"))
          .filter((t) => t.parentElement?.closest("td, th") === cell);
        const typed = n === 0 ? text : "";
        for (const table of tables) {
          const id = this.anchorIdOf(table);
          if (id) step(bridge.DeleteBlock(this.handle, id));
        }
        for (const block of blocks.slice(1)) {
          const id = this.anchorIdOf(block);
          const synced = id ? this.syncBlock(block, id) : undefined;
          if (!synced) throw new Error("a block could not be committed");
          step(bridge.DeleteBlock(this.handle, synced));
        }
        const keep = blocks[0];
        if (keep) {
          const fullId = this.anchorIdOf(keep);
          const id = fullId ? this.syncBlock(keep, fullId) : undefined;
          if (!id) throw new Error("a block could not be committed");
          const length = blockContentText(keep).length;
          if (length > 0 || typed) step(bridge.ReplaceTextAtSpan(this.handle, id, 0, length, typed, ""));
        }
      });
    });
    this.afterCellEdit(ok, firstIndex, text.length);
    return ok;
  }

  /**
   * Word's Backspace (and Cut) over cells: when the selection takes whole rows they go, and the
   * whole table when it takes all of it; otherwise the cells' contents go ({@link clearSelectedCells}).
   * One undo step. False when no cells are selected or the engine refused.
   */
  deleteSelectedCells(): boolean {
    const sel = this.cellSel;
    if (this.closed || !this.options.editable || !sel || !sel.anchor.isConnected) return false;
    const { rect, grid } = sel;
    if (rect.c0 !== 0 || rect.c1 !== grid.columns - 1) return this.clearSelectedCells();
    const bridge = this.exports.DocxSessionBridge;
    const table = grid.table;
    const firstBlock = Array.from(sel.cells[0].querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))[0];
    let index = firstBlock ? this.editableList().indexOf(firstBlock) : -1;
    const whole = rect.r0 === 0 && rect.r1 === grid.rows - 1;
    // (typing not yet committed goes in first)
    const active = this.activeBlock;
    const activeId = active?.isConnected ? this.anchorIdOf(active) : undefined;
    if (active && activeId && !this.syncBlock(active, activeId)) return false;
    const ok = this.cellEdit((step) => {
      if (whole) {
        const id = this.anchorIdOf(table);
        if (!id) throw new Error("the table has no anchor");
        step(bridge.DeleteBlock(this.handle, id));
        return;
      }
      // (each row by a cell of its own, the last first)
      const ids: string[] = [];
      for (let r = rect.r1; r >= rect.r0; r--) {
        const cell = table.rows[r]?.cells[0] as HTMLElement | undefined;
        const id = cell ? this.anchorIdOf(cell) : undefined;
        if (!id) throw new Error("a row has no cell of its own");
        ids.push(id);
      }
      for (const id of ids) step(bridge.DeleteTableRow(this.handle, id));
    });
    if (ok && whole) index = Math.max(0, index - 1);
    this.afterCellEdit(ok, index, 0);
    return ok;
  }

  /**
   * The cell selection, when cells are selected (Word's: dragged across, Shift+click, Shift+arrows):
   * its rows and columns on the table's grid (from 0, inclusive), how many cells, and the table's
   * size; null when none is.
   */
  cellSelection(): { rows: [number, number]; columns: [number, number]; cells: number; tableRows: number; tableColumns: number } | null {
    const sel = this.cellSel;
    if (!sel || !sel.anchor.isConnected) return null;
    return {
      rows: [sel.rect.r0, sel.rect.r1], columns: [sel.rect.c0, sel.rect.c1], cells: sel.cells.length,
      tableRows: sel.grid.rows, tableColumns: sel.grid.columns,
    };
  }

  /**
   * Word's Select menu (Table Layout > Select): the cell, row, column or whole table at the caret,
   * or around the cells selected (Row: their rows, Column: their columns), as a cell selection.
   * False when the caret is not in a table.
   */
  selectTablePart(part: "cell" | "row" | "column" | "table"): boolean {
    if (this.closed) return false;
    let grid: TableGrid, rect: CellRect;
    if (this.cellSel?.anchor.isConnected) {
      grid = this.cellSel.grid;
      rect = { ...this.cellSel.rect };
    } else {
      const block = this.activeBlock;
      const cell = block?.isConnected ? block.closest<HTMLTableCellElement>("td, th") : null;
      const table = cell?.closest<HTMLTableElement>("table");
      if (!cell || !table) return false;
      grid = new TableGrid(table);
      const g = grid.of(cell);
      if (!g) return false;
      rect = { r0: g.row, c0: g.col, r1: g.row + g.rowSpan - 1, c1: g.col + g.colSpan - 1 };
    }
    if (part === "row" || part === "table") { rect.c0 = 0; rect.c1 = grid.columns - 1; }
    if (part === "column" || part === "table") { rect.r0 = 0; rect.r1 = grid.rows - 1; }
    return this.selectCellRect(grid, rect);
  }

  /** A rectangle of `grid` as the cell selection (a ragged row: its nearest cells). */
  private selectCellRect(grid: TableGrid, rect: CellRect): boolean {
    const near = (r: number, c: number, step: 1 | -1) => {
      const row = grid.slots[r] ?? [];
      for (let x = c; x >= 0 && x < Math.max(row.length, c + 1); x += step) if (row[x]) return row[x]!;
      for (let x = c; x >= 0 && x < row.length; x -= step) if (row[x]) return row[x]!;
      return undefined;
    };
    const a = near(rect.r0, rect.c0, 1), b = near(rect.r1, rect.c1, -1);
    if (!a || !b) return false;
    return this.setCellSelection(grid.table, a.cell, b.cell);
  }

  /** The ⊞ handle's click: the whole table. */
  private selectWholeTable(table: HTMLTableElement): void {
    const grid = new TableGrid(table);
    this.selectCellRect(grid, grid.all());
  }

  /** The innermost table under the mouse (the ⊞ handle follows it). */
  private readonly onTableHover = (event: MouseEvent): void => {
    if (this.closed || !this.options.editable) return;
    const target = event.target instanceof Element ? event.target : null;
    if (target && this.tableHandle?.el === target) { clearTimeout(this.hoverTimer); return; }    // (on the handle: it stays)
    const table = target?.closest<HTMLTableElement>("table") ?? null;
    const inside = table && this.container.contains(table) && this.editableBlockOf(table.querySelector('[data-anchor][contenteditable="true"]'))
      ? table : null;
    clearTimeout(this.hoverTimer);
    if (inside === this.hoverTable) return;
    const apply = () => { this.hoverTable = inside; this.scheduleTableHandle(); };
    // Out of a nested table into the one around it (or off the tables): after a moment, as the
    // mouse may be on its way to the nested table's handle.
    if (this.hoverTable?.isConnected && (!inside || inside.contains(this.hoverTable))) this.hoverTimer = setTimeout(apply, 400);
    else apply();
  };
  private hoverTimer: ReturnType<typeof setTimeout> | undefined;

  private scheduleTableHandle(): void {
    const view = this.container.ownerDocument.defaultView;
    if (!view || this.tableHandleFrame) return;
    this.tableHandleFrame = view.requestAnimationFrame(() => {
      this.tableHandleFrame = 0;
      this.updateTableHandle();
    });
  }

  /** Show the ⊞ handle on the table under the mouse, else the caret's; else hide it. */
  private updateTableHandle(): void {
    if (this.closed || !this.options.editable) return;
    const caret = this.activeBlock?.isConnected && this.container.contains(this.activeBlock)
      ? this.activeBlock.closest<HTMLTableElement>("table") : null;
    const table = this.hoverTable?.isConnected ? this.hoverTable : caret;
    if (!table) { this.tableHandle?.hideSoon(); return; }
    this.tableHandle ??= new TableHandle(this.container.ownerDocument, (t) => this.selectWholeTable(t),
      () => this.scroller()?.getBoundingClientRect() ?? null);
    this.tableHandle.show(table);
  }

  /** Select the whole of the document's body (Ctrl+A when the focus is not in the document); false
   *  when there is nothing to select. */
  selectAll(): boolean {
    const first = Array.from(this.editRoot.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((b) => !textBoxOf(b));
    if (this.closed || !first) return false;
    const body = this.storyBlocks(first).filter((b) => !this.isBandBlock(b));
    const last = body[body.length - 1];
    if (!body[0] || !last) return false;
    this.selectBetween(contentPositionIn(body[0], 0), contentPositionIn(last, blockContentText(last).length));
    return true;
  }

  /** Put a collapsed caret at `point` (in an editable block) and scroll it into view. */
  private moveCaretTo(point: DomSelectionPoint, scrollTo?: HTMLElement): void {
    const block = this.editableBlockOf(point.node);
    if (!block) return;
    // (as an offset: moving the focus may render the block left behind afresh)
    const offset = contentOffsetOf(block, point.node, point.offset);
    if (document.activeElement !== block) block.focus({ preventScroll: true });
    const live = block.isConnected ? block : this.editableBlockOf(point.node) ?? block;
    this.activeBlock = live;
    placeCaretAtOffset(live, offset);
    if (scrollTo) scrollTo.scrollIntoView({ block: "start" });
    else scrollToBlock(live, this.caretPoint(), "nearest");
  }

  /**
   * Where each page of the body starts, in document order: in page view the top of each page box
   * (a paragraph carried over from the page before starts the page at its first line there); in
   * continuous view the document's start and the place after each page break and section break.
   */
  private pageStarts(): Array<{ point: DomSelectionPoint; box?: HTMLElement }> {
    const root = this.editRoot;
    const body = Array.from(root.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .filter((b) => this.ownerRoot(b) === root && !this.isBandBlock(b) && !textBoxOf(b));
    if (body.length === 0) return [];
    const out: Array<{ point: DomSelectionPoint; box?: HTMLElement }> = [];
    if (this.options.paginated) {
      const seen = new Set<string>();
      for (const box of Array.from(root.querySelectorAll<HTMLElement>(".page-box:not([data-section-filler])"))) {
        // (a paragraph that runs on from the page before in place: its first text here)
        const rest = pageSplitRestOn(box);
        const paragraph = rest ? splitParagraphOf(root, rest) : null;
        const start = paragraph && body.includes(paragraph) ? pageSplitStart(paragraph, rest!) : null;
        if (start) {
          out.push({ point: start, box });
          continue;
        }
        const first = body.find((b) => box.contains(b));
        if (!first) continue;
        const unid = first.getAttribute("data-anchor") ?? "";
        let point = DocxEditor.blockEdge(first, false);
        if (seen.has(unid)) {
          // (the rest of a paragraph begun on the page before: its first line on this page)
          const rect = first.getClientRects()[0];
          const at = rect ? caretPointFromClient(document, rect.left + 1, rect.top + Math.min(4, rect.height / 2)) : null;
          if (at && this.editableBlockOf(at.node) === first) point = at;
        }
        for (const b of body) if (box.contains(b)) seen.add(b.getAttribute("data-anchor") ?? "");
        out.push({ point, box });
      }
      return out;
    }
    out.push({ point: DocxEditor.blockEdge(body[0], false) });
    for (let i = 0; i < body.length; i++) {
      const block = body[i];
      const section = block.closest<HTMLElement>("[data-section-index]");
      const before = i > 0 ? body[i - 1].closest<HTMLElement>("[data-section-index]") : section;
      if (i > 0 && section && before && section !== before) out.push({ point: DocxEditor.blockEdge(block, false) });
      if (i > 0 && block.hasAttribute("data-page-break-before")) out.push({ point: DocxEditor.blockEdge(block, false) });
      for (const br of Array.from(block.querySelectorAll<HTMLElement>("[data-page-break], [data-docx-page-break]"))) {
        const after = { node: br.parentNode!, offset: Array.prototype.indexOf.call(br.parentNode!.childNodes, br) + 1 };
        // (a break that ends its paragraph: the page starts with the next one)
        const rest = blockContentText(block).slice(contentOffsetOf(block, after.node, after.offset)).replace(/[\s\u00a0\u200e\u200f]/g, "") === "";
        if (rest && body[i + 1]) out.push({ point: DocxEditor.blockEdge(body[i + 1], false) });
        else if (!rest) out.push({ point: after });
      }
    }
    return out;
  }

  /** Ctrl+PgDn / Ctrl+PgUp: the caret to the top of the next or previous page (the body only). */
  private browsePage(el: HTMLElement, next: boolean, ev: KeyboardEvent): boolean {
    if (this.isBandBlock(el)) return false;
    const starts = this.pageStarts();
    const sel = window.getSelection();
    if (starts.length === 0 || !sel || sel.rangeCount === 0) return false;
    ev.preventDefault();
    const caret = sel.getRangeAt(0);
    // (the page the caret is on: the last whose start is not after it)
    let current = 0;
    for (let i = 0; i < starts.length; i++) {
      const p = starts[i].point;
      if (caret.comparePoint(p.node, p.offset) <= 0 || (caret.collapsed && caret.startContainer === p.node && caret.startOffset === p.offset)) current = i;
      else break;
    }
    if (next) {
      const target = starts[current + 1];
      if (target) this.moveCaretTo(target.point, target.box);
      else {
        // (the last page: its end, as Word's goes no further)
        const body = Array.from(this.editRoot.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
          .filter((b) => this.ownerRoot(b) === this.editRoot && !this.isBandBlock(b) && !textBoxOf(b));
        const last = body[body.length - 1];
        if (last) this.moveCaretTo(DocxEditor.blockEdge(last, true));
      }
    } else {
      const target = starts[Math.max(0, current - 1)];
      this.moveCaretTo(target.point, target.box);
    }
    return true;
  }

  /** The point where `block`'s text starts or ends. */
  private static blockEdge(block: HTMLElement, end: boolean): DomSelectionPoint {
    return contentPositionIn(block, end ? blockContentText(block).length : 0);
  }

  /**
   * Shift+arrow keys, Shift+Home/End and their Ctrl forms, as Word has them. Inside one block the
   * browser's own movement stands (words, lines, bidi); the editor steps in only where the browser
   * cannot go on: at a block's edge, moving on into the next or previous block, and once the
   * selection spans blocks, where it moves the selection's moving end with the same native step
   * taken from a caret at that end. Returns true when it handled the key.
   */
  private extendSelectionByKey(el: HTMLElement, ev: KeyboardEvent): boolean {
    if (!ev.shiftKey || ev.altKey || ev.metaKey) return false;
    const forward = ev.key === "ArrowRight" || ev.key === "ArrowDown" || ev.key === "End";
    const ctrl = ev.ctrlKey;
    let granularity: "character" | "word" | "line" | "paragraph" | "lineboundary" | null = null;
    if (ev.key === "ArrowLeft" || ev.key === "ArrowRight") granularity = ctrl ? "word" : "character";
    else if (ev.key === "ArrowUp" || ev.key === "ArrowDown") granularity = ctrl ? "paragraph" : "line";
    else if (ev.key === "Home" || ev.key === "End") granularity = "lineboundary";
    if (!granularity) return false;
    const sel = window.getSelection();
    const ends = this.selectionEnds();
    if (!sel || !ends) return false;
    const focusBlock = this.editableBlockOf(ends.focus.node);
    const anchorBlock = this.editableBlockOf(ends.anchor.node);
    if (!focusBlock || !anchorBlock || this.ownerRoot(focusBlock) !== this.ownerRoot(anchorBlock)) return false;
    const story = this.storyBlocks(focusBlock);

    // Ctrl+Shift+Home/End: to the start or end of the story.
    if (ctrl && granularity === "lineboundary") {
      const target = forward ? story[story.length - 1] : story[0];
      if (!target) return false;
      ev.preventDefault();
      const edge = DocxEditor.blockEdge(target, forward);
      this.selectBetween(ends.anchor, edge);
      this.revealPoint(edge);
      return true;
    }

    // Shift+End/Home in one block past a tab's layout wrapper, where the browser's line boundary stops short.
    const across = anchorBlock !== focusBlock;
    if (granularity === "lineboundary" && !across) {
      const to = lineBoundaryAcrossTabs(focusBlock, ends.focus, forward);
      if (to) {
        ev.preventDefault();
        sel.setBaseAndExtent(ends.anchor.node, ends.anchor.offset, to.node, to.offset);
        return true;
      }
    }

    // Where the browser's own step takes a caret at the moving end (within that block).
    const extend = sel as Selection & { modify?: (alter: string, direction: string, granularity: string) => void };
    if (typeof extend.modify !== "function") return false;
    let moved: DomSelectionPoint | null = null;
    try {
      sel.collapse(ends.focus.node, ends.focus.offset);
      extend.modify("move", forward ? "forward" : "backward", granularity);
      if (sel.focusNode) moved = { node: sel.focusNode, offset: sel.focusOffset };
    } catch {
      moved = null;
    }
    // (a line step on a block's last or first line goes to that line's end or start instead of
    // failing: still the edge, in Word the next paragraph's line)
    const stayed = !moved || (moved.node === ends.focus.node && moved.offset === ends.focus.offset)
      || this.editableBlockOf(moved.node) !== focusBlock
      || (granularity === "line" && sameLine(ends.focus, moved));
    // Put the selection back as it was before deciding.
    if (across) setSelectionBetween(ends.anchor, ends.focus);
    else sel.setBaseAndExtent(ends.anchor.node, ends.anchor.offset, ends.focus.node, ends.focus.offset);
    // One block, and the browser can move within it: its own extend does the rest.
    if (!across && !stayed) return false;

    let next: DomSelectionPoint | null = stayed ? null : moved;
    // Shift+arrows at a cell's edge: on into the cell beside or below it on the grid, as whole
    // cells (Word's), when the selection began in that table.
    if (stayed && !ctrl && (granularity === "line" || granularity === "character")) {
      const cell = focusBlock.closest<HTMLTableCellElement>("td, th");
      const table = cell?.closest<HTMLTableElement>("table");
      const i = story.indexOf(focusBlock);
      const beyond = story[i + (forward ? 1 : -1)];
      const anchorCell = table ? ownCell(anchorBlock, table) : null;
      if (cell && table && anchorCell && (!beyond || ownCell(beyond, table) !== cell)) {
        const grid = new TableGrid(table);
        const line = granularity === "line";
        const to = grid.step(cell, line ? (forward ? 1 : -1) : 0, line ? 0 : (forward ? 1 : -1));
        if (to) {
          ev.preventDefault();
          this.setCellSelection(table, anchorCell, to.cell, ends.anchor);
          return true;
        }
      }
    }
    // Word's Ctrl+Shift+Down/Up at a paragraph's edge goes on to the next one's end/start.
    if (stayed && granularity !== "lineboundary") {
      const i = story.indexOf(focusBlock);
      const target = story[i + (forward ? 1 : -1)];
      if (!target) { ev.preventDefault(); return true; }    // at the story's edge: nothing more to take
      // (the line position is read off the screen: the next paragraph must be in view for it)
      if (granularity === "line") {
        this.revealPoint(DocxEditor.blockEdge(target, !forward));
        next = this.pointOnLineOf(target, ends.focus, forward);
      }
      next ??= DocxEditor.blockEdge(target, granularity === "paragraph" ? forward : !forward);
    }
    ev.preventDefault();
    if (next) {
      this.selectBetween(ends.anchor, next);
      this.revealPoint(next);
    }
    return true;
  }

  /**
   * ArrowUp on a block's first line, or ArrowDown on its last (`caretOnEdgeLine`), moves the caret on into the nearest point
   * of the line of the paragraph above or below, as in Word and as Shift+ArrowUp/Down already extend (issue #1928). Each
   * block is its own editing host, which the browser's own step never leaves; at a list item's start it put the caret
   * before the item's number instead. Anywhere else the browser's own step stands, with the column it keeps across
   * steps; so does a step in a table or a header or footer, and out of the body into a note or back. Returns true when
   * it moved the caret.
   */
  private moveCaretAcrossBlocks(el: HTMLElement, ev: KeyboardEvent): boolean {
    if ((ev.key !== "ArrowUp" && ev.key !== "ArrowDown") || ev.shiftKey || ev.ctrlKey || ev.metaKey || ev.altKey
      || ev.isComposing || el.closest("table") || this.isBandBlock(el)) return false;
    const sel = el.ownerDocument.defaultView?.getSelection();
    const down = ev.key === "ArrowDown";
    if (!sel?.isCollapsed || !sel.focusNode || !el.contains(sel.focusNode) || !caretOnEdgeLine(el, down)) return false;
    // The nearest block of the same story (the anchor's scope: the body, or a note), past a note the page view lays out
    // between two body paragraphs.
    const scope = (block: HTMLElement) => this.anchorIdOf(block)?.split(":")[1];
    const story = this.storyBlocks(el);
    let at = story.indexOf(el) + (down ? 1 : -1);
    while (story[at] && scope(story[at]) !== scope(el)) at += down ? 1 : -1;
    const target = story[at];
    // A paragraph the page view splits across pages goes on in a fragment of its own, which is no block and takes no
    // caret: at that edge the caret stays, rather than skip the text there (`continuesOnNextPage`).
    if (!target || target.closest("table") || this.continuesOnNextPage(down ? el : target)) return false;
    ev.preventDefault();
    // In view, as the browser's own step brings the caret's line, so the point under the caret's x can be found there. A
    // step that goes on from where the last one left the caret keeps that run's column (`verticalColumn`), so a short
    // paragraph or line on the way does not pull the caret to its end for the rest of the run (issue #1940).
    const from = { node: sel.focusNode, offset: sel.focusOffset };
    const x = this.verticalColumn(from);
    scrollToBlock(target, DocxEditor.blockEdge(target, !down), "nearest");
    const point = this.pointOnLineOf(target, from, down, x) ?? DocxEditor.blockEdge(target, !down);
    const offset = contentOffsetOf(target, point.node, point.offset);
    const unid = target.getAttribute("data-anchor");
    // The block left commits as it loses the focus, which can draw the page again.
    target.focus({ preventScroll: true });
    const now = target.isConnected ? target : this.editableList().find((block) => block.getAttribute("data-anchor") === unid);
    // At offset 0 the caret goes before a tracked deletion or a note citation the text starts with, as at the start of
    // the line.
    if (now) offset === 0 ? placeCaretAtStart(now) : placeCaretAtOffset(now, offset);
    this.verticalGoal = null;
    const landed = now?.ownerDocument.defaultView?.getSelection();
    const landing = landed?.focusNode ? { node: landed.focusNode, offset: landed.focusOffset } : null;
    const left = landing ? caretRect(landing)?.left : undefined;
    if (x !== undefined && landing && left !== undefined)
      this.verticalGoal = { x, node: landing.node, offset: landing.offset, left };
    return true;
  }

  /** The column a vertical step from `from` keeps: the run's (`verticalGoal`), while the caret is where the run left it and
   *  the page shows that point where it did; else the caret's own x. */
  private verticalColumn(from: DomSelectionPoint): number | undefined {
    const here = caretRect(from)?.left;
    const goal = this.verticalGoal;
    if (!goal || here === undefined) return here;
    if (goal.node === null) return goal.key.defaultPrevented ? here : goal.x;
    return goal.node === from.node && goal.offset === from.offset && Math.abs(here - goal.left) < 1 ? goal.x : here;
  }

  /** Keep the run's column through a vertical step the browser takes itself, between the lines of one paragraph (issue
   *  #1940): the browser keeps a column only within the paragraph, so a short line there would narrow the run. Where the
   *  step lands is read when the selection changes (`followVerticalGoal`). */
  private keepColumnThroughBrowserStep(el: HTMLElement, key: KeyboardEvent): void {
    const sel = el.ownerDocument.defaultView?.getSelection();
    const x = sel?.isCollapsed && sel.focusNode && el.contains(sel.focusNode)
      ? this.verticalColumn({ node: sel.focusNode, offset: sel.focusOffset }) : undefined;
    this.verticalGoal = x === undefined ? null : { x, node: null, key };
  }

  /** On a selection change: a run of vertical steps keeps its column only while the caret stays where the last step left
   *  it. The point a step the browser took itself lands at becomes that place; any other change ends the run. */
  private followVerticalGoal(sel: Selection): void {
    const goal = this.verticalGoal;
    const node = sel.focusNode;
    if (!goal) return;
    if (!sel.isCollapsed || !node || !this.editableBlockOf(node)) {
      this.verticalGoal = null;
    } else if (goal.node === null) {
      const left = goal.key.defaultPrevented ? undefined : caretRect({ node, offset: sel.focusOffset })?.left;
      this.verticalGoal = left === undefined ? null : { x: goal.x, node, offset: sel.focusOffset, left };
    } else if (goal.node !== node || goal.offset !== sel.focusOffset) {
      this.verticalGoal = null;
    }
  }

  /** The point in `target`'s first (going down) or last (going up) line nearest the x of `from` (or `left`, read from it
   *  before the page scrolled). */
  private pointOnLineOf(target: HTMLElement, from: DomSelectionPoint, down: boolean, left?: number): DomSelectionPoint | null {
    const x = left ?? caretRect(from)?.left ?? null;    // (no layout: the caller falls back to the block's edge)
    const box = target.getBoundingClientRect();
    if (x === null || box.height === 0) return null;
    const y = down ? box.top + Math.min(4, box.height / 2) : box.bottom - Math.min(4, box.height / 2);
    const point = caretPointFromClient(document, Math.min(Math.max(x, box.left + 1), box.right - 1), y);
    return point && this.editableBlockOf(point.node) === target ? point : null;
  }

  /**
   * Up and Down as Word has them. Each paragraph is an editable island of its own, so the
   * browser's caret stops on a paragraph's first or last line; there the editor carries it on to
   * the next or previous paragraph of the story, at the same distance across the line. Ctrl+Down
   * goes to the start of the next paragraph, Ctrl+Up to the start of this one (the one before
   * when already there). Inside a paragraph the browser's own step stands. Returns true when it
   * handled the key.
   */
  private moveCaretAcrossEdge(ev: KeyboardEvent): boolean {
    const sel = window.getSelection();
    const ends = this.selectionEnds();
    if (!sel || !ends || !sel.isCollapsed) return false;
    const block = this.editableBlockOf(ends.focus.node);
    // (table cells: the browser's own and the Tab keys)
    if (!block || block.closest("table")) return false;
    const rtl = getComputedStyle(block).direction === "rtl";
    const forward = (ev.key === "ArrowRight") !== rtl;
    // (only at the paragraph's edge: inside it the browser and moveAcrossTab step)
    const at = caretOffsetIn(block);
    const text = blockContentText(block);
    if (at === null || (forward ? trimSpaces(text.slice(at)).length > 0 : at > 0)) return false;
    const step = sel as Selection & { modify?: (alter: string, direction: string, granularity: string) => void };
    if (typeof step.modify !== "function") return false;
    let moved: DomSelectionPoint | null = null;
    try {
      step.modify("move", forward ? "forward" : "backward", ev.ctrlKey ? "word" : "character");
      if (sel.focusNode) moved = { node: sel.focusNode, offset: sel.focusOffset };
    } catch {
      moved = null;
    }
    const stayed = !moved || (moved.node === ends.focus.node && moved.offset === ends.focus.offset)
      || this.editableBlockOf(moved.node) !== block;
    // (within the paragraph: the browser's own step, already taken)
    if (!stayed) {
      ev.preventDefault();
      return true;
    }
    sel.collapse(ends.focus.node, ends.focus.offset);
    const story = this.storyBlocks(block);
    const next = story[story.indexOf(block) + (forward ? 1 : -1)];
    ev.preventDefault();
    if (next) this.moveCaretTo(DocxEditor.blockEdge(next, !forward));
    return true;
  }

  private moveCaretByLineKey(ev: KeyboardEvent): boolean {
    const down = ev.key === "ArrowDown";
    const sel = window.getSelection();
    const ends = this.selectionEnds();
    if (!sel || !ends) return false;
    const block = this.editableBlockOf(ends.focus.node);
    // (in a table the next block in the story is the cell beside, not the one below: the browser's own)
    if (!block || block.closest("table")) return false;
    const story = this.storyBlocks(block);
    const i = story.indexOf(block);
    if (i < 0) return false;
    const next = story[i + (down ? 1 : -1)];

    if (ev.ctrlKey) {
      ev.preventDefault();
      if (down) this.moveCaretTo(next ? DocxEditor.blockEdge(next, false) : DocxEditor.blockEdge(block, true));
      else {
        const atStart = sel.isCollapsed && caretOffsetIn(block) === 0;
        this.moveCaretTo(DocxEditor.blockEdge(atStart && next ? next : block, false));
      }
      return true;
    }

    const step = sel as Selection & { modify?: (alter: string, direction: string, granularity: string) => void };
    if (typeof step.modify !== "function") return false;
    // In the body and its notes, upstream 17.2's step (`moveCaretAcrossBlocks`): on into the next paragraph of the same
    // story from the first or last line only, past a note the page view lays out between, not past the second part of
    // a paragraph the page splits, before a tracked deletion a paragraph starts with; inside a paragraph the browser's
    // own step. (dAHKxodus fork) On the story's last or first line, with no paragraph of its own beyond, Word goes to
    // that line's end or start.
    if (!this.isBandBlock(block)) {
      if (this.moveCaretAcrossBlocks(block, ev)) return true;
      const scope = (b: HTMLElement) => this.anchorIdOf(b)?.split(":")[1];
      const beyond = (down ? story.slice(i + 1) : story.slice(0, i)).some((b) => scope(b) === scope(block));
      if (beyond || !sel.isCollapsed || this.spansPages(block) || !caretOnEdgeLine(block, down)) return false;
      ev.preventDefault();
      try { step.modify("move", down ? "forward" : "backward", "lineboundary"); } catch { /* the caret stays */ }
      return true;
    }
    let moved: DomSelectionPoint | null = null;
    try {
      sel.collapse(ends.focus.node, ends.focus.offset);
      step.modify("move", down ? "forward" : "backward", "line");
      if (sel.focusNode) moved = { node: sel.focusNode, offset: sel.focusOffset };
    } catch {
      moved = null;
    }
    const stayed = !moved || (moved.node === ends.focus.node && moved.offset === ends.focus.offset)
      || this.editableBlockOf(moved.node) !== block || sameLine(ends.focus, moved);
    ev.preventDefault();
    // (within the paragraph: the browser's own step, already taken)
    if (!stayed) return true;
    if (!next) {
      // (the story's first or last line: Word goes to that line's start or end)
      this.moveCaretTo(moved && this.editableBlockOf(moved.node) === block ? moved : DocxEditor.blockEdge(block, down));
      return true;
    }
    scrollToBlock(next, DocxEditor.blockEdge(next, !down), "nearest");
    this.moveCaretTo(this.pointOnLineOf(next, ends.focus, down) ?? DocxEditor.blockEdge(next, !down));
    return true;
  }

  /**
   * PgUp and PgDn as Word has them: the view scrolls a screenful (less a line or two, so some text
   * stays in sight) and the caret lands where it was on the screen, in the paragraph now under that
   * spot; with Shift the selection's moving end goes there and the other end stays. Where the view
   * can scroll no further, the caret goes to the story's start or end. Returns true when it handled
   * the key.
   */
  private moveByScreen(ev: KeyboardEvent): boolean {
    const down = ev.key === "PageDown";
    const ends = this.selectionEnds();
    if (!ends) return false;
    const block = this.editableBlockOf(ends.focus.node);
    const scroller = this.scroller();
    if (!block || !scroller) return false;
    const story = this.storyBlocks(block).filter((b) => b.getBoundingClientRect().height > 0);
    if (story.length === 0) return false;
    ev.preventDefault();
    const caret = caretRect(ends.focus) ?? block.getBoundingClientRect();
    const x = caret.left, y = caret.top + Math.min(caret.height, 20) / 2;
    const isPage = scroller === document.scrollingElement;
    const height = isPage ? window.innerHeight : scroller.clientHeight;
    const before = scroller.scrollTop;
    scroller.scrollTop += (down ? 1 : -1) * Math.max(40, height - 48);
    let point: DomSelectionPoint;
    if (scroller.scrollTop === before) {
      // (the view is at its end already: Word goes on to the story's start or end)
      point = DocxEditor.blockEdge(down ? story[story.length - 1] : story[0], down);
    } else {
      point = this.pointNearScreenY(story, x, y) ?? DocxEditor.blockEdge(down ? story[story.length - 1] : story[0], down);
    }
    if (ev.shiftKey) {
      this.selectBetween(ends.anchor, point);
      this.revealPoint(point, 0);
    } else {
      // (not moveCaretTo: it scrolls the caret's whole paragraph into view, which moves the view on
      // past the screenful when that paragraph runs off the screen's edge)
      const target = this.editableBlockOf(point.node);
      if (!target) return true;
      const offset = contentOffsetOf(target, point.node, point.offset);
      if (document.activeElement !== target) target.focus({ preventScroll: true });
      const live = target.isConnected ? target : this.editableBlockOf(point.node) ?? target;
      this.activeBlock = live;
      placeCaretAtOffset(live, offset);
      this.revealPoint(contentPositionIn(live, offset), 0);    // (only if it is off the screen)
    }
    return true;
  }

  /** The text position in `story` at screen point (x, y): in the block under y, else the nearest
   *  block below it (or the last above it); null when the story has no block there. */
  private pointNearScreenY(story: HTMLElement[], x: number, y: number): DomSelectionPoint | null {
    // (blocks run down the screen in story order: a binary search for the first ending below y)
    let lo = 0, hi = story.length - 1, found = story.length;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (story[mid].getBoundingClientRect().bottom >= y) { found = mid; hi = mid - 1; } else lo = mid + 1;
    }
    const target = story[Math.min(found, story.length - 1)];
    const box = target.getBoundingClientRect();
    const inside = y >= box.top && y <= box.bottom;
    const py = inside ? y : found >= story.length ? box.bottom - 2 : box.top + 2;
    const point = caretPointFromClient(document, Math.min(Math.max(x, box.left + 1), box.right - 1), py);
    if (point && this.editableBlockOf(point.node) === target) return point;
    return DocxEditor.blockEdge(target, found >= story.length);
  }

  /** Ctrl+A: the whole story the caret is in (the body, or the header or footer being edited). */
  private selectStory(el: HTMLElement): void {
    const story = this.storyBlocks(el);
    if (story.length < 2) return;    // one block: the browser's own select-all is the same thing
    this.selectBetween(DocxEditor.blockEdge(story[0], false), DocxEditor.blockEdge(story[story.length - 1], true));
  }

  /**
   * Shift+click in another block of the same story extends the selection to the click, from its
   * fixed end. Returns true when it took the click.
   */
  private extendSelectionByClick(event: MouseEvent): boolean {
    if (!event.shiftKey || event.button !== 0) return false;
    const ends = this.selectionEnds();
    const anchorBlock = ends ? this.editableBlockOf(ends.anchor.node) : null;
    if (!ends || !anchorBlock) return false;
    const point = caretPointFromClient(document, event.clientX, event.clientY);
    const target = point ? this.editableBlockOf(point.node) : null;
    if (!point || !target || this.ownerRoot(target) !== this.ownerRoot(anchorBlock)) return false;
    // Within the anchor's own block, and the selection all in it, the browser extends natively.
    if (target === anchorBlock && this.editableBlockOf(ends.focus.node) === anchorBlock) return false;
    event.preventDefault();
    this.selectBetween(ends.anchor, point);
    return true;
  }

  /**
   * Replace a selection that spans blocks with `text` (empty: just delete it), as Word does: the
   * first block keeps its start and takes the text, the blocks between go, the last block's
   * selected start goes and what is left of it joins the first. Lines of `text` after the first
   * become paragraphs of their own. One engine transaction, so one undo step. Returns false, with
   * nothing changed, when the selection does not span blocks or is one {@link crossBlockEditable}
   * leaves to the browser; true when it took the edit, whether or not the engine could make it.
   */
  private replaceCrossBlockSelection(text: string): boolean {
    let blocks = this.crossBlockSelection();
    if (!blocks || !this.crossBlockEditable(blocks)) return false;
    if (blocks.some((b) => this.topTable(b))) return this.replaceMixedSelection(blocks, text);
    // (Word's selection over a field: reaching into one from outside takes the whole field)
    const grew = this.growSelectionToFields();
    if (grew) {
      blocks = this.crossBlockSelection();
      if (!blocks || !this.crossBlockEditable(blocks)) return true;
    }
    const bridge = this.exports.DocxSessionBridge;
    const targets = this.multiBlockTargets(blocks);
    const first = targets[0], last = targets[targets.length - 1];
    // Text that would go into a paragraph wholly in a field's code is refused there as typing is; the selection stays.
    if (text && this.refusesText(first.block)) return true;
    let firstSpan = first.span ?? { start: 0, length: blockContentText(first.block).length };
    // A selection starting at a link's display text, all of which it holds, takes the link's field whole (#1899).
    const wholeFrom = startTakingWholeLinks(first.block, firstSpan.start, firstSpan.start + firstSpan.length);
    firstSpan = { start: wholeFrom, length: firstSpan.length + firstSpan.start - wholeFrom };
    const lastSpan = last.span ?? { start: 0, length: blockContentText(last.block).length };
    // A grown selection that takes the whole of its last paragraph takes that paragraph too: its
    // field markers go with it rather than being joined onto the first.
    const lastWhole = grew && lastSpan.start === 0 && lastSpan.length >= blockContentText(last.block).length
      && typeof bridge.DeleteBlock === "function";
    // Likewise its first paragraph, taken from its start, when nothing is typed over it: what is
    // left of the last paragraph keeps that paragraph's own style (not a contents entry's).
    const firstWhole = grew && !lastWhole && text === "" && firstSpan.start === 0 && typeof bridge.DeleteRange === "function";
    const firstIndex = this.editableList().indexOf(first.block);
    const lines = text.split(/\r\n|\r|\n/);
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true, stopped = -1;
    let caretIndex = firstIndex, caretOffset = firstSpan.start + lines[0].length;
    // A refusal is reported once the replacement is rolled back and the page shown again, so the host never sees what
    // the steps before it made, the pending edits of the blocks (a picture taken out among them) included.
    const outer = this.heldFailures;
    const refused: EditResultLite["error"][] = [];
    this.heldFailures = refused;
    try {
      // (typing not yet committed in any of them goes in first, so the spans match the session)
      const shownAgain: HTMLElement[] = [];
      const ids = targets.map((t) => (t.fullId ? this.syncBlock(t.block, t.fullId, shownAgain) : undefined));
      // Where the engine accepted the typing but the page could not be given back what the session kept, the typing
      // stays: only the replacement stops, the block shown again from the session, and the host hears of that block. A
      // block whose typing the engine refused rolls it all back. A refusal of part of a commit the engine made, as of a
      // paste's link, is no refusal of the typing: it is reported at the end either way.
      if (ids.some((id) => !id)) {
        if (targets.every((t, k) => !t.fullId || ids[k] || shownAgain.includes(t.block))) {
          stopped = targets.findIndex((t, k) => t.fullId && !ids[k]);
        }
        throw new Error("a block could not be committed");
      }
      const step = (json: string) => {
        const res = this.parseEdit(json);
        if (!res.success) throw new Error("the engine refused the edit");
        return res;
      };
      // A link's code markers in a span stay, while the link keeps text it shows past the span (#1899): the span is
      // replaced around them, its parts last first. What is kept is the text between the parts.
      const replaceAround = (block: HTMLElement, id: string, start: number, length: number, text: string) => {
        const parts = partsOutsideKeptCode(block, start, start + length);
        for (let k = parts.length - 1; k >= 0; k--) {
          const [from, to] = parts[k];
          if (to > from || (k === 0 && text)) {
            id = step(bridge.ReplaceTextAtSpan(this.handle, id, from, to - from, k === 0 ? text : "", "")).modified?.[0]?.id ?? id;
          }
        }
        const shown = blockContentText(block);
        return { id, kept: parts.slice(1).map(([from], k) => shown.slice(parts[k][1], from)).join("") };
      };
      let firstId = ids[0]!, lastId = ids[ids.length - 1]!;
      if (!firstWhole) firstId = replaceAround(first.block, firstId, firstSpan.start, firstSpan.length, lines[0]).id;
      let keptInLast = "";
      if (lastSpan.length > 0 && !lastWhole) {
        ({ id: lastId, kept: keptInLast } = replaceAround(last.block, lastId, 0, lastSpan.length, ""));
      }
      // The two ends as the session holds them: it can keep a link's address the page no longer shows (#1899). (An end
      // taken whole keeps nothing.)
      const kept = firstWhole ? ""
        : this.sessionTextOf(firstId) ?? blockContentText(first.block).slice(0, firstSpan.start) + lines[0];
      const rest = lastWhole ? ""
        : this.sessionTextOf(lastId) ?? keptInLast + blockContentText(last.block).slice(lastSpan.start + lastSpan.length);
      // Whole blocks before the last: one DeleteRange when they share a parent, else one by one
      // (a contents table in its content control, and the text after it)
      const deleteWhole = (list: string[]) => {
        if (list.length === 0) return;
        if (typeof bridge.DeleteRange === "function"
          && this.parseEdit(bridge.DeleteRange(this.handle, list[0], lastId), { expectRejection: true }).success) return;
        for (const id of list) step(bridge.DeleteBlock(this.handle, id));
      };
      if (firstWhole) deleteWhole([firstId, ...(ids.slice(1, -1) as string[])]);
      else deleteWhole(ids.slice(1, -1) as string[]);
      let current = firstWhole ? lastId
        : lastWhole ? (step(bridge.DeleteBlock(this.handle, lastId)), firstId)
        : step(bridge.MergeParagraphs(this.handle, firstId, lastId)).modified?.[0]?.id ?? firstId;
      // MergeParagraphs puts a space between the two when neither side has one (right for
      // Backspace joining two paragraphs, which Word does the same way); deleting a selection
      // joins its two ends as they are. (Tracked, the merge is only recorded: nothing to take out.)
      // The space is taken out only where the merged paragraph has one: an engine that joins
      // without it leaves the text as it is.
      const tracked = this.options.trackedChanges === TrackedChangeMode.RenderInline;
      if (!tracked && kept && rest && !/\s$/.test(kept) && !/^\s/.test(rest)
        && this.sessionTextOf(current)?.[kept.length] === " ") {
        current = step(bridge.ReplaceTextAtSpan(this.handle, current, kept.length, 1, "", "")).modified?.[0]?.id ?? current;
      }
      for (const line of lines.slice(1)) {
        const split = step(bridge.SplitParagraph(this.handle, current, caretOffset));
        const second = split.created?.[0]?.id;
        if (!second) throw new Error("the engine made no new paragraph");
        current = line ? step(bridge.ReplaceTextAtSpan(this.handle, second, 0, 0, line, "")).modified?.[0]?.id ?? second : second;
        caretIndex++;
        caretOffset = line.length;
      }
      // (whatever field markers the edit still parted from their partners: the field is gone)
      if (typeof bridge.RepairFields === "function") step(bridge.RepairFields(this.handle, current));
    } catch {
      ok = false;
    } finally {
      this.heldFailures = outer;
      if (tx) {
        if (ok || stopped >= 0) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
    }
    this.extendedSelection = null;
    this.lastCrossBlockSelection = null;
    try {
      // A merge or a split can change list numbering and border grouping: the whole flow again.
      this.remount(ok ? caretIndex : firstIndex);
      const target = this.editableList()[ok ? caretIndex : firstIndex];
      if (target) placeCaretAtOffset(target, ok ? caretOffset : firstSpan.start);
      // (the blocks are the ones the selection held, in order: the stop left them as they were)
      const edited = ok ? target : this.editableList()[firstIndex + stopped];
      if ((ok || stopped >= 0) && edited) {
        this.options.onEdit?.({ anchorId: this.anchorIdOf(edited) ?? "", unid: edited.getAttribute("data-anchor") ?? "" });
      }
    } finally {
      for (const error of refused) this.reportEditFailure(error);
    }
    return true;
  }

  /**
   * Word's selection over complex fields: a selection reaching into a field from outside (into a
   * table of contents from the text before it, say) grows to cover the whole field, so an edit
   * never takes part of a field's markers. True when the selection grew. (A link's text is text to
   * edit: the session does not grow into it, upstream #1899.) Not while a paragraph of the selection
   * holds typing the session does not have yet: the page's offsets are not the session's there, and
   * the replacement commits that typing first, with its own stops (upstream 17.2). Nor from a
   * paragraph wholly in a field's code: the selection starts inside that field, and text typed there
   * is refused (upstream #1886).
   */
  private growSelectionToFields(): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.ExpandRangeToFields !== "function") return false;
    const blocks = this.crossBlockSelection();
    if (blocks?.some(holdsUncommittedEdit) || blocks?.[0]?.hasAttribute("data-docx-field-code")) return false;
    const range = this.selectionDocumentRange();
    if (!range) return false;
    let grown: DocumentRange | null;
    try {
      grown = JSON.parse(bridge.ExpandRangeToFields(this.handle, range.startAnchorId, range.startOffset,
        range.endAnchorId, range.endOffset)) as DocumentRange | null;
    } catch {
      return false;
    }
    if (!grown || (grown.startAnchorId === range.startAnchorId && grown.startOffset === range.startOffset
      && grown.endAnchorId === range.endAnchorId && grown.endOffset === range.endOffset)) return false;
    const startBlock = this.blockOfAnchor(grown.startAnchorId);
    const endBlock = this.blockOfAnchor(grown.endAnchorId);
    if (!startBlock || !endBlock) return false;
    this.selectBetween(contentPositionIn(startBlock, grown.startOffset), contentPositionIn(endBlock, grown.endOffset));
    return true;
  }

  /**
   * Whether {@link replaceCrossBlockSelection} edits this selection. Not one in a header or footer
   * (a band repaints on its own, not through the body's remount): over that the browser's own
   * editing runs, so a key is never dropped. One reaching into a body table takes whole rows
   * ({@link replaceMixedSelection}).
   */
  private crossBlockEditable(blocks: HTMLElement[]): boolean {
    return !blocks.some((b) => this.isBandBlock(b));
  }

  /** The outermost table `el` is in (a table of the body, not one nested in a cell), or null. */
  private topTable(el: Element): HTMLTableElement | null {
    let table = el.closest<HTMLTableElement>("table");
    for (let up = table?.parentElement?.closest<HTMLTableElement>("table"); up && this.container.contains(up); up = up.parentElement?.closest<HTMLTableElement>("table"))
      table = up;
    return table && this.container.contains(table) ? table : null;
  }

  /**
   * What a selection spanning blocks takes of the tables it reaches into, as Word does: a table it
   * covers goes whole; one an end of it is in loses the rows from that end's row to the table's
   * edge the selection runs over (all of it when that is every row). Null when it reaches into
   * no table.
   */
  private mixedSelectionPlan(blocks: HTMLElement[]): Array<{ table: HTMLTableElement; whole: boolean; r0: number; r1: number }> | null {
    const tables: HTMLTableElement[] = [];
    for (const b of blocks) {
      const t = this.topTable(b);
      if (t && !tables.includes(t)) tables.push(t);
    }
    if (tables.length === 0) return null;
    const first = blocks[0], last = blocks[blocks.length - 1];
    const firstTable = this.topTable(first), lastTable = this.topTable(last);
    return tables.map((table) => {
      const grid = new TableGrid(table);
      let r0 = 0, r1 = grid.rows - 1;
      if (table === firstTable) {
        const g = grid.of(ownCell(first, table)!);
        if (g) r0 = g.row;
      }
      if (table === lastTable) {
        const g = grid.of(ownCell(last, table)!);
        if (g) r1 = g.row + g.rowSpan - 1;
      }
      return { table, whole: r0 === 0 && r1 === grid.rows - 1, r0, r1 };
    });
  }

  /** Rows a mixed selection will take, shaded as a cell selection's cells are (Word shows them so). */
  private mixedShaded: HTMLTableCellElement[] = [];
  private shadeMixedSelection(): void {
    for (const cell of this.mixedShaded) cell.classList.remove(CELL_SELECTED_CLASS);
    this.mixedShaded = [];
    if (this.cellSel || !this.options.editable) return;
    const blocks = this.crossBlockSelection();
    const plan = blocks && this.crossBlockEditable(blocks) ? this.mixedSelectionPlan(blocks) : null;
    if (!plan) return;
    ensureCellSelectionStyles(this.container.ownerDocument);
    for (const { table, r0, r1 } of plan) {
      const grid = new TableGrid(table);
      for (const g of grid.cellsOf({ r0, c0: 0, r1, c1: Math.max(0, grid.columns - 1) })) {
        g.cell.classList.add(CELL_SELECTED_CLASS);
        this.mixedShaded.push(g.cell);
      }
    }
  }

  /**
   * {@link replaceCrossBlockSelection} for a selection reaching into body tables (Word's): the
   * text selected in the paragraphs at its ends goes, the paragraphs between go, and the tables
   * go as {@link mixedSelectionPlan} says; the two end paragraphs join, and `text` takes the
   * selection's place (a paragraph for each line). One undo step; the document is left as it was
   * when the engine refuses a part.
   */
  private replaceMixedSelection(blocks: HTMLElement[], text: string): boolean {
    const plan = this.mixedSelectionPlan(blocks)!;
    const bridge = this.exports.DocxSessionBridge;
    const targets = this.multiBlockTargets(blocks);
    const first = targets[0], last = targets[targets.length - 1];
    const firstPara = !this.topTable(first.block), lastPara = !this.topTable(last.block);
    const list = this.editableList();
    // What goes: the blocks of the rows (or tables) taken, and the paragraphs between the ends.
    const gone = new Set<HTMLElement>();
    for (const { table, whole, r0, r1 } of plan) {
      const rows = whole ? Array.from(table.rows) : Array.from(table.rows).slice(r0, r1 + 1);
      if (whole) table.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]').forEach((b) => gone.add(b));
      else for (const tr of rows) tr.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]').forEach((b) => gone.add(b));
    }
    const between = targets.slice(firstPara ? 1 : 0, lastPara ? -1 : undefined).filter((t) => !this.topTable(t.block));
    for (const t of between) gone.add(t.block);
    // The paragraph the text goes in: the first end's, else the last's, else none (both ends in
    // tables with nothing between kept: the text has nowhere to go).
    const kept = firstPara ? first : lastPara ? last : null;
    const keptIndex = kept ? list.indexOf(kept.block) : -1;
    const lines = text.split(/\r\n|\r|\n/);
    // (the caret: where the kept paragraph lands, counting the blocks before it that stay)
    const before = (el: HTMLElement | null) => {
      const at = el ? list.indexOf(el) : list.length;
      return list.slice(0, at).filter((b) => !gone.has(b)).length;
    };
    let caretIndex = kept ? before(kept.block) : before(list.find((b, i) => i > list.indexOf(last.block)) ?? null);
    let caretOffset = 0;
    const ok = this.cellEdit((step) => {
      const ids = targets.map((t) => (t.fullId ? this.syncBlock(t.block, t.fullId) : undefined));
      if (ids.some((id) => !id)) throw new Error("a block could not be committed");
      const idOf = (t: typeof first) => ids[targets.indexOf(t)]!;
      const spanOf = (t: typeof first) => t.span ?? { start: 0, length: blockContentText(t.block).length };
      let firstId = firstPara ? idOf(first) : "", lastId = lastPara ? idOf(last) : "";
      if (firstPara) {
        const span = spanOf(first);
        firstId = step(bridge.ReplaceTextAtSpan(this.handle, firstId, span.start, span.length, lines[0], "")).modified?.[0]?.id ?? firstId;
        caretOffset = span.start + lines[0].length;
      }
      if (lastPara) {
        const span = spanOf(last);
        const typed = firstPara ? "" : lines[0];
        if (span.length > 0 || typed)
          lastId = step(bridge.ReplaceTextAtSpan(this.handle, lastId, 0, span.length, typed, "")).modified?.[0]?.id ?? lastId;
        if (!firstPara) caretOffset = typed.length;
      }
      for (const t of between) step(bridge.DeleteBlock(this.handle, idOf(t)));
      for (const { table, whole, r0, r1 } of plan) {
        if (whole) {
          const id = this.anchorIdOf(table);
          if (!id) throw new Error("the table has no anchor");
          step(bridge.DeleteBlock(this.handle, id));
          continue;
        }
        const rowIds: string[] = [];
        for (let r = r1; r >= r0; r--) {
          const cell = table.rows[r]?.cells[0] as HTMLElement | undefined;
          const id = cell ? this.anchorIdOf(cell) : undefined;
          if (!id) throw new Error("a row has no cell of its own");
          rowIds.push(id);
        }
        for (const id of rowIds) step(bridge.DeleteTableRow(this.handle, id));
      }
      let current = firstPara ? firstId : lastId;
      if (firstPara && lastPara)
        current = step(bridge.MergeParagraphs(this.handle, firstId, lastId)).modified?.[0]?.id ?? firstId;
      // (MergeParagraphs puts a space between two ends that have none: a selection's ends join as they are)
      const tracked = this.options.trackedChanges === TrackedChangeMode.RenderInline;
      if (firstPara && lastPara && !tracked) {
        const keptText = blockContentText(first.block).slice(0, spanOf(first).start) + lines[0];
        const lastSpan = spanOf(last);
        const rest = blockContentText(last.block).slice(lastSpan.start + lastSpan.length);
        if (keptText && rest && !/\s$/.test(keptText) && !/^\s/.test(rest) && this.sessionTextOf(current)?.[keptText.length] === " ")
          current = step(bridge.ReplaceTextAtSpan(this.handle, current, keptText.length, 1, "", "")).modified?.[0]?.id ?? current;
      }
      if (!current) return;
      for (const line of lines.slice(1)) {
        const split = step(bridge.SplitParagraph(this.handle, current, caretOffset));
        const second = split.created?.[0]?.id;
        if (!second) throw new Error("the engine made no new paragraph");
        current = line ? step(bridge.ReplaceTextAtSpan(this.handle, second, 0, 0, line, "")).modified?.[0]?.id ?? second : second;
        caretIndex++;
        caretOffset = line.length;
      }
      if (typeof bridge.RepairFields === "function") step(bridge.RepairFields(this.handle, current));
    });
    this.extendedSelection = null;
    this.lastCrossBlockSelection = null;
    for (const cell of this.mixedShaded) cell.classList.remove(CELL_SELECTED_CLASS);
    this.mixedShaded = [];
    this.remount(ok ? caretIndex : Math.max(0, keptIndex));
    const fresh = this.editableList();
    const target = fresh[Math.min(ok ? caretIndex : Math.max(0, keptIndex), fresh.length - 1)];
    if (target) placeCaretAtOffset(target, ok ? caretOffset : 0);
    if (ok && target) this.options.onEdit?.({ anchorId: this.anchorIdOf(target) ?? "", unid: target.getAttribute("data-anchor") ?? "" });
    return true;
  }

  /** The session's text of block `fullId` (`GetAnchorInfo`'s visibleText without the list number
   *  and the space that visibleText puts before a numbered paragraph's text), or null. */
  private sessionTextOf(fullId: string): string | null {
    try {
      const raw = this.exports.DocxSessionBridge.GetAnchorInfo?.(this.handle, fullId);
      if (raw === undefined) return null;
      const info = JSON.parse(raw) as { visibleText?: unknown; autoNumberPrefix?: unknown };
      const text = info.visibleText;
      if (typeof text !== "string") return null;
      const prefix = typeof info.autoNumberPrefix === "string" ? info.autoNumberPrefix : "";
      if (!prefix) return text;
      if (text === prefix) return "";
      return text.startsWith(prefix + " ") ? text.slice(prefix.length + 1) : null;
    } catch {
      return null;
    }
  }

  /** The text of `range` over `blocks`, a line for each block, each field the text it shows, and with `numbers` a list
   *  item's number before it when the range holds the item's start. An empty paragraph is an empty line: the space it
   *  renders as is not its text (issue #1886). */
  private crossBlockText(range: Range, blocks: HTMLElement[], numbers = false): string {
    return blocks.map((block) => {
      const part = document.createRange();
      part.selectNodeContents(block);
      const startsHere = block.contains(range.startContainer);
      if (startsHere) part.setStart(range.startContainer, range.startOffset);
      if (block.contains(range.endContainer)) part.setEnd(range.endContainer, range.endOffset);
      const text = shownTextIn(block, part);
      // A selection that ends where a list item starts holds none of it, its number included.
      const parts = numbers && !part.collapsed ? listNumberParts(block) : [];
      const number = parts.length && (!startsHere || contentOffsetOf(block, range.startContainer, range.startOffset) === 0)
        ? parts.map(listNumberText).join("") : "";
      const id = trimSpaces(text) ? undefined : this.anchorIdOf(block);
      return number + (id && this.sessionTextOf(id) === "" ? "" : text);
    }).join("\n");
  }

  /** Cut of a selection spanning blocks, or in a block holding a field: the browser's cut would remove the focused
   *  block's part only, and would write the text the page hides into the clipboard HTML (issue #1886). The clipboard
   *  gets the selection as a copy gives it, without list numbers, then the selection goes: by the editor across the
   *  blocks it edits, a field's box with it in one block, else by the browser's own deletion. */
  private readonly onCut = (ev: ClipboardEvent): void => {
    if (this.closed || ev.defaultPrevented || !ev.clipboardData) return;
    // Cells: copied as copy gives them, then taken as Backspace takes them (whole rows, the
    // table, or the cells' contents).
    const cells = this.copyIsOurs(ev) ? this.serializeCellSelection() : null;
    if (cells) {
      ev.preventDefault();
      if (!this.options.editable) return;
      ev.clipboardData.setData("text/plain", cells.text);
      ev.clipboardData.setData("text/html", cells.html);
      this.deleteSelectedCells();
      return;
    }
    const selection = window.getSelection();
    const range = selection?.rangeCount && !selection.isCollapsed ? selection.getRangeAt(0) : null;
    if (!range || !this.container.contains(range.startContainer) || !this.container.contains(range.endContainer)) return;
    const blocks = this.blocksInRange(range);
    if (!blocks.length || (blocks.length < 2 && liveFields(blocks[0]).length === 0 && !holdsCaretHolderMark(range))
      || this.reachesUneditedParagraphs(range)) return;
    ev.preventDefault();
    const { text, html } = this.clipboardPayload(range, blocks, false);
    ev.clipboardData.setData("text/html", html);
    ev.clipboardData.setData("text/plain", text);
    const spanning = this.crossBlockSelection();
    // The deletion fires no `beforeinput`, so where it starts is noted here (see `restoreCaretHolder`).
    if (blocks.length === 1) deletionStarts.set(blocks[0], contentOffsetOf(blocks[0], range.startContainer, range.startOffset));
    if (spanning && this.crossBlockEditable(spanning)) this.replaceCrossBlockSelection("");
    else if (blocks.length === 1 && takeSelectionHoldingFields(blocks[0])) {
      blocks[0].dispatchEvent(new InputEvent("input", { inputType: "deleteByCut", bubbles: true, composed: true }));
    } else blocks[0].ownerDocument.execCommand("delete");
  };

  /** Paste over a selection spanning blocks: the selection goes, and the clipboard's text takes
   *  its place, a paragraph for each line. */
  private readonly onPasteOverBlocks = (ev: ClipboardEvent): void => {
    if (this.closed || ev.defaultPrevented || !ev.clipboardData) return;
    const blocks = this.crossBlockSelection();
    if (!blocks || !this.crossBlockEditable(blocks)) return;
    ev.preventDefault();
    this.replaceCrossBlockSelection(ev.clipboardData.getData("text/plain"));
  };

  /**
   * Keys over a selection spanning blocks, and the keys that make one (see
   * {@link extendSelectionByKey}, {@link selectStory}). Returns true when it handled the key.
   */
  private crossBlockKey(el: HTMLElement, ev: KeyboardEvent): boolean {
    if (ev.isComposing) return false;
    if (this.extendSelectionByKey(el, ev)) return true;
    const ctrl = ev.ctrlKey || ev.metaKey;
    if (ctrl && !ev.altKey && !ev.shiftKey && (ev.key ?? "").toLowerCase() === "a") {
      // (a story whose selection could not be typed over keeps the browser's own select-all)
      const story = this.storyBlocks(el);
      if (story.length < 2 || !this.crossBlockEditable(story)) return false;
      ev.preventDefault();
      this.selectStory(el);
      return true;
    }
    // Ctrl+Home / Ctrl+End: the start or end of the story (the browser's own stops at the paragraph's).
    if (ctrl && !ev.altKey && !ev.shiftKey && (ev.key === "Home" || ev.key === "End")) {
      const story = this.storyBlocks(el);
      const target = ev.key === "End" ? story[story.length - 1] : story[0];
      if (!target) return false;
      ev.preventDefault();
      this.moveCaretTo(DocxEditor.blockEdge(target, ev.key === "End"));
      return true;
    }
    // Ctrl+PgUp / Ctrl+PgDn: the top of the previous or next page, as in Word.
    if (ctrl && !ev.altKey && !ev.shiftKey && (ev.key === "PageUp" || ev.key === "PageDown")) {
      return this.browsePage(el, ev.key === "PageDown", ev);
    }
    // Up / Down (Ctrl+Up / Ctrl+Down: by paragraph): on into the next or previous paragraph.
    if (!ev.shiftKey && !ev.altKey && !ev.metaKey && (ev.key === "ArrowUp" || ev.key === "ArrowDown")) {
      if (this.moveCaretByLineKey(ev)) return true;
    }
    // Left / Right (Ctrl: by word) at a paragraph's edge: on into the paragraph before or after.
    if (!ev.shiftKey && !ev.altKey && !ev.metaKey && (ev.key === "ArrowLeft" || ev.key === "ArrowRight")) {
      if (this.moveCaretAcrossEdge(ev)) return true;
    }
    // PgUp / PgDn (with Shift: selecting): a screenful up or down, as in Word.
    if (!ctrl && !ev.altKey && (ev.key === "PageUp" || ev.key === "PageDown")) {
      if (this.moveByScreen(ev)) return true;
    }
    const blocks = this.crossBlockSelection();
    if (!blocks || !this.crossBlockEditable(blocks)) return false;
    const printable = !ctrl && !ev.altKey && typeof ev.key === "string" && [...ev.key].length === 1;
    let text: string | null = null;
    if (printable) text = ev.key;
    else if ((ev.key === "Backspace" || ev.key === "Delete") && !ev.altKey) text = "";
    else if (ev.key === "Enter" && !ctrl && !ev.altKey) text = ev.shiftKey ? "" : "\n";
    if (text === null) return false;
    ev.preventDefault();
    const shiftEnter = ev.key === "Enter" && ev.shiftKey;
    this.replaceCrossBlockSelection(text);
    if (shiftEnter && this.activeBlock) this.insertLineBreakAtCaret(this.activeBlock);
    return true;
  }

  /** Editable blocks the current selection covers, in document order. Uses Range.comparePoint
   *  (robust to a selection boundary that normalized onto a wrapper element rather than a block
   *  or text node — Range.intersectsNode misses the end block at a `(block, childCount)` boundary).
   *  A collapsed or single-block selection yields just the active block. */
  private selectedBlocks(): HTMLElement[] {
    let sel = typeof window !== "undefined" ? window.getSelection() : null;
    if ((!sel || sel.rangeCount === 0 || sel.isCollapsed) && this.lastCrossBlockSelection) {
      this.restoreCrossBlockSelection();
      sel = typeof window !== "undefined" ? window.getSelection() : null;
    }
    // Enumerate the ACTIVE block's own root — a band's story container, else the body edit root —
    // so a selection can never span a band and the body (different OOXML parts).
    const root = this.activeBlock ? this.ownerRoot(this.activeBlock) : this.editRoot;
    // (nor a text box and the text around it: each is a story of its own)
    const box = this.activeBlock ? textBoxOf(this.activeBlock) : null;
    const all = Array.from(
      root.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'),
    ).filter((b) => textBoxOf(b) === box);
    if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
      const range = sel.getRangeAt(0);
      const hit = all.filter((b) => {
        try {
          const startsAfterEnd = range.comparePoint(b, 0) > 0; // block begins after the selection ends
          const endsBeforeStart = range.comparePoint(b, b.childNodes.length) < 0; // block ends before it starts
          return !startsAfterEnd && !endsBeforeStart;
        } catch {
          return false;
        }
      });
      if (hit.length > 1) return hit;
    }
    return this.activeBlock ? [this.activeBlock] : [];
  }

  /** The selection's span within `block`, clipped to the block (for inline ops across blocks):
   *  the first block runs selection-start→end-of-block, middle blocks are whole, the last block
   *  runs start-of-block→selection-end. Returns null for a whole-block apply. */
  private blockSpanForSelection(block: HTMLElement): { start: number; length: number } | null {
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return null;
    const range = sel.getRangeAt(0);
    const hasStart = block.contains(range.startContainer);
    const hasEnd = block.contains(range.endContainer);
    if (hasStart && hasEnd) return selectionSpanIn(block);
    // Partial/whole slices are normalized into the committed run-text space for the same reason
    // selectionSpanIn is (see trimmedSpan): a session op rejects a span past the committed end.
    const contentLen = blockContentText(block).length;
    if (hasStart) {
      const start = contentOffsetOf(block, range.startContainer, range.startOffset);
      return trimmedSpan(block, { start, length: Math.max(0, contentLen - start) });
    }
    if (hasEnd) {
      const end = contentOffsetOf(block, range.endContainer, range.endOffset);
      return trimmedSpan(block, { start: 0, length: end });
    }
    return trimmedSpan(block, { start: 0, length: contentLen }); // fully-spanned middle block
  }

  /** Apply an inline ApplyFormat op to each block's slice of the selection, then reconcile
   *  the DOM incrementally (see {@link finishMultiBlockOp} — a full remount costs a whole-
   *  document convert, seconds on a large doc, where per-block swaps are ~10 ms each).
   *  Returns false (caller falls back to the single-block path) for a 1-block selection. */
  private applyInlineOpAcrossBlocks(blocks: HTMLElement[], op: object): boolean {
    if (blocks.length <= 1) return false;
    const targets = this.multiBlockTargets(blocks);
    for (const t of targets) {
      if (!t.fullId || (t.span && t.span.length === 0)) continue;
      const synced = this.syncBlock(t.block, t.fullId);
      if (!synced) continue;
      const res = this.parseEdit(this.exports.DocxSessionBridge.ApplyFormat(
        this.handle, synced, t.span ? JSON.stringify(t.span) : "", JSON.stringify(op),
      ));
      if (res.success) t.res = res;
    }
    this.finishMultiBlockOp(targets, false);
    return true;
  }

  /** Apply a whole-block (paragraph-level) op to each selected block, then reconcile the DOM
   *  incrementally ({@link finishMultiBlockOp}). `forceRemount` is for ops whose rendering
   *  needs whole-document context (e.g. border-div regrouping after clearBorders). Returns
   *  false for a 1-block selection (caller uses the single-block path). */
  private applyParagraphOpAcrossBlocks(
    blocks: HTMLElement[],
    run: (fullId: string) => string,
    forceRemount = false,
  ): boolean {
    if (blocks.length <= 1) return false;
    const targets = this.multiBlockTargets(blocks);
    for (const t of targets) {
      if (!t.fullId) continue;
      const synced = this.syncBlock(t.block, t.fullId);
      if (!synced) continue;
      const res = this.parseEdit(run(synced));
      if (res.success) t.res = res;
    }
    this.finishMultiBlockOp(targets, forceRemount);
    return true;
  }

  /** Snapshot each selected block's identity + selection slice BEFORE any session op runs
   *  (ops never mutate the DOM, so spans captured here stay valid until the swap phase). */
  private multiBlockTargets(blocks: HTMLElement[]): Array<{
    block: HTMLElement;
    unid: string | null;
    fullId: string | undefined;
    span: { start: number; length: number } | null;
    res: EditResultLite | null;
  }> {
    // A link's code markers an edit took are put back first, so the spans count them as the session does (#1899).
    blocks.forEach(keepCodeMarkers);
    return blocks.map((b) => {
      const unid = b.getAttribute("data-anchor");
      return {
        block: b,
        unid,
        fullId: this.anchorIdOf(b),
        span: this.blockSpanForSelection(b),
        res: null,
      };
    });
  }

  /**
   * Reconcile the DOM after a multi-block op. Fidelity-identical to the single-block path by
   * construction: each edited block is swapped for its own session-attached single-block
   * render — exactly what format()/setFontSize()/applyParagraphFormat() do for one block —
   * so a multi-block apply is N single-block applies, not one whole-document re-render
   * (which froze the UI for the full-document convert time on every ribbon action). Falls
   * back to ONE full remount when the op touched a list item (numbering continuation needs
   * whole-document context) or the caller forced it. Restores the cross-block selection so
   * consecutive ribbon actions (center, then bold) keep targeting the same range.
   */
  private finishMultiBlockOp(
    targets: Array<{
      block: HTMLElement;
      unid: string | null;
      span: { start: number; length: number } | null;
      res: EditResultLite | null;
    }>,
    forceRemount: boolean,
    /** In page view too, swap each block in place (an op that keeps every block's length, as
     *  Change Case does) unless one is split across two pages. */
    swapInPageView = false,
  ): void {
    const edited = targets.filter((t) => t.res && t.unid);
    if (edited.length === 0) return;
    const splitAcrossPages = (unid: string) => this.editRoot.querySelectorAll(`[data-anchor="${CSS.escape(unid)}"]`).length > 1;
    const pageViewSwap = swapInPageView && !!this.options.paginated && !edited.some((t) => splitAcrossPages(t.unid!));
    // Paginated mode: a multi-block format change can alter block heights, and page boxes
    // need a reflow — keep the (pre-existing) full remount there until M4 lands a scoped
    // re-paginate. Continuous mode reconciles incrementally.
    if (forceRemount || (this.options.paginated && !pageViewSwap) || edited.some((t) => this.affectsList(t.res!))) {
      this.refreshAfter(edited[0].block, -1, false);
      return;
    }
    const swapped: Array<{ el: HTMLElement; span: { start: number; length: number } | null }> = [];
    for (const t of edited) {
      // A flush before it showed the page again (`showAgain`): the block is found again by its anchor, as `replaceAll` does.
      const block = t.block.isConnected ? t.block
        : this.editableList().find((shown) => shown.getAttribute("data-anchor") === t.unid) ?? t.block;
      const fresh = this.swapBlock(block, t.unid!, t.res!.modified?.[0]);
      swapped.push({ el: fresh ?? block, span: t.span });
    }
    const first = swapped[0];
    const last = swapped[swapped.length - 1];
    if (!first.el.isConnected || !last.el.isConnected) return;
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel) return;
    const startOff = first.span?.start ?? 0;
    const endOff = last.span ? last.span.start + last.span.length : blockContentText(last.el).length;
    const startPos = contentPositionIn(first.el, startOff);
    const endPos = contentPositionIn(last.el, endOff);
    try {
      const range = document.createRange();
      range.setStart(startPos.node, startPos.offset);
      range.setEnd(endPos.node, endPos.offset);
      sel.removeAllRanges();
      sel.addRange(range);
    } catch {
      /* selection restore is best-effort — the edits themselves are already committed */
    }
  }

  /**
   * Toggle (or set) an inline format on the current selection in the active block.
   * A selection spanning multiple blocks applies to each. With no selection, applies to
   * the whole paragraph. Routes through DocxSession (`ApplyFormat`) so it is lossless and
   * supports underline/strike, not just markdown.
   */
  format(key: FormatKey, value?: boolean): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    if (blocks.length > 1) {
      const on0 = value ?? !selectionHasFormat(key, blocks[0]);
      const multiOp =
        key === "superscript" || key === "subscript"
          ? { vertAlign: on0 ? key : "" }
          : { [key]: on0 };
      if (this.applyInlineOpAcrossBlocks(blocks, multiOp)) return;
    }
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;

    const span = selectionSpanIn(block);
    const on = value ?? !selectionHasFormat(key, block);
    // Super/subscript map to the single-valued w:vertAlign; the rest are boolean toggles.
    const op =
      key === "superscript" || key === "subscript"
        ? { vertAlign: on ? key : "" }
        : { [key]: on };
    fullId = this.syncBlock(block, fullId); // don't clobber uncommitted typing
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.ApplyFormat(
        this.handle,
        fullId,
        span ? JSON.stringify(span) : "",
        JSON.stringify(op),
      ),
    );
    if (!res.success) return;
    this.showFormatted(block, unid, res, span);
  }

  /**
   * Show `block` again from the session after a format applied to `span` of it, or with no span to the whole paragraph,
   * and put the selection back: the same text, or the collapsed caret where it was (where it last was when a control
   * the format came from took the focus, `lastCaret`), so the next character typed lands where the user left the
   * caret, not at the paragraph's start (issue #1927). A change that reaches a list, or one the caller `force`s, draws
   * the page again instead (`refreshAfter`, laying the pages out anew with `remount`), and the caret goes back the same
   * way.
   */
  private showFormatted(block: HTMLElement, unid: string, res: EditResultLite,
    span: { start: number; length: number } | null, force = false, remount = false): void {
    const live = span ? null : caretOffsetIn(block);
    const kept = !span && live === null && this.lastCaret?.unid === unid ? this.lastCaret : null;
    // Past the spaces the page shows before the text that the session does not hold (`trimBounds`), but not clamped at
    // the text's end as an offset sent to the session is: every space the paragraph ends with may be its own, and the
    // redraw puts an offset past its end at its end. Then past the islands at that offset the caret was after.
    const unpadded = (from: HTMLElement, offset: number) => Math.max(0, offset - trimBounds(from).leading);
    const caret = live !== null ? unpadded(block, live) : kept ? unpadded(kept.block, kept.offset) : null;
    const selection = block.ownerDocument.defaultView?.getSelection();
    const islands = live !== null && selection?.rangeCount ? islandsBefore(block, selection.getRangeAt(0)) : kept?.islands ?? 0;
    let fresh: HTMLElement | null;
    if (this.affectsList(res) || force) {
      this.refreshAfter(block, this.blockIndex(block), false, remount);
      fresh = this.activeBlock;
      if (fresh && caret !== null) placeCaretPast(fresh, caret, islands);
    } else fresh = this.swapBlock(block, unid, res.modified?.[0], true, caret, true, islands);
    if (fresh && span) selectRange(fresh, span.start, span.length);
    else if (caret === null && fresh) focusBlock(fresh);
  }

  /**
   * Set the font size (in points) of the current selection in the active block; with no
   * selection, applies to the whole paragraph. `pts <= 0` clears the explicit size. Routes
   * through DocxSession `ApplyFormat` (`w:sz`), so it is lossless and survives save.
   */
  setFontSize(pts: number): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    if (blocks.length > 1 && this.applyInlineOpAcrossBlocks(blocks, { fontSizePts: pts })) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    // Use the live selection; if the font-size combobox stole focus and collapsed it, fall back to
    // the last real selection cached for this block so a sub-range still sizes (finding 3).
    let span = selectionSpanIn(block);
    if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.ApplyFormat(
        this.handle,
        fullId,
        span ? JSON.stringify(span) : "",
        JSON.stringify({ fontSizePts: pts }),
      ),
    );
    if (!res.success) return;
    this.showFormatted(block, unid, res, span);
  }

  /**
   * Set the font family of the current selection in the active block; with no selection,
   * applies to the whole paragraph. `""` clears the explicit font (inherits the style/default).
   * Routes through DocxSession `ApplyFormat` (`w:rFonts`), so it is lossless and survives save.
   * Multi-block + last-selection plumbing matches {@link setFontSize} (a focus-stealing font
   * dropdown still applies to the real sub-range).
   */
  setFontFamily(name: string): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    if (blocks.length > 1 && this.applyInlineOpAcrossBlocks(blocks, { fontFamily: name })) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    let span = selectionSpanIn(block);
    if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.ApplyFormat(
        this.handle,
        fullId,
        span ? JSON.stringify(span) : "",
        JSON.stringify({ fontFamily: name }),
      ),
    );
    if (!res.success) return;
    this.showFormatted(block, unid, res, span);
  }

  /** Set paragraph alignment (left/center/right/justify) on the active block. */
  setAlignment(alignment: EditorAlignment): void {
    this.applyParagraphFormat({ alignment });
  }

  /**
   * Insert an S-1-style horizontal rule (an empty paragraph with a bottom border) after the
   * active block. `weight` is the rule thickness in eighths of a point (default 12 ≈ 1.5pt).
   * Re-renders fully (a new block needs whole-document context to lay out).
   */
  insertHorizontalRule(weight = 12, style = "single", position: "above" | "below" = "below"): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    const idx = this.blockIndex(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.InsertHorizontalRule(
        this.handle,
        fullId,
        position === "above" ? "before" : "after",
        JSON.stringify({ style, size: weight, color: "auto" }),
      ),
    );
    if (!res.success) return;
    // Remount from the active block's index re-renders the new rule whether it landed just
    // above (at idx) or just below (at idx+1) the active block. Forced: a rule is a bordered
    // paragraph, and border-div grouping is whole-document render context.
    this.refreshAfter(block, idx, false, /* forceRemount */ true);
  }

  /**
   * Insert a `rows`×`cols` table after the active block. `options.cellContents` (row-major
   * markdown) seeds the cells, `options.borderless` makes an invisible layout table, and
   * `options.cellAlignment` aligns every cell. Re-renders fully (tables need document context).
   */
  insertTable(
    rows: number,
    cols: number,
    options?: {
      borderless?: boolean;
      cellContents?: string[];
      cellAlignment?: EditorAlignment;
      columnWidths?: number[];
    },
  ): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    const idx = this.blockIndex(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    // If the caret is on an empty paragraph (not a table cell), insert the table BEFORE it so the
    // empty paragraph becomes the editable line BELOW the table — no stray blank line above it, and
    // a reachable paragraph below (S-1 smoke-test findings 2 + 4). Otherwise insert after.
    const emptyHere =
      !block.closest("table") && blockContentText(block).replace(/[\s ]+/g, "").length === 0;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.InsertTable(
        this.handle,
        fullId,
        emptyHere ? "before" : "after",
        rows,
        cols,
        options ? JSON.stringify(options) : "",
      ),
    );
    if (!res.success) return;
    this.refreshAfter(block, idx, false);
  }

  // ─── Table row / column editing (active block must be inside a table cell) ──────────

  /** Run a table-structure op on the active cell's canonical tc anchor and re-render. */
  private tableEdit(run: (cellAnchor: string) => string): void {
    const block = this.activeBlock;
    const cell = block?.closest<HTMLElement>("td, th");
    if (this.closed || !block || !cell || !block.closest("table")) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    const paragraphId = this.anchorIdOf(block);
    const cellId = this.anchorIdOf(cell);
    if (!paragraphId || !cellId) return;
    const idx = this.blockIndex(block);
    if (!this.syncBlock(block, paragraphId)) return; // flush uncommitted cell text first
    const res = this.parseEdit(run(cellId));
    if (!res.success) return;
    this.refreshAfter(block, idx, false);
  }

  /** Insert a row above/below the active cell's row. No-op outside a table. */
  insertTableRow(where: "above" | "below"): void {
    this.tableEdit((a) =>
      this.exports.DocxSessionBridge.InsertTableRow(this.handle, a, where === "above" ? "before" : "after"),
    );
  }

  /** Insert a column left/right of the active cell's column. No-op outside a table. */
  insertTableColumn(where: "left" | "right"): void {
    this.tableEdit((a) =>
      this.exports.DocxSessionBridge.InsertTableColumn(this.handle, a, where === "left" ? "before" : "after"),
    );
  }

  /** Delete the active cell's row (deleting the last row removes the table). No-op outside a table. */
  deleteTableRow(): void {
    this.tableEdit((a) => this.exports.DocxSessionBridge.DeleteTableRow(this.handle, a));
  }

  /** Delete the active cell's column (deleting the last column removes the table). No-op outside a table. */
  deleteTableColumn(): void {
    this.tableEdit((a) => this.exports.DocxSessionBridge.DeleteTableColumn(this.handle, a));
  }

  /**
   * Indent/outdent the active block. On a LIST item this changes the list NESTING LEVEL
   * (`SetListLevel`) so numbering nests (e.g. 1, 2 → a sub-level) rather than the item just
   * shifting sideways with flat numbering. On a plain paragraph it adjusts the left indent by
   * `deltaTwips` (default ±720 = 0.5"), clamped at 0.
   */
  indent(deltaTwips = 720): void {
    if (this.activeBlock && isListBlock(this.activeBlock)) {
      this.setListLevel(deltaTwips >= 0 ? 1 : -1);
      return;
    }
    this.applyParagraphFormat({ indentDelta: deltaTwips });
  }

  /** Change the active list item's nesting level by `delta` (+1 deeper, −1 shallower). */
  private setListLevel(delta: number): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    const idx = this.blockIndex(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(this.exports.DocxSessionBridge.SetListLevel(this.handle, fullId, delta));
    if (!res.success) return;
    // A level change ripples through the whole list's numbering — re-render with full document
    // context (sibling numbers shift without sibling XML changing), keeping the caret in place.
    this.refreshAfter(block, idx, false, /* forceRemount */ true);
  }

  /** Toggle (or set) page-break-before on the active block. */
  pageBreakBefore(value = true): void {
    this.applyParagraphFormat({ pageBreakBefore: value });
  }

  /**
   * Toggle the active block between a bullet/numbered list item and a plain paragraph.
   * Clicking the same kind it already is removes the list; any other state applies the kind.
   */
  toggleList(kind: "bullet" | "decimal"): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;

    let membership: { format?: string } | null = null;
    try {
      membership = JSON.parse(this.exports.DocxSessionBridge.GetListMembership(this.handle, fullId));
    } catch { /* treat as not-a-list */ }
    const isThisKind =
      !!membership && typeof membership.format === "string" &&
      membership.format.toLowerCase().startsWith(kind === "bullet" ? "bullet" : "decimal");

    const idx = this.blockIndex(block); // capture before the op
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const tx = this.beginListTransaction();
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.ApplyListFormat(this.handle, fullId, isThisKind ? "none" : kind),
    );
    if (res.success && !membership && !isThisKind) this.applyListDefaults(res.modified?.[0]?.id ?? fullId, kind);
    this.endListTransaction(tx);
    if (!res.success) return;
    // Numbering continuation across the list needs whole-document context — re-render fully
    // (sibling numbers shift without sibling XML changing).
    this.refreshAfter(block, idx, false, /* forceRemount */ true);
  }

  /** Clear all paragraph borders (e.g. remove an inserted horizontal rule) on the active block —
   *  or every block in a multi-block selection. The engine/wire already accept `clearBorders`;
   *  this surfaces it on the editor so an HR border is removable (S-1 smoke-test finding 1b). */
  clearParagraphBorders(): void {
    this.applyParagraphFormat({ clearBorders: true });
  }

  /**
   * Delete the active block (e.g. a stray empty paragraph left above/below a table). Routes
   * through DocxSession `DeleteBlock` + re-render, focusing the previous block. No-op when the
   * caret is inside a table (remove cells via the table toolbar's delete row/column instead) and
   * no-op when it is the only editable block (don't empty the document). Closes the S-1
   * smoke-test "no block-delete affordance" gap.
   */
  deleteBlock(): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    if (block.closest("table")) return; // cells are removed via the table toolbar, not here
    if (this.editableList().length <= 1) return; // never delete the last editable block
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    const fullId = this.anchorIdOf(block);
    if (!fullId) return;
    const idx = this.blockIndex(block);
    const res = this.parseEdit(this.exports.DocxSessionBridge.DeleteBlock(this.handle, fullId));
    if (!res.success) return;
    this.refreshAfter(block, Math.max(0, idx - 1), true);
  }

  /**
   * Cite a new footnote from the caret position in the active body block. The note definition is
   * created (writing the whole Word scaffold — part, reserved separator notes, settings
   * declaration, styles — on a document that has none yet) and its body renders as ordinary
   * editable `data-anchor` blocks in the notes section, so editing it afterwards needs no new op.
   *
   * Body blocks only: Word disallows a note reference inside a header/footer story or inside
   * another note, and the session rejects those with `AnchorWrongKind`. Reconciliation creates
   * the first notes section when needed and renumbers every affected citation in place.
   */
  insertFootnote(markdown = "New footnote."): void {
    this.insertNote("footnote", markdown);
  }

  /** Cite a new endnote from the caret — see {@link insertFootnote}; writes the endnotes part. */
  insertEndnote(markdown = "New endnote."): void {
    this.insertNote("endnote", markdown);
  }

  private insertNote(kind: "footnote" | "endnote", markdown: string): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    // A note reference is legal only in the main story: not in a header/footer band, and not
    // inside an existing note's body (both render as editable blocks here).
    if (this.isBandBlock(block) || block.closest(".footnotes, .endnotes")) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    const idx = this.blockIndex(block);
    // Offset first: syncBlock re-renders the block and would drop the live selection.
    const raw = caretOffsetIn(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const offset = trimmedSplitOffset(block, raw ?? (block.textContent ?? "").length);
    const bridge = this.exports.DocxSessionBridge;
    const call = kind === "footnote" ? bridge.InsertFootnote : bridge.InsertEndnote;
    if (!call) return; // bridge predates note authoring
    const res = this.parseEdit(call.call(bridge, this.handle, fullId, offset, markdown));
    if (!res.success) return;
    this.reconcile(idx, false);
  }

  /**
   * Add a native Word comment on the current selection in the active block — or on the whole
   * block when the selection is collapsed (a null span comments the paragraph). The definition,
   * threading parts, and body-side range markers are written by the session's `AddComment`
   * (issue #300); the re-render shows the marker chrome the converter already draws. The
   * annotation type legal review runs on, finally authorable from the shipped surface
   * (issue #580).
   */
  addComment(
    markdown = "New comment.",
    author = this.options.commentAuthor,
    target?: CommentTarget,
  ): CommentListEntry | null {
    let block = target?.block.isConnected ? target.block : this.activeBlock;
    let span = target ? target.span : null;
    if (target && !target.block.isConnected) {
      // The draft's block was swapped since it was captured — the click that posts a draft
      // blurs and commits the paragraph. Find the same paragraph by anchor rather than taking
      // whatever block is active now, and keep the span only while the text it was measured
      // on is unchanged; otherwise comment the whole paragraph rather than the wrong characters.
      const live = target.anchor === undefined ? null : this.blockByAnchor(target.anchor);
      if (live) block = live;
      if (!live || target.text === undefined || blockContentText(live) !== target.text) span = null;
    }
    if (this.closed || !block) return null;
    const bridge = this.exports.DocxSessionBridge;
    if (!bridge.AddComment) return null; // bridge predates comment authoring
    let fullId = this.anchorIdOf(block);
    if (!fullId) return null;
    const idx = this.blockIndex(block);
    // Span first: syncBlock re-renders the block and would drop the live selection. A target
    // captured earlier (the gutter's draft bubble) wins over whatever the selection is now.
    if (!target) span = selectionSpanIn(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return null;
    const res = this.parseEdit(
      bridge.AddComment(
        this.handle, fullId, span ? JSON.stringify(span) : "", author, this.commentInitialsFor(author),
        commentTimestamp(), markdown,
      ),
    );
    if (!res.success) return null;
    const created = res.created?.find((a) => a.kind === "cmt")?.id ?? null;
    // Comment markup lands inside the host paragraph, so it re-renders like any text edit; the
    // gutter then picks the new highlight up on its next layout.
    if (this.isBandBlock(block)) this.refreshAfter(block, idx, false);
    else this.reconcile(idx, false);
    const entry = created ? this.listComments().find((c) => c.anchorId === created) ?? null : null;
    return entry;
  }

  /** Reply to a thread root (or any comment) as a native Word reply (`commentsExtended`). */
  addCommentReply(parentAnchorId: string, markdown: string, author = this.options.commentAuthor): boolean {
    if (this.closed) return false;
    const bridge = this.exports.DocxSessionBridge;
    if (!bridge.AddCommentReply) return false;
    const res = this.parseEdit(
      bridge.AddCommentReply(this.handle, parentAnchorId, author, this.commentInitialsFor(author),
        commentTimestamp(), markdown),
    );
    if (!res.success) return false;
    // A reply adds a reference run beside the parent's, so the host paragraph re-renders.
    this.reconcile();
    return true;
  }

  /** Replace a comment's body text; author/date are preserved. */
  updateComment(commentAnchorId: string, markdown: string): boolean {
    if (this.closed) return false;
    const bridge = this.exports.DocxSessionBridge;
    if (!bridge.UpdateComment) return false;
    return this.parseEdit(bridge.UpdateComment(this.handle, commentAnchorId, markdown)).success;
  }

  /** Delete a comment: the definition and its range markers everywhere. */
  removeComment(commentAnchorId: string): boolean {
    if (this.closed) return false;
    const bridge = this.exports.DocxSessionBridge;
    if (!bridge.RemoveComment) return false;
    const res = this.parseEdit(bridge.RemoveComment(this.handle, commentAnchorId));
    if (!res.success) return false;
    this.reconcile();
    return true;
  }

  /** What "New comment" would comment on right now: the active block and the selection in it. */
  commentTarget(): CommentTarget | null {
    const block = this.activeBlock;
    if (this.closed || !block || !block.isConnected) return null;
    let span = selectionSpanIn(block);
    const unid = block.getAttribute("data-anchor");
    if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    return { block, span, anchor: this.anchorIdOf(block), text: blockContentText(block) };
  }

  /** The live block for a full anchor id, or null when no mounted block resolves to it. */
  private blockByAnchor(anchor: string): HTMLElement | null {
    for (const el of Array.from(this.container.querySelectorAll<HTMLElement>("[data-anchor]"))) {
      if (this.anchorIdOf(el) === anchor) return el;
    }
    return null;
  }

  /** Open a draft comment bubble beside the selection (Word's "New Comment"). */
  beginComment(): boolean {
    return this.gutter?.beginDraft() ?? false;
  }

  cancelComment(): void {
    this.gutter?.cancelDraft();
  }

  /** Activate a thread by `cmt` anchor id or numeric comment id (null clears). */
  activateComment(id: string | null): void {
    this.gutter?.setActive(id, { scrollBubble: true, scrollAnchor: true });
  }

  /** Step to the next (+1) / previous (−1) thread in document order. */
  stepComment(direction: 1 | -1): CommentListEntry | null {
    return this.gutter?.step(direction) ?? null;
  }

  /** The active thread root's anchor id, or null. */
  get activeComment(): string | null {
    return this.gutter?.active ?? null;
  }

  /** Show or hide the comment gutter (the markup stays in the document). */
  showComments(visible: boolean): void {
    this.gutter?.setVisible(visible);
  }

  get commentsVisible(): boolean {
    return this.gutter?.isVisible ?? false;
  }

  /** Force the gutter to lay out now (tests). */
  layoutComments(): void {
    this.gutter?.layout();
  }

  /** The document's native comment threads (session truth), for review UIs — flat entries
   *  with `parentAnchorId` linking replies and `resolved` carrying thread state. */
  listComments(): CommentListEntry[] {
    if (this.closed) return [];
    const bridge = this.exports.DocxSessionBridge;
    if (!bridge.ListComments) return [];
    try {
      return JSON.parse(bridge.ListComments(this.handle)) as CommentListEntry[];
    } catch {
      return [];
    }
  }

  /** Resolve or reopen a comment thread by its `cmt` anchor id (from {@link listComments}).
   *  Resolution is thread metadata (`commentsExtended`), not body markup, so no re-render is
   *  needed — a review UI re-reads {@link listComments} for the new state. */
  setCommentResolved(commentAnchorId: string, resolved: boolean): boolean {
    if (this.closed) return false;
    const bridge = this.exports.DocxSessionBridge;
    if (!bridge.SetCommentResolved) return false;
    return this.parseEdit(bridge.SetCommentResolved(this.handle, commentAnchorId, resolved)).success;
  }

  /**
   * Word's Paragraph dialog in one call: every field given is set on the active paragraph, or on
   * every paragraph of a multi-paragraph selection, as ONE undo step; fields left out stay as
   * they are. Indents and spacing are twips (1440 an inch, 20 a point); see
   * {@link EditorParagraphFormat}. Returns false when there is no paragraph to format.
   */
  setParagraphFormat(op: EditorParagraphFormat): boolean {
    if (this.closed || !this.activeBlock) return false;
    const clean: EditorParagraphFormat = {};
    for (const [key, value] of Object.entries(op) as Array<[keyof EditorParagraphFormat, unknown]>) {
      if (value !== undefined && value !== null) (clean as Record<string, unknown>)[key] = value;
    }
    if (Object.keys(clean).length === 0) return true;
    const bridge = this.exports.DocxSessionBridge;
    // Several paragraphs are several engine ops: one transaction makes them one undo step.
    const tx = this.selectedBlocks().length > 1 && typeof bridge.BeginTransaction === "function"
      ? bridge.BeginTransaction(this.handle) : 0;
    try {
      this.applyParagraphFormat(clean);
    } finally {
      if (tx) bridge.CommitTransaction!(tx);
    }
    return true;
  }

  /** The effective paragraph formatting of each paragraph the selection covers (the caret's
   *  paragraph when nothing is selected) — what a Paragraph dialog shows; it leaves a field
   *  blank where they differ. Empty when there is no paragraph. */
  paragraphFormats(): EditorParagraphFormat[] {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !this.activeBlock || typeof bridge.GetFormatting !== "function") return [];
    const out: EditorParagraphFormat[] = [];
    for (const block of this.selectedBlocks()) {
      const fullId = this.anchorIdOf(block);
      if (!fullId) continue;
      try {
        const parsed = JSON.parse(bridge.GetFormatting(this.handle, fullId)) as FormattingInspection | null;
        if (parsed && typeof parsed === "object" && parsed.effectiveParagraph) out.push(asEditorParagraphFormat(parsed.effectiveParagraph));
      } catch {
        // A block the engine cannot inspect (a table, a field result) has no paragraph format.
      }
    }
    return out;
  }

  private applyParagraphFormat(op: EditorParagraphFormat & {
    indentDelta?: number;
    clearBorders?: boolean;
    suppressLineNumbers?: boolean;
  }): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    // A border change regroups the wrapping border <div>s, and a bordered paragraph's wrapper
    // carries its indentation and outer spacing — both are whole-document context. (A bordered
    // table cell is no such wrapper.)
    // In page view the page-keeping rules decide where pages break, which only a new layout of the
    // whole flow shows (a swapped block keeps its old page).
    const repaginates = !!this.options.paginated && (op.pageBreakBefore !== undefined || op.keepNext !== undefined
      || op.keepLines !== undefined || op.widowControl !== undefined);
    // Line numbers are counted across the page view: suppressing one paragraph's renumbers the rest.
    const rewraps = !!op.clearBorders || repaginates || op.suppressLineNumbers !== undefined
      || [block, ...blocks].some((b) => b.parentElement?.tagName === "DIV" && inBorderWrapper(b));
    if (
      blocks.length > 1 &&
      this.applyParagraphOpAcrossBlocks(
        blocks,
        (id) => this.exports.DocxSessionBridge.SetParagraphFormat(this.handle, id, JSON.stringify(op)),
        rewraps,
      )
    )
      return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.SetParagraphFormat(this.handle, fullId, JSON.stringify(op)),
    );
    if (!res.success) return;
    // A single-block swap can't restructure or restyle the wrapping border <div> — re-render fully
    // (like list edits) so the wrapper appears, disappears or takes its new spacing cleanly.
    this.showFormatted(block, unid, res, null, rewraps, true);
  }

  /**
   * Where the caret's paragraph sits on screen and its indents and tab stops — what a ruler
   * draws. Null without an editable paragraph (or with a right-to-left one, which the ruler does
   * not draw yet).
   */
  rulerState(): EditorRulerState | null {
    const block = this.rulerBlock();
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block || typeof bridge.GetFormatting !== "function") return null;
    this.rulerAnchor = block.getAttribute("data-anchor");
    const fullId = this.anchorIdOf(block);
    if (!fullId) return null;
    let format: EditorParagraphFormat;
    let tabs: TabStopsInfo | null = null;
    try {
      const parsed = JSON.parse(bridge.GetFormatting(this.handle, fullId)) as FormattingInspection | null;
      if (!parsed?.effectiveParagraph) return null;
      format = asEditorParagraphFormat(parsed.effectiveParagraph);
      if (typeof bridge.GetTabStops === "function")
        tabs = JSON.parse(bridge.GetTabStops(this.handle, fullId)) as TabStopsInfo | null;
    } catch {
      return null;
    }
    if (typeof getComputedStyle === "function" && getComputedStyle(block).direction === "rtl") return null;
    const rect = block.getBoundingClientRect();
    // Screen pixels per CSS pixel, whatever scales the view (a transform, CSS zoom): a twip is a
    // fifteenth of a CSS pixel (1/20 pt, 96 px to 72 pt).
    const screenScale = block.offsetWidth > 0 ? rect.width / block.offsetWidth : 1;
    const pxPerTwip = screenScale / 15;
    const leftIndent = format.leftIndent ?? 0;
    const rightIndent = format.rightIndent ?? 0;
    const originLeft = rect.left - leftIndent * pxPerTwip;
    const originRight = rect.right + rightIndent * pxPerTwip;

    // The page: the page box in page view; in continuous view the section wrapper, which is
    // either the sheet itself or only its text column.
    const section = block.closest<HTMLElement>("[data-section-index]")
      ?? (this.editRoot.querySelector<HTMLElement>("[data-section-index]") ?? this.editRoot);
    const dims = parseSectionDimensions(section);
    const pxPerPt = pxPerTwip * 20;
    const page = block.closest<HTMLElement>(".page-box");
    let pageLeft: number;
    if (page) {
      pageLeft = page.getBoundingClientRect().left;
    } else {
      const box = section.getBoundingClientRect();
      const sheet = Math.abs(box.width - dims.pageWidth * pxPerPt) < Math.abs(box.width - dims.contentWidth * pxPerPt);
      pageLeft = sheet ? box.left : box.left - dims.marginLeft * pxPerPt;
    }
    const pageRight = pageLeft + dims.pageWidth * pxPerPt;
    const textLeft = pageLeft + dims.marginLeft * pxPerPt;
    const textRight = pageRight - dims.marginRight * pxPerPt;
    const cell = block.closest<HTMLElement>("td, th");
    const inSectionColumn = !cell && !this.isBandBlock(block)
      && Math.abs(originLeft - textLeft) < 1.5 && Math.abs(originRight - textRight) < 1.5;
    const cellBox = cell?.getBoundingClientRect();
    let table: EditorRulerState["table"];
    const tableInfo = cell ? this.tablePropertiesOf(cell) : null;
    const row = cell?.closest("tr");
    if (tableInfo && row) {
      const cells = Array.from(row.children).filter((c): c is HTMLElement => c.tagName === "TD" || c.tagName === "TH");
      const boundaries: { x: number; grid: number }[] = [];
      let grid = 0;
      cells.forEach((c, i) => {
        if (i > 0) boundaries.push({ x: c.getBoundingClientRect().left, grid });
        grid += Math.max(1, (c as HTMLTableCellElement).colSpan || 1);
      });
      const last = cells[cells.length - 1];
      if (last) boundaries.push({ x: last.getBoundingClientRect().right, grid: tableInfo.columnWidthsTwips.length });
      table = { boundaries, widthsTwips: tableInfo.columnWidthsTwips };
    }
    return {
      pageLeft, pageRight, textLeft, textRight, originLeft, originRight, pxPerTwip, inSectionColumn,
      boundsLeft: cellBox ? cellBox.left : pageLeft,
      boundsRight: cellBox ? cellBox.right : pageRight,
      ...(table ? { table } : {}),
      marginLeftTwips: Math.round(dims.marginLeft * 20),
      marginRightTwips: Math.round(dims.marginRight * 20),
      leftIndent,
      rightIndent,
      firstLine: format.hangingIndent ? -format.hangingIndent : (format.firstLineIndent ?? 0),
      tabs: tabs?.stops ?? [],
      defaultTabStopTwips: tabs?.defaultTabStopTwips ?? 720,
    };
  }

  /** The paragraph whose layout the ruler shows, as Word shows it whether or not the document has
   *  the focus: the caret's; else, after a re-render (a view switch) or with the focus in the
   *  ribbon, the one it showed last, found again by its anchor; else the document's first. */
  private rulerBlock(): HTMLElement | null {
    const shown = (el: HTMLElement | null | undefined): el is HTMLElement =>
      !!el && el.isConnected && !el.closest("#pagination-staging, .page-staging");
    if (shown(this.activeBlock)) return this.activeBlock;
    if (this.rulerAnchor) {
      const again = Array.from(this.container.querySelectorAll<HTMLElement>(
        `[data-anchor="${CSS.escape(this.rulerAnchor)}"][contenteditable="true"]`)).find(shown);
      if (again) return again;
    }
    return Array.from(this.editRoot.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((el) => shown(el) && !this.isBandBlock(el)) ?? null;
  }

  /** Before a ruler edit: when the caret is not in the document (the focus is in the ribbon, or a
   *  view switch rendered it afresh), put it in the paragraph the ruler shows, so the edit lands
   *  there. A selection in the document is kept. */
  focusRulerParagraph(): void {
    const block = this.rulerBlock();
    if (!block || block === this.activeBlock) return;
    block.focus({ preventScroll: true });
    if (typeof window !== "undefined") {
      const sel = window.getSelection();
      if (sel && !block.contains(sel.anchorNode)) sel.collapse(block, 0);
    }
  }

  /**
   * Make `stops` the tab stops of the active paragraph, or of every selected one, as ONE undo
   * step (Word's Tabs dialog and ruler). Returns false when there is no paragraph or the engine
   * has no tab-stop op.
   */
  setTabStops(stops: TabStop[]): boolean {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block || typeof bridge.SetTabStops !== "function") return false;
    const json = JSON.stringify(stops);
    const blocks = this.selectedBlocks();
    const tx = blocks.length > 1 && typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    try {
      if (blocks.length > 1 && this.applyParagraphOpAcrossBlocks(blocks, (id) => bridge.SetTabStops!(this.handle, id, json)))
        return true;
      const unid = block.getAttribute("data-anchor");
      let fullId = unid ? this.anchorIdOf(block) : undefined;
      if (!unid || !fullId) return false;
      fullId = this.syncBlock(block, fullId);
      if (!fullId) return false;
      const res = this.parseEdit(bridge.SetTabStops(this.handle, fullId, json));
      if (!res.success) return false;
      const fresh = this.swapBlock(block, unid, res.modified?.[0]);
      if (fresh) focusBlock(fresh);
      return true;
    } finally {
      if (tx) bridge.CommitTransaction!(tx);
    }
  }

  /** The document's default tab interval (twips): the automatic stops after the last set one.
   *  One undo step; the whole document is laid out again. */
  setDefaultTabStop(twips: number): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.SetDefaultTabStop !== "function") return false;
    const res = this.parseEdit(bridge.SetDefaultTabStop(this.handle, twips));
    if (!res.success) return false;
    this.remount(this.activeBlock ? this.blockIndex(this.activeBlock) : -1, false);
    return true;
  }

  /** The document's custom properties (Word's File > Properties > Custom), in the file's order;
   *  [] when there are none or the engine predates them. */
  customProperties(): { name: string; value: string }[] {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.ListCustomProperties !== "function") return [];
    return JSON.parse(bridge.ListCustomProperties(this.handle)) as { name: string; value: string }[];
  }

  /** Set a custom document property as text (null removes it), as Word's File > Properties >
   *  Custom does: one undo step, nothing on the page changes. False when the engine refused (a
   *  name that is empty, too long or holds control characters) or predates the command. */
  setCustomProperty(name: string, value: string | null): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.SetCustomProperty !== "function") return false;
    // Typing not yet committed goes in first, so it stays a step of its own before this one.
    const block = this.activeBlock;
    const fullId = block ? this.anchorIdOf(block) : null;
    if (block && fullId) this.syncBlock(block, fullId);
    return this.parseEdit(bridge.SetCustomProperty(this.handle, name, value)).success;
  }

  /** Create or change a paragraph or character style (Word's Create New Style and Modify Style).
   *  One undo step; the whole document is laid out again. Returns the style's id, or null when the
   *  engine refused (`lastStyleError` says why). */
  setStyle(op: StyleDefinitionOp): string | null {
    const bridge = this.exports.DocxSessionBridge;
    this.lastStyleError = null;
    if (this.closed || typeof bridge.SetStyle !== "function") return null;
    // Typing not yet committed goes in first, so the remount does not lose it.
    const block = this.activeBlock;
    const fullId = block ? this.anchorIdOf(block) : null;
    if (block && fullId) this.syncBlock(block, fullId);
    const raw = JSON.parse(bridge.SetStyle(this.handle, JSON.stringify(op))) as EditResult;
    if (!raw.success) {
      this.lastStyleError = raw.error ? { code: raw.error.code, message: raw.error.message } : null;
      return null;
    }
    this.parseEdit(JSON.stringify(raw));
    this.stylesEdited = true;
    this.stylesVersion++;
    this.remount(this.activeBlock ? this.blockIndex(this.activeBlock) : -1, false);
    return raw.styleId ?? op.styleId ?? null;
  }

  /** Delete a custom paragraph or character style (Word's Styles pane). One undo step; the whole
   *  document is laid out again. False when the engine refused (`lastStyleError` says why). */
  deleteStyle(styleId: string): boolean {
    const bridge = this.exports.DocxSessionBridge;
    this.lastStyleError = null;
    if (this.closed || typeof bridge.DeleteStyle !== "function") return false;
    const block = this.activeBlock;
    const fullId = block ? this.anchorIdOf(block) : null;
    if (block && fullId) this.syncBlock(block, fullId);
    const raw = JSON.parse(bridge.DeleteStyle(this.handle, styleId)) as EditResult;
    if (!raw.success) {
      this.lastStyleError = raw.error ? { code: raw.error.code, message: raw.error.message } : null;
      return false;
    }
    this.parseEdit(JSON.stringify(raw));
    this.stylesEdited = true;
    this.stylesVersion++;
    this.remount(this.activeBlock ? this.blockIndex(this.activeBlock) : -1, false);
    return true;
  }

  /** The styles of another document or template (its bytes as base64), or null when it is not a
   *  Word package (or the engine build has no Copy Styles). */
  stylesInFile(documentBase64: string): StyleInfo[] | null {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.ListStylesIn !== "function") return null;
    try {
      const parsed = JSON.parse(bridge.ListStylesIn(documentBase64)) as StyleInfo[] | { error?: unknown };
      return Array.isArray(parsed) ? parsed : null;
    } catch {
      return null;
    }
  }

  /** Copy styles (ids in the other file) from another document or template (its bytes as base64),
   *  as Word's Organizer does. One undo step; the whole document is laid out again. False when the
   *  engine refused (`lastStyleError` says why). */
  copyStyles(documentBase64: string, styleIds: string[]): boolean {
    const bridge = this.exports.DocxSessionBridge;
    this.lastStyleError = null;
    if (this.closed || typeof bridge.CopyStyles !== "function") return false;
    const block = this.activeBlock;
    const fullId = block ? this.anchorIdOf(block) : null;
    if (block && fullId) this.syncBlock(block, fullId);
    const raw = JSON.parse(bridge.CopyStyles(this.handle, documentBase64, JSON.stringify(styleIds))) as EditResult;
    if (!raw.success) {
      this.lastStyleError = raw.error ? { code: raw.error.code, message: raw.error.message } : null;
      return false;
    }
    this.parseEdit(JSON.stringify(raw));
    this.stylesEdited = true;
    this.stylesVersion++;
    this.remount(this.activeBlock ? this.blockIndex(this.activeBlock) : -1, false);
    return true;
  }

  /** Why the last `setStyle` was refused (the engine's error), or null. */
  lastStyleError: { code: string; message: string } | null = null;

  /** Goes up whenever the document's styles change (a `setStyle`, or an Undo or Redo of one), so
   *  a styles gallery knows to read them again. */
  stylesVersion = 0;

  /** Whether a style was edited in this session: only then can Undo and Redo change the styles,
   *  and only then are they compared around a step (reading them costs a little). */
  private stylesEdited = false;

  private stylesSignature(): string {
    const bridge = this.exports.DocxSessionBridge;
    try { return typeof bridge.ListStyles === "function" ? bridge.ListStyles(this.handle) : ""; } catch { return ""; }
  }

  /** Apply character formatting to the selection (with none, to the caret's paragraph), as the
   *  Font dialog's OK and a character style do. One `ApplyFormat` per paragraph. */
  applyRunFormat(op: FormatOp): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    if (blocks.length > 1 && this.applyInlineOpAcrossBlocks(blocks, op)) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    let span = selectionSpanIn(block);
    if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.ApplyFormat(this.handle, fullId, span ? JSON.stringify(span) : "", JSON.stringify(op)),
    );
    if (!res.success) return;
    if (this.affectsList(res)) { this.refreshAfter(block, this.blockIndex(block), false); return; }
    const fresh = this.swapBlock(block, unid, res.modified?.[0]);
    if (fresh && span) selectRange(fresh, span.start, span.length);
    else if (fresh) focusBlock(fresh);
  }

  /** The effective character formatting where the selection starts (or at the caret): what a Font
   *  dialog shows. Null when there is no paragraph. */
  runFormatAtSelection(): RunFormattingInfo | null {
    const block = this.activeBlock;
    const info = this.paragraphFormatting();
    if (!block || !info) return null;
    const unid = block.getAttribute("data-anchor");
    let span = selectionSpanIn(block);
    if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    const at = span?.start ?? 0;
    const runs = info.runs.filter((r) => r.span.length > 0);
    // The run the selection starts in; at a run's end with nothing selected, the run before (Word
    // types in the formatting to the left).
    const hit = runs.find((r) => at >= r.span.start && at < r.span.start + r.span.length)
      ?? runs.filter((r) => r.span.start < at).pop() ?? runs[0];
    return hit ? { ...hit.effective } : {};
  }

  /** Word's "Suppress line numbers" for the active paragraph (or every selected one). */
  setSuppressLineNumbers(on = true): void {
    this.applyParagraphFormat({ suppressLineNumbers: on });
  }

  /** Set the paragraph style of the active block — or of every block in a multi-block selection
   *  (e.g. "Heading1", "Heading2", "Normal"). */
  setParagraphStyle(styleId: string): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    if (
      blocks.length > 1 &&
      this.applyParagraphOpAcrossBlocks(blocks, (id) =>
        this.exports.DocxSessionBridge.SetParagraphStyle(this.handle, id, styleId),
      )
    )
      return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(this.exports.DocxSessionBridge.SetParagraphStyle(this.handle, fullId, styleId));
    if (!res.success) return;
    this.showFormatted(block, unid, res, null, false, true);
  }

  /** Undo the last edit (incremental repaint; falls back to a full re-render). Typing still in the
   *  focused block is committed first, as a step of its own, so it is what Undo takes back. */
  undo(): void {
    this.deselectPicture();
    this.stepHistory((handle) => this.exports.DocxSessionBridge.Undo(handle));
  }

  /** Redo the last undone edit (incremental repaint; falls back to a full re-render). */
  redo(): void {
    this.deselectPicture();
    this.stepHistory((handle) => this.exports.DocxSessionBridge.Redo(handle));
  }

  /**
   * Undo or Redo as Word does them from the keyboard. A block commits its typing on blur, so
   * without this a Ctrl+Z pressed while typing undid an OLDER step, and the typing then committed
   * on blur as a new edit, which emptied Redo. (A ribbon button worked: the click blurs the block
   * first.) The caret goes back where it was, so the next Ctrl+Z, Ctrl+Shift+Z or Ctrl+Y still
   * reaches the editor after the repaint has replaced the focused block.
   */
  private stepHistory(step: (handle: number) => boolean): void {
    if (this.closed) return;
    const el = this.activeBlock;
    const focused = !!el && el.isConnected && el.contains(el.ownerDocument.activeElement);
    let caret: { index: number; offset: number } | null = null;
    let story: { which: BandWhich; offset: number } | null = null;
    if (this.typingPause !== null) clearTimeout(this.typingPause); // (committed below, if anything)
    this.typingPause = null;
    // A block that took a note citation off the page, or one left active without the focus (a replacement selected), is
    // committed as upstream's commands commit it (`flushActiveBlock`), which draws it again (#1940); else the typing is one step.
    if (el?.isConnected && (!focused || lostCitation(el))) {
      if (!this.flushActiveBlock()) return;
    } else if (focused && el && this.commitTypingStep(el) === false) return; // refused: the block shows the session again
    if (focused && el) {
      const offset = caretOffsetIn(el) ?? 0;
      const band = this.region?.bandOf(el);
      if (band) story = { which: this.region!.whichOf(band), offset };
      else {
        const index = this.editableList().indexOf(el);
        if (index >= 0) caret = { index, offset };
      }
    }
    // (the paragraphs shown, to find where the step changed them: the caret goes there, as Word's does)
    const blocksBefore = story ? null : this.editableList();
    // (an undone Enter joins the caret's paragraph to the one before: the caret goes back where it split, on its side of
    // the note citations and shown deletions there, `paragraphBeforeCaret`)
    const head = caret ? this.paragraphBeforeCaret() : null;
    const caretUnid = caret ? el!.getAttribute("data-anchor") : null;
    const sectionsBefore = timed("undo:sections", () => this.sectionSignature(blocksBefore ?? undefined));
    const stylesBefore = this.stylesEdited ? this.stylesSignature() : null;
    if (!timed("undo:step", () => step(this.handle))) return;
    this.invalidateBlockMoveTargets();
    timed("undo:reconcile", () => this.reconcile());
    // Style definitions live in the styles part, which the paragraph diff cannot see: when an
    // undone or redone step changed them, every paragraph in them looks different.
    if (stylesBefore !== null && this.stylesSignature() !== stylesBefore) {
      this.stylesVersion++;
      this.remount();
    }
    // A section's columns, start and page live in its w:sectPr, which the paragraph diff cannot
    // see either: when an undone or redone step changed them, the whole flow renders again.
    let blocksAfter = this.editableList();
    if (timed("undo:sections", () => this.sectionSignature(blocksAfter)) !== sectionsBefore) {
      this.remount();
      blocksAfter = this.editableList();
    }
    // A list's levels live in the numbering part, not in any paragraph, so the paragraph diff
    // cannot see an undone or redone level change: when the numbers shown no longer match the
    // document's, the whole flow renders again.
    if (timed("undo:lists", () => this.listNumbersStale(blocksAfter))) {
      this.remount();
      blocksAfter = this.editableList();
    }
    // The header and footer stories sit outside the body's diff, so repaint them from the session
    // too (two small renders); otherwise an undone header edit stays on screen.
    timed("undo:bands", () => this.region?.refreshAll());
    let target: HTMLElement | undefined;
    if (story) {
      if (!this.region?.focusStory(story.which, null)) return;
      const active = el?.ownerDocument.activeElement;
      target = active instanceof HTMLElement && active.isContentEditable ? active : undefined;
    } else {
      // Where the text changed: the first paragraph that differs, at the first character that
      // differs (an undone paste over three paragraphs: where the selection began). A step that
      // changed no text (formatting, a style) keeps the caret where it was. (The body's blocks are
      // blocksAfter: only the header and footer bands were repainted since, which it leaves out.)
      const blocks = blocksAfter;
      const joined = head && caretUnid && !blocks.some((b) => b.getAttribute("data-anchor") === caretUnid)
        ? blocks.find((b) => b.getAttribute("data-anchor") === head.unid) : undefined;
      if (joined && this.sessionTextOf(this.anchorIdOf(joined) ?? "")?.startsWith(head!.text)) {
        this.activeBlock = joined;
        joined.focus({ preventScroll: true });
        placeCaretPast(joined, head!.text.length, head!.islands);
        const sel = joined.ownerDocument.defaultView?.getSelection();
        if (sel?.focusNode) this.revealPoint({ node: sel.focusNode, offset: sel.focusOffset } as DomSelectionPoint);
        return;
      }
      const changed = blocksBefore ? timed("undo:caret", () => firstBlockChange(blocksBefore, blocks)) : null;
      if (changed) {
        const at = blocks[changed.index];
        this.activeBlock = at;
        // (an undo with the focus outside the document, a ribbon button's, leaves the focus there: the next command acts on
        // the paragraph on screen)
        if (!focused && !this.container.contains(this.container.ownerDocument.activeElement)) return;
        placeCaretAtOffset(at, changed.offset);
        const sel = at.ownerDocument.defaultView?.getSelection();
        if (sel?.focusNode) this.revealPoint({ node: sel.focusNode, offset: sel.focusOffset } as DomSelectionPoint);
        return;
      }
      if (caret) target = blocks[Math.min(caret.index, blocks.length - 1)];
    }
    if (!target) return;
    this.activeBlock = target;
    const offset = (story ?? caret)!.offset;
    placeCaretAtOffset(target, Math.min(offset, blockContentText(target).length));
  }

  /** The paragraph before the one holding the caret and the text the session holds in it, read before an undo or redo:
   *  an undone Enter joins the two, and the caret goes back to where that text ends (`blockAfterRepaint`, issue #1940). */
  private paragraphBeforeCaret(): { unid: string; text: string; islands: number } | null {
    const block = this.activeBlock;
    const blocks = block?.isConnected ? this.editableList() : [];
    const head = blocks[blocks.indexOf(block!) - 1];
    const unid = head?.getAttribute("data-anchor");
    const text = head ? this.sessionTextOf(this.anchorIdOf(head) ?? "") : null;
    if (!head || !unid || text === null) return null;
    // Note citations and shown deletions take no room in the text, so the offset of the split names both their sides. The
    // ones the caret was after stand before it once the two paragraphs are joined: those an Enter after them kept at the
    // end of the paragraph before (issue #1958), and those it took into the new paragraph that the caret, at its start,
    // is after (issue #1940).
    const sel = head.ownerDocument.defaultView?.getSelection();
    const caret = sel?.rangeCount && block!.contains(sel.focusNode) ? sel.getRangeAt(0) : null;
    const atStart = caret?.collapsed && contentOffsetOf(block!, caret.startContainer, caret.startOffset) === 0;
    const end = head.ownerDocument.createRange();
    end.selectNodeContents(head);
    end.collapse(false);
    return { unid, text, islands: atStart ? islandsBefore(head, end) + islandsBefore(block!, caret!) : 0 };
  }

  /**
   * Commit the typing in `el` as one step, keeping the DOM (it already shows the typing). Null
   * when nothing was typed (no step, so Redo keeps its steps); false when the engine refused it.
   */
  /**
   * `typingUndo: "word"`: commit the typing as a word ends (a space typed after a non-space), and
   * after a pause of a second, so each becomes its own undo step. Nothing happens while an IME is
   * composing, nor for anything but plain typing and deleting (paste, drops and line breaks have
   * their own paths, and Enter splits the block, which commits it).
   */
  private onTypingInput(el: HTMLElement, ev: InputEvent): void {
    if (this.options.typingUndo !== "word" || this.closed) return;
    if (this.typingPause !== null) clearTimeout(this.typingPause);
    this.typingPause = null;
    if (ev.isComposing || !/^(insertText|deleteContent)/.test(ev.inputType)) return;
    const commitIfStillHere = () => {
      this.typingPause = null;
      if (this.closed || this.replacing || !el.isConnected) return;
      if (el.ownerDocument.activeElement !== el) return; // the blur already committed it
      this.commitTypingStep(el);
    };
    const text = blockContentText(el);
    const caret = caretOffsetIn(el);
    const endsWord = ev.inputType === "insertText" && typeof ev.data === "string" && /^[  ]$/.test(ev.data)
      && caret !== null && caret >= 2 && !/\s/.test(text[caret - 2] ?? " ");
    if (endsWord) commitIfStillHere();
    else this.typingPause = setTimeout(commitIfStillHere, 1000);
  }

  /**
   * Show the session's text in `el` (its contents re-rendered in place: the element, its wiring
   * and the focus stay), the caret at `caret` when the block has the focus. See commitTypingStep.
   */
  private showCommittedText(el: HTMLElement, anchorId: string, caret: number | null): void {
    const fresh = this.renderInto(anchorId);
    if (!fresh || fresh.tagName !== el.tagName) return;
    el.replaceChildren(...Array.from(fresh.childNodes));
    if (caret !== null && el.ownerDocument.activeElement === el)
      placeCaretAtOffset(el, Math.min(caret, blockContentText(el).length));
  }

  private commitTypingStep(el: HTMLElement): boolean | null {
    const fullId = this.anchorIdOf(el);
    if (!fullId) return null;
    // The first typing in a blank paragraph goes in trimmed (commitTextChange), while the DOM
    // still holds the placeholder space the paragraph rendered as, before or after the typing.
    // The DOM then no longer matches the session, offset by offset, and the next commit's span
    // lands past the session's text: the engine refuses it, and the block shows the session
    // again, taking back what was typed since (and the focus). So such a commit shows the
    // session's text in the block, the caret mapped into it as the commit trimmed it.
    // (the baseline is the block's committed text, `markCommitted`: since upstream 17.2 it lives off the DOM)
    const wasBlank = trimSpaces(stripBidi(committedTexts.get(el) ?? "")).length === 0;
    // (a word deletion that took a note citation off the page: the session keeps it, so the block is drawn again, #1940)
    const lost = lostCitation(el);
    const domCaret = wasBlank ? caretOffsetIn(el) : null;
    const caretAfter = domCaret === null ? null : trimmedSplitOffset(el, domCaret);
    // (a refusal restores the block from the session and is reported once it is restored, `commitOrRestore`)
    const result = this.commitOrRestore(el, fullId);
    if (!result) return null;
    if (!result.success) return false;
    try {
      const modified = result.modified?.[0];
      const id = modified?.id ?? fullId;
      if (wasBlank || lost) this.showCommittedText(el, id, wasBlank ? caretAfter : caretOffsetIn(el));
      if (lost) this.maybeRenumberNotes(el);
      // The block keeps its unid, and its render signature still describes the text BEFORE the
      // typing. Undo gives the session that text back, so the repaint's diff would match the
      // signature and leave the typing on screen. Without one the block reads as a single-block swap
      // (which never carries a signature) and is repainted. Should the commit move the block to
      // another unid, follow it, as the blur commit does. (A band block resolves through
      // data-hf-anchor and is repainted by its own region.)
      this.dropStaleSignatures(el);
      const oldUnid = el.getAttribute("data-anchor");
      if (modified?.unid && modified.id && oldUnid && modified.unid !== oldUnid && !this.isBandBlock(el)) {
        el.setAttribute("data-anchor", modified.unid);
        this.unidToFullId.delete(oldUnid);
        this.unidToFullId.set(modified.unid, modified.id);
      }
      // The page gets back the addresses of links the session kept (#1899), else the block is shown again from the
      // session; either way the new baseline is the text the session now holds, or the next commit would make the
      // same edit again (and the engine refuse it, which stopped the next Undo).
      if (this.keepAddressesTheSessionKept(el, id)) {
        markCommitted(el);
        // A tab's width was measured when the line was drawn: text typed before it leaves the gap as it was, and a tab
        // to a right stop then pushes what follows onto a line of its own. Drawn again, each tab reaches its stop.
        if (!wasBlank && el.querySelector("[data-docx-tab]")) this.showCommittedText(el, id, caretOffsetIn(el));
      } else this.showAgain(el, modified, true, caretOffsetIn(el), false);
      this.options.onEdit?.({ anchorId: id, unid: modified?.unid ?? oldUnid ?? "" });
      return true;
    } finally {
      this.reportFinishedCommit();
    }
  }

  /**
   * Commit the active block's pending typing before Undo or Redo, as every other edit command does first. That typing is
   * the newest change, so Undo reverses it (Word's order) rather than an older edit, and a repaint that re-renders the
   * block's table cannot drop text the session never got. False when the session refused the text (the block is then
   * restored from it): the history op must not run. A header/footer band outside page view is left alone: the
   * incremental repaint after an undo does not cover the bands, so typing taken back there would stay on screen; it
   * stays pending and its blur commits it. Page view repaints by a remount, margin stories included. With `later`, a
   * block drawn again for a lost note citation is drawn when the caller runs the redraw it is handed, not here.
   */
  private flushActiveBlock(later?: (redraw: () => void) => void): boolean {
    const block = this.activeBlock;
    if (!block?.isConnected || (this.isBandBlock(block) && !this.options.paginated)) return true;
    const fullId = this.anchorIdOf(block);
    if (!fullId) return true;
    // Typing that took a note citation off the page, which the session keeps, is committed here in place, so nothing draws
    // the block again: it is drawn again now, as a blur's commit draws it (#1924), or every later citation takes the number
    // and the link of the note before its own (#1940). The command that flushed acts elsewhere, so the block may change.
    const lost = lostCitation(block);
    if (this.syncBlock(block, fullId) === undefined) return false;
    const redraw = () => {
      if (!lost || !block.isConnected) return;
      const focused = block.contains(block.ownerDocument.activeElement), active = this.activeBlock;
      const unid = active?.getAttribute("data-anchor"), inBody = !!active && !this.isBandBlock(active);
      const selected = focused || !active ? null : selectionSpanIn(active);
      this.showAgain(block, undefined, focused, focused ? caretOffsetIn(block) : null);
      // Drawn after the caller's edit and without the caret, the block does not become the active one: the block the
      // edit left active, as a replacement it selected, is still the one Undo commits first. In page view the redraw can
      // draw the whole page again, that block with it: a body block is found again by its anchor, as a repaint puts the
      // caret back, and what was selected in it is selected again, where the repaint puts back only a caret. A header's
      // or footer's block is never looked for among the body's: the page's redraw closed the story it was in. The host
      // hears of the redraw (`showAgain`) and may move the focus to its own control: it keeps it, as after `swapBlock`.
      if (focused || !active) return;
      const shown = active.isConnected ? active
        : inBody ? this.editableList().find((el) => el.getAttribute("data-anchor") === unid) : undefined;
      if (!shown) return;
      this.activeBlock = shown;
      const now = shown.ownerDocument.activeElement;
      if (selected && shown !== active && (!now || now === shown.ownerDocument.body || this.container.contains(now)))
        selectRange(shown, selected.start, selected.length);
    };
    if (later) later(redraw);
    else redraw();
    return true;
  }

  // ─── Header/footer region commands (no-ops unless `headerFooter` is on) ───────────────

  /**
   * Select which story kind a band edits (`"default"` / `"first"` / `"even"`). A kind with no
   * existing part is created empty, so the band always presents something editable. `"first"`
   * sets the section's `w:titlePg`; `"even"` sets the document-global `w:evenAndOddHeaders`
   * (which also governs footers — the band surfaces that caveat inline). Under tracked changes
   * the engine refuses `"even"` (that setting has no revision form): the refusal reaches
   * `onEditFailed` and the band keeps the kind it showed.
   */
  setHeaderFooterKind(which: BandWhich, kind: HeaderFooterKind): void {
    this.assertOpen();
    this.region?.setKind(which, kind);
  }

  /** The story kind a band is currently editing, or null when the region is off. */
  headerFooterKind(which: BandWhich): HeaderFooterKind | null {
    return this.region?.kindOf(which) ?? null;
  }

  /**
   * Append a page-number field to the focused header/footer story paragraph (falling back to the
   * band's last paragraph — Word's convention). No-op outside a band.
   */
  insertPageNumber(field: "currentPage" | "totalPages" | "pageOfTotal" = "currentPage"): void {
    this.assertOpen();
    if (!this.region) return;
    const block = this.activeBlock;
    const band = block ? this.region.bandOf(block) : null;
    const anchorId = block?.getAttribute("data-hf-anchor");
    if (block && band && anchorId) {
      // Flush uncommitted typing first: the field appends to the SESSION paragraph, and the
      // story repaint that follows would otherwise blur-commit stale DOM text over it.
      const synced = this.syncBlock(block, anchorId);
      if (!synced) return;
      this.region.insertPageNumber(this.region.whichOf(band), synced, field);
      return;
    }
    // No band block focused — target the footer, where page numbers overwhelmingly live.
    this.region.insertPageNumberInBand("footer", field);
  }

  /**
   * Insert > Page Number > Top or Bottom of Page, Left, Center or Right, as Word's gallery does it: the header (`top`) or
   * footer (`bottom`) of the current page's section becomes one paragraph holding the page number, so aligned, whatever
   * it held (Word replaces it too; a number in the text keeps its place by Current Position, `insertPageNumberAtCaret`).
   * One undo step. The caret waits at the start of the number's line. Returns false when nothing was inserted.
   */
  insertPageNumberAt(
    where: "top" | "bottom",
    align: "left" | "center" | "right",
    field: "currentPage" | "totalPages" | "pageOfTotal" = "currentPage",
  ): boolean {
    this.assertOpen();
    if (!this.region) return false;
    const which: BandWhich = where === "top" ? "header" : "footer";
    // (typing not committed yet in the story goes to the session first: the repaint would commit it over the new story)
    const active = this.activeBlock;
    if (active && this.region.bandOf(active)) {
      const id = active.getAttribute("data-hf-anchor");
      if (id && !this.syncBlock(active, id)) return false;
    }
    // (the story on the current page opened, as Word takes the caret into it)
    if (this.region.openStoryForPageNumber(which).length === 0) return false;
    const bridge = this.exports.DocxSessionBridge;
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let target: string | null = null;
    try {
      target = this.region.emptyStory(which);
      const ok = target !== null
        && this.parseEdit(bridge.InsertPageNumberField(this.handle, target, field, "")).success
        && (align === "left" || this.parseEdit(bridge.SetParagraphFormat(this.handle, target, JSON.stringify({ alignment: align }))).success);
      if (!ok) target = null;
    } finally {
      if (tx) {
        if (target) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
    }
    this.region.refresh(which);
    if (!target) return false;
    const line = this.region.openStoryForPageNumber(which).find((b) => b.getAttribute("data-hf-anchor") === target);
    const selection = line ? line.ownerDocument.getSelection() : null;
    if (line && selection) {
      line.focus({ preventScroll: true });
      selection.collapse(line, 0);
    }
    return true;
  }

  /**
   * Insert > Page Number > Current Position: a PAGE field (`PAGE \* MERGEFORMAT`, as Word writes it) where the caret is,
   * in a header, a footer or the body, everything else kept; a selection in one paragraph is replaced. It shows the
   * number of the caret's page. Returns false when nothing was inserted.
   */
  insertPageNumberAtCaret(): boolean {
    this.assertOpen();
    const code = "PAGE \\* MERGEFORMAT";
    const block = this.activeBlock;
    const page = this.pageBoxOf(block);
    const shown = page?.dataset.displayedPageNumber ?? page?.dataset.pageNumber ?? "1";
    const band = block && this.region ? this.region.bandOf(block) : null;
    const anchorId = block?.getAttribute("data-hf-anchor");
    if (!block || !band || !anchorId || !this.region) return this.insertField(code, null, shown).ok;
    // In a header or footer: the story drawn again in place (a remount would close it).
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.InsertField !== "function") return false;
    const span = selectionSpanIn(block);
    const at = span?.start ?? caretOffsetIn(block);
    const synced = this.syncBlock(block, anchorId);
    if (!synced || at === null) return false;
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = false;
    let id = synced;
    let before = 0;
    try {
      if (span) id = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, id, span.start, span.length, "", "")).modified?.[0]?.id ?? id;
      before = this.sessionTextOf(id)?.length ?? 0;
      const res = this.parseEdit(bridge.InsertField(this.handle, id, at, code, shown));
      ok = res.success;
      id = res.modified?.[0]?.id ?? id;
    } catch {
      ok = false;
    } finally {
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
    }
    const which = this.region.whichOf(band);
    this.region.refresh(which);
    if (!ok) return false;
    {
      const end = at + ((this.sessionTextOf(id)?.length ?? before) - before);
      const line = this.region.openStoryForPageNumber(which).find((b) => b.getAttribute("data-hf-anchor") === id);
      if (line) { line.focus({ preventScroll: true }); placeCaretAtOffset(line, end); }
      return true;
    }
  }

  /**
   * Set the page numbering of the section the bands describe (`w:pgNumType`) — Word's *Format Page
   * Numbers…*: `start` restarts numbering at that number, `format` chooses `1, 2, 3` vs
   * `i, ii, iii` etc. Omitted fields are left unchanged. Requires the header/footer region
   * (`{ headerFooter: true }`); a no-op otherwise.
   *
   * Inserted page-number fields are plain, so they render through this. The editor's own view still
   * shows each field's cached result — Word recomputes on open — but `{ paginated: true }`
   * substitutes the real per-page number and so reflects the change immediately.
   */
  setPageNumbering(op: { start?: number; format?: NumberFormat }): void {
    this.assertOpen();
    this.region?.setPageNumbering(op);
  }

  /** Remove the section's page-numbering start/format: it reverts to continuing the previous
   *  section's numbering in Word's default `1, 2, 3`. */
  clearPageNumbering(): void {
    this.assertOpen();
    this.region?.clearPageNumbering();
  }

  /** This section's page numbering as the document currently states it — `{}` when the section
   *  sets neither (it continues the previous section in the default format). */
  pageNumbering(): { start?: number; format?: NumberFormat } {
    return this.region?.pageNumbering() ?? {};
  }

  // ─── Font group ──────────────────────────────────────────────────────

  /**
   * Apply one inline `FormatOp` to the selection: a sub-range of the active block, the whole
   * block when the caret is collapsed, or every block of a multi-block selection. The last real
   * selection is used when a focus-stealing control (a colour picker) collapsed the live one.
   */
  private applyInlineFormat(op: Record<string, unknown>): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    if (blocks.length > 1 && this.applyInlineOpAcrossBlocks(blocks, op)) return;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return;
    let span = selectionSpanIn(block);
    if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return;
    const res = this.parseEdit(
      this.exports.DocxSessionBridge.ApplyFormat(
        this.handle, fullId, span ? JSON.stringify(span) : "", JSON.stringify(op),
      ),
    );
    if (!res.success) return;
    this.showFormatted(block, unid, res, span);
  }

  /** Font colour as a hex triplet (with or without '#'); `""` clears the explicit colour. */
  setFontColor(hex: string): void {
    this.applyInlineFormat({ color: hex.replace(/^#/, "").toUpperCase() });
  }

  /** Word highlight colour name (`"yellow"`, `"green"`, …); `""` removes the highlight. */
  setHighlight(name: string): void {
    this.applyInlineFormat({ highlight: name });
  }

  setAllCaps(on: boolean): void {
    this.applyInlineFormat({ caps: on });
  }

  setSmallCaps(on: boolean): void {
    this.applyInlineFormat({ smallCaps: on });
  }

  /** Word's "Clear All Formatting": drop every direct run property on the selection. */
  clearFormatting(): void {
    this.applyInlineFormat({
      bold: false, italic: false, underline: false, strike: false, code: false, color: "",
      highlight: "", vertAlign: "", fontSizePts: 0, fontFamily: "", runStyle: "",
      caps: false, smallCaps: false,
    });
  }

  // ─── Format Painter ──────────────────────────────────────────────────

  /** What Copy Formatting took, for Paste Formatting and the painter. */
  private copiedFormat: CopiedFormatting | null = null;
  /** Format Painter's state: off, one paint, or until turned off. */
  private painter: FormatPainterState = "off";

  /**
   * Word's Copy Formatting (Ctrl+Shift+C): remember the formatting at the caret or of the
   * selection. With a caret it takes the paragraph's formatting (style, alignment, indents,
   * spacing, list) and the character formatting there; with a selection, the character
   * formatting most of it has, and the paragraph's only when the selection takes in the
   * paragraph's end. False when there is nothing to copy from.
   */
  copyFormatting(): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !this.activeBlock || typeof bridge.GetFormatting !== "function") return false;
    const blocks = this.selectedBlocks();
    const block = blocks[0] ?? this.activeBlock;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return false;
    const unid = block.getAttribute("data-anchor");
    const cross = blocks.length > 1;
    let span = cross ? this.blockSpanForSelection(block) : selectionSpanIn(block);
    if (!span && !cross && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    const caret = span ? null : caretOffsetIn(block) ?? 0;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return false;
    let inspection: FormattingInspection | null;
    try {
      inspection = JSON.parse(bridge.GetFormatting(this.handle, fullId)) as FormattingInspection | null;
    } catch {
      inspection = null;
    }
    if (!inspection) return false;
    const run = runOpFromDirect(pickRunFormat(inspection.runs ?? [], span, caret));
    const length = trimBounds(block).trimmedLen;
    const withParagraph = !span || cross || span.start + span.length >= length;
    let paragraph: CopiedFormatting["paragraph"] = null;
    if (withParagraph && inspection.effectiveParagraph) {
      let list: { numId: number; level: number } | null = null;
      try {
        const m = JSON.parse(bridge.GetListMembership(this.handle, fullId)) as { numId?: number; level?: number } | null;
        if (m && typeof m.numId === "number" && m.numId > 0) list = { numId: m.numId, level: m.level ?? 0 };
      } catch {
        list = null;
      }
      paragraph = {
        styleId: inspection.effectiveParagraph.styleId ?? inspection.directParagraph?.styleId ?? null,
        format: asEditorParagraphFormat(inspection.effectiveParagraph),
        list,
      };
    }
    this.copiedFormat = { run, paragraph };
    return true;
  }

  /**
   * Word's Paste Formatting (Ctrl+Shift+V): give the selection what {@link copyFormatting} took —
   * with a caret, the word around it — and, when the copy took the paragraph's formatting, every
   * paragraph the selection touches. One undo step. False when nothing was copied or there is
   * nowhere to paint.
   */
  pasteFormatting(): boolean {
    const copied = this.copiedFormat;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !copied || !this.activeBlock) return false;
    const blocks = this.selectedBlocks();
    const first = blocks[0] ?? this.activeBlock;
    // What to paint in each block, read before any edit: a span, the whole block (null), or no
    // characters at all (a caret between words: the paragraph only).
    let caret: number | null = null;
    let restore: { start: number; length: number } | null = null;
    let targets: Array<{ block: HTMLElement; fullId: string | undefined; span: { start: number; length: number } | null; chars: boolean }>;
    if (blocks.length > 1) {
      targets = this.multiBlockTargets(blocks).map((t) => ({ block: t.block, fullId: t.fullId, span: t.span, chars: true }));
    } else {
      const block = this.activeBlock;
      const unid = block.getAttribute("data-anchor");
      let span = selectionSpanIn(block);
      if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
      restore = span;
      let chars = true;
      if (!span) {
        caret = caretOffsetIn(block) ?? 0;
        const word = wordSpanAt(blockContentText(block), caret);
        span = word ? trimmedSpan(block, word) : null;
        chars = !!span && span.length > 0;
      }
      targets = [{ block, fullId: this.anchorIdOf(block), span, chars }];
    }
    if (!copied.paragraph && !targets.some((t) => t.chars)) return false;
    const index = this.blockIndex(first);
    const tx = this.beginListTransaction();
    let edited: { anchorId: string; unid: string } | null = null;
    // Like every other format command, a paint repaints only the blocks it changed (a swap
    // each); the whole document renders again only when the paint changed what a swap cannot
    // show: list numbering, a border wrapper, or — in page view — where pages break.
    let wholeFlow = false;
    const done: Array<{ block: HTMLElement; unid: string | null; span: { start: number; length: number } | null; res: EditResultLite | null }> = [];
    try {
      for (const t of targets) {
        if (!t.fullId) continue;
        let id = this.syncBlock(t.block, t.fullId);
        if (!id) continue;
        const unid = t.block.getAttribute("data-anchor");
        let last: EditResultLite | null = null;
        const step = (json: string): void => {
          const res = this.parseEdit(json);
          if (!res.success) return;
          id = res.modified?.[0]?.id ?? id;
          last = res;
          if (this.affectsList(res)) wholeFlow = true;
          edited = { anchorId: id!, unid: unid ?? "" };
        };
        const para = copied.paragraph;
        if (para) {
          if (t.block.parentElement?.tagName === "DIV" && inBorderWrapper(t.block)) wholeFlow = true;
          if (this.options.paginated && this.pageKeepingDiffers(id, para.format)) wholeFlow = true;
        }
        if (t.chars) {
          step(bridge.ApplyFormat(this.handle, id, t.span ? JSON.stringify(t.span) : "", JSON.stringify(copied.run)));
        }
        if (para) {
          if (para.styleId) step(bridge.SetParagraphStyle(this.handle, id!, para.styleId));
          if (para.list && typeof bridge.SetListMembership === "function") {
            step(bridge.SetListMembership(this.handle, id!, para.list.numId, para.list.level));
            wholeFlow = true;
          } else if (!para.list && isListBlock(t.block)) {
            step(bridge.ApplyListFormat(this.handle, id!, "none"));
            wholeFlow = true;
          }
          step(bridge.SetParagraphFormat(this.handle, id!, JSON.stringify(para.format)));
        }
        done.push({ block: t.block, unid, span: t.span, res: last });
      }
    } finally {
      this.endListTransaction(tx);
    }
    if (!edited) return false;
    if (blocks.length > 1) {
      // The multi-block finisher swaps each block and keeps the selection (or renders the flow
      // again where it must: lists, page view).
      this.finishMultiBlockOp(done, wholeFlow);
      this.options.onEdit?.(edited);
      return true;
    }
    const only = done[0];
    let block: HTMLElement | null | undefined = null;
    if (!wholeFlow && only?.res && only.unid) {
      block = this.swapBlock(only.block, only.unid, (only.res as EditResultLite).modified?.[0]);
    }
    if (!block) {
      this.refreshAfter(first, index, false, true);
      block = this.editableList()[index];
      this.options.onEdit?.(edited);
    }
    if (block) {
      this.activeBlock = block;
      if (restore) selectRange(block, restore.start, restore.length);
      else placeCaretAtOffset(block, caret ?? 0);
    }
    return true;
  }

  /** Whether painting `format` on the paragraph `fullId` changes where pages break (Page break
   *  before, Keep with next, Keep lines together, Widow/Orphan control). */
  private pageKeepingDiffers(fullId: string, format: EditorParagraphFormat): boolean {
    let now: ParagraphFormatting | undefined;
    try {
      now = (JSON.parse(this.exports.DocxSessionBridge.GetFormatting!(this.handle, fullId)) as FormattingInspection | null)
        ?.effectiveParagraph;
    } catch {
      return true;
    }
    if (!now) return true;
    return !!format.pageBreakBefore !== !!now.pageBreakBefore || !!format.keepNext !== !!now.keepNext
      || !!format.keepLines !== !!now.keepLines || (format.widowControl ?? true) !== (now.widowControl ?? true);
  }

  /**
   * Turn Format Painter on: copy the formatting here ({@link copyFormatting}), then paint it on
   * the next click or selection in the document — once, or with `sticky` (Word's double-click on
   * the brush) every time until {@link stopFormatPainter} or Esc. False when there is nothing to
   * copy from.
   */
  formatPainter(sticky = false): boolean {
    if (this.closed || !this.copyFormatting()) return false;
    this.setPainter(sticky ? "sticky" : "once");
    return true;
  }

  /** Turn Format Painter off (Esc, or a second click on its button). */
  stopFormatPainter(): void {
    this.setPainter("off");
  }

  /** Whether Format Painter is on, and for how long. */
  get formatPainterState(): FormatPainterState {
    return this.painter;
  }

  private setPainter(state: FormatPainterState): void {
    if (state === this.painter) return;
    const doc = this.container.ownerDocument;
    if (state !== "off") {
      ensureFormatPainterStyles(doc);
      doc.addEventListener("keydown", this.onPainterKey, true);
    } else {
      doc.removeEventListener("keydown", this.onPainterKey, true);
    }
    this.container.classList.toggle("docx-format-painting", state !== "off");
    this.painter = state;
    this.options.onFormatPainterChange?.(state);
  }

  private readonly onPainterKey = (ev: KeyboardEvent): void => {
    if (ev.key !== "Escape" || this.painter === "off") return;
    ev.preventDefault();
    ev.stopPropagation();
    this.stopFormatPainter();
  };

  /** A click or drag ended in the document while Format Painter is on. */
  private paintAtSelection(): void {
    if (this.closed || this.painter === "off") return;
    this.pasteFormatting();
    if (this.painter === "once") this.stopFormatPainter();
  }

  // ─── Change Case ─────────────────────────────────────────────────────

  /**
   * Word's Change Case on the selection — with a caret, the word around it: Sentence case,
   * lowercase, UPPERCASE, Capitalize Each Word, tOGGLE cASE, or Headline Case (small words in
   * lower case, abbreviations as written: the `headlineCaseLists`). `"cycle"` is Word's Shift+F3:
   * capitals go to lower case, lower case to Capitalize Each Word, anything else to capitals. Only
   * the letters that change are written, each keeping its formatting. One undo step; the
   * selection stays. False when there is nothing to change.
   */
  changeCase(mode: CaseMode | "cycle"): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !this.activeBlock || typeof bridge.GetFormatting !== "function") return false;
    const blocks = this.selectedBlocks();
    const first = blocks[0] ?? this.activeBlock;
    let caret: number | null = null;
    let restore: { start: number; length: number } | null = null;
    let targets: Array<{ block: HTMLElement; fullId: string | undefined; span: { start: number; length: number } | null }>;
    if (blocks.length > 1) {
      targets = this.multiBlockTargets(blocks).map((t) => ({ block: t.block, fullId: t.fullId, span: t.span }));
    } else {
      const block = this.activeBlock;
      const unid = block.getAttribute("data-anchor");
      let span = selectionSpanIn(block);
      if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
      restore = span;
      if (!span) {
        caret = caretOffsetIn(block) ?? 0;
        const word = wordSpanAt(blockContentText(block), caret);
        span = word ? trimmedSpan(block, word) : null;
        if (!span || span.length === 0) return false;
      }
      targets = [{ block, fullId: this.anchorIdOf(block), span }];
    }
    // Each block's text as the engine has it, run by run (characters no run covers are passed
    // over), and the selected stretch of it.
    type Piece = { block: HTMLElement; span: { start: number; length: number } | null; id: string; runs: InlineSpan[]; flat: string[]; hidden: boolean[]; from: number; to: number };
    const pieces: Piece[] = [];
    for (const t of targets) {
      if (!t.fullId) continue;
      const id = this.syncBlock(t.block, t.fullId);
      if (!id) continue;
      let runs: InlineSpan[];
      try {
        runs = (JSON.parse(bridge.GetFormatting(this.handle, id)) as FormattingInspection | null)?.runs ?? [];
      } catch {
        continue;
      }
      runs = runs.filter((r) => r.span.length > 0 && r.text.length === r.span.length);
      const end = runs.reduce((m, r) => Math.max(m, r.span.start + r.span.length), 0);
      const flat: string[] = new Array<string>(end).fill(" ");
      const hidden: boolean[] = new Array<boolean>(end).fill(true);
      for (const r of runs) {
        for (let k = 0; k < r.span.length; k++) { flat[r.span.start + k] = r.text[k]!; hidden[r.span.start + k] = false; }
      }
      const from = Math.min(t.span?.start ?? 0, end);
      const to = Math.min(t.span ? t.span.start + t.span.length : end, end);
      if (to > from) pieces.push({ block: t.block, span: t.span, id, runs, flat, hidden, from, to });
    }
    if (pieces.length === 0) return false;
    // The selection as one text (a paragraph a line), so Sentence and Headline Case see where
    // lines start and end.
    const text = pieces.map((p) => p.flat.slice(p.from, p.to).join("")).join("\n");
    const hidden = pieces.flatMap((p, i) => [...p.hidden.slice(p.from, p.to), ...(i < pieces.length - 1 ? [false] : [])]);
    const resolved: CaseMode = mode === "cycle" ? nextCycleCase(text.split("").filter((_, i) => !hidden[i]).join("")) : mode;
    const cased = changeCase(text, resolved, this.options.headlineCaseLists ?? DEFAULT_HEADLINE_CASE_LISTS, hidden);
    if (cased === text) return false;
    const index = this.blockIndex(first);
    const tx = this.beginListTransaction();
    let edited: { anchorId: string; unid: string } | null = null;
    const done: Array<{ block: HTMLElement; unid: string | null; span: { start: number; length: number } | null; res: EditResultLite | null }> = [];
    try {
      let at = 0;
      for (const p of pieces) {
        const want = cased.slice(at, at + (p.to - p.from));
        at += p.to - p.from + 1;
        const unid = p.block.getAttribute("data-anchor");
        let id = p.id;
        let last: EditResultLite | null = null;
        // The stretches to write: changed characters inside one run, joined across unchanged
        // letters, digits and spaces (never across a quote, which the engine would make curly).
        for (const r of p.runs) {
          const lo = Math.max(p.from, r.span.start), hi = Math.min(p.to, r.span.start + r.span.length);
          let k = lo;
          while (k < hi) {
            if (want[k - p.from] === p.flat[k]) { k++; continue; }
            let e = k + 1, lastChanged = k;
            while (e < hi) {
              const same = want[e - p.from] === p.flat[e];
              if (!same) lastChanged = e;
              else if (!/[\p{L}\p{N} ]/u.test(p.flat[e]!)) break;
              e++;
            }
            const len = lastChanged - k + 1;
            const res = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, id, k, len, want.slice(k - p.from, k - p.from + len)));
            if (res.success) {
              id = res.modified?.[0]?.id ?? id;
              last = res;
              edited = { anchorId: id, unid: unid ?? "" };
            }
            k = lastChanged + 1;
          }
        }
        done.push({ block: p.block, unid, span: p.span, res: last });
      }
    } finally {
      this.endListTransaction(tx);
    }
    if (!edited) return false;
    if (blocks.length > 1) {
      this.finishMultiBlockOp(done, false, /* swapInPageView */ true);
      this.options.onEdit?.(edited);
      return true;
    }
    const only = done[0];
    let block: HTMLElement | null | undefined = null;
    if (only?.res && only.unid) block = this.swapBlock(only.block, only.unid, (only.res as EditResultLite).modified?.[0]);
    if (!block) {
      this.refreshAfter(first, index, false, true);
      block = this.editableList()[index];
      this.options.onEdit?.(edited);
    }
    if (block) {
      this.activeBlock = block;
      if (restore) selectRange(block, restore.start, restore.length);
      else placeCaretAtOffset(block, caret ?? 0);
    }
    return true;
  }

  /** The word lists Headline Case uses (see the `headlineCaseLists` option). */
  setHeadlineCaseLists(lists: HeadlineCaseLists | null): void {
    this.options.headlineCaseLists = lists ?? undefined;
  }

  // ─── Show/Hide ¶ and joining paragraphs ──────────────────────────────

  /** Word's Show/Hide ¶ (see the `showFormattingMarks` option). */
  setShowFormattingMarks(on: boolean): void {
    if (!!this.options.showFormattingMarks === on) return;
    this.options.showFormattingMarks = on;
    this.applyFormattingMarks();
    this.options.onFormattingMarksChange?.(on);
  }

  /** Whether Show/Hide ¶ is on. */
  get showFormattingMarks(): boolean {
    return !!this.options.showFormattingMarks;
  }

  private applyFormattingMarks(): void {
    const on = !!this.options.showFormattingMarks;
    ensureSectionBreakStyles(this.container.ownerDocument);
    this.container.classList.toggle("docx-paginated", !!this.options.paginated);
    if (on) ensureFormattingMarksStyles(this.container.ownerDocument);
    this.container.classList.toggle("docx-show-marks", on);
    if (on && this.editRoot) this.fitBreakLabels();
  }

  /**
   * Join the paragraphs the selection touches into one, keeping the last one's paragraph mark —
   * Word's "delete every ¶ but the last", the way to mend text copied from a PDF with a paragraph
   * for every printed line. Where two lines meet without a space, a space goes in, except after a
   * hyphen. The joined paragraph keeps the first one's formatting. One undo step. False when the
   * selection is in one paragraph, or takes in a table.
   */
  joinParagraphs(): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !this.activeBlock) return false;
    const blocks = this.selectedBlocks();
    if (blocks.length < 2) return false;
    // Paragraphs side by side in the body (a table, or a cell's paragraphs, are left alone).
    if (blocks.some((b) => b.closest("table") || this.isBandBlock(b))) return false;
    const first = blocks[0]!;
    const index = this.blockIndex(first);
    const ids: string[] = [];
    for (const b of blocks) {
      const full = this.anchorIdOf(b);
      const id = full ? this.syncBlock(b, full) : undefined;
      if (!id) return false;
      ids.push(id);
    }
    const text = (id: string): string => {
      try {
        const runs = (JSON.parse(bridge.GetFormatting!(this.handle, id)) as FormattingInspection | null)?.runs ?? [];
        return runs.map((r) => r.text).join("");
      } catch {
        return "";
      }
    };
    const tracked = this.options.trackedChanges === TrackedChangeMode.RenderInline;
    const tx = this.beginListTransaction();
    let current = ids[0]!;
    let joined = 0;
    try {
      for (const next of ids.slice(1)) {
        const before = text(current);
        const after = text(next);
        const res = this.parseEdit(bridge.MergeParagraphs(this.handle, current, next));
        if (!res.success) break;
        current = res.modified?.[0]?.id ?? current;
        joined++;
        // The engine puts a space between two lines that have none; after a hyphen there is none.
        if (!tracked && /-$/.test(before) && before.length > 0 && after.length > 0 && !/^\s/.test(after)) {
          const fix = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, current, before.length, 1, ""));
          if (fix.success) current = fix.modified?.[0]?.id ?? current;
        }
      }
    } finally {
      this.endListTransaction(tx);
    }
    if (joined === 0) return false;
    this.invalidateBlockMoveTargets();
    this.reconcile();
    const block = this.editableList()[index];
    if (block) {
      this.activeBlock = block;
      placeCaretAtOffset(block, blockContentText(block).length);
    }
    this.options.onEdit?.({ anchorId: current, unid: block?.getAttribute("data-anchor") ?? "" });
    return true;
  }

  /** The caret's rendered font size in points (from computed style), or null. */
  fontSizeAtCaret(): number | null {
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    let el: HTMLElement | null = this.activeBlock;
    if (sel && sel.rangeCount > 0) {
      const range = sel.getRangeAt(0);
      let n: Node = range.startContainer;
      // A selection that begins between children (a page number selected whole, as a double click or a size change
      // leaves it) sizes from its first text, not from the paragraph: a second Ctrl+[ read the paragraph's size again.
      if (!range.collapsed && n.nodeType === 1) {
        const walker = n.ownerDocument!.createTreeWalker(range.commonAncestorContainer, NodeFilter.SHOW_TEXT,
          { acceptNode: (t) => (t.textContent && range.intersectsNode(t) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP) });
        n = walker.nextNode() ?? n;
      }
      const candidate = n.nodeType === 3 ? n.parentElement : (n as HTMLElement);
      if (candidate && this.container.contains(candidate)) el = candidate;
    }
    if (!el || typeof getComputedStyle !== "function") return null;
    const px = parseFloat(getComputedStyle(el).fontSize);
    return px > 0 ? Math.round(px * 0.75 * 2) / 2 : null;
  }

  /** Grow (+) or shrink (−) the selection's font size by `delta` points (Word's A↑ / A↓). */
  adjustFontSize(delta: number): void {
    const size = this.fontSizeAtCaret();
    if (size == null) return;
    this.setFontSize(Math.max(1, Math.round((size + delta) * 2) / 2));
  }

  // ─── Paragraph group ─────────────────────────────────────────────────

  /** Line spacing as a multiple of single (1, 1.15, 1.5, 2 …) — `w:spacing/@w:line` under `auto`. */
  setLineSpacing(multiple: number): void {
    this.applyParagraphFormat({ lineSpacing: Math.round(multiple * 240), lineSpacingRule: "auto" });
  }

  /** Space before/after the paragraph, in POINTS (Word's Paragraph dialog units). */
  setParagraphSpacing(op: { beforePt?: number; afterPt?: number }): void {
    const payload: { spacingBefore?: number; spacingAfter?: number } = {};
    if (op.beforePt != null) payload.spacingBefore = Math.max(0, Math.round(op.beforePt * 20));
    if (op.afterPt != null) payload.spacingAfter = Math.max(0, Math.round(op.afterPt * 20));
    if (Object.keys(payload).length === 0) return;
    this.applyParagraphFormat(payload);
  }

  /** First-line indent in twips (0 = none); removes any hanging indent. */
  setFirstLineIndent(twips: number): void {
    this.applyParagraphFormat({ firstLineIndent: Math.max(0, twips) });
  }

  /** Hanging indent in twips (0 = none); removes any first-line indent. */
  setHangingIndent(twips: number): void {
    this.applyParagraphFormat({ hangingIndent: Math.max(0, twips) });
  }

  /**
   * Make the active block (or every selected block) a list item of `kind` — the full Word
   * numbering gallery, not just bullets/decimal — or a plain paragraph with `"none"`.
   */
  setListFormat(kind: ListFormat): void {
    const block = this.activeBlock;
    if (this.closed || !block) return;
    const blocks = this.selectedBlocks();
    const wasList = isListBlock(block);
    const tx = this.beginListTransaction();
    try {
      let firstId: string | undefined;
      if (
        blocks.length > 1 &&
        this.applyParagraphOpAcrossBlocks(
          blocks,
          (id) => {
            const json = this.exports.DocxSessionBridge.ApplyListFormat(this.handle, id, kind);
            try { firstId ??= (JSON.parse(json) as EditResultLite).modified?.[0]?.id ?? id; } catch { /* the op's own error */ }
            return json;
          },
          true,
        )
      ) {
        if (!wasList && firstId && kind !== "none") this.applyListDefaults(firstId, kind, true);
        return;
      }
      const unid = block.getAttribute("data-anchor");
      if (!unid) return;
      let fullId = this.anchorIdOf(block);
      if (!fullId) return;
      const idx = this.blockIndex(block);
      fullId = this.syncBlock(block, fullId);
      if (!fullId) return;
      const res = this.parseEdit(this.exports.DocxSessionBridge.ApplyListFormat(this.handle, fullId, kind));
      if (!res.success) return;
      if (!wasList && kind !== "none") this.applyListDefaults(res.modified?.[0]?.id ?? fullId, kind);
      this.refreshAfter(block, idx, false, /* forceRemount */ true);
    } finally {
      this.endListTransaction(tx);
    }
  }

  // ─── List levels (Word's Define New Multilevel List), restart and continue ──────────────

  /** True when a list item's number on the page differs from the number the document gives it
   *  (bullets, whose glyph the engine does not report, are not compared). */
  /** The body's sections as the engine has them now (columns, start, page, line numbers), one entry per
   *  section the view shows, for telling whether a step changed any. */
  private sectionSignature(blocks?: HTMLElement[]): string {
    if (this.closed) return "";
    const bridge = this.exports.DocxSessionBridge;
    // What the flow is laid out from, per section.
    const layout = (i: SectionInfo): string => JSON.stringify([i.columns, i.columnSpaceTwips, i.columnSeparator,
      i.sectionStart, i.pageWidthTwips, i.pageHeightTwips, i.marginTopTwips, i.marginBottomTwips, i.marginLeftTwips,
      i.marginRightTwips, i.lineNumbering ?? null]);
    // Every section in one call: asking per section walked the whole body each time (~5 ms a
    // section on a slow PC, twice an Undo). It also sees a section with no block on screen.
    if (typeof bridge.ListSections === "function") {
      try {
        return (JSON.parse(bridge.ListSections(this.handle)) as SectionInfo[]).map(layout).join(";");
      } catch {
        // (fall back to asking per section)
      }
    }
    const seen = new Set<string>();
    const out: string[] = [];
    // The first block of each section. Page view: from the elements that carry the section (every
    // block inside one is of its section), not a closest() per block (~0.1 s of an Undo on a slow
    // PC); the continuous view: by each block's section (a few section wrappers).
    const firsts: HTMLElement[] = [];
    const editable = '[data-anchor][contenteditable="true"]';
    const holders = this.editRoot.querySelectorAll<HTMLElement>("[data-pagination-section]");
    if (holders.length > 0) {
      for (const holder of Array.from(holders)) {
        const key = holder.dataset.paginationSection!;
        if (seen.has(key)) continue;
        const block = holder.matches(editable) ? holder : holder.querySelector<HTMLElement>(editable);
        if (!block || this.isBandBlock(block)) continue;
        seen.add(key);
        firsts.push(block);
      }
    } else {
      for (const block of blocks ?? this.editableList()) {
        if (this.isBandBlock(block)) continue;
        const key = this.sectionKeyOf(block);
        if (seen.has(key)) continue;
        seen.add(key);
        firsts.push(block);
      }
    }
    for (const block of firsts) {
      const fullId = this.anchorIdOf(block);
      if (!fullId) continue;
      try {
        const i = JSON.parse(bridge.GetSectionInfo(this.handle, fullId)) as SectionInfo | null;
        if (i) out.push(layout(i));
      } catch {
        // (an engine without section info: nothing to compare)
      }
    }
    return out.join(";");
  }

  private listNumbersStale(blocks = this.editableList()): boolean {
    const bridge = this.exports.DocxSessionBridge;
    for (const block of blocks) {
      if (!isListBlock(block)) continue;
      const fullId = this.anchorIdOf(block);
      if (!fullId) continue;
      let label: string | null | undefined;
      try {
        label = (JSON.parse(bridge.GetListMembership(this.handle, fullId)) as { generatedLabel?: string } | null)?.generatedLabel;
      } catch {
        continue;
      }
      if (!label) continue;
      const shown = Array.from(block.querySelectorAll(":scope > [data-list-marker]"))
        .map((m) => m.textContent ?? "").join("").replace(/\s+/g, " ").trim();
      if (shown !== label.trim()) return true;
    }
    return false;
  }

  /** Several list ops as one undo step (0 when the engine has no transactions). */
  private beginListTransaction(): number {
    const bridge = this.exports.DocxSessionBridge;
    return typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
  }

  private endListTransaction(tx: number): void {
    if (tx) this.exports.DocxSessionBridge.CommitTransaction!(tx);
  }

  /** Write the `listDefaults` into the list `anchorId` was just made an item of: whole for a
   *  numbered list, positions only for any other format. `remount` re-renders afterwards (the
   *  multi-block path has rendered already). When the nearest list before it already has those
   *  levels (and the same format), the new list continues that one instead, as a new list of the
   *  engine's own levels continues the one before it. */
  private applyListDefaults(anchorId: string, kind: string, remount = false): void {
    const defaults = this.options.listDefaults;
    const bridge = this.exports.DocxSessionBridge;
    if (!defaults?.length || typeof bridge.SetListLevels !== "function" || typeof bridge.GetListLevels !== "function") return;
    const levels: ListLevelSpec[] = kind === "decimal" ? defaults
      : defaults.map((l) => ({ level: l.level, numberPositionTwips: l.numberPositionTwips, textPositionTwips: l.textPositionTwips }));
    const read = (id: string) => {
      try { return JSON.parse(bridge.GetListLevels!(this.handle, id)) as ListLevelInfo[] | null; } catch { return null; }
    };
    const mine = read(anchorId);
    const all = this.editableList();
    const here = this.activeBlock ? all.indexOf(this.activeBlock) : -1;
    const before = here > 0 ? all.slice(0, here).reverse().find((b) => isListBlock(b) && !b.closest("table")) : undefined;
    const beforeId = before ? this.anchorIdOf(before) : undefined;
    const theirs = beforeId ? read(beforeId) : null;
    const same = !!mine && !!theirs && theirs[0]?.format === mine[0]?.format
      && levels.every((spec) => {
        const l = theirs.find((x) => x.level === spec.level);
        return !!l && (Object.keys(spec) as Array<keyof ListLevelSpec>).every((k) => spec[k] === undefined || spec[k] === l[k as keyof ListLevelInfo]);
      });
    // The levels first: ContinueNumbering joins only a list with the same number text (Word's rule).
    const set = this.parseEdit(bridge.SetListLevels(this.handle, anchorId, JSON.stringify(levels)));
    if (same && typeof bridge.ContinueNumbering === "function") {
      this.parseEdit(bridge.ContinueNumbering(this.handle, set.modified?.[0]?.id ?? anchorId));
    }
    if (remount) this.remount(here);
  }

  /** The levels new lists start from (see the `listDefaults` option); [] for the engine's own. */
  setListDefaults(levels: ListLevelSpec[]): void {
    this.options.listDefaults = levels.map((l) => ({ ...l }));
  }

  /** The levels of the caret's list — format, number text (`%1.%2`), start, positions — or null
   *  when the caret is not in a list item. */
  listLevels(): ListLevelInfo[] | null {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block || typeof bridge.GetListLevels !== "function") return null;
    const fullId = this.anchorIdOf(block);
    if (!fullId) return null;
    try {
      return JSON.parse(bridge.GetListLevels(this.handle, fullId)) as ListLevelInfo[] | null;
    } catch {
      return null;
    }
  }

  /** Run a list op on the caret's paragraph (committing its typing first) and re-render. */
  private listOp(run: (fullId: string) => string): boolean {
    const block = this.activeBlock;
    if (this.closed || !block) return false;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return false;
    const idx = this.blockIndex(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return false;
    const res = this.parseEdit(run(fullId));
    if (!res.success) return false;
    this.refreshAfter(block, idx, false, /* forceRemount */ true);
    return true;
  }

  /**
   * Change the caret's list's levels (Word's Define New Multilevel List: format, number text,
   * start, positions, legal flag), as one undo step. Paragraphs not yet in a list (the selection's,
   * or the caret's) are made a numbered list first.
   */
  setListLevels(levels: ListLevelSpec[]): boolean {
    const bridge = this.exports.DocxSessionBridge;
    const block = this.activeBlock;
    if (this.closed || !block || typeof bridge.SetListLevels !== "function") return false;
    if (isListBlock(block)) return this.listOp((id) => bridge.SetListLevels!(this.handle, id, JSON.stringify(levels)));
    // Not a list yet: a numbered list first, then its levels, as one step.
    const tx = this.beginListTransaction();
    let ok = false;
    try {
      // (the paragraph is found again by its place: making the list renders the document afresh)
      const index = this.editableList().indexOf(this.selectedBlocks()[0] ?? block);
      const saved = this.options.listDefaults;
      this.options.listDefaults = undefined;    // (the levels given are the ones wanted)
      try { this.setListFormat("decimal"); } finally { this.options.listDefaults = saved; }
      const now = this.editableList()[index];
      if (now && isListBlock(now)) {
        this.activeBlock = now;
        ok = this.listOp((fullId) => bridge.SetListLevels!(this.handle, fullId, JSON.stringify(levels)));
      }
    } finally {
      this.endListTransaction(tx);
    }
    return ok;
  }

  /**
   * Legal numbering — 1., 1.1, 1.1.1 by level — on the caret's list (the selection, or the
   * caret's paragraph, made a numbered list first when it is not one). `periods`: `"top"` ends
   * the top level's number with a period (1. then 1.1), `"all"` every level's (1.1.), `"none"`
   * none (1, 1.1).
   */
  setLegalNumbering(periods: "top" | "all" | "none" = "top"): boolean {
    return this.setListLevels(legalLevels(periods));
  }

  /** Restart the caret's list at `start` (Word's Restart at 1 / Set Numbering Value). */
  restartNumbering(start = 1): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetListStartOverride !== "function" || !this.activeBlock || !isListBlock(this.activeBlock)) return false;
    return this.listOp((id) => bridge.SetListStartOverride!(this.handle, id, Math.max(0, Math.round(start))));
  }

  /** Word's Continue Numbering: the caret's item, and the rest of its list, join the list before. */
  continueNumbering(): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.ContinueNumbering !== "function" || !this.activeBlock || !isListBlock(this.activeBlock)) return false;
    return this.listOp((id) => bridge.ContinueNumbering!(this.handle, id));
  }

  /** The active block's list format (`"bullet"`, `"decimal"`, …), or null when it is not a list item. */
  listFormatAtCaret(): string | null {
    const block = this.activeBlock;
    if (this.closed || !block || !isListBlock(block)) return null;
    const fullId = this.anchorIdOf(block);
    if (!fullId) return null;
    try {
      const membership = JSON.parse(this.exports.DocxSessionBridge.GetListMembership(this.handle, fullId)) as { format?: string } | null;
      return membership?.format ?? null;
    } catch {
      return null;
    }
  }

  /** Paragraph formatting (direct + effective) of the active block, for ribbon state. */
  paragraphFormatting(): FormattingInspection | null {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block || typeof bridge.GetFormatting !== "function") return null;
    const fullId = this.anchorIdOf(block);
    if (!fullId) return null;
    try {
      const parsed = JSON.parse(bridge.GetFormatting(this.handle, fullId)) as FormattingInspection | null;
      return parsed && typeof parsed === "object" && "effectiveParagraph" in parsed ? parsed : null;
    } catch {
      return null;
    }
  }

  // ─── Links, images, references ───────────────────────────────────────

  /** Wrap the selection in a hyperlink (external URL, or an internal bookmark name). */
  insertHyperlink(target: string, kind: "external" | "internal" = "external"): boolean {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block || typeof bridge.AddHyperlink !== "function") return false;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return false;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return false;
    let span = selectionSpanIn(block);
    if (!span && this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
    if (!span) return false; // Word needs a range to link
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return false;
    const res = this.parseEdit(
      bridge.AddHyperlink(this.handle, fullId, span.start, span.length, kind, target),
    );
    if (!res.success) return false;
    const fresh = this.swapBlock(block, unid, res.modified?.[0]);
    if (fresh) selectRange(fresh, span.start, span.length);
    return true;
  }

  /** The hyperlink the caret (or selection start) sits in, or null. */
  hyperlinkAtCaret(): HyperlinkInfo | null {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block || typeof bridge.ListHyperlinks !== "function") return null;
    const fullId = this.anchorIdOf(block);
    if (!fullId) return null;
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    let offset = 0;
    if (sel && sel.rangeCount > 0 && block.contains(sel.getRangeAt(0).startContainer)) {
      const r = sel.getRangeAt(0);
      offset = contentOffsetOf(block, r.startContainer, r.startOffset);
    }
    try {
      const links = JSON.parse(bridge.ListHyperlinks(this.handle, 63)) as HyperlinkInfo[];
      return (
        links.find(
          (l) => l.anchorId === fullId && offset >= l.span.start && offset <= l.span.start + l.span.length,
        ) ?? null
      );
    } catch {
      return null;
    }
  }

  /** Remove the hyperlink at the caret, keeping its text. */
  removeHyperlink(): boolean {
    const link = this.hyperlinkAtCaret();
    const bridge = this.exports.DocxSessionBridge;
    const block = this.activeBlock;
    if (!link || !block || typeof bridge.RemoveHyperlink !== "function") return false;
    const unid = block.getAttribute("data-anchor");
    const res = this.parseEdit(bridge.RemoveHyperlink(this.handle, link.id));
    if (!res.success) return false;
    if (unid) this.swapBlock(block, unid, res.modified?.[0]);
    return true;
  }

  // ─── Bookmarks ───────────────────────────────────────────────────────

  /** The engine's bookmark list, read again only when the document's version moves. */
  private bookmarkCache: { version: number | null; list: BookmarkInfo[] } | null = null;

  /**
   * The document's bookmarks, in document order. Word's own (`_Toc…`, `_Ref…`, `_GoBack`: a name
   * starting with `_`) only with `hidden`, as Word's Bookmark dialog has them; Docxodus's managed
   * ones never.
   */
  bookmarks(hidden = false): BookmarkInfo[] {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.ListBookmarks !== "function") return [];
    let version: number | null = null;
    try { version = this.version; } catch { version = null; }
    let list = this.bookmarkCache && version !== null && this.bookmarkCache.version === version ? this.bookmarkCache.list : null;
    if (!list) {
      try {
        list = JSON.parse(bridge.ListBookmarks(this.handle, 63 /* ProjectionScopes.All */)) as BookmarkInfo[];
      } catch {
        list = [];
      }
      this.bookmarkCache = { version, list };
    }
    return list.filter((b) => !b.isManaged && (hidden || !b.name.startsWith("_")));
  }

  /**
   * The selection (or the caret) as a document range, its paragraphs' typing committed first; null
   * when the caret is in no editable block. A dialog that takes the focus asks for this before it
   * opens and hands it back to {@link addBookmark}.
   */
  selectionDocumentRange(): DocumentRange | null {
    if (this.closed) return null;
    // (the focus is outside the document, in a dialog that stays open beside it: the selection the
    // document last had, as the editor remembered it)
    const live = typeof window !== "undefined" ? window.getSelection() : null;
    if (!live || live.rangeCount === 0 || !this.container.contains(live.anchorNode)) {
      const remembered = this.rememberedDocumentRange();
      if (remembered) return remembered;
    }
    const blocks = this.crossBlockSelection();
    if (blocks) {
      const targets = this.multiBlockTargets(blocks);
      const first = targets[0], last = targets[targets.length - 1];
      if (!first.fullId || !last.fullId) return null;
      const startId = this.syncBlock(first.block, first.fullId);
      const endId = this.syncBlock(last.block, last.fullId);
      if (!startId || !endId) return null;
      const lastSpan = last.span ?? { start: 0, length: blockContentText(last.block).length };
      return { startAnchorId: startId, startOffset: first.span?.start ?? 0, endAnchorId: endId, endOffset: lastSpan.start + lastSpan.length };
    }
    const block = this.activeBlock;
    if (!block?.isConnected) return null;
    const fullId = this.anchorIdOf(block);
    if (!fullId) return null;
    const unid = block.getAttribute("data-anchor");
    // (a selection's span is in the session's offsets already: selectionSpanIn trims it; a caret's is the DOM's)
    let span = selectionSpanIn(block);
    let fromDom = false;
    if (!span) {
      const caret = caretOffsetIn(block);
      fromDom = caret !== null || !(this.lastSelection && this.lastSelection.unid === unid);
      if (caret !== null) span = { start: caret, length: 0 };
      else if (this.lastSelection && this.lastSelection.unid === unid) span = this.lastSelection.span;
      else if (this.lastCaret && this.lastCaret.unid === unid) span = { start: this.lastCaret.offset, length: 0 };
      else span = { start: 0, length: 0 };
    }
    const id = this.syncBlock(block, fullId);
    if (!id) return null;
    if (fromDom) span = this.sessionSpanOf(block, id, span);
    return { startAnchorId: id, startOffset: span.start, endAnchorId: id, endOffset: span.start + span.length };
  }

  /**
   * A span measured in `block`'s DOM, in the session's offsets (the block committed, as `id`).
   * The DOM can keep the placeholder space an empty paragraph rendered as in front of what was
   * typed into it, which the session's text does not have: offsets measured in the DOM are then
   * past the session's by that much (a paragraph that does start with spaces has them in both).
   */
  private sessionSpanOf(block: HTMLElement, id: string, span: { start: number; length: number }): { start: number; length: number } {
    const lead = (blockContentText(block).match(LEADING_SPACES)?.[0] ?? "").length;
    if (lead === 0 || LEADING_SPACES.test(this.sessionTextOf(id) ?? " ")) return span;
    const start = Math.max(0, span.start - lead);
    return { start, length: Math.max(0, span.start + span.length - lead) - start };
  }

  /**
   * Word's merge field at the selection (MERGEFIELD, IF, =, FILLIN...: one the converter marked
   * with its code): the one the selection holds, else the one just before the caret, else the one
   * just after it. Its code (nested fields in braces), kind, MERGEFIELD name and document range.
   */
  mergeFieldAt(): { code: string; kind: string; name: string; range: DocumentRange } | null {
    if (this.closed) return null;
    const block = this.activeBlock;
    if (!block?.isConnected) return null;
    const fields = Array.from(block.querySelectorAll<HTMLElement>("[data-field-code]"))
      .filter((f) => !f.parentElement?.closest("[data-field-code]"));
    if (fields.length === 0) return null;
    const startOf = (f: HTMLElement) => contentOffsetOf(block, f.parentNode!, Array.prototype.indexOf.call(f.parentNode!.childNodes, f));
    const lengthOf = (f: HTMLElement) => stripBidi(atomText(f) ?? "").length;
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    const range = sel && sel.rangeCount ? sel.getRangeAt(0) : null;
    const beside = (caret: number) =>
      fields.find((f) => startOf(f) + lengthOf(f) === caret) ?? fields.find((f) => startOf(f) === caret);
    let field: HTMLElement | undefined;
    const unid = block.getAttribute("data-anchor");
    const seen = this.textSelection;
    if (range && block.contains(range.startContainer)) {
      if (!range.collapsed) field = fields.find((f) => range.intersectsNode(f));
      if (!field) {
        const inside = fields.find((f) => f === range.startContainer || f.contains(range.startContainer));
        field = inside ?? beside(contentOffsetOf(block, range.startContainer, range.startOffset));
      }
    } else if (seen && seen.startUnid === unid) {
      // (the focus is outside the document, in a pane beside it: the selection it last had, in the DOM's offsets)
      const lo = Math.min(seen.startOffset, seen.endUnid === unid ? seen.endOffset : seen.startOffset);
      const hi = Math.max(seen.startOffset, seen.endUnid === unid ? seen.endOffset : seen.startOffset);
      if (hi > lo) field = fields.find((f) => startOf(f) < hi && startOf(f) + lengthOf(f) > lo);
      field ??= beside(lo);
    }
    if (!field) return null;
    const domSpan = { start: startOf(field), length: lengthOf(field) };
    const fullId = this.anchorIdOf(block);
    if (!fullId) return null;
    const id = this.syncBlock(block, fullId);
    if (!id) return null;
    const span = this.sessionSpanOf(block, id, domSpan);
    return {
      code: field.dataset.fieldCode ?? "",
      kind: field.dataset.field ?? "",
      name: field.dataset.fieldTarget ?? "",
      range: { startAnchorId: id, startOffset: span.start, endAnchorId: id, endOffset: span.start + span.length },
    };
  }

  /** Change the merge field at the selection ({@link mergeFieldAt}) to field `code`: one undo step. */
  replaceMergeField(code: string): { ok: boolean; code?: string; after?: DocumentRange } {
    const field = this.mergeFieldAt();
    if (!field) return { ok: false, code: "no_field" };
    return this.insertField(code, field.range);
  }

  /** The document range of the selection (or caret) the editor last saw in the text, its blocks'
   *  typing committed; null when it saw none, or its blocks are gone. */
  private rememberedDocumentRange(): DocumentRange | null {
    const blockOf = (unid: string) =>
      this.container.querySelector<HTMLElement>(`[data-anchor="${CSS.escape(unid)}"][contenteditable="true"]`);
    const idOf = (block: HTMLElement | null) => {
      const fullId = block ? this.anchorIdOf(block) : null;
      return block && fullId ? this.syncBlock(block, fullId) : null;
    };
    const seen = this.textSelection;
    if (!seen) return null;
    const startId = idOf(blockOf(seen.startUnid));
    const endId = seen.endUnid === seen.startUnid ? startId : idOf(blockOf(seen.endUnid));
    if (!startId || !endId) return null;
    // (the DOM counts the placeholder space an empty or trailing line shows: keep within the text)
    const clamp = (id: string, offset: number) => Math.min(offset, this.sessionTextOf(id)?.length ?? offset);
    return { startAnchorId: startId, startOffset: clamp(startId, seen.startOffset), endAnchorId: endId, endOffset: clamp(endId, seen.endOffset) };
  }

  /**
   * Word's Bookmark > Add: put bookmark `name` on `range` (by default the selection, or the caret
   * for an empty one). A name the document already has moves that bookmark here, as in Word. One
   * undo step. The engine's refusal (an invalid or reserved name, ...) comes back as its code.
   */
  addBookmark(name: string, range?: DocumentRange | null): { ok: boolean; code?: string } {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.AddBookmark !== "function" || typeof bridge.MoveBookmark !== "function") return { ok: false };
    const at = range ?? this.selectionDocumentRange();
    if (!at) return { ok: false, code: "no_selection" };
    const exists = this.bookmarks(true).some((b) => b.name === name);
    const call = exists ? bridge.MoveBookmark : bridge.AddBookmark;
    const old = exists ? this.bookmarkBlocks(name) : [];
    const res = this.parseEdit(call(this.handle, name, at.startAnchorId, at.startOffset, at.endAnchorId, at.endOffset), { expectRejection: true });
    if (!res.success) return { ok: false, code: res.error?.code };
    this.rerenderBookmarkBlocks([...old, ...this.blocksOfAnchors([at.startAnchorId, at.endAnchorId])], res.modified ?? []);
    return { ok: true };
  }

  /**
   * Word's Bookmark > Delete. Refused (code `bookmark_in_use`) while a link or a cross-reference
   * points to it: the reference would show "Error! Bookmark not defined.". One undo step.
   */
  removeBookmark(name: string): { ok: boolean; code?: string } {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.RemoveBookmark !== "function") return { ok: false };
    const blocks = this.bookmarkBlocks(name);
    const res = this.parseEdit(bridge.RemoveBookmark(this.handle, name), { expectRejection: true });
    if (!res.success) return { ok: false, code: res.error?.code };
    this.rerenderBookmarkBlocks(blocks, []);
    return { ok: true };
  }

  /**
   * Word's Bookmark > Go To: select the bookmarked text (place the caret, for an empty bookmark)
   * and scroll it into view. False when the document has no such bookmark, or it lies where the
   * editor shows no editable text (a footnote, an endnote, a comment).
   */
  goToBookmark(name: string): boolean {
    const mark = this.bookmarks(true).find((b) => b.name === name);
    const segments = mark?.segments ?? [];
    if (!mark || segments.length === 0) return false;
    const first = segments[0], last = segments[segments.length - 1];
    const startBlock = this.blockOfAnchor(first.anchorId);
    const endBlock = this.blockOfAnchor(last.anchorId);
    if (!startBlock || !endBlock) return false;
    scrollToBlock(startBlock, contentPositionIn(startBlock, first.span.start), "center");
    if (startBlock === endBlock) {
      this.activeBlock = startBlock;
      selectRange(startBlock, first.span.start, last.span.start + last.span.length - first.span.start);
    } else {
      this.selectBetween(contentPositionIn(startBlock, first.span.start), contentPositionIn(endBlock, last.span.start + last.span.length));
    }
    this.snapshotLiveSelection();
    return true;
  }

  /**
   * Where each bookmark starts and ends on screen (client coordinates, the caret's box there), for
   * Word's "Show bookmarks" brackets. Bookmarks in text the editor does not show are left out.
   */
  bookmarkPositions(): Array<{ name: string; start: DOMRect; end: DOMRect; empty: boolean }> {
    const out: Array<{ name: string; start: DOMRect; end: DOMRect; empty: boolean }> = [];
    if (this.closed) return out;
    const blocks = new Map<string, HTMLElement>();
    for (const el of Array.from(this.container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))) {
      const id = this.anchorIdOf(el);
      if (id && !blocks.has(id)) blocks.set(id, el);
    }
    for (const mark of this.bookmarks(false)) {
      const segments = mark.segments;
      if (segments.length === 0) continue;
      const first = segments[0], last = segments[segments.length - 1];
      const a = blocks.get(first.anchorId), b = blocks.get(last.anchorId);
      if (!a || !b) continue;
      const start = caretRect(contentPositionIn(a, first.span.start));
      const end = caretRect(contentPositionIn(b, last.span.start + last.span.length));
      if (!start || !end || (start.width === 0 && start.height === 0)) continue;
      out.push({ name: mark.name, start, end, empty: a === b && first.span.length === 0 && segments.length === 1 });
    }
    return out;
  }

  /** The editable block of full anchor id `id` (the body's, or a header's or footer's), or null. */
  private blockOfAnchor(id: string): HTMLElement | null {
    for (const el of Array.from(this.container.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]')))
      if (this.anchorIdOf(el) === id) return el;
    return null;
  }

  // ─── Cross-references: Word's Insert > Cross-reference ─────────────────

  /**
   * The body's numbered paragraphs (Word's "Numbered item" list): anchor, number and text, in
   * document order. Bullets are left out, as in Word.
   */
  numberedItems(): Array<{ anchorId: string; number: string; text: string }> {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.ListAnchors !== "function") return [];
    try {
      const index = (JSON.parse(bridge.ListAnchors(this.handle)) as {
        anchorIndex: Record<string, AnchorTargetLite & { autoNumberPrefix?: string }>;
      }).anchorIndex;
      const out: Array<{ anchorId: string; number: string; text: string }> = [];
      for (const [id, target] of Object.entries(index)) {
        if (target.scope !== "body" || !["p", "h", "li"].includes(target.kind)) continue;
        const number = target.autoNumberPrefix ?? this.numberOf(id);
        if (!/[\p{L}\p{N}]/u.test(number)) continue;
        out.push({ anchorId: id, number, text: target.textPreview ?? this.sessionTextOf(id) ?? "" });
      }
      return out;
    } catch {
      return [];
    }
  }

  /** The list number (as Word shows it) of body paragraph `anchorId`, or "". */
  numberOf(anchorId: string): string {
    try {
      const raw = this.exports.DocxSessionBridge.GetAnchorInfo?.(this.handle, anchorId);
      const prefix = raw ? (JSON.parse(raw) as { autoNumberPrefix?: unknown }).autoNumberPrefix : undefined;
      return typeof prefix === "string" ? prefix : "";
    } catch {
      return "";
    }
  }

  /**
   * Word's Cross-reference > Insert: a REF (or, with `pageNumber`, PAGEREF) field at `at` (the
   * selection the dialog was opened on: a selection in one paragraph is replaced) to bookmark
   * `target.bookmark`, or to a whole paragraph `target.anchorId` (a heading, a numbered item)
   * through its hidden `_Ref` bookmark, made here when it has none. One undo step. In page view a
   * page number is cached as the target's page. (dAHKxodus fork) `text`, when given, is typed just
   * before the field in the same undo step ("Interrogatory No. " before a reference to the number).
   * Returns the caret place after the field, for the next Insert.
   */
  insertCrossReference(
    at: DocumentRange | null,
    target: { bookmark: string } | { anchorId: string; part?: ReferenceTargetPart },
    options: CrossReferenceOptions,
    text?: string,
  ): { ok: boolean; code?: string; after?: DocumentRange } {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.InsertCrossReference !== "function") return { ok: false };
    const where = at ?? this.selectionDocumentRange();
    if (!where) return { ok: false, code: "no_selection" };
    if (!where.startAnchorId.includes(":body:")) return { ok: false, code: "anchor_wrong_kind" };
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true;
    let code: string | undefined;
    let id = where.startAnchorId;
    let offset = where.startOffset;
    let after: DocumentRange | undefined;
    const typed = typeof text === "string" ? text.replace(/[\r\n\t]+/g, " ") : "";
    try {
      const step = (json: string) => {
        const r = this.parseEdit(json, { expectRejection: true });
        if (!r.success) { code = r.error?.code; throw new Error("refused"); }
        return r;
      };
      if (where.endAnchorId === id && where.endOffset > offset)
        id = step(bridge.ReplaceTextAtSpan(this.handle, id, offset, where.endOffset - offset, "", "")).modified?.[0]?.id ?? id;
      if (typed) {
        id = step(bridge.ReplaceTextAtSpan(this.handle, id, offset, 0, typed, "")).modified?.[0]?.id ?? id;
        offset += typed.length;
      }
      let name: string;
      let targetAnchor: string | null = null;
      if ("anchorId" in target) {
        if (typeof bridge.AddReferenceBookmark !== "function") throw new Error("no AddReferenceBookmark");
        const part = target.part ?? "paragraph";
        if (part !== "paragraph" && typeof bridge.AddReferenceBookmarkPart !== "function") throw new Error("no AddReferenceBookmarkPart");
        const made = step(part === "paragraph" ? bridge.AddReferenceBookmark(this.handle, target.anchorId)
          : bridge.AddReferenceBookmarkPart!(this.handle, target.anchorId, part));
        name = made.bookmarkName ?? "";
        targetAnchor = target.anchorId;
        // (the bookmark's markers may give the insertion paragraph a new anchor, when they share it)
        id = made.modified?.find((m) => unidOfAnchor(m.id) === unidOfAnchor(id))?.id ?? id;
      } else {
        name = target.bookmark;
        targetAnchor = this.bookmarks(true).find((b) => b.name === name)?.segments[0]?.anchorId ?? null;
      }
      const opts: CrossReferenceOptions = { ...options };
      if (opts.pageNumber && !opts.cachedPage && targetAnchor) {
        const page = this.pageOfAnchor(targetAnchor);
        if (page) opts.cachedPage = page;
      }
      const before = this.sessionTextOf(id)?.length ?? null;
      const res = step(bridge.InsertCrossReference(this.handle, id, offset, name, JSON.stringify(opts)));
      id = res.modified?.[0]?.id ?? id;
      const length = this.sessionTextOf(id)?.length ?? null;
      const end = before !== null && length !== null ? offset + (length - before) : offset;
      after = { startAnchorId: id, startOffset: end, endAnchorId: id, endOffset: end };
    } catch {
      ok = false;
    } finally {
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
    }
    if (!ok) return { ok: false, code };
    this.remount();
    if (after) this.placeCaretAt(after);
    return { ok: true, after };
  }

  /**
   * A field from its code, as Word shows it with field codes on (`MERGEFIELD Name \* Upper`,
   * `IF { MERGEFIELD X } = True "a" "b"`): each `{ }` pair a nested field. At `at` (else the
   * selection; a selection in one paragraph is replaced). One undo step. Returns the caret place
   * after the field, for the next insert.
   */
  insertField(code: string, at?: DocumentRange | null, cachedResult?: string): { ok: boolean; code?: string; after?: DocumentRange } {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.InsertField !== "function") return { ok: false };
    const where = at ?? this.selectionDocumentRange();
    if (!where) return { ok: false, code: "no_selection" };
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true;
    let error: string | undefined;
    let id = where.startAnchorId;
    const offset = where.startOffset;
    let after: DocumentRange | undefined;
    try {
      const step = (json: string) => {
        const r = this.parseEdit(json, { expectRejection: true });
        if (!r.success) { error = r.error?.code; throw new Error("refused"); }
        return r;
      };
      if (where.endAnchorId === id && where.endOffset > offset)
        id = step(bridge.ReplaceTextAtSpan(this.handle, id, offset, where.endOffset - offset, "", "")).modified?.[0]?.id ?? id;
      const before = this.sessionTextOf(id)?.length ?? null;
      id = step(bridge.InsertField(this.handle, id, offset, code, cachedResult ?? "")).modified?.[0]?.id ?? id;
      const length = this.sessionTextOf(id)?.length ?? null;
      const end = before !== null && length !== null ? offset + (length - before) : offset;
      after = { startAnchorId: id, startOffset: end, endAnchorId: id, endOffset: end };
    } catch {
      ok = false;
    } finally {
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
    }
    if (!ok) return { ok: false, code: error };
    this.remount();
    if (after) this.placeCaretAt(after);
    return { ok: true, after };
  }

  /** Word's Mailings > Highlight Merge Fields: merge fields shaded grey while on. */
  setHighlightMergeFields(on: boolean): void {
    this.container.toggleAttribute("data-highlight-merge-fields", on);
  }

  get highlightMergeFields(): boolean {
    return this.container.hasAttribute("data-highlight-merge-fields");
  }

  /** The names of the MERGEFIELDs in the shown document, in order, once each. */
  mergeFieldNames(): string[] {
    const names: string[] = [];
    for (const el of Array.from(this.container.querySelectorAll<HTMLElement>('[data-field="MERGEFIELD"][data-field-target]'))) {
      const name = el.dataset.fieldTarget ?? "";
      if (name && !names.some((n) => n.toLowerCase() === name.toLowerCase())) names.push(name);
    }
    return names;
  }

  /** Put the caret (or the selection) on document range `range`, when it is in one shown block. */
  placeCaretAt(range: DocumentRange): boolean {
    const el = this.blockOfAnchor(range.startAnchorId);
    if (!el) return false;
    this.activeBlock = el;
    if (range.endAnchorId === range.startAnchorId && range.endOffset > range.startOffset)
      selectRange(el, range.startOffset, range.endOffset - range.startOffset);
    else placeCaretAtOffset(el, range.startOffset);
    this.snapshotLiveSelection();
    return true;
  }

  /** In page view, the displayed number of the page block `anchorId` is on; null otherwise. */
  private pageOfAnchor(anchorId: string): string | null {
    if (!this.options.paginated) return null;
    const box = this.blockOfAnchor(anchorId)?.closest<HTMLElement>(".page-box");
    return box?.dataset.displayedPageNumber ?? box?.dataset.pageNumber ?? null;
  }

  /** (dAHKxodus fork) The document's link under `target` that Ctrl+click follows: not a note's or a comment's reference
   *  mark, which the converter also draws as a link. */
  private followableLink(target: EventTarget | null): HTMLAnchorElement | null {
    const link = target instanceof Element ? target.closest<HTMLAnchorElement>("a[href]") : null;
    if (!link || !this.container.contains(link) || !this.editableBlockOf(link)) return null;
    if (link.matches('.footnote-ref, .endnote-ref, [class$="-backref"], .comment-marker') || link.closest("[data-list-marker]")) return null;
    return link;
  }

  /**
   * (dAHKxodus fork) Ctrl+click on a link, as Word follows one: a link to a place in the document goes there (the
   * bookmark's text selected); one to a web or mail address goes to the host (`onOpenLink`), or opens in a new window.
   * Any other address (a file, a script) is not followed.
   */
  private followLink(event: MouseEvent): boolean {
    if (!(event.ctrlKey || event.metaKey) || event.altKey || event.shiftKey) return false;
    const link = this.followableLink(event.target);
    if (!link) return false;
    event.preventDefault();
    const href = link.getAttribute("href") ?? "";
    if (href.startsWith("#")) {
      let name = href.slice(1);
      try { name = decodeURIComponent(name); } catch { /* (the name as written) */ }
      this.goToBookmark(name);
      return true;
    }
    const address = followableAddress(href);
    if (!address) return true;
    if (this.options.onOpenLink) this.options.onOpenLink(address);
    else window.open(address, "_blank", "noopener,noreferrer");
    return true;
  }

  /** (dAHKxodus fork) The click of a Ctrl+click on a link: the mousedown followed it, so the browser must not (a
   *  WebView would open its own window). */
  private readonly onLinkClick = (event: MouseEvent): void => {
    if (this.closed || !(event.ctrlKey || event.metaKey) || !this.followableLink(event.target)) return;
    event.preventDefault();
  };

  /** (dAHKxodus fork) The link whose tooltip shows now; the title is set only while the pointer is on it, so the
   *  page (and a copy of it) holds no attribute the document does not. */
  private tippedLink: HTMLAnchorElement | null = null;

  /** (dAHKxodus fork) Word's tooltip over a link: its address, then "Ctrl+Click to follow link" (a link to a place in the
   *  document: that line alone). */
  private readonly onLinkHover = (event: MouseEvent): void => {
    if (this.closed) return;
    const link = this.followableLink(event.target);
    if (link === this.tippedLink) return;
    this.onLinkLeave();
    if (!link || link.hasAttribute("title")) return;
    const href = link.getAttribute("href") ?? "";
    const address = href.startsWith("#") ? null : followableAddress(href) ?? href;
    link.title = (address ? address + "\n" : "") + this.options.followLinkText;
    this.tippedLink = link;
  };

  private readonly onLinkLeave = (event?: MouseEvent): void => {
    const link = this.tippedLink;
    if (!link) return;
    // (moving between elements inside the link keeps its tooltip)
    if (event && event.relatedTarget instanceof Node && link.contains(event.relatedTarget)) return;
    link.removeAttribute("title");
    this.tippedLink = null;
  };

  /** Ctrl+click on a cross-reference inserted as a hyperlink: go to what it refers to. */
  private followReferenceField(event: MouseEvent): boolean {
    if (!(event.ctrlKey || event.metaKey) || event.altKey || event.shiftKey) return false;
    const el = event.target instanceof Element ? event.target.closest<HTMLElement>("[data-field-hyperlink][data-field-target]") : null;
    const name = el?.dataset.fieldTarget;
    if (!el || !name || !this.container.contains(el)) return false;
    event.preventDefault();
    this.goToBookmark(name);
    return true;
  }

  /** The cross-reference fields shaded gray now (Word's field shading "When selected"). */
  private shadedFields: HTMLElement[] = [];

  /** Shade the cross-reference fields the selection takes in, or the one the caret is beside. */
  private shadeReferenceFields(range: Range | null): void {
    for (const field of this.shadedFields) field.removeAttribute("data-field-shaded");
    this.shadedFields = [];
    if (!range) return;
    let found: HTMLElement[] = [];
    if (!range.collapsed) {
      found = Array.from(this.container.querySelectorAll<HTMLElement>("[data-field-target]"))
        .filter((field) => range.intersectsNode(field));
    } else {
      const block = this.editableBlockOf(range.startContainer);
      if (!block) return;
      const near = (node: Node | null, toward: "previousSibling" | "nextSibling"): HTMLElement | null => {
        let current: Node | null = node;
        while (current && current !== block) {
          const sibling = current[toward];
          if (sibling) {
            if (sibling.nodeType === 3 && (sibling.textContent ?? "") !== "") return null;
            return sibling.nodeType === 1
              ? ((sibling as Element).closest<HTMLElement>("[data-field-target]")
                ?? (sibling as Element).querySelector<HTMLElement>("[data-field-target]"))
              : null;
          }
          current = current.parentNode;
        }
        return null;
      };
      const container = range.startContainer;
      const inside = fieldOf(container);
      if (inside?.dataset.fieldTarget) found = [inside];
      else if (container.nodeType === 3) {
        const text = container.textContent ?? "";
        const field = range.startOffset === 0 ? near(container, "previousSibling")
          : range.startOffset === text.length ? near(container, "nextSibling") : null;
        if (field) found = [field];
      } else {
        const before = container.childNodes[range.startOffset - 1] ?? null;
        const afterNode = container.childNodes[range.startOffset] ?? null;
        const pick = (node: Node | null) => node && node.nodeType === 1
          ? ((node as Element).closest<HTMLElement>("[data-field-target]") ?? (node as Element).querySelector<HTMLElement>("[data-field-target]"))
          : null;
        const field = pick(before) ?? pick(afterNode);
        if (field) found = [field];
      }
    }
    for (const field of found) field.setAttribute("data-field-shaded", "");
    this.shadedFields = found;
  }

  private blocksOfAnchors(ids: string[]): HTMLElement[] {
    return ids.map((id) => this.blockOfAnchor(id)).filter((el): el is HTMLElement => !!el);
  }

  /** The blocks bookmark `name` starts and ends in. */
  private bookmarkBlocks(name: string): HTMLElement[] {
    const segments = this.bookmarks(true).find((b) => b.name === name)?.segments ?? [];
    if (segments.length === 0) return [];
    return this.blocksOfAnchors([segments[0].anchorId, segments[segments.length - 1].anchorId]);
  }

  /** Render the blocks whose bookmark markers changed afresh (the converter writes each bookmark's
   *  start as a link target), keeping the caret's block where it was. */
  private rerenderBookmarkBlocks(blocks: HTMLElement[], modified: AnchorRef[]): void {
    const active = this.activeBlock;
    const caret = active ? caretOffsetIn(active) : null;
    const seen = new Set<HTMLElement>();
    for (const el of blocks) {
      if (seen.has(el) || !el.isConnected) continue;
      seen.add(el);
      const unid = el.getAttribute("data-anchor");
      if (!unid) continue;
      const id = this.anchorIdOf(el);
      const ref = modified.find((m) => m.id === id || m.unid === unid);
      const fresh = this.swapBlock(el, unid, ref);
      if (el === active && fresh) {
        this.activeBlock = fresh;
        if (caret !== null) placeCaretAtOffset(fresh, caret);
      }
    }
  }

  // ─── Outline: Word's Navigation Pane ───────────────────────────────────

  private outlineCache: { version: number | null; list: OutlineEntry[] } | null = null;

  /**
   * The body's headings in document order (level 1-9, text, the last block of each heading's
   * part), as Word's Navigation Pane lists them. Read again only when the document's version moves.
   */
  outline(): OutlineEntry[] {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.ListOutline !== "function") return [];
    let version: number | null = null;
    try { version = this.version; } catch { version = null; }
    if (this.outlineCache && version !== null && this.outlineCache.version === version) return this.outlineCache.list;
    let list: OutlineEntry[];
    try {
      list = JSON.parse(bridge.ListOutline(this.handle)) as OutlineEntry[];
    } catch {
      list = [];
    }
    this.outlineCache = { version, list };
    return list;
  }

  /** The heading whose part of the document the caret is in (its anchor), or null before the
   *  first heading or outside the body. */
  headingAtCaret(): string | null {
    const caretBlock = this.activeBlock;
    if (!caretBlock?.isConnected || this.isBandBlock(caretBlock)) return null;
    let found: string | null = null;
    const byUnid = new Map<string, HTMLElement>();
    for (const el of this.editableList()) {
      const unid = el.getAttribute("data-anchor");
      if (unid && !byUnid.has(unid)) byUnid.set(unid, el);
    }
    for (const entry of this.outline()) {
      const unid = unidOfAnchor(entry.anchorId);
      const el = unid ? byUnid.get(unid) : undefined;
      if (!el) continue;
      if (el === caretBlock || (el.compareDocumentPosition(caretBlock) & Node.DOCUMENT_POSITION_FOLLOWING)) found = entry.anchorId;
      else break;
    }
    return found;
  }

  /** Put the caret at the start of heading `anchorId` and scroll it into view. */
  goToHeading(anchorId: string): boolean {
    const el = this.blockOfAnchor(anchorId);
    if (!el) return false;
    el.scrollIntoView({ block: "start" });
    this.activeBlock = el;
    placeCaretAtOffset(el, 0);
    return true;
  }

  /**
   * Move heading `anchorId` with everything under it (Word's Navigation Pane drag) before or
   * after the block `targetAnchorId`: one undo step. Refused (with the engine's code) across a
   * section break, into its own part, and under tracked changes.
   */
  moveHeading(anchorId: string, targetAnchorId: string, position: "before" | "after"): { ok: boolean; code?: string } {
    const bridge = this.exports.DocxSessionBridge;
    const entry = this.outline().find((e) => e.anchorId === anchorId);
    if (this.closed || !entry || typeof bridge.MoveBlockRange !== "function") return { ok: false };
    this.commitActiveTyping();
    const unid = unidOfAnchor(anchorId);
    const res = this.parseEdit(bridge.MoveBlockRange(this.handle, entry.anchorId, entry.lastAnchorId, targetAnchorId, position), { expectRejection: true });
    if (!res.success) return { ok: false, code: res.error?.code };
    this.remountAt(unid);
    return { ok: true };
  }

  /**
   * Give heading `anchorId` outline level `level` (1-9) through the document's own "heading N"
   * style (found by its name, so a localized document's "Título 1" serves), as Word's Promote and
   * Demote do. One undo step.
   */
  setHeadingLevel(anchorId: string, level: number): { ok: boolean; code?: string } {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || level < 1 || level > 9) return { ok: false };
    this.commitActiveTyping();
    const res = this.parseEdit(bridge.SetParagraphStyle(this.handle, anchorId, this.headingStyleId(level)), { expectRejection: true });
    if (!res.success) return { ok: false, code: res.error?.code };
    this.remountAt(unidOfAnchor(anchorId), true);
    return { ok: true };
  }

  /**
   * Word's New Heading Before / New Heading After / New Subheading: an empty heading before
   * `anchorId`, after its part (at its level), or after its part one level down; the caret goes
   * into it. One undo step.
   */
  insertHeading(anchorId: string, where: "before" | "after" | "sub"): boolean {
    const bridge = this.exports.DocxSessionBridge;
    const entry = this.outline().find((e) => e.anchorId === anchorId);
    if (this.closed || !entry || typeof bridge.InsertParagraph !== "function") return false;
    this.commitActiveTyping();
    const level = where === "sub" ? Math.min(entry.level + 1, 9) : entry.level;
    const at = where === "before" ? entry.anchorId : entry.lastAnchorId;
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true;
    let unid: string | null = null;
    try {
      const step = (json: string) => {
        const r = this.parseEdit(json);
        if (!r.success) throw new Error("refused");
        return r;
      };
      // (the engine takes no empty paragraph: one letter, styled, then taken out)
      let id = step(bridge.InsertParagraph(this.handle, at, where === "before" ? "before" : "after", "x")).created?.[0]?.id;
      if (!id) throw new Error("no paragraph");
      id = step(bridge.SetParagraphStyle(this.handle, id, this.headingStyleId(level))).modified?.[0]?.id ?? id;
      id = step(bridge.ReplaceTextAtSpan(this.handle, id, 0, 1, "", "")).modified?.[0]?.id ?? id;
      unid = unidOfAnchor(id);
    } catch {
      ok = false;
    } finally {
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
    }
    if (!ok) return false;
    this.remountAt(unid);
    return true;
  }

  /**
   * Word's Delete in the Navigation Pane: heading `anchorId` and everything under it. One undo
   * step. The body's last paragraph cannot go: it is emptied instead.
   */
  deleteHeadingSection(anchorId: string): boolean {
    const bridge = this.exports.DocxSessionBridge;
    const entry = this.outline().find((e) => e.anchorId === anchorId);
    if (this.closed || !entry) return false;
    this.commitActiveTyping();
    const index = this.editableList().indexOf(this.blockOfAnchor(entry.anchorId) ?? document.body);
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true;
    try {
      if (entry.lastAnchorId !== entry.anchorId) {
        if (typeof bridge.DeleteRange !== "function") throw new Error("no DeleteRange");
        const r = this.parseEdit(bridge.DeleteRange(this.handle, entry.anchorId, entry.lastAnchorId));
        if (!r.success) throw new Error("refused");
      }
      const last = this.parseEdit(bridge.DeleteBlock(this.handle, entry.lastAnchorId), { expectRejection: true });
      if (!last.success) {
        // (the document's last paragraph: keep it, empty, as body text)
        const text = this.sessionTextOf(entry.lastAnchorId) ?? "";
        let id = entry.lastAnchorId;
        if (text) {
          const r = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, id, 0, text.length, "", ""));
          if (!r.success) throw new Error("refused");
          id = r.modified?.[0]?.id ?? id;
        }
        this.parseEdit(bridge.SetParagraphStyle(this.handle, id, "Normal"), { expectRejection: true });
      }
    } catch {
      ok = false;
    } finally {
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
    }
    this.remount(Math.max(0, index - 1), true);
    return ok;
  }

  // ─── Outline View (Word's) ────────────────────────────────────────────

  private outlineLayer: OutlineLayer | null = null;
  private outlineWasPaginated = false;
  private outlineListeners: { selection: () => void; down: (ev: MouseEvent) => void } | null = null;

  /** Whether Outline View is on. */
  get outlineView(): boolean {
    return !!this.outlineLayer;
  }

  /**
   * Word's Outline View: the continuous view with each paragraph indented by its outline level and
   * Word's symbol beside it; headings collapse and expand, and a level can be chosen to show down
   * to. Off, the view the document had before comes back. The document itself does not change.
   */
  setOutlineView(on: boolean): void {
    this.assertOpen();
    if (on === !!this.outlineLayer) return;
    this.commitTyping();
    if (on) {
      this.outlineWasPaginated = !!this.options.paginated;
      this.options.paginated = false;
      this.outlineLayer = new OutlineLayer({ outline: () => this.outline() });
      // Whatever puts the caret in hidden text (Find, Go To, a link) opens the headings over it.
      const selection = () => {
        const sel = window.getSelection();
        const node = sel?.focusNode;
        const el = node ? (node.nodeType === 1 ? node as Element : node.parentElement) : null;
        if (el && this.editRoot.contains(el) && isOutlineHidden(el)) this.outlineLayer?.reveal(el);
      };
      // A click on a heading's symbol collapses or expands it (Word's double-click on the symbol).
      // (found by where the click is: the drag handle may sit over the symbol)
      const down = (ev: MouseEvent) => {
        if (ev.button !== 0) return;
        const block = Array.from(this.editRoot.querySelectorAll<HTMLElement>('[data-outline-sym]:not([data-outline-hidden])')).find((b) => {
          const r = b.getBoundingClientRect();
          return ev.clientY >= r.top && ev.clientY < r.bottom && ev.clientX < r.left && ev.clientX >= r.left - 22;
        });
        if (!block) return;
        ev.preventDefault();
        ev.stopPropagation();
        const unid = block.getAttribute("data-anchor");
        if (!unid || block.getAttribute("data-outline-sym") !== "plus") return;
        this.toggleOutlineHeading(unid);
      };
      document.addEventListener("selectionchange", selection);
      this.container.addEventListener("mousedown", down, true);
      this.outlineListeners = { selection, down };
    } else {
      this.outlineLayer?.detach();
      this.outlineLayer = null;
      if (this.outlineListeners) {
        document.removeEventListener("selectionchange", this.outlineListeners.selection);
        this.container.removeEventListener("mousedown", this.outlineListeners.down, true);
        this.outlineListeners = null;
      }
      this.container.classList.remove("docx-outline", "docx-outline-firstline", "docx-outline-plain");
      this.options.paginated = this.outlineWasPaginated;
    }
    const unid = this.activeBlock?.getAttribute("data-anchor") ?? null;
    if (unid) this.remountAt(unid);
    else this.remount();
  }

  /** Outline View: show body text's first line only (Word's Show First Line Only). */
  setOutlineFirstLineOnly(on: boolean): void {
    this.container.classList.toggle("docx-outline-firstline", on);
  }

  /** Outline View: show the text plain (Word's Show Text Formatting off). */
  setOutlineTextFormatting(on: boolean): void {
    this.container.classList.toggle("docx-outline-plain", !on);
  }

  get outlineFirstLineOnly(): boolean {
    return this.container.classList.contains("docx-outline-firstline");
  }

  get outlineTextFormatting(): boolean {
    return !this.container.classList.contains("docx-outline-plain");
  }

  /** Outline View: the level shown down to (1-9), or null for all levels. */
  get outlineShownLevel(): number | null {
    return this.outlineLayer?.showLevel ?? null;
  }

  /** Outline View: show headings down to `level` (1-9) only, or everything (null). Collapsed
   *  headings open, as Word's Show Level does. */
  outlineShowLevel(level: number | null): boolean {
    const layer = this.outlineLayer;
    if (!layer) return false;
    layer.collapsed.clear();
    layer.showLevel = level !== null && level >= 1 && level <= 9 ? Math.floor(level) : null;
    layer.apply();
    this.keepCaretVisible();
    return true;
  }

  /** The outline level of the paragraph at the caret: 1-9, 0 for body text, null outside the body. */
  outlineLevelAtCaret(): number | null {
    const block = this.activeBlock;
    if (!block?.isConnected || this.isBandBlock(block) || block.closest("td, th")) return null;
    const unid = block.getAttribute("data-anchor");
    const entry = this.outline().find((e) => unidOfAnchor(e.anchorId) === unid);
    return entry ? entry.level : 0;
  }

  /** The outline blocks the selection covers (top level: a cell's paragraph counts as its table);
   *  `withParts` adds a collapsed heading's hidden part. */
  private outlineSelection(withParts: boolean): OutlineBlock[] {
    const layer = this.outlineLayer;
    if (!layer) return [];
    const picked: OutlineBlock[] = [];
    for (const el of this.selectedBlocks()) {
      const b = layer.blockOf(el);
      if (b && !picked.some((p) => p.el === b.el)) picked.push(b);
    }
    if (!withParts) return picked;
    // (the layer makes its block records afresh on each read: they are matched by element)
    const out = new Set<HTMLElement>(picked.map((b) => b.el));
    for (const b of picked) {
      if (b.level > 0 && b.el.hasAttribute("data-outline-collapsed")) for (const x of layer.partOf(b.unid)) out.add(x.el);
    }
    return layer.list().filter((b) => out.has(b.el));
  }

  /** The headings Expand and Collapse act on: those selected, else the one the caret is under. */
  private outlineTargetHeadings(): OutlineBlock[] {
    const layer = this.outlineLayer;
    if (!layer) return [];
    const picked = this.outlineSelection(false);
    const heads = picked.filter((b) => b.level > 0);
    if (heads.length) return heads;
    const parent = picked[0]?.parent;
    const head = parent ? layer.list().find((b) => b.unid === parent) : undefined;
    return head ? [head] : [];
  }

  /** A shown level becomes the collapsed headings it showed (so one of them can open). */
  private outlineLevelToCollapsed(): void {
    const layer = this.outlineLayer;
    if (!layer || layer.showLevel === null) return;
    const list = layer.list();
    list.forEach((b, i) => {
      if (b.level > 0 && !b.hidden && b.el.hasAttribute("data-outline-collapsed") && list[i + 1]?.hidden) layer.collapsed.add(b.unid);
    });
    layer.showLevel = null;
  }

  /** Outline View: collapse the selected headings (Word's Collapse, Alt+Shift+Minus). */
  outlineCollapse(): boolean {
    const layer = this.outlineLayer;
    const heads = this.outlineTargetHeadings();
    if (!layer || !heads.length) return false;
    for (const h of heads) layer.collapsed.add(h.unid);
    layer.apply();
    this.keepCaretVisible();
    return true;
  }

  /** Outline View: expand the selected headings (Word's Expand, Alt+Shift+Plus). */
  outlineExpand(): boolean {
    const layer = this.outlineLayer;
    const heads = this.outlineTargetHeadings();
    if (!layer || !heads.length) return false;
    this.outlineLevelToCollapsed();
    for (const h of heads) layer.collapsed.delete(h.unid);
    layer.apply();
    return true;
  }

  private toggleOutlineHeading(unid: string): void {
    const layer = this.outlineLayer;
    if (!layer) return;
    const block = layer.list().find((b) => b.unid === unid);
    if (!block) return;
    if (block.el.hasAttribute("data-outline-collapsed")) {
      this.outlineLevelToCollapsed();
      layer.collapsed.delete(unid);
    } else {
      layer.collapsed.add(unid);
    }
    layer.apply();
    this.keepCaretVisible();
  }

  /** After a collapse the caret may sit in hidden text: it goes to the end of the heading over it. */
  private keepCaretVisible(): void {
    const layer = this.outlineLayer;
    const block = this.activeBlock;
    if (!layer || !block?.isConnected || !isOutlineHidden(block)) return;
    const list = layer.list();
    let b = layer.blockOf(block);
    while (b && b.hidden) {
      const parent: string | null = b.parent;
      b = parent ? list.find((x) => x.unid === parent) ?? null : null;
    }
    const target = b?.el.matches('[contenteditable="true"]') ? b.el : null;
    if (!target) return;
    this.activeBlock = target;
    placeCaretAtOffset(target, blockContentText(target).length);
  }

  /** Give paragraphs outline levels (0 = body text) as one undo step. */
  private applyOutlineLevels(changes: Array<{ el: HTMLElement; level: number }>): boolean {
    const bridge = this.exports.DocxSessionBridge;
    const todo = changes.filter((c) => c.el.matches('[contenteditable="true"]'));
    if (this.closed || !todo.length) return false;
    this.commitActiveTyping();
    const caretUnid = this.activeBlock?.getAttribute("data-anchor") ?? null;
    const caretAt = this.activeBlock ? caretOffsetIn(this.activeBlock) : null;
    const styles = new Map<number, string>();
    const styleOf = (level: number): string => {
      if (level === 0) return "Normal";
      if (!styles.has(level)) styles.set(level, this.headingStyleId(level));
      return styles.get(level)!;
    };
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true;
    try {
      for (const c of todo) {
        const id = this.anchorIdOf(c.el);
        if (!id) continue;
        const r = this.parseEdit(bridge.SetParagraphStyle(this.handle, id, styleOf(c.level)), { expectRejection: true });
        if (!r.success) { ok = false; break; }
      }
    } finally {
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
    }
    this.remountAt(caretUnid);
    if (caretAt !== null && this.activeBlock) placeCaretAtOffset(this.activeBlock, Math.min(caretAt, blockContentText(this.activeBlock).length));
    return ok;
  }

  /** Outline View: give the selected paragraphs outline level `level` (1-9, 0 = body text). */
  setOutlineLevel(level: number): boolean {
    if (!this.outlineLayer || level < 0 || level > 9) return false;
    return this.applyOutlineLevels(this.outlineSelection(false).map((b) => ({ el: b.el, level: Math.floor(level) })));
  }

  /**
   * Outline View: Promote (`step` -1) or Demote (+1) the selected paragraphs one level, a
   * collapsed heading with the headings of its part. Body text promotes to its heading's level
   * and demotes one below it.
   */
  outlinePromote(step: -1 | 1): boolean {
    const layer = this.outlineLayer;
    if (!layer) return false;
    const list = layer.list();
    const levelOf = (unid: string | null) => (unid ? list.find((b) => b.unid === unid)?.level ?? 0 : 0);
    const changes = this.outlineSelection(true)
      .filter((b) => b.level > 0 || !b.hidden)
      .map((b) => {
        if (b.level > 0) return { el: b.el, level: Math.min(9, Math.max(1, b.level + step)) };
        const parent = levelOf(b.parent);
        return { el: b.el, level: step < 0 ? Math.max(1, parent) : Math.min(9, parent + 1) };
      });
    return this.applyOutlineLevels(changes);
  }

  /**
   * Outline View: Move Up / Move Down (Alt+Shift+Up/Down): the selected paragraphs, with a collapsed
   * heading's hidden part, go past the paragraph shown before or after them (past a collapsed
   * heading's whole part). One undo step.
   */
  outlineMove(direction: "up" | "down"): boolean {
    const layer = this.outlineLayer;
    const bridge = this.exports.DocxSessionBridge;
    if (!layer || this.closed || typeof bridge.MoveBlockRange !== "function") return false;
    const moving = this.outlineSelection(true);
    if (!moving.length) return false;
    const list = layer.list();
    const first = list.findIndex((b) => b.el === moving[0].el);
    const last = list.findIndex((b) => b.el === moving[moving.length - 1].el);
    if (first < 0 || last < 0) return false;
    let target: OutlineBlock | undefined;
    let position: "before" | "after";
    if (direction === "up") {
      target = list.slice(0, first).reverse().find((b) => !b.hidden);
      position = "before";
    } else {
      const nextShown = list.findIndex((b, i) => i > last && !b.hidden);
      if (nextShown < 0) return false;
      const after = list.findIndex((b, i) => i > nextShown && !b.hidden);
      target = list[(after < 0 ? list.length : after) - 1];
      position = "after";
    }
    const firstId = this.anchorIdOf(moving[0].el);
    const lastId = this.anchorIdOf(moving[moving.length - 1].el);
    const targetId = target ? this.anchorIdOf(target.el) : undefined;
    if (!target || !firstId || !lastId || !targetId) return false;
    this.commitActiveTyping();
    const caretUnid = this.activeBlock?.getAttribute("data-anchor") ?? moving[0].unid;
    const caretAt = this.activeBlock ? caretOffsetIn(this.activeBlock) : null;
    const res = this.parseEdit(bridge.MoveBlockRange(this.handle, firstId, lastId, targetId, position), { expectRejection: true });
    if (!res.success) return false;
    this.remountAt(caretUnid);
    if (caretAt !== null && this.activeBlock) placeCaretAtOffset(this.activeBlock, Math.min(caretAt, blockContentText(this.activeBlock).length));
    return true;
  }

  /** Outline View: whether Tab / Shift+Tab at the caret demote / promote (at a heading's start, or
   *  over a selection of paragraphs), as Word's Tab does there. */
  outlineTabApplies(): boolean {
    if (!this.outlineLayer) return false;
    const block = this.activeBlock;
    if (!block?.isConnected || block.closest("td, th") || this.isBandBlock(block)) return false;
    const sel = window.getSelection();
    if (sel && !sel.isCollapsed) return true;
    return this.outlineLevelAtCaret() !== 0 && (caretOffsetIn(block) ?? 0) === 0;
  }

  /** Word's Select Heading and Content: from the heading's start to the end of its part. */
  selectHeadingSection(anchorId: string): boolean {
    const entry = this.outline().find((e) => e.anchorId === anchorId);
    const start = entry ? this.blockOfAnchor(entry.anchorId) : null;
    if (!entry || !start) return false;
    let end = this.blockOfAnchor(entry.lastAnchorId);
    if (!end) {
      // a table: its last cell's last paragraph
      const unid = unidOfAnchor(entry.lastAnchorId);
      const table = unid ? this.container.querySelector<HTMLElement>(`[data-anchor="${CSS.escape(unid)}"]`) : null;
      const cells = table ? Array.from(table.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]')) : [];
      end = cells[cells.length - 1] ?? start;
    }
    start.scrollIntoView({ block: "start" });
    if (end === start) {
      this.activeBlock = start;
      selectRange(start, 0, blockContentText(start).length);
    } else {
      this.selectBetween(DocxEditor.blockEdge(start, false), DocxEditor.blockEdge(end, true));
    }
    return true;
  }

  /** The style id of the document's "heading N" (its name, as every language's Word writes it),
   *  else the built-in id the engine makes when the document has none. */
  private headingStyleId(level: number): string {
    try {
      const raw = this.exports.DocxSessionBridge.ListStyles?.(this.handle);
      const styles = raw ? (JSON.parse(raw) as Array<{ id: string; name: string; type: string }>) : [];
      const named = styles.find((s) => s.type === "paragraph" && s.name.toLowerCase() === `heading ${level}`);
      if (named) return named.id;
    } catch {
      /* fall through */
    }
    return `Heading${level}`;
  }

  /** Commit the focused block's typing before a structural edit reads the session. */
  private commitActiveTyping(): void {
    const block = this.activeBlock;
    const id = block ? this.anchorIdOf(block) : undefined;
    if (block?.isConnected && id) this.syncBlock(block, id);
  }

  /** Re-render the whole document (list numbers and pages follow a structural edit) and put the
   *  caret at the start, or the end, of the block with this unid. */
  private remountAt(unid: string | null, end = false): void {
    this.remount();
    const el = unid ? this.container.querySelector<HTMLElement>(`[data-anchor="${CSS.escape(unid)}"][contenteditable="true"]`) : null;
    if (!el) return;
    scrollToBlock(el, DocxEditor.blockEdge(el, end), "nearest");
    this.activeBlock = el;
    const text = blockContentText(el);
    // An empty paragraph renders a placeholder space: selected, typing replaces it (a caret before
    // it would keep it, and the document would get the space after the typed text).
    if (text.length > 0 && trimSpaces(text.replace(/ /g, " ")).length === 0) selectRange(el, 0, text.length);
    else placeCaretAtOffset(el, end ? text.length : 0);
  }

  /** Insert an inline image (base64 bytes) at the caret in the active body block. */
  insertImage(imageBase64: string, options: ImageInsertOptions = {}): boolean {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block || typeof bridge.InsertImage !== "function" || this.refusesText(block)) return false;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return false;
    const idx = this.blockIndex(block);
    const raw = caretOffsetIn(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return false;
    const offset = trimmedSplitOffset(block, raw ?? (block.textContent ?? "").length);
    const res = this.parseEdit(
      bridge.InsertImage(this.handle, fullId, offset, imageBase64, JSON.stringify(options)),
    );
    if (!res.success) return false;
    // Image parts are not in the block-render shell, so a single-block swap would drop the
    // picture; the full render is the only path that shows it.
    this.refreshAfter(block, idx, true, /* forceRemount */ true);
    return true;
  }

  /**
   * Word's Insert > Text Box: a floating box at the caret (square wrap, at the column's left and level
   * with the paragraph, white with a thin border, sized to its text), the caret going into it. False
   * (nothing changed) with no caret in the text, in a header or footer, or where the engine refuses
   * one: in a text box, a note or a comment.
   */
  insertTextBox(options: TextBoxInsertOptions = {}): boolean {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block?.isConnected || this.isBandBlock(block) || typeof bridge.InsertTextBox !== "function") return false;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return false;
    const raw = caretOffsetIn(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return false;
    const offset = trimmedSplitOffset(block, raw ?? blockContentText(block).length);
    const res = this.parseEdit(bridge.InsertTextBox(this.handle, fullId, offset, JSON.stringify(options)));
    if (!res.success) return false;
    // (a new drawing: the pages are laid out again, and the caret goes into the box)
    const created = res.created?.[0];
    this.remountAt(created?.unid ?? null, true);
    this.options.onEdit?.({ anchorId: created?.id ?? fullId, unid: created?.unid ?? "" });
    return true;
  }

  /**
   * Word's Ctrl+Enter / Ctrl+Shift+Enter: a page or column break at the caret. The break ends
   * the text before the caret; the rest goes on as a paragraph of its own, where the caret lands.
   * False (nothing changed) in a table, a text box, a header or footer, or while changes are
   * tracked.
   */
  insertBreak(kind: "page" | "column" = "page"): boolean {
    return this.splitWithBreak((bridge, id, offset) => bridge.InsertBreak?.(this.handle, id, offset, kind), false);
  }

  /**
   * Word's Layout > Breaks > Section Breaks: end the section at the caret. The new section keeps
   * the page setup, headers and footers of the one it came from and starts as `start` says.
   * False (nothing changed) where {@link insertBreak} is refused.
   */
  insertSectionBreak(start: SectionStart = "nextPage"): boolean {
    return this.splitWithBreak((bridge, id, offset) => bridge.InsertSectionBreak?.(this.handle, id, offset, start), true);
  }

  private splitWithBreak(
    call: (bridge: DocxEditorExports["DocxSessionBridge"], fullId: string, offset: number) => string | undefined,
    sections: boolean,
  ): boolean {
    const block = this.activeBlock;
    if (this.closed || !block || this.isBandBlock(block)) return false;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return false;
    const idx = this.blockIndex(block);
    const raw = caretOffsetIn(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return false;
    const offset = trimmedSplitOffset(block, raw ?? (block.textContent ?? "").length);
    const json = call(this.exports.DocxSessionBridge, fullId, offset);
    if (json === undefined) return false;
    const res = this.parseEdit(json);
    if (!res.success) return false;
    // A section break changes the section wrappers (and page view's page sizes), which only
    // the full render lays out; a page or column break is two paragraphs, which reconcile does.
    this.refreshAfter(block, idx + 1, false, sections);
    const created = res.created?.[0];
    if (created) this.options.onEdit?.({ anchorId: created.id, unid: created.unid });
    return true;
  }

  // ─── Pictures: selection, size, wrapping, position, alt text ─────────

  private pictureOverlay: PictureOverlay | null = null;
  private selectedPictureId: string | null = null;

  private overlay(): PictureOverlay {
    if (!this.pictureOverlay) {
      this.pictureOverlay = new PictureOverlay(this.container.ownerDocument, {
        resize: (wr, hr) => this.resizePictureBy(wr, hr),
        move: (dx, dy) => this.movePictureBy(dx, dy),
      });
    }
    return this.pictureOverlay;
  }

  /** Every image occurrence the engine knows, in document order. */
  private listImages(): ImageOccurrence[] {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.ListImages !== "function") return [];
    try {
      return JSON.parse(bridge.ListImages(this.handle, 63 /* ProjectionScopes.All */)) as ImageOccurrence[];
    } catch {
      return [];
    }
  }

  /** The rendered pictures of a block, outermost only (a vector frame's own parts are not). */
  private picturesIn(block: HTMLElement): HTMLElement[] {
    const own = Array.from(block.querySelectorAll<HTMLElement>(PICTURE_SELECTOR))
      .filter((p) => !p.parentElement?.closest(PICTURE_SELECTOR));
    // Page view lifts floating drawings out to the page box; it remembers where each stood.
    const lifted = Array.from(this.container.querySelectorAll<HTMLElement>("[data-docx-drawing-anchor]"))
      .filter((anchor) => { const home = liftedDrawingHomes.get(anchor); return !!home && block.contains(home.parent); })
      .flatMap((anchor) => Array.from(anchor.querySelectorAll<HTMLElement>(PICTURE_SELECTOR))
        .filter((p) => !p.parentElement?.closest(PICTURE_SELECTOR)));
    if (lifted.length === 0) return own;
    const doc = block.ownerDocument;
    const point = (p: HTMLElement): Range => {
      const r = doc.createRange();
      const home = this.pictureHome(p);
      if (home) r.setStart(home.parent, home.index); else r.setStartBefore(p);
      return r;
    };
    return [...own, ...lifted].sort((a, b) => point(a).compareBoundaryPoints(Range.START_TO_START, point(b)));
  }

  /** Where a picture page view lifted out of its paragraph stood in it, or null. */
  private pictureHome(picture: HTMLElement): { parent: Node; index: number } | null {
    for (let el: HTMLElement | null = picture; el && el !== this.container; el = el.parentElement) {
      const home = liftedDrawingHomes.get(el);
      if (home) return home.parent.isConnected && this.container.contains(home.parent) ? home : null;
    }
    return null;
  }

  /** A collapsed range just before (or after) a picture, at its place in its paragraph. */
  private rangeAtPicture(picture: HTMLElement, before: boolean): Range {
    const range = picture.ownerDocument.createRange();
    const home = this.pictureHome(picture);
    if (home) range.setStart(home.parent, Math.min(home.index, home.parent.childNodes.length));
    else if (before) range.setStartBefore(picture);
    else range.setStartAfter(picture);
    range.collapse(true);
    return range;
  }

  /** A picture's place in its block: its content offset (pictures take none) and its rank among
   *  the pictures at that offset, which is how the engine's occurrences line up with it. */
  private picturePlace(picture: HTMLElement, block: HTMLElement): { offset: number; rank: number } {
    const offsetOf = (p: HTMLElement): number => {
      const home = this.pictureHome(p);
      if (home) return contentOffsetOf(block, home.parent, home.index);
      const parent = p.parentNode!;
      return contentOffsetOf(block, parent, Array.prototype.indexOf.call(parent.childNodes, p));
    };
    const offset = offsetOf(picture);
    const same = this.picturesIn(block).filter((p) => offsetOf(p) === offset);
    return { offset, rank: Math.max(0, same.indexOf(picture)) };
  }

  private pictureAtPlace(block: HTMLElement, place: { offset: number; rank: number }): HTMLElement | null {
    const same = this.picturesIn(block).filter((p) => this.picturePlace(p, block).offset === place.offset);
    return same[place.rank] ?? null;
  }

  /** The engine's occurrence for a picture at `place` in the block whose anchor is `anchorId`. */
  private occurrenceAt(anchorId: string, place: { offset: number; rank: number }): ImageOccurrence | null {
    const candidates = this.listImages().filter((i) => i.anchorId === anchorId && i.span.start === place.offset);
    return candidates[place.rank] ?? null;
  }

  /** A click on a picture selects it (left or right button). True when it did. */
  private pictureMouseDown(event: MouseEvent): boolean {
    const target = event.target instanceof Element ? event.target : null;
    if (this.pictureOverlay?.owns(target)) return true;
    const picture = target?.closest<HTMLElement>(PICTURE_SELECTOR) ?? null;
    const block = picture ? this.editableBlockOf(this.pictureHome(picture)?.parent ?? picture) : null;
    if (!picture || !block || (event.button !== 0 && event.button !== 2)) {
      // A click elsewhere in the document drops the selection; one in the ribbon or a dialog keeps it.
      if (this.selectedPictureId && event.button === 0 && target && this.container.contains(target)) this.deselectPicture();
      return false;
    }
    if (event.button === 0) event.preventDefault();
    const selected = (this.selectedPictureId && this.pictureOverlay?.picture === picture)
      || this.selectPictureElement(picture, block);
    // A floating picture page view placed can be dragged somewhere else straight away.
    const shown = this.pictureOverlay?.picture;
    if (selected && event.button === 0 && shown && this.movablePicture(shown)) this.pictureOverlay!.startMove(event);
    return selected;
  }

  /** Where a floating picture in page view stands (its page box and the paragraph it is
   *  anchored in), when it can be moved by dragging; null otherwise (continuous view places
   *  floating pictures by CSS float, not by position). */
  private movablePicture(picture: HTMLElement): { page: HTMLElement; paragraph: HTMLElement } | null {
    const page = picture.closest<HTMLElement>("[data-page-number][data-section-index]");
    if (!page || !this.container.contains(page)) return null;
    const occurrence = this.selectedPictureId ? this.listImages().find((i) => i.id === this.selectedPictureId) : undefined;
    if (occurrence?.placement !== "floating" || !pictureInfoOf(occurrence).can.layout) return null;
    // Page view draws a top-and-bottom picture in its paragraph's flow, wherever its position says:
    // a drag would change the document without moving it on screen.
    const mode = occurrence.floatingLayout?.wrapMode;
    if (mode === "top_and_bottom" || mode === "unknown") return null;
    // A lifted picture is measured from the paragraph its hidden marker stands in.
    const homeParent = this.pictureHome(picture)?.parent;
    const at = homeParent ? (homeParent instanceof Element ? homeParent : homeParent.parentElement) : picture;
    const paragraph = at?.closest<HTMLElement>("p, h1, h2, h3, h4, h5, h6, [data-anchor]");
    return paragraph ? { page, paragraph } : null;
  }

  /**
   * Move the selected floating picture by a dragged distance: across from the page's edge, and
   * down from its own paragraph (so it still travels with its text), as Word keeps it. One undo step.
   */
  private movePictureBy(dxPixels: number, dyPixels: number): boolean {
    const picture = this.pictureOverlay?.picture;
    const id = this.selectedPictureId;
    const occurrence = id ? this.listImages().find((i) => i.id === id) : undefined;
    const where = picture ? this.movablePicture(picture) : null;
    if (!picture || !occurrence?.floatingLayout || !where) return false;
    const info = pictureInfoOf(occurrence);
    const rect = picture.getBoundingClientRect();
    const pixelsPerPoint = info.widthPoints && rect.width > 0 ? rect.width / info.widthPoints : 0;
    if (!(pixelsPerPoint > 0)) return false;
    const layout = draggedLayout(rect, where, writableLayout(occurrence.floatingLayout), pixelsPerPoint, dxPixels, dyPixels);
    return this.changePicture((bridge, imageId) => bridge.SetImageFloatingLayout?.(this.handle, imageId, JSON.stringify(layout)));
  }

  private selectPictureElement(picture: HTMLElement, block: HTMLElement): boolean {
    // Commit the block's typing first: the change that follows renders from the session.
    let place = this.picturePlace(picture, block);
    let fullId = this.anchorIdOf(block);
    if (!fullId) return false;
    const idx = this.blockIndex(block);
    const synced = this.syncBlock(block, fullId);
    if (!synced) return false;
    fullId = synced;
    if (!block.isConnected) {
      const fresh = this.blockForAnchorId(fullId) ?? this.editableList()[idx];
      if (!fresh) return false;
      block = fresh;
    }
    const occurrence = this.occurrenceAt(fullId, place);
    const element = picture.isConnected ? picture : this.pictureAtPlace(block, place);
    if (!occurrence || !element) return false;
    place = { ...place };
    this.showPictureSelection(occurrence, element, block);
    return true;
  }

  private showPictureSelection(occurrence: ImageOccurrence, picture: HTMLElement, block: HTMLElement): void {
    this.selectedPictureId = occurrence.id;
    this.activeBlock = block;
    const info = pictureInfoOf(occurrence);
    this.overlay().show(picture, info.can.size);
    this.overlay().follow();
    if (this.movablePicture(picture)) picture.style.cursor = "move";
    // The caret waits just after the picture, so typing goes on from there.
    if (document.activeElement !== block) block.focus({ preventScroll: true });
    const sel = window.getSelection();
    if (sel) {
      sel.removeAllRanges();
      sel.addRange(this.rangeAtPicture(picture, false));
    }
    this.options.onPictureChange?.(info);
  }

  /** Select the picture the engine calls `imageId` again, after a render replaced its element. */
  private reselectPicture(imageId: string): boolean {
    const occurrence = this.listImages().find((i) => i.id === imageId);
    const block = occurrence ? this.blockForAnchorId(occurrence.anchorId) : null;
    if (!occurrence || !block) { this.deselectPicture(); return false; }
    const rank = this.listImages()
      .filter((i) => i.anchorId === occurrence.anchorId && i.span.start === occurrence.span.start)
      .findIndex((i) => i.id === imageId);
    const picture = this.pictureAtPlace(block, { offset: occurrence.span.start, rank: Math.max(0, rank) });
    if (!picture) { this.deselectPicture(); return false; }
    this.showPictureSelection(occurrence, picture, block);
    return true;
  }

  private readonly onPictureKey = (ev: KeyboardEvent): void => {
    if (!this.selectedPictureId || this.closed) return;
    const picture = this.pictureOverlay?.picture;
    if (!picture?.isConnected) { this.deselectPicture(); return; }
    const active = document.activeElement;
    if (!active || !this.container.contains(active)) return;
    const caretBy = (before: boolean): void => {
      const sel = window.getSelection();
      if (!sel) return;
      sel.removeAllRanges();
      sel.addRange(this.rangeAtPicture(picture, before));
    };
    switch (ev.key) {
      case "Delete":
      case "Backspace":
        ev.preventDefault();
        ev.stopPropagation();
        this.removePicture();
        return;
      case "Escape":
        ev.preventDefault();
        this.deselectPicture();
        return;
      case "ArrowLeft":
      case "ArrowUp":
      case "ArrowRight":
      case "ArrowDown":
        ev.preventDefault();
        caretBy(ev.key === "ArrowLeft" || ev.key === "ArrowUp");
        this.deselectPicture();
        return;
      case "Shift": case "Control": case "Alt": case "Meta": case "ContextMenu":
        return;
      default:
        if (ev.ctrlKey || ev.metaKey || ev.altKey) return;
        this.deselectPicture();
    }
  };

  /** The selected picture, or null. */
  selectedPicture(): PictureInfo | null {
    if (!this.selectedPictureId) return null;
    const occurrence = this.listImages().find((i) => i.id === this.selectedPictureId);
    return occurrence ? pictureInfoOf(occurrence) : null;
  }

  /** Select the `index`th picture of the body (0 = the first), as a click on it does. */
  selectPicture(index = 0): boolean {
    this.assertOpen();
    let n = 0;
    for (const block of this.editableList()) {
      if (this.isBandBlock(block)) continue;
      for (const picture of this.picturesIn(block)) {
        if (n++ !== index) continue;
        return this.selectPictureElement(picture, block);
      }
    }
    return false;
  }

  /** Clear the picture selection (the caret stays where it is). */
  deselectPicture(): void {
    if (!this.selectedPictureId && !this.pictureOverlay?.picture) return;
    this.selectedPictureId = null;
    this.pictureOverlay?.hide();
    this.options.onPictureChange?.(null);
  }

  /** Run one engine change on the selected picture, re-render, and keep it selected. */
  private changePicture(
    call: (bridge: DocxEditorExports["DocxSessionBridge"], id: string, occurrence: ImageOccurrence) => string | undefined,
    keepSelected = true,
  ): boolean {
    if (this.closed) return false;
    const id = this.selectedPictureId;
    const occurrence = id ? this.listImages().find((i) => i.id === id) : undefined;
    if (!id || !occurrence) return false;
    const json = call(this.exports.DocxSessionBridge, id, occurrence);
    if (json === undefined) return false;
    const res = this.parseEdit(json);
    if (!res.success) return false;
    const block = this.blockForAnchorId(occurrence.anchorId);
    // Picture media and drawings are not in the block-render shell: only the full render shows them.
    // The selection is held quietly across it (no "deselected" for the ribbon to act on), then found again.
    this.selectedPictureId = null;
    this.remount(block ? this.blockIndex(block) : -1, false);
    if (keepSelected) this.reselectPicture(res.imageId ?? id);
    else this.deselectPicture();
    return true;
  }

  /**
   * Size the selected picture, in points. Give one side with `lockAspect` (the default) and the
   * other follows; give both to set both exactly.
   */
  setPictureSize(widthPoints?: number | null, heightPoints?: number | null, lockAspect = true): boolean {
    const w = widthPoints ?? undefined, h = heightPoints ?? undefined;
    if (w === undefined && h === undefined) return false;
    return this.changePicture((bridge, id) => bridge.SetImageDimensions?.(this.handle, id, JSON.stringify({
      ...(w !== undefined ? { widthPoints: w } : {}),
      ...(h !== undefined ? { heightPoints: h } : {}),
      preserveAspect: lockAspect && (w === undefined || h === undefined),
    })));
  }

  /** The picture's own size (Word's Reset Picture & Size, size only). */
  resetPictureSize(): boolean {
    const info = this.selectedPicture();
    if (!info?.originalWidthPoints || !info.originalHeightPoints) return false;
    return this.setPictureSize(info.originalWidthPoints, info.originalHeightPoints, false);
  }

  private resizePictureBy(widthRatio: number, heightRatio: number): void {
    const info = this.selectedPicture();
    if (!info?.widthPoints || !info.heightPoints) return;
    const round = (n: number): number => Math.round(n * 100) / 100;
    this.setPictureSize(round(info.widthPoints * widthRatio), round(info.heightPoints * heightRatio), false);
  }

  /** Word's Wrap Text for the selected picture. */
  setPictureWrap(wrap: PictureWrap): boolean {
    return this.changePicture((bridge, id, occurrence) => {
      if (wrap === "inline") {
        if (occurrence.placement === "inline") return JSON.stringify({ success: true, imageId: id });
        return bridge.SetImagePlacement?.(this.handle, id, "inline", null);
      }
      const floating = occurrence.placement === "floating";
      let base: FloatingImageLayout;
      if (floating && occurrence.floatingLayout) base = writableLayout(occurrence.floatingLayout);
      else {
        // Made to float: where it was (its paragraph, the column's edge), above the other floating
        // pictures, with Word's clearance at its sides.
        const highest = this.listImages().reduce((max, i) => Math.max(max, i.floatingLayout?.relativeHeight ?? 0), 251658240);
        base = {
          horizontalRelativeFrom: "column", horizontalOffsetEmu: 0, horizontalAlignment: null,
          verticalRelativeFrom: "paragraph", verticalOffsetEmu: 0, verticalAlignment: null,
          wrapSide: "both_sides", distanceTopEmu: 0, distanceBottomEmu: 0,
          distanceLeftEmu: FLOAT_SIDE_DISTANCE_EMU, distanceRightEmu: FLOAT_SIDE_DISTANCE_EMU,
          relativeHeight: Math.min(highest + 1, 0xfffffffe), locked: false, layoutInCell: true, allowOverlap: true,
        };
      }
      const mode = ({ square: "square", tight: "tight", through: "through", topAndBottom: "top_and_bottom",
        behind: "none", inFront: "none" } as const)[wrap];
      const layout: FloatingImageLayout = { ...base, wrapMode: mode, behindDocument: wrap === "behind" };
      if (layout.wrapSide === "unknown") layout.wrapSide = "both_sides";
      return floating
        ? bridge.SetImageFloatingLayout?.(this.handle, id, JSON.stringify(layout))
        : bridge.SetImagePlacement?.(this.handle, id, "floating", JSON.stringify(layout));
    });
  }

  /** Position and wrap a floating picture (the Layout tab of the picture dialog). */
  setPictureLayout(layout: FloatingImageLayout): boolean {
    return this.changePicture((bridge, id, occurrence) => occurrence.placement === "floating"
      ? bridge.SetImageFloatingLayout?.(this.handle, id, JSON.stringify(writableLayout(layout)))
      : bridge.SetImagePlacement?.(this.handle, id, "floating", JSON.stringify(writableLayout(layout))));
  }

  /** The selected picture's alt text (description) and title; null or "" clears one. */
  setPictureAltText(altText: string | null, title?: string | null): boolean {
    return this.changePicture((bridge, id, occurrence) => bridge.SetImageMetadata?.(this.handle, id,
      altText || null, title === undefined ? occurrence.title ?? null : title || null));
  }

  /** Put new picture bytes (base64) in place of the selected picture's, keeping its size and place. */
  replacePicture(imageBase64: string): boolean {
    return this.changePicture((bridge, id) => bridge.ReplaceImage?.(this.handle, id, imageBase64));
  }

  /** Read a picked file and put it in place of the selected picture. */
  async replacePictureFile(file: Blob): Promise<boolean> {
    const bytes = new Uint8Array(await file.arrayBuffer());
    let binary = "";
    for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
    return this.replacePicture(btoa(binary));
  }

  /** Delete the selected picture. */
  removePicture(): boolean {
    const id = this.selectedPictureId;
    const occurrence = id ? this.listImages().find((i) => i.id === id) : undefined;
    const ok = this.changePicture((bridge, imageId) => bridge.RemoveImage?.(this.handle, imageId), false);
    if (ok && occurrence) {
      const block = this.blockForAnchorId(occurrence.anchorId);
      if (block) {
        this.activeBlock = block;
        placeCaretAtOffset(block, occurrence.span.start);
      }
    }
    return ok;
  }

  /** Delete the Word horizontal line `line` in `el` (Backspace after it, Delete before it); the caret stays where
   *  it was, the line taking no offset in the text. Tracked as a deletion when Track Changes is on. */
  private removeHorizontalLine(el: HTMLElement, line: HTMLElement): boolean {
    if (this.closed) return false;
    const index = liveHorizontalLines(el).indexOf(line);
    const offset = caretOffsetIn(el) ?? 0;
    const fullId = this.anchorIdOf(el);
    if (index < 0 || !fullId) return false;
    // Commit the paragraph's typing first: the change renders from the session.
    const id = this.syncBlock(el, fullId);
    if (!id) return false;
    const json = this.exports.DocxSessionBridge.RemoveHorizontalLine?.(this.handle, id, index);
    if (json === undefined) return false;
    const res = this.parseEdit(json);
    if (!res.success) return false;
    const blockAt = this.blockIndex(el);
    // (the line is VML, which the block-render shell leaves out: only the full render draws the paragraph again)
    this.remount(blockAt, false);
    const block = this.blockForAnchorId(res.modified?.[0]?.id ?? id);
    if (block) {
      this.activeBlock = block;
      block.focus({ preventScroll: true });
      placeCaretAtOffset(block, offset);
    }
    return true;
  }

  // ─── Text boxes: the frame, moving and sizing, Shape Format ─────────

  private boxOverlay: PictureOverlay | null = null;
  /** The box the frame is on (its `[data-docx-textbox]` element), and the engine's id for it. */
  private boxElement: HTMLElement | null = null;
  private boxId: string | null = null;
  /** The box itself is selected (Esc, a click on its border), not the text in it. */
  private boxSelected = false;

  private textBoxOverlay(): PictureOverlay {
    if (!this.boxOverlay) {
      this.boxOverlay = new PictureOverlay(this.container.ownerDocument, {
        resize: (wr, hr) => this.resizeTextBoxBy(wr, hr),
        move: (dx, dy) => this.moveTextBoxBy(dx, dy),
        framePress: (ev) => this.textBoxFramePress(ev),
      });
    }
    return this.boxOverlay;
  }

  /** Every DrawingML text box the engine knows, in document order. */
  private listTextBoxes(): TextBoxOccurrence[] {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.ListTextBoxes !== "function") return [];
    try {
      return JSON.parse(bridge.ListTextBoxes(this.handle)) as TextBoxOccurrence[];
    } catch {
      return [];
    }
  }

  /** The engine's text box for a rendered one, found by its first paragraph. */
  private textBoxOccurrenceOf(box: HTMLElement): TextBoxOccurrence | null {
    const first = box.querySelector<HTMLElement>("[data-anchor]");
    const id = first && textBoxOf(first) === box ? this.anchorIdOf(first) : undefined;
    if (!id) return null;
    return this.listTextBoxes().find((b) => b.firstParagraphAnchorId === id) ?? null;
  }

  /** The rendered box the engine calls `id`, or null. */
  private textBoxElementFor(id: string): HTMLElement | null {
    const occurrence = this.listTextBoxes().find((b) => b.id === id);
    const first = occurrence?.firstParagraphAnchorId ? this.blockForAnchorId(occurrence.firstParagraphAnchorId) : null;
    return first ? textBoxOf(first) : null;
  }

  /** The paragraph a box is anchored in (page view lifts the box out of it). */
  private textBoxHost(box: HTMLElement): HTMLElement | null {
    const home = this.pictureHome(box)?.parent ?? box.parentElement;
    return home ? this.editableBlockOf(home) : null;
  }

  /** The caret moved: the frame goes round the box it is in, and away when it leaves (unless the box
   *  itself is selected, when the caret waits in the box's paragraph). */
  private followTextBox(block: HTMLElement | null): void {
    if (!block) return;
    const box = textBoxOf(block);
    if (box) {
      if (box !== this.boxElement || this.boxSelected || !this.boxOverlay?.picture) this.showTextBox(box, false);
      else this.boxOverlay.place();
      return;
    }
    if (!this.boxSelected) this.hideTextBox();
  }

  /** After a render replaced the box's element: the frame goes round the new one, or away. */
  private refollowTextBox(): void {
    const id = this.boxId;
    const box = id ? this.textBoxElementFor(id) : null;
    if (!box) { this.hideTextBox(); return; }
    if (this.boxSelected) this.selectTextBoxElement(box);
    else this.showTextBox(box, false);
  }

  private showTextBox(box: HTMLElement, selected: boolean): void {
    const occurrence = this.textBoxOccurrenceOf(box);
    if (!occurrence) { this.hideTextBox(); return; }
    this.boxElement = box;
    this.boxId = occurrence.id;
    this.boxSelected = selected;
    const overlay = this.textBoxOverlay();
    overlay.show(box, occurrence.canMutate, { frame: true, editing: !selected, keepShape: false });
    overlay.follow();
    this.options.onTextBoxChange?.(textBoxInfoOf(occurrence, selected, this.drawnHeight(box, occurrence)));
  }

  /** A box's height as drawn, in points (a box that fits its text is as tall as its text). */
  private drawnHeight(box: HTMLElement, occurrence: TextBoxOccurrence): number | null {
    const rect = box.getBoundingClientRect();
    if (!occurrence.widthPoints || rect.width <= 0) return null;
    return Math.round((rect.height * occurrence.widthPoints) / rect.width * 100) / 100;
  }

  private hideTextBox(): void {
    const had = !!this.boxElement;
    this.boxElement = null;
    this.boxId = null;
    this.boxSelected = false;
    this.boxOverlay?.hide();
    if (had) this.options.onTextBoxChange?.(null);
  }

  /** Select the box itself, as Esc in its text or a click on its border does in Word: the caret waits
   *  at the box's place in its paragraph, where Delete deletes the box. */
  private selectTextBoxElement(box: HTMLElement): boolean {
    // Commit the box's typing first: what follows renders from the session.
    const active = this.activeBlock;
    if (active?.isConnected && textBoxOf(active) === box) {
      const id = this.anchorIdOf(active);
      if (id && !this.syncBlock(active, id)) return false;
      if (!box.isConnected) {
        const again = this.boxId ? this.textBoxElementFor(this.boxId) : null;
        if (!again) return false;
        box = again;
      }
    }
    const host = this.textBoxHost(box);
    if (!host) return false;
    this.activeBlock = host;
    if (document.activeElement !== host) host.focus({ preventScroll: true });
    const sel = window.getSelection();
    if (sel) {
      sel.removeAllRanges();
      sel.addRange(this.rangeAtPicture(box, false));
    }
    this.showTextBox(box, true);
    return this.boxSelected;
  }

  /** A press on the box's border selects the box; in page view a drag from there moves it. */
  private textBoxFramePress(event: MouseEvent): void {
    const box = this.boxElement;
    if (!box || this.closed) return;
    if (!this.boxSelected && !this.selectTextBoxElement(box)) return;
    const shown = this.boxOverlay?.picture;
    if (event.button === 0 && shown && this.movableTextBox(shown)) this.boxOverlay!.startMove(event);
  }

  /** A click in the document while a box is selected drops the selection (a click in the box's text
   *  puts the frame back round it, dashed). True when the click was on the frame. */
  private textBoxMouseDown(event: MouseEvent): boolean {
    const target = event.target instanceof Element ? event.target : null;
    if (this.boxOverlay?.owns(target)) return true;
    if (this.boxSelected && target && this.container.contains(target)) this.hideTextBox();
    return false;
  }

  private readonly onTextBoxKey = (ev: KeyboardEvent): void => {
    if (this.closed || !this.boxElement) return;
    const box = this.boxElement;
    if (!box.isConnected) { this.hideTextBox(); return; }
    const active = document.activeElement;
    if (!active || !this.container.contains(active)) return;
    if (!this.boxSelected) {
      // Esc in a box's text selects the box.
      if (ev.key === "Escape" && !ev.ctrlKey && !ev.altKey && !ev.metaKey && textBoxOf(active as HTMLElement) === box) {
        ev.preventDefault();
        ev.stopPropagation();
        this.selectTextBoxElement(box);
      }
      return;
    }
    switch (ev.key) {
      case "Delete":
      case "Backspace":
        ev.preventDefault();
        ev.stopPropagation();
        this.removeTextBox();
        return;
      case "Escape":
        ev.preventDefault();
        this.hideTextBox();
        return;
      case "Enter": {
        // Enter on a selected box goes into its text, at the end.
        ev.preventDefault();
        ev.stopPropagation();
        const paragraphs = Array.from(box.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
          .filter((p) => textBoxOf(p) === box);
        const last = paragraphs[paragraphs.length - 1];
        if (!last) return;
        this.boxSelected = false;
        this.activeBlock = last;
        last.focus({ preventScroll: true });
        placeCaretAtOffset(last, (last.textContent ?? "").length);
        return;
      }
      case "Shift": case "Control": case "Alt": case "Meta": case "ContextMenu":
        return;
      default:
        if (ev.ctrlKey || ev.metaKey || ev.altKey) return;
        // Arrows and typing go on in the paragraph, from the box's place.
        this.hideTextBox();
    }
  };

  /** Where a floating box in page view stands (its page box and the paragraph it is anchored in), when
   *  it can be moved by dragging; null otherwise (continuous view places floating boxes by CSS float). */
  private movableTextBox(box: HTMLElement): { page: HTMLElement; paragraph: HTMLElement } | null {
    const page = box.closest<HTMLElement>("[data-page-number][data-section-index]");
    if (!page || !this.container.contains(page)) return null;
    const occurrence = this.boxId ? this.listTextBoxes().find((b) => b.id === this.boxId) : undefined;
    if (!occurrence || !textBoxInfoOf(occurrence, true, null).can.layout) return null;
    const mode = occurrence.floatingLayout?.wrapMode;
    if (mode === "top_and_bottom" || mode === "unknown") return null;
    const homeParent = this.pictureHome(box)?.parent;
    const at = homeParent ? (homeParent instanceof Element ? homeParent : homeParent.parentElement) : box.parentElement;
    const paragraph = at?.closest<HTMLElement>("p, h1, h2, h3, h4, h5, h6, [data-anchor]");
    return paragraph ? { page, paragraph } : null;
  }

  private moveTextBoxBy(dxPixels: number, dyPixels: number): boolean {
    const box = this.boxOverlay?.picture;
    const occurrence = this.boxId ? this.listTextBoxes().find((b) => b.id === this.boxId) : undefined;
    const where = box ? this.movableTextBox(box) : null;
    if (!box || !occurrence?.floatingLayout || !occurrence.widthPoints || !where) return false;
    const rect = box.getBoundingClientRect();
    const pixelsPerPoint = rect.width > 0 ? rect.width / occurrence.widthPoints : 0;
    if (!(pixelsPerPoint > 0)) return false;
    return this.setTextBoxFormat({
      floatingLayout: draggedLayout(rect, where, writableLayout(occurrence.floatingLayout), pixelsPerPoint, dxPixels, dyPixels),
    });
  }

  /** A handle let go: the width follows a side or corner; a new height stops the box fitting its text. */
  private resizeTextBoxBy(widthRatio: number, heightRatio: number): void {
    const box = this.boxOverlay?.picture;
    const occurrence = this.boxId ? this.listTextBoxes().find((b) => b.id === this.boxId) : undefined;
    if (!box || !occurrence?.widthPoints) return;
    const round = (n: number): number => Math.round(n * 100) / 100;
    const format: TextBoxFormat = {};
    if (Math.abs(widthRatio - 1) >= 0.002) format.widthPoints = round(occurrence.widthPoints * widthRatio);
    if (Math.abs(heightRatio - 1) >= 0.002) {
      const height = this.drawnHeight(box, occurrence) ?? occurrence.heightPoints;
      if (height) {
        format.heightPoints = round(height * heightRatio);
        format.autoFit = false;
      }
    }
    if (Object.keys(format).length > 0) this.setTextBoxFormat(format);
  }

  /** Run one engine change on the box the caret is in (or the selected one), re-render, and keep the box selected. */
  private changeTextBox(
    call: (bridge: DocxEditorExports["DocxSessionBridge"], id: string, occurrence: TextBoxOccurrence) => string | undefined,
    keepSelected = true,
  ): boolean {
    if (this.closed || !this.boxId || !this.boxElement) return false;
    // Commit the box's typing first: the change renders from the session.
    const active = this.activeBlock;
    if (active?.isConnected && textBoxOf(active) === this.boxElement) {
      const id = this.anchorIdOf(active);
      if (id && !this.syncBlock(active, id)) return false;
    }
    const id = this.boxId;
    const occurrence = this.listTextBoxes().find((b) => b.id === id);
    if (!occurrence) return false;
    const json = call(this.exports.DocxSessionBridge, id, occurrence);
    if (json === undefined) return false;
    const res = this.parseEdit(json);
    if (!res.success) return false;
    const host = this.blockForAnchorId(occurrence.anchorId);
    // Drawings are not in the block-render shell: only the full render shows them. The frame is held
    // quietly across it, then put round the box again.
    this.boxElement = null;
    this.boxOverlay?.hide();
    this.remount(host ? this.blockIndex(host) : -1, false);
    const box = keepSelected ? this.textBoxElementFor(id) : null;
    if (box) this.selectTextBoxElement(box);
    else {
      this.boxId = null;
      this.boxSelected = false;
      this.options.onTextBoxChange?.(null);
    }
    return true;
  }

  /** The text box the caret is in, or the selected one; null when there is none. */
  selectedTextBox(): TextBoxInfo | null {
    const box = this.boxElement;
    if (!box?.isConnected) return null;
    const occurrence = this.boxId ? this.listTextBoxes().find((b) => b.id === this.boxId) : undefined;
    return occurrence ? textBoxInfoOf(occurrence, this.boxSelected, this.drawnHeight(box, occurrence)) : null;
  }

  /** Select the text box the caret is in, as Esc does there; or, given `index`, the body's `index`th box. */
  selectTextBox(index?: number): boolean {
    this.assertOpen();
    if (index === undefined) {
      const box = this.boxElement ?? (this.activeBlock ? textBoxOf(this.activeBlock) : null);
      return !!box && this.selectTextBoxElement(box);
    }
    const boxes = Array.from(this.editRoot.querySelectorAll<HTMLElement>(TEXT_BOX_SELECTOR))
      .filter((b) => !b.closest("[data-hf-band]") && this.textBoxOccurrenceOf(b));
    const box = boxes[index];
    return !!box && this.selectTextBoxElement(box);
  }

  /** Drop the text box selection (the caret stays where it is). */
  deselectTextBox(): void {
    if (this.boxSelected) this.hideTextBox();
  }

  /** Word's Shape Format tab on the text box the caret is in, or the selected one. One undo step. */
  setTextBoxFormat(format: TextBoxFormat): boolean {
    return this.changeTextBox((bridge, id) => bridge.SetTextBoxFormat?.(this.handle, id, JSON.stringify(format)));
  }

  /** Word's Wrap Text for a floating text box (an inline box stays inline). */
  setTextBoxWrap(wrap: PictureWrap): boolean {
    if (wrap === "inline") return false;
    return this.changeTextBox((bridge, id, occurrence) => {
      if (occurrence.placement !== "floating" || !occurrence.floatingLayout) return undefined;
      const mode = ({ square: "square", tight: "tight", through: "through", topAndBottom: "top_and_bottom",
        behind: "none", inFront: "none" } as const)[wrap];
      const layout: FloatingImageLayout = { ...writableLayout(occurrence.floatingLayout), wrapMode: mode, behindDocument: wrap === "behind" };
      if (layout.wrapSide === "unknown") layout.wrapSide = "both_sides";
      return bridge.SetTextBoxFormat?.(this.handle, id, JSON.stringify({ floatingLayout: layout }));
    });
  }

  /** Delete the text box the caret is in, or the selected one, with its text. */
  removeTextBox(): boolean {
    const id = this.boxId;
    const occurrence = id ? this.listTextBoxes().find((b) => b.id === id) : undefined;
    const ok = this.changeTextBox((bridge, boxId) => bridge.RemoveTextBox?.(this.handle, boxId), false);
    if (ok && occurrence) {
      const block = this.blockForAnchorId(occurrence.anchorId);
      if (block) {
        this.activeBlock = block;
        block.focus({ preventScroll: true });
        placeCaretAtOffset(block, occurrence.span.start);
      }
    }
    return ok;
  }

  /** Read a picked file and insert it as an inline image. */
  async insertImageFile(file: Blob, options: ImageInsertOptions = {}): Promise<boolean> {
    const bytes = new Uint8Array(await file.arrayBuffer());
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
    }
    return this.insertImage(btoa(binary), options);
  }

  /** Insert a table of contents (a real TOC field) before the active block. */
  insertTableOfContents(options: TableOfContentsOptions = {}): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.InsertTableOfContents !== "function") return false;
    return this.insertReferenceTable((id) => bridge.InsertTableOfContents!(this.handle, id, "before", JSON.stringify(options)));
  }

  /** Insert a table of figures (Word's References > Insert Table of Figures) before the active
   *  block, filled with the label's captions at once. */
  insertTableOfFigures(options: TableOfFiguresOptions = {}): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.InsertTableOfFigures !== "function") return false;
    return this.insertReferenceTable((id) => bridge.InsertTableOfFigures!(this.handle, id, "before", JSON.stringify(options)));
  }

  /** Word's Insert Table of Authorities before the active block, filled at once (Word's dialog writes
   *  `{ categoryHeading: true, passim: true }`); `category: "all"` writes one table for each category
   *  the document has marked citations of. */
  insertTableOfAuthorities(options: TableOfAuthoritiesOptions = {}): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.InsertTableOfAuthorities !== "function") return false;
    return this.insertReferenceTable((id) => bridge.InsertTableOfAuthorities!(this.handle, id, "before", JSON.stringify(options)));
  }

  /** The authorities the document has marked, sorted as a table sorts them (see
   *  {@link DocxSession.listCitations}): Mark Citation's list of short citations. */
  citations(): CitationInfo[] {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.ListCitations !== "function") return [];
    try {
      return JSON.parse(bridge.ListCitations(this.handle)) as CitationInfo[];
    } catch {
      return [];
    }
  }

  /**
   * Word's Mark Citation: a `TA` field right after the text `at` selects (the selection the dialog
   * was opened on; else the selection now; one paragraph), the long citation that text with its
   * formatting unless `options` gives it. The mark shows nothing; the selection stays. One undo
   * step; `code` says why the engine refused (changes are tracked, a selection across paragraphs).
   */
  markCitation(options: CitationOptions, at?: DocumentRange | null): { ok: boolean; code?: string } {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.MarkCitation !== "function") return { ok: false };
    const where = at ?? this.selectionDocumentRange();
    if (!where) return { ok: false, code: "no_selection" };
    const res = this.parseEdit(bridge.MarkCitation(this.handle, where.startAnchorId, where.startOffset,
      where.endAnchorId, where.endOffset, JSON.stringify(options)), { expectRejection: true });
    if (!res.success) return { ok: false, code: res.error?.code };
    this.reconcile();
    const id = res.modified?.find((m) => unidOfAnchor(m.id) === unidOfAnchor(where.startAnchorId))?.id ?? where.startAnchorId;
    this.placeCaretAt({ ...where, startAnchorId: id, endAnchorId: id });
    return { ok: true };
  }

  /**
   * Word's Mark All: every citation of the authority not yet marked, in the body and the notes, is
   * marked (see {@link DocxSession.markAllCitations}). `marked`: how many marks it added. One undo
   * step; none when nothing was left to mark.
   */
  markAllCitations(options: CitationOptions): { ok: boolean; code?: string; marked: number } {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.MarkAllCitations !== "function") return { ok: false, marked: 0 };
    const keep = this.selectionDocumentRange();
    const count = () => this.citations().find((c) => c.shortCitation === options.shortCitation.trim().replace(/\s+/g, " "))?.marks ?? 0;
    const before = count();
    const res = this.parseEdit(bridge.MarkAllCitations(this.handle, JSON.stringify(options)), { expectRejection: true });
    if (!res.success) return { ok: false, code: res.error?.code, marked: 0 };
    const marked = count() - before;
    if (marked === 0) return { ok: true, marked };
    this.reconcile();
    if (keep) this.placeCaretAt(keep);
    return { ok: true, marked };
  }

  /** Every citation mark, where it is and what it names (see {@link DocxSession.listCitationMarks}). */
  citationMarks(): CitationMarkInfo[] {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.ListCitationMarks !== "function") return [];
    try {
      return JSON.parse(bridge.ListCitationMarks(this.handle)) as CitationMarkInfo[];
    } catch {
      return [];
    }
  }

  /**
   * Go to the next citation mark after the selection (of the authority `shortCitation`; any, when absent), from the
   * top again after the last: the citation it follows selected (its long or short citation, as the text before it
   * reads), else the caret put right after it. False when there is no such mark in a shown paragraph.
   */
  goToCitationMark(shortCitation?: string | null): boolean {
    if (this.closed) return false;
    const marks = this.citationMarks().filter((m) => m.anchorId && (!shortCitation || m.shortCitation === shortCitation))
      .map((m) => ({ mark: m, block: this.blockOfAnchor(m.anchorId!) }))
      .filter((m): m is { mark: CitationMarkInfo; block: HTMLElement } => !!m.block);
    if (marks.length === 0) return false;
    // (the paragraphs' order on screen: the notes after the body)
    marks.sort((a, b) => a.block === b.block ? a.mark.offset - b.mark.offset
      : a.block.compareDocumentPosition(b.block) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1);
    const at = this.selectionDocumentRange();
    const here = at ? this.blockOfAnchor(at.endAnchorId) : null;
    const next = (here && marks.find((m) => m.block === here ? m.mark.offset > at!.endOffset
      : !!(here.compareDocumentPosition(m.block) & Node.DOCUMENT_POSITION_FOLLOWING))) || marks[0];
    const { mark } = next;
    const text = this.sessionTextOf(mark.anchorId!) ?? "";
    const before = text.slice(0, mark.offset);
    const cited = [mark.longCitation, mark.shortCitation].find((c) => c && before.endsWith(c));
    const start = cited ? mark.offset - cited.length : mark.offset;
    return this.placeCaretAt({ startAnchorId: mark.anchorId!, startOffset: start, endAnchorId: mark.anchorId!, endOffset: mark.offset });
  }

  /**
   * Take out the citation marks in the selected text (`at`: the selection a dialog was opened on), a mark right
   * after it included; with a caret, the mark right there. `removed`: how many. One undo step; `code` says why the
   * engine refused (changes are tracked).
   */
  unmarkCitations(at?: DocumentRange | null): { ok: boolean; code?: string; removed: number } {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.RemoveCitationMarks !== "function") return { ok: false, removed: 0 };
    const where = at ?? this.selectionDocumentRange();
    if (!where) return { ok: false, code: "no_selection", removed: 0 };
    const before = this.citationMarks().length;
    const res = this.parseEdit(bridge.RemoveCitationMarks(this.handle, where.startAnchorId, where.startOffset,
      where.endAnchorId, where.endOffset), { expectRejection: true });
    if (!res.success) return { ok: false, code: res.error?.code, removed: 0 };
    const removed = before - this.citationMarks().length;
    if (removed > 0) {
      this.reconcile();
      this.placeCaretAt(where);
    }
    return { ok: true, removed };
  }

  /** Take out every mark of the authority `shortCitation` names: its entry leaves the table at the next update.
   *  `removed`: how many. One undo step. */
  removeCitation(shortCitation: string): { ok: boolean; code?: string; removed: number } {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.RemoveCitation !== "function") return { ok: false, removed: 0 };
    const keep = this.selectionDocumentRange();
    const before = this.citationMarks().length;
    const res = this.parseEdit(bridge.RemoveCitation(this.handle, shortCitation), { expectRejection: true });
    if (!res.success) return { ok: false, code: res.error?.code, removed: 0 };
    const removed = before - this.citationMarks().length;
    if (removed > 0) {
      this.reconcile();
      if (keep) this.placeCaretAt(keep);
    }
    return { ok: true, removed };
  }

  /**
   * Word's Next Citation (the Mark Citation dialog): select the next text after the selection that
   * citations use ("v.", "In re", "Id.", "§", "U.S.C."…), from the start again after the last one.
   * False when the document has none.
   */
  nextCitation(): boolean {
    if (this.closed) return false;
    const matches = this.find(CITATION_TERMS, { regex: true });
    if (matches.length === 0) return false;
    const at = this.selectionDocumentRange();
    const block = at ? this.blockOfAnchor(at.endAnchorId) : null;
    const next = (block && matches.find((m) => m.block === block ? m.start >= at!.endOffset
      : !!(block.compareDocumentPosition(m.block) & Node.DOCUMENT_POSITION_FOLLOWING))) || matches[0];
    this.selectMatch(next);
    return true;
  }

  /** The body's captions, in document order (see {@link DocxSession.listCaptions}). */
  captions(): CaptionInfo[] {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.ListCaptions !== "function") return [];
    try {
      return JSON.parse(bridge.ListCaptions(this.handle)) as CaptionInfo[];
    } catch {
      return [];
    }
  }

  /** What Insert Caption would caption: the caret's table, else the caret's paragraph (one holding
   *  a picture among them); null outside the body. */
  captionTarget(): { kind: "table" | "paragraph"; element: HTMLElement } | null {
    const block = this.activeBlock;
    if (this.closed || !block || this.isBandBlock(block) || block.closest(".footnotes, .endnotes")) return null;
    const anchor = this.anchorIdOf(block);
    if (!anchor || !anchor.includes(":body:")) return null;
    // (the outermost table: a caption goes beside the whole of it)
    let table: HTMLElement | null = block.closest<HTMLElement>("table");
    for (let outer = table?.parentElement?.closest<HTMLElement>("table"); outer; outer = outer.parentElement?.closest<HTMLElement>("table") ?? null)
      table = outer;
    if (table && this.anchorIdOf(table)) return { kind: "table", element: table };
    return { kind: "paragraph", element: block };
  }

  /** The number a new caption of `label` (as shown: spaces, not underscores) would take at the
   *  caret: one more than the captions of that label before the captioned item (below it: through it). */
  nextCaptionNumber(label: string, position: "above" | "below"): number {
    const target = this.captionTarget();
    const id = label.trim().replace(/ /g, "_").toLowerCase();
    let n = 1;
    for (const caption of this.captions()) {
      if (caption.label.toLowerCase() !== id) continue;
      const unid = unidOfAnchor(caption.anchorId);
      const el = unid ? this.editRoot.querySelector<HTMLElement>(`[data-anchor="${CSS.escape(unid)}"]`) : null;
      if (!target || !el) continue;
      const order = target.element.compareDocumentPosition(el);
      if (order & Node.DOCUMENT_POSITION_PRECEDING || (position === "below" && order & Node.DOCUMENT_POSITION_CONTAINED_BY)) n++;
    }
    return n;
  }

  /** Word's Insert Caption on {@link captionTarget}: one undo step; false when the engine refused
   *  (changes are tracked) or there is nothing to caption. */
  insertCaption(options: CaptionOptions = {}): boolean {
    const bridge = this.exports.DocxSessionBridge;
    const target = this.captionTarget();
    const block = this.activeBlock;
    if (!target || !block || typeof bridge.InsertCaption !== "function") return false;
    this.commitActiveTyping();
    let id = this.anchorIdOf(target.element);
    if (!id) return false;
    if (target.kind === "paragraph") id = this.syncBlock(block, id);
    if (!id) return false;
    const idx = this.blockIndex(block);
    const res = this.parseEdit(bridge.InsertCaption(this.handle, id, JSON.stringify(options)), { expectRejection: true });
    if (!res.success) return false;
    this.refreshAfter(block, idx, false, /* forceRemount */ true);
    // (the caret goes to the end of the new caption, where Word leaves it)
    const created = res.created?.[0]?.id;
    const unid = created ? unidOfAnchor(created) : null;
    const caption = unid ? this.editRoot.querySelector<HTMLElement>(`[data-anchor="${CSS.escape(unid)}"]`) : null;
    if (caption) { this.activeBlock = caption; placeCaretAtOffset(caption, blockContentText(caption).length); }
    return true;
  }

  /** Insert a reference table (contents, figures) before the active block with `insert`, and fill it
   *  in the same undo step, as Word does. */
  private insertReferenceTable(insert: (anchorId: string) => string): boolean {
    const block = this.activeBlock;
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !block) return false;
    if (this.isBandBlock(block) || block.closest("table, .footnotes, .endnotes")) return false;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return false;
    const idx = this.blockIndex(block);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return false;
    // (Word fills a new table at once: the insert and its first update are one undo step)
    const tx = typeof bridge.BeginTransaction === "function" && typeof bridge.UpdateFields === "function"
      ? bridge.BeginTransaction(this.handle) : 0;
    const res = this.parseEdit(insert(fullId));
    if (res.success && tx) {
      const filled: UpdateFieldsOptions = { tablesOfContentsOnly: true, pages: this.pageMap(true) };
      this.parseEdit(bridge.UpdateFields!(this.handle, JSON.stringify(filled)));
    }
    if (tx) {
      if (res.success) bridge.CommitTransaction!(tx);
      else bridge.RollbackTransaction?.(tx);
    }
    if (!res.success) return false;
    this.refreshAfter(block, idx, false, /* forceRemount */ true);
    return true;
  }

  // ─── Fields: Word's Update Field (F9), Update Table ───────────────────────

  /**
   * The page each body paragraph is on (its unid to the page number shown): read off the page
   * view's boxes, or - in continuous view, or with `fromSession` when the view does not show the
   * session's latest state yet, or with a `layout` - from a pagination of the document laid out off screen.
   * A paragraph split across pages also gives each later page's part as `"<unid>@<offset>"`, the text
   * before it (see {@link UpdateFieldsOptions.pages}).
   */
  pageMap(fromSession = false, layout?: PageMapLayout): Record<string, string> {
    const pages: Record<string, string> = {};
    const read = (root: ParentNode) => {
      // (a paragraph that runs on to another page: each later page's part, keyed "<unid>@<offset>" by the text
      // before it, gives the page of a table of authorities' citation there)
      // (the paginator leaves the editor's data-anchor on one piece of a paragraph; every piece keeps the source's
      // anchor id and its index among them)
      const parts = new Map<string, { el: HTMLElement; page: string }[]>();
      const unids = new Map<string, string>();
      for (const box of Array.from(root.querySelectorAll<HTMLElement>(".page-box:not([data-section-filler])"))) {
        const page = box.dataset.displayedPageNumber ?? box.dataset.pageNumber;
        if (!page) continue;
        for (const el of Array.from(box.querySelectorAll<HTMLElement>("[data-anchor], [data-source-anchor-id][data-fragment-index]"))) {
          const unid = el.getAttribute("data-anchor");
          if (unid && !(unid in pages)) pages[unid] = page;
          const source = el.dataset.sourceAnchorId;
          // (only the body's and the notes' paragraphs run on: a header's repeats on every page, a comment is no page's)
          if (!source || el.dataset.fragmentIndex === undefined || source.startsWith("cmt:")
            || /^(hdr|ftr|cmt)/.test(source.split(":")[1] ?? "")) continue;
          if (unid) unids.set(source, unid);
          const list = parts.get(source);
          if (list) list.push({ el, page });
          else parts.set(source, [{ el, page }]);
        }
      }
      // (the text before each piece of a paragraph in pieces)
      const textBefore = new Map<HTMLElement, number>();
      for (const [source, list] of parts) {
        if (list.length < 2) continue;
        const unid = unids.get(source) ?? source.slice(source.lastIndexOf(":") + 1);
        list.sort((a, b) => Number(a.el.dataset.fragmentIndex) - Number(b.el.dataset.fragmentIndex));
        let start = 0;
        for (let i = 0; i < list.length; i++) {
          if (i > 0 && start > 0) pages[`${unid}@${start}`] = list[i].page;
          textBefore.set(list[i].el, start);
          start += blockContentText(list[i].el).length;
        }
      }
      // A paragraph that runs on in place: the first text on each later page.
      for (const el of Array.from(root.querySelectorAll<HTMLElement>(`[${PAGE_SPLIT_ATTRIBUTE}][data-anchor]`))) {
        for (const rest of pageSplitRests(el)) {
          const box = rest.closest<HTMLElement>(".page-box"), at = pageSplitStart(el, rest);
          const page = box?.dataset.displayedPageNumber ?? box?.dataset.pageNumber;
          const offset = at ? (textBefore.get(el) ?? 0) + contentOffsetOf(el, at.node, at.offset) : 0;
          if (page && offset > 0) pages[`${el.getAttribute("data-anchor")}@${offset}`] = page;
        }
      }
    };
    if (this.options.paginated && !fromSession && !layout) {
      read(this.editRoot);
      return pages;
    }
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.RenderEditorHtml !== "function" || typeof document === "undefined") return pages;
    const split = layout?.splitParagraphs === true;
    const html = bridge.RenderEditorHtml(this.handle, JSON.stringify({ ...JSON.parse(this.editorRenderProfile()), paginated: true, scale: 1,
      ...(layout?.trackedChanges !== undefined ? { renderTrackedChanges: layout.trackedChanges } : {}) }));
    const host = document.createElement("div");
    host.setAttribute("aria-hidden", "true");
    host.style.cssText = "position:absolute;left:-100000px;top:0;visibility:hidden;pointer-events:none;";
    document.body.appendChild(host);
    try {
      // (split, as the print's export lays the pages out: paragraphs run on, baselines on Word's)
      paginateHtml(html, host, {
        scale: 1,
        cssPrefix: "page-",
        fragmentParagraphs: split,
        splitParagraphsInPlace: !split && this.options.splitParagraphs,
        commentColumnPlacement: "margin",
        alignBaselinesToWord: split,
      });
      host.querySelector("#pagination-staging, .page-staging")?.remove();
      read(host);
    } catch {
      /* no layout: the fields keep the pages they have */
    } finally {
      host.remove();
    }
    return pages;
  }

  /**
   * Word's Update Field: `selection` - the fields in the selection's paragraphs (F9; a selection
   * of the whole document is `all`); `all` - every field (Ctrl+A, F9; afterwards the document no
   * longer asks Word to update its fields on open); `tables` - the tables of contents (Update
   * Table). Page numbers come from {@link pageMap}: the page view's, or with `layout` those of the
   * pages laid out so (a print's, paragraphs split as Word splits them). One undo step; false when
   * the engine refused (changes are tracked) or cannot.
   */
  updateFields(scope: "selection" | "all" | "tables" = "selection", at?: DocumentRange | null, layout?: PageMapLayout): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.UpdateFields !== "function") return false;
    let range: DocumentRange | null = null;
    if (scope === "selection") {
      range = at ?? this.selectionDocumentRange();
      // (the whole document selected: Word's Ctrl+A, F9)
      const body = this.storyBlocks(this.editRoot.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]') ?? this.editRoot)
        .filter((b) => !this.isBandBlock(b));
      const firstId = body[0] ? this.anchorIdOf(body[0]) : null;
      const lastBlock = body[body.length - 1];
      const lastId = lastBlock ? this.anchorIdOf(lastBlock) : null;
      if (range && firstId && lastId && range.startAnchorId === firstId && range.startOffset === 0
        && range.endAnchorId === lastId && range.endOffset >= blockContentText(lastBlock).trimEnd().length) range = null;
      if (range && !range.startAnchorId.includes(":body:")) return false;
    }
    const keep = this.selectionDocumentRange();
    this.commitActiveTyping();
    const options: UpdateFieldsOptions = { pages: this.pageMap(false, layout) };
    if (scope === "tables") options.tablesOfContentsOnly = true;
    if (range) options.range = range;
    const before = bridge.GetVersion?.(this.handle) ?? null;
    const res = this.parseEdit(bridge.UpdateFields(this.handle, JSON.stringify(options)), { expectRejection: true });
    if (!res.success) return false;
    // (nothing changed - no field to update, or each one already shows what it would: the engine took no undo step,
    // so the version stands, and the view already shows the document; no second layout of a long one before a print)
    if (before !== null && bridge.GetVersion?.(this.handle) === before) return true;
    this.remount();
    if (keep && !this.placeCaretAt(keep)) {
      const first = this.editRoot.querySelector<HTMLElement>('[data-anchor][contenteditable="true"]');
      if (first) { this.activeBlock = first; placeCaretAtOffset(first, 0); }
    }
    return true;
  }

  // ─── Table group (extended) ──────────────────────────────────────────

  /** Merge the active cell with `rowSpan`×`colSpan` neighbours (down and right). */
  mergeCells(rowSpan: number, colSpan: number): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.MergeCells !== "function") return;
    this.tableEdit((a) => bridge.MergeCells!(this.handle, a, rowSpan, colSpan, ""));
  }

  /** Split a merged cell back into its grid cells. */
  unmergeCells(): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.UnmergeCells !== "function") return;
    this.tableEdit((a) => bridge.UnmergeCells!(this.handle, a));
  }

  /** Set (or with `style: "none"` remove) the borders of the active cell's table. */
  setTableBorders(spec: TableBorderSpec): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetTableBorders !== "function") return;
    this.tableEdit((a) => bridge.SetTableBorders!(this.handle, a, JSON.stringify(spec)));
  }

  /** Shade the active cell (or its row/column/table) with a hex fill; `""` clears. */
  setCellShading(fill: string, scope: "cell" | "row" | "column" | "table" = "cell"): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetCellShading !== "function") return;
    this.tableEdit((a) => bridge.SetCellShading!(this.handle, a, fill.replace(/^#/, ""), scope));
  }

  /** Repeat the active cell's row at the top of every page the table spans. */
  setRepeatHeaderRow(repeat: boolean): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetRepeatHeaderRow !== "function") return;
    this.tableEdit((a) => bridge.SetRepeatHeaderRow!(this.handle, a, repeat));
  }

  /** The Table Properties dialog's values for the table, row and cell the caret is in, or null. */
  tableProperties(): TablePropertiesInfo | null {
    return this.tablePropertiesOf(this.activeBlock?.closest<HTMLElement>("td, th") ?? null);
  }

  /** Set the widths (twips) of the caret's table's grid columns, as one undo step (the ruler's
   *  column markers). */
  setTableColumnWidths(widthsTwips: number[]): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetColumnWidths !== "function" || widthsTwips.some((w) => !(w > 0))) return;
    const json = JSON.stringify(widthsTwips.map((w) => Math.round(w)));
    this.tableEdit((a) => bridge.SetColumnWidths!(this.handle, a, json));
  }

  private tablePropertiesOf(cell: HTMLElement | null): TablePropertiesInfo | null {
    const bridge = this.exports.DocxSessionBridge;
    const cellId = cell ? this.anchorIdOf(cell) : undefined;
    if (this.closed || !cellId || typeof bridge.GetTableProperties !== "function") return null;
    try {
      return JSON.parse(bridge.GetTableProperties!(this.handle, cellId)) as TablePropertiesInfo | null;
    } catch {
      return null;
    }
  }

  /** Word's Table Properties for the table the caret is in (width, alignment, indent, cell
   *  margins, alt text). One undo step. */
  setTableProperties(op: TablePropertiesOp): void {
    this.applyTableProperties({ table: op });
  }

  /** The vertical alignment (or other cell properties) of the caret's cell, row, column or table. */
  setCellProperties(op: CellPropertiesOp, scope: TableCellScope = "cell"): void {
    this.applyTableProperties({ cell: op, cellScope: scope });
  }

  /** Row options of the caret's row: height and its rule, break across pages, repeat as header. */
  setTableRowOptions(options: TableRowOptions): void {
    this.applyTableProperties({ row: options });
  }

  /** The width of the caret's column, twips (a merged cell's width is shared out over the grid
   *  columns it spans, in their proportions). */
  setColumnWidth(twips: number): void {
    this.applyTableProperties({ columnWidthTwips: twips });
  }

  /**
   * Apply the Table Properties dialog's changes to the table, row, column and cell the caret is in,
   * as one edit and one undo step. Each part is optional.
   */
  applyTableProperties(changes: {
    table?: TablePropertiesOp;
    row?: TableRowOptions;
    columnWidthTwips?: number;
    cell?: CellPropertiesOp;
    cellScope?: TableCellScope;
  }): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetTableProperties !== "function" || typeof bridge.SetCellProperties !== "function"
      || typeof bridge.SetTableRowOptions !== "function" || typeof bridge.SetColumnWidths !== "function") return;
    const info = changes.columnWidthTwips !== undefined ? this.tableProperties() : null;
    this.tableEdit((a) => {
      const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
      let last = JSON.stringify({ success: true });
      let ok = true;
      const step = (json: string): void => {
        if (!ok) return;
        last = json;
        try { ok = (JSON.parse(json) as { success?: boolean }).success === true; } catch { ok = false; }
      };
      if (changes.columnWidthTwips !== undefined && info && changes.columnWidthTwips > 0) {
        const widths = info.columnWidthsTwips.slice();
        const span = widths.slice(info.columnIndex, info.columnIndex + info.columnSpan);
        const total = span.reduce((sum, w) => sum + w, 0) || span.length;
        let given = 0;
        span.forEach((w, i) => {
          const share = i === span.length - 1
            ? changes.columnWidthTwips! - given
            : Math.round((changes.columnWidthTwips! * (total === span.length ? 1 : w)) / total);
          widths[info.columnIndex + i] = Math.max(1, share);
          given += share;
        });
        step(bridge.SetColumnWidths!(this.handle, a, JSON.stringify(widths)));
      }
      if (changes.row) {
        const r = changes.row;
        step(bridge.SetTableRowOptions!(this.handle, a, r.repeatHeader ?? null, r.allowBreakAcrossPages ?? null,
          r.heightTwips ?? null, r.heightRule ?? "atLeast"));
      }
      if (changes.cell) step(bridge.SetCellProperties!(this.handle, a, JSON.stringify(changes.cell), changes.cellScope ?? "cell"));
      // The table's own properties last: SetColumnWidths sizes the table to its columns' sum.
      if (changes.table) step(bridge.SetTableProperties!(this.handle, a, JSON.stringify(changes.table)));
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
      return last;
    });
  }

  /**
   * Lay the caret's table out as a fixed grid, as one edit and one undo step (Mailings > Labels):
   * its grid columns' widths, every row's height (exact unless `heightRule` says otherwise), its
   * cell margins and indent, and every paragraph in it formatted with `paragraph` (a label's lines
   * with no space between them). False outside a table or when the engine refuses a part.
   */
  formatTableGrid(spec: {
    columnWidthsTwips: number[];
    rowHeightTwips: number;
    heightRule?: TableRowHeightRule;
    cellMargins?: TableCellMargins;
    indentTwips?: number;
    paragraph?: EditorParagraphFormat;
  }): boolean {
    const bridge = this.exports.DocxSessionBridge;
    const block = this.activeBlock;
    const table = block?.closest<HTMLElement>("table");
    const cell = block?.closest<HTMLElement>("td, th");
    if (this.closed || !block || !table || !cell || typeof bridge.SetTableRowOptions !== "function"
      || typeof bridge.SetColumnWidths !== "function" || typeof bridge.SetTableProperties !== "function") return false;
    if (spec.columnWidthsTwips.some((w) => !(w > 0)) || !(spec.rowHeightTwips > 0)) return false;
    const paragraphId = this.anchorIdOf(block);
    const cellId = this.anchorIdOf(cell);
    if (!paragraphId || !cellId) return false;
    const idx = this.blockIndex(block);
    if (!this.syncBlock(block, paragraphId)) return false;
    // (this table's own rows and paragraphs, not a nested table's)
    const rows = Array.from(table.querySelectorAll<HTMLElement>("tr")).filter((tr) => tr.closest("table") === table);
    const rowCells = rows.map((tr) => Array.from(tr.children).find((c) => /^(TD|TH)$/.test(c.tagName)) as HTMLElement | undefined)
      .map((c) => (c ? this.anchorIdOf(c) : undefined));
    const paragraphs = Array.from(table.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .filter((p) => p.closest("table") === table).map((p) => this.anchorIdOf(p));
    if (!rowCells.length || rowCells.some((id) => !id) || paragraphs.some((id) => !id)) return false;
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true;
    const step = (json: string): void => {
      if (!ok) return;
      try { ok = (JSON.parse(json) as { success?: boolean }).success === true; } catch { ok = false; }
    };
    step(bridge.SetColumnWidths(this.handle, cellId, JSON.stringify(spec.columnWidthsTwips.map((w) => Math.round(w)))));
    for (const id of rowCells) step(bridge.SetTableRowOptions(this.handle, id!, null, null, Math.round(spec.rowHeightTwips), spec.heightRule ?? "exact"));
    if (spec.paragraph) for (const id of paragraphs) step(bridge.SetParagraphFormat(this.handle, id!, JSON.stringify(spec.paragraph)));
    // (the table's own properties last: SetColumnWidths sizes the table to its columns' sum)
    const tableOp: TablePropertiesOp = {};
    if (spec.cellMargins) tableOp.cellMargins = spec.cellMargins;
    if (spec.indentTwips !== undefined) tableOp.indentTwips = Math.round(spec.indentTwips);
    if (Object.keys(tableOp).length) step(bridge.SetTableProperties(this.handle, cellId, JSON.stringify(tableOp)));
    if (tx) {
      if (ok) bridge.CommitTransaction!(tx);
      else bridge.RollbackTransaction?.(tx);
    }
    this.refreshAfter(block, idx, false, true);
    return ok;
  }

  /** Delete the whole table the caret is in. */
  deleteTable(): void {
    const block = this.activeBlock;
    const table = block?.closest<HTMLElement>("table");
    if (this.closed || !block || !table) return;
    const tableId = this.anchorIdOf(table);
    if (!tableId) return;
    const idx = this.blockIndex(block);
    const res = this.parseEdit(this.exports.DocxSessionBridge.DeleteBlock(this.handle, tableId));
    if (!res.success) return;
    this.refreshAfter(block, Math.max(0, idx - 1), true);
  }

  // ─── Review group ────────────────────────────────────────────────────

  /** How edits are being recorded right now. */
  get trackedChanges(): TrackedChangeMode {
    return this.options.trackedChanges;
  }

  /**
   * Switch tracked-changes mode mid-session (Word's "Track Changes" toggle). Undo history and
   * edits survive; the document re-renders, and unless `showRevisions` was set, revisions show
   * (or stop showing) inline with it.
   */
  setTrackedChanges(mode: TrackedChangeMode): void {
    this.assertOpen();
    if (this.options.trackedChanges === mode) return;
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetTrackedChanges !== "function") return;
    bridge.SetTrackedChanges(this.handle, mode);
    this.options.trackedChanges = mode;
    this.remount();
  }

  /** Whether the document's tracked revisions currently render inline. */
  get revisionsVisible(): boolean {
    return this.renderTrackedChanges;
  }

  /**
   * Show or hide the document's tracked revisions (Word's "All Markup" / "No Markup") without
   * changing how edits are recorded. The choice then holds across `setTrackedChanges`.
   */
  showRevisions(visible: boolean): void {
    this.assertOpen();
    const was = this.renderTrackedChanges;
    this.options.showRevisions = visible;
    if (was !== visible) this.remount();
  }

  /**
   * Change who later comments and replies are from (the gutter's included): `author`, with
   * `initials` (or, when omitted or empty, the first letter of each word of `author`).
   * Comments already in the document keep theirs.
   */
  setCommentAuthor(author: string, initials = ""): void {
    this.assertOpen();
    this.options.commentAuthor = author;
    this.options.commentInitials = initials;
  }

  /** The initials for a comment by `author`: the configured ones for the configured author. */
  private commentInitialsFor(author: string): string {
    return author === this.options.commentAuthor && this.options.commentInitials
      ? this.options.commentInitials
      : nameInitials(author);
  }

  setRevisionAuthor(author: string): void {
    this.assertOpen();
    this.options.revisionAuthor = author;
    this.exports.DocxSessionBridge.SetRevisionAuthor?.(this.handle, author);
  }

  /** Configure account ownership without changing the document or its history. */
  setRevisionIdentities(identities: readonly RevisionIdentity[] | null): void {
    this.assertOpen();
    const copied = identities?.map(identity => ({...identity})) ?? null;
    const bridge = this.exports.DocxSessionBridge;
    requireRevisionIdentitySupport(bridge, copied);
    bridge.SetRevisionIdentities?.(this.handle, JSON.stringify(copied));
    this.options.revisionIdentities = copied;
  }

  getRevisionAuthorNameStatus(author?: string | null): RevisionAuthorNameInfo {
    this.assertOpen();
    const query = this.exports.DocxSessionBridge.GetRevisionAuthorNameStatus;
    if (typeof query !== 'function') throw new Error('Revision author name queries require a renderer that supports them.');
    return JSON.parse(query(this.handle, author ?? '')) as RevisionAuthorNameInfo;
  }

  /** Every tracked revision in the document, from the session's registry. */
  listRevisions(): RevisionListEntry[] {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.ListRevisions !== "function") return [];
    try {
      const parsed = JSON.parse(bridge.ListRevisions(this.handle)) as RevisionListEntry[] | { error?: string };
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  }

  acceptRevision(revisionId: string): boolean {
    return this.resolveRevision("AcceptRevision", revisionId);
  }

  rejectRevision(revisionId: string): boolean {
    return this.resolveRevision("RejectRevision", revisionId);
  }

  acceptAllRevisions(): boolean {
    return this.resolveRevision("AcceptAllRevisions");
  }

  rejectAllRevisions(): boolean {
    return this.resolveRevision("RejectAllRevisions");
  }

  private resolveRevision(
    op: "AcceptRevision" | "RejectRevision" | "AcceptAllRevisions" | "RejectAllRevisions",
    revisionId?: string,
  ): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed) return false;
    const idx = this.activeBlock ? this.blockIndex(this.activeBlock) : -1;
    let json: string;
    if (op === "AcceptRevision" || op === "RejectRevision") {
      const fn = bridge[op];
      if (typeof fn !== "function" || !revisionId) return false;
      json = fn(this.handle, revisionId);
    } else {
      const fn = bridge[op];
      if (typeof fn !== "function") return false;
      json = fn(this.handle);
    }
    const res = this.parseEdit(json);
    if (!res.success) return false;
    // Resolution rewrites markup across the document; the reconciler proves what it can.
    this.reconcile(idx, false);
    return true;
  }

  /** Rendered revision marks in document order — what Previous/Next step through. */
  revisionElements(): HTMLElement[] {
    return Array.from(
      this.container.querySelectorAll<HTMLElement>(
        'ins[class*="-ins"], del[class*="-del"], ins[class*="move-to"], del[class*="move-from"], ' +
          'tr[class*="row-ins"], tr[class*="row-del"]',
      ),
    ).filter((el) => !el.closest("#pagination-staging, .docx-comment-gutter"));
  }

  /** The registry entry a rendered revision mark belongs to (matched by block, then by text). */
  revisionAt(el: HTMLElement): RevisionListEntry | null {
    const block = el.closest<HTMLElement>("[data-anchor]");
    const unid = block?.getAttribute("data-anchor");
    const candidates = this.listRevisions().filter((r) => r.resolutionStatus === "supported"
      && r.diagnostic?.code !== "inert_move_range" && r.diagnostic?.code !== "empty_wrapper_range"
      && (r.text.length > 0 || !!r.anchorId || r.affectedAnchors.length > 0));
    if (!unid) return candidates[0] ?? null;
    const inBlock = candidates.filter(
      (r) => r.anchorId?.endsWith(unid) || r.affectedAnchors?.some((a) => a.unid === unid),
    );
    if (inBlock.length === 0) return null;
    const text = (el.textContent ?? "").trim();
    return inBlock.find((r) => text && r.text.trim() === text) ?? inBlock[0];
  }

  // ─── Find & replace ──────────────────────────────────────────────────

  /**
   * Every hit of `query` in the editable blocks, in document order, with Word's find options
   * (see find-query.ts). The paragraphs of one story (the body between tables, one table cell,
   * one header or footer) are searched as one text with a paragraph mark between them, so ^p, a
   * wildcard's ^13 or a regex's \n find hits that run over several paragraphs; a hit never
   * crosses from one story into another. An invalid pattern finds nothing (`compileFind` says why).
   */
  find(query: string, options: FindOptions = {}): EditorMatch[] {
    if (!query) return [];
    const compiled = compileFind(query, options);
    if (!compiled.ok) return [];
    // Typing still in the focused block goes in first (it may re-render the block), so the hits
    // point at blocks that stay, and a replacement does not remount over text the session lacks.
    this.commitTyping();
    const re = compiled.regex;
    const out: EditorMatch[] = [];
    for (const segment of this.findSegments()) {
      const { blocks, starts, text } = segment;
      const blockAt = (pos: number): number => {
        let lo = 0, hi = starts.length - 1;
        while (lo < hi) {
          const mid = (lo + hi + 1) >> 1;
          if (starts[mid] <= pos) lo = mid; else hi = mid - 1;
        }
        return lo;
      };
      re.lastIndex = 0;
      for (let hit = re.exec(text); hit; hit = re.exec(text)) {
        if (hit[0].length === 0) {
          // A zero-length hit (^, \b, a lookaround) marks no text: step past it.
          re.lastIndex = hit.index + 1;
          if (re.lastIndex > text.length) break;
          continue;
        }
        const from = hit.index, to = hit.index + hit[0].length;
        const first = blockAt(from), last = blockAt(to);
        const start = from - starts[first];
        const found = hit;
        const expand = (replacement: string) => expandReplacement(replacement, found, options);
        if (first === last) {
          out.push({ block: blocks[first], start, length: to - from, text: hit[0], expand });
        } else {
          out.push({
            block: blocks[first], start, length: segment.lengths[first] - start,
            endBlock: blocks[last], endOffset: to - starts[last],
            between: blocks.slice(first + 1, last), text: hit[0], expand,
          });
        }
        if (out.length >= FIND_HIT_LIMIT) return out;
      }
    }
    return out;
  }

  /** Why `query` cannot be searched for with `options`, or null when it can. */
  findError(query: string, options: FindOptions = {}): string | null {
    if (!query) return null;
    const compiled = compileFind(query, options);
    return compiled.ok ? null : compiled.error;
  }

  /** The searchable stories: runs of consecutive editable blocks in the same container. */
  private findSegments(): Array<{ blocks: HTMLElement[]; starts: number[]; lengths: number[]; text: string }> {
    const blocks = this.editableList().concat(
      Array.from(this.container.querySelectorAll<HTMLElement>('[data-hf-band] [data-anchor][contenteditable="true"]')),
    );
    const segments: Array<{ blocks: HTMLElement[]; starts: number[]; lengths: number[]; text: string }> = [];
    let current: (typeof segments)[number] | null = null;
    let currentKey: Element | null | undefined;
    let previous: HTMLElement | null = null;
    for (const block of blocks) {
      const key = block.closest("td, th, [data-hf-band]");
      // A new story starts in another container, and after anything that is not a paragraph
      // (a table between two body paragraphs).
      const adjacent = previous !== null && key === currentKey && !key
        ? !this.tableBetween(previous, block)
        : key === currentKey;
      if (!current || !adjacent) {
        current = { blocks: [], starts: [], lengths: [], text: "" };
        segments.push(current);
        currentKey = key;
      }
      // An empty paragraph's placeholder space is no text (as plainBlockText reads it).
      const raw = blockStreamText(block);
      const text = trimSpaces(raw).length === 0 ? "" : raw;
      if (current.blocks.length > 0) current.text += "\r";
      current.starts.push(current.text.length);
      current.lengths.push(text.length);
      current.blocks.push(block);
      current.text += text;
      previous = block;
    }
    return segments;
  }

  /** True when a table (or anything else no find can cross) sits between two body blocks. */
  private tableBetween(a: HTMLElement, b: HTMLElement): boolean {
    const range = a.ownerDocument.createRange();
    try {
      range.setStartAfter(a);
      range.setEndBefore(b);
    } catch {
      return true;
    }
    const between = range.cloneContents();
    return between.querySelector("table") !== null;
  }

  /** The DOM range a hit covers (across blocks for a hit that runs over paragraph marks). */
  private matchRange(match: EditorMatch): Range | null {
    if (!match.endBlock) return contentRangeIn(match.block, match.start, match.length);
    if (!match.block.isConnected || !match.endBlock.isConnected) return null;
    const range = match.block.ownerDocument.createRange();
    const from = contentPositionIn(match.block, match.start);
    const to = contentPositionIn(match.endBlock, match.endOffset ?? 0);
    try {
      range.setStart(from.node, from.offset);
      range.setEnd(to.node, to.offset);
    } catch {
      return null;
    }
    return range;
  }

  /**
   * Select a match, focus its block and scroll it into view — the caret lands on the hit, so
   * typing continues in the document. A find box that is still being typed into wants
   * `showFindMatches` instead; this is the commit step (closing the bar, jumping in to edit).
   */
  selectMatch(match: EditorMatch): void {
    if (!match.block.isConnected) return;
    this.clearFindMatches();
    this.activeBlock = match.block;
    if (match.endBlock) {
      // Over paragraph marks: the editor's own selection across blocks (as Shift+Down makes).
      if (!match.endBlock.isConnected) return;
      this.selectBetween(
        contentPositionIn(match.block, match.start),
        contentPositionIn(match.endBlock, match.endOffset ?? 0),
      );
    } else {
      selectRange(match.block, match.start, match.length);
    }
    scrollToBlock(match.block, contentPositionIn(match.block, match.start), "center", true);
  }

  /**
   * Paint `matches` and scroll the one at `activeIndex` into view WITHOUT moving focus or the
   * caret. This is what a find field calls on every keystroke: the document shows where the hits
   * are and rides to the current one, while the keyboard stays in the search box.
   *
   * Falls back to the document selection where the CSS Custom Highlight API is missing — still
   * without focusing the block, so the next character typed goes to the search field either way.
   */
  showFindMatches(matches: EditorMatch[], activeIndex: number): void {
    const active = matches[activeIndex];
    this.clearFindMatches();
    if (!active || !active.block.isConnected) return;
    this.activeBlock = active.block;
    const activeRange = this.matchRange(active);
    const registry = highlightRegistry();
    if (registry && activeRange) {
      ensureFindHighlightStyles(this.container.ownerDocument);
      const rest: Range[] = [];
      for (let i = 0; i < matches.length && rest.length < FIND_PAINT_LIMIT; i++) {
        if (i === activeIndex) continue;
        const range = this.matchRange(matches[i]);
        if (range) rest.push(range);
      }
      if (rest.length > 0) registry.set(FIND_HIGHLIGHT, makeHighlight(rest));
      registry.set(FIND_HIGHLIGHT_ACTIVE, makeHighlight([activeRange]));
      findPaintOwner = this;
    } else if (activeRange) {
      // No highlight registry (older Firefox/Safari): the document selection is the only paint
      // available. It is not registry-owned, so `clearFindMatches` leaves it — the next
      // `showFindMatches` or the closing `selectMatch` overwrites it.
      const sel = this.container.ownerDocument.defaultView?.getSelection();
      sel?.removeAllRanges();
      sel?.addRange(activeRange);
    }
    scrollToBlock(active.block, contentPositionIn(active.block, active.start), "center", true);
  }

  /** Drop the find painting (closing the find bar, or committing a match to the caret). */
  clearFindMatches(): void {
    if (findPaintOwner !== this) return;
    const registry = highlightRegistry();
    registry?.delete(FIND_HIGHLIGHT);
    registry?.delete(FIND_HIGHLIGHT_ACTIVE);
    findPaintOwner = null;
  }

  /**
   * Replace one match. `replacement` is read as the find that made the match reads it (^p, ^&,
   * \1, $1 ...: see `expandReplacement`); a match made by hand ({block, start, length}) takes it
   * as it is. Formatting of the surrounding run is inherited. `focus: false` leaves the keyboard
   * where it is — a Replace button pressed from the find bar must not drag the caret into the
   * document mid-search.
   */
  replaceMatch(
    match: EditorMatch,
    replacement: string,
    options: { focus?: boolean } = {},
  ): boolean {
    let block = match.block;
    // A match whose block has left the page since it was found is stale: the block was drawn again, as a commit on leaving
    // it draws it, so its text may no longer be the text the match's offsets name.
    if (this.closed || !block.isConnected) return false;
    const text = match.expand ? match.expand(replacement) : replacement;
    if (match.endBlock || text.includes("\r")) {
      if (this.activeBlock !== block && !this.flushActiveBlock()) return false;
      return this.replaceMatches([{ match, text }]) > 0;
    }
    // The match in the session's offsets, read from the drawing it was found in: the one below can be replaced.
    const found = trimmedSpan(block, { start: match.start, length: match.length });
    // Typing still pending in another block reaches the session first, as before Undo: in page view the replacement
    // can redraw the page (`swapBlock`), which rebuilds that block from the session. The flush draws that block again if
    // it lost a note citation (#1940), which in page view can redraw the whole page: a header's or footer's match would go
    // with the story shown live there, so for one the block is drawn again after the replacement instead.
    const inBand = this.isBandBlock(block);
    let redrawLater: (() => void) | undefined;
    if (this.activeBlock !== block && !this.flushActiveBlock(inBand ? (redraw) => { redrawLater = redraw; } : undefined)) {
      return false;
    }
    try {
      // A body paragraph the flush took off the page is found again in the block now shown for it. Its text in the
      // session is unchanged, so the match keeps its session offsets.
      let redrawn = false;
      if (!block.isConnected && !inBand) {
        const anchor = block.getAttribute("data-anchor");
        block = this.editableList().find((shown) => shown.getAttribute("data-anchor") === anchor) ?? block;
        redrawn = true;
      }
      if (!block.isConnected) return false;
      const unid = block.getAttribute("data-anchor");
      if (!unid) return false;
      let fullId = this.anchorIdOf(block);
      if (!fullId) return false;
      fullId = this.syncBlock(block, fullId);
      if (!fullId) return false;
      const span = redrawn ? found : trimmedSpan(block, { start: match.start, length: match.length });
      if (span.length === 0) return false;
      const runText = streamToRunText(text);
      const res = this.parseEdit(
        this.exports.DocxSessionBridge.ReplaceTextAtSpan(
          this.handle, fullId, span.start, span.length, runText,
        ),
      );
      if (!res.success) return false;
      const fresh = this.swapBlock(block, unid, res.modified?.[0], options.focus !== false);
      if (fresh && options.focus !== false) selectRange(fresh, span.start, runText.length);
      return true;
    } finally {
      redrawLater?.();
    }
  }

  /** Replace every hit of `query` (read with `options`, as `find` reads it); returns how many
   *  were replaced. One undo step. */
  replaceAll(
    query: string,
    replacement: string,
    options: FindOptions & { focus?: boolean } = {},
  ): number {
    if (this.closed || !query) return 0;
    const matches = this.find(query, options);
    if (matches.length === 0) return 0;
    // Typing pending in the active block reaches the session first, and a block it took a note citation from is drawn again
    // only after the replacements (#1940): drawn first, it could redraw the page and take the matches off it.
    let redrawLater: (() => void) | undefined;
    if (!this.flushActiveBlock((redraw) => { redrawLater = redraw; })) return 0;
    try {
      return this.replaceMatches(matches.map((match) => ({
        match, text: match.expand ? match.expand(replacement) : replacement,
      })));
    } finally {
      redrawLater?.();
    }
  }

  /**
   * (dAHKxodus fork) The hits of `query` (read with `options`, as `find` reads it), for a host that picks which to
   * format ({@link formatMatches}): each one's number in `find`'s order, its paragraph (`anchorId`, as selections and
   * citation marks name one), where it is in that paragraph's text (the session's offsets, as a citation mark's
   * `offset`), its text, and the paragraph's style id (`styleId`; null when it can't be read), so that a host can leave
   * out a table of contents' or authorities' own entries. A hit over a paragraph mark also has `endAnchorId`; a hit
   * inside a field's result has `field`, the field's kind and target.
   */
  findMatches(query: string, options: FindOptions = {}): FoundMatch[] {
    if (this.closed || !query) return [];
    const styles = new Map<HTMLElement, string | null>();
    const fields = new Map<HTMLElement, Array<{ el: HTMLElement; start: number; length: number }>>();
    return this.find(query, options).map((m, index) => {
      const span = trimmedSpan(m.block, { start: m.start, length: m.length });
      const found: FoundMatch = {
        index, anchorId: this.anchorIdOf(m.block) ?? null, start: span.start, length: span.length,
        text: m.text ?? "", styleId: this.paragraphStyleOf(m.block, styles),
      };
      if (m.endBlock) found.endAnchorId = this.anchorIdOf(m.endBlock) ?? null;
      else {
        let own = fields.get(m.block);
        if (!own) fields.set(m.block, own = fieldSpansIn(m.block));
        const holder = own.find((f) => f.length > 0 && f.start <= m.start && m.start + m.length <= f.start + f.length);
        if (holder) found.field = { kind: holder.el.dataset.field ?? "", target: holder.el.dataset.fieldTarget ?? "" };
      }
      return found;
    });
  }

  /**
   * (dAHKxodus fork) Replace hits of finds with fields as ONE undo step (numbers typed by hand made SEQ fields, say):
   * for each item, the hits of `query` read with `items`' `options` that `fields` names by their numbers (as
   * {@link findMatches} numbers them, before any is replaced), each replaced by a field of `code` (as
   * {@link insertField} takes it) that shows `result` until fields are updated. A hit inside a field's result
   * (findMatches' `field`) gives that field the new code instead, the field kept whole with its result and the
   * bookmarks around it (a cross-reference to it still points to it); its result changes when fields are updated
   * (`options.updateFields`). A hit over a paragraph mark or one cutting into a field is left out, and so is a second
   * hit of one place. The caret stays in its paragraph, after the fields put in before it. Returns how many hits are
   * fields now (0 when the engine refused one: then nothing changed; Update Fields is refused while changes are
   * tracked).
   */
  fieldMatches(items: FieldMatchesItem[], options: FieldMatchesOptions = {}): number {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !Array.isArray(items) || items.length === 0 || typeof bridge.InsertField !== "function") return 0;
    const inPlace = typeof bridge.SetFieldCode === "function";
    const update = options?.updateFields === true;
    if (update && typeof bridge.UpdateFields !== "function") return 0;
    // Every item's hits are read before anything is replaced, so `index` means what findMatches said.
    const work: Array<{ block: HTMLElement; start: number; length: number; code: string; result: string; field: boolean }> = [];
    const fields = new Map<HTMLElement, Array<{ el: HTMLElement; start: number; length: number }>>();
    for (const item of items) {
      if (!item?.query || !Array.isArray(item.fields) || item.fields.length === 0) continue;
      const matches = this.find(item.query, item.options ?? {});
      for (const wanted of item.fields) {
        const m = typeof wanted?.index === "number" ? matches[wanted.index] : undefined;
        if (!m || m.endBlock || typeof wanted.code !== "string" || !wanted.code.trim()) continue;
        let own = fields.get(m.block);
        if (!own) fields.set(m.block, own = fieldSpansIn(m.block));
        let span = { start: m.start, length: m.length };
        const end = m.start + m.length;
        const holder = own.find((f) => f.length > 0 && f.start <= m.start && end <= f.start + f.length);
        if (holder) span = { start: holder.start, length: holder.length };
        else if (own.some((f) => f.start < end && m.start < f.start + f.length)) continue;
        const at = trimmedSpan(m.block, span);
        if (at.length === 0) continue;
        if (work.some((w) => w.block === m.block && w.start < at.start + at.length && at.start < w.start + w.length)) continue;
        work.push({ block: m.block, ...at, code: wanted.code, result: typeof wanted.result === "string" ? wanted.result : "", field: !!holder });
      }
    }
    if (work.length === 0) return 0;
    // From the last to the first, so that the offsets of the earlier ones in a paragraph stay true.
    const list = this.editableList();
    const order = new Map<HTMLElement, number>();
    const orderOf = (block: HTMLElement): number => {
      if (!order.has(block)) order.set(block, list.indexOf(block));
      return order.get(block)!;
    };
    work.sort((a, b) => orderOf(b.block) - orderOf(a.block) || b.start - a.start);
    let redrawLater: (() => void) | undefined;
    if (!this.flushActiveBlock((redraw) => { redrawLater = redraw; })) return 0;
    // (the caret, put back afterwards in its paragraph, moved by what was replaced before it there)
    const active = this.activeBlock;
    const keepUnid = active?.getAttribute("data-anchor") ?? null;
    let keepCaret = active ? caretOffsetIn(active) ?? selectionSpanIn(active)?.start ?? null : null;
    const inBody = work.map((w) => orderOf(w.block)).filter((i) => i >= 0);
    const firstIndex = inBody.length > 0 ? Math.min(...inBody) : 0;
    const ids = new Map<HTMLElement, string>();
    // (the pages a table of contents or a PAGEREF would take, read before the view changes)
    const updateOptions: UpdateFieldsOptions = { pages: update ? this.pageMap(false) : {} };
    const before = bridge.GetVersion?.(this.handle) ?? null;
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true;
    let made = 0;
    try {
      const step = (json: string) => {
        const res = this.parseEdit(json, { expectRejection: true });
        if (!res.success) throw new Error("the engine refused the edit");
        return res;
      };
      for (const w of work) {
        if (!w.block.isConnected) continue;
        let id = ids.get(w.block);
        if (!id) {
          const fullId = this.anchorIdOf(w.block);
          id = fullId ? this.syncBlock(w.block, fullId) : undefined;
          if (!id) throw new Error("a block could not be committed");
        }
        if (w.field && inPlace) {
          id = step(bridge.SetFieldCode!(this.handle, id, w.start, w.code)).modified?.[0]?.id ?? id;
        } else {
          id = step(bridge.ReplaceTextAtSpan(this.handle, id, w.start, w.length, "", "")).modified?.[0]?.id ?? id;
          id = step(bridge.InsertField!(this.handle, id, w.start, w.code, w.result)).modified?.[0]?.id ?? id;
          if (w.block === active && keepCaret !== null && w.start < keepCaret)
            keepCaret = Math.max(w.start + w.result.length, keepCaret + w.result.length - w.length);
        }
        ids.set(w.block, id);
        made++;
      }
      if (update) step(bridge.UpdateFields!(this.handle, JSON.stringify(updateOptions)));
    } catch {
      ok = false;
      made = 0;
    } finally {
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
      redrawLater?.();
    }
    if (!ok) {
      // Without a transaction, part of the work may be in the session: show what it holds.
      if (!tx) this.remount(firstIndex);
      return 0;
    }
    if (made === 0) return 0;
    // (each field had its code already, and showed what an update would: nothing to draw again)
    if (before !== null && bridge.GetVersion?.(this.handle) === before) return made;
    this.remount();
    const back = keepUnid ? this.editableList().find((b) => b.getAttribute("data-anchor") === keepUnid) : undefined;
    if (back && keepCaret !== null) {
      this.activeBlock = back;
      placeCaretAtOffset(back, Math.min(keepCaret, blockContentText(back).length));
      this.snapshotLiveSelection();
    }
    const target = this.editableList()[firstIndex];
    if (target) this.options.onEdit?.({ anchorId: this.anchorIdOf(target) ?? "", unid: target.getAttribute("data-anchor") ?? "" });
    return made;
  }

  /**
   * (dAHKxodus fork) Format the hits of several finds as ONE undo step (Word's Replace with Format, for many patterns
   * at once): for each item, `format` (the run options `applyRunFormat` takes: italic, underline, highlight…) on the
   * hits of `query` read with `options`, all of them or only those `indexes` numbers (as {@link findMatches} numbers
   * them, before any is formatted). A hit over a paragraph mark is left out. The selection stays where it was. Returns
   * how many hits were formatted (0 when the engine refused one: then none is).
   */
  formatMatches(items: FormatMatchesItem[]): number {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !Array.isArray(items) || items.length === 0) return 0;
    // Every item's hits are read before anything is formatted, so `indexes` mean what findMatches said.
    const work: Array<{ block: HTMLElement; span: { start: number; length: number }; format: FormatOp }> = [];
    for (const item of items) {
      if (!item?.query || !item.format || typeof item.format !== "object") continue;
      const only = Array.isArray(item.indexes) ? new Set(item.indexes) : null;
      this.find(item.query, item.options ?? {}).forEach((m, index) => {
        if (m.endBlock || (only && !only.has(index))) return;
        const span = trimmedSpan(m.block, { start: m.start, length: m.length });
        if (span.length > 0) work.push({ block: m.block, span, format: item.format });
      });
    }
    if (work.length === 0) return 0;
    let redrawLater: (() => void) | undefined;
    if (!this.flushActiveBlock((redraw) => { redrawLater = redraw; })) return 0;
    // (the selection, put back afterwards as Paste Formatting puts it back)
    const active = this.activeBlock;
    const keepUnid = active?.getAttribute("data-anchor") ?? null;
    const keepSpan = active ? selectionSpanIn(active) : null;
    const keepCaret = active && !keepSpan ? caretOffsetIn(active) : null;
    const firstIndex = this.editableList().indexOf(work[0].block);
    const ids = new Map<HTMLElement, string>();
    const results = new Map<HTMLElement, EditResultLite>();
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true;
    let made = 0;
    try {
      for (const w of work) {
        if (!w.block.isConnected) continue;
        let id = ids.get(w.block);
        if (!id) {
          const fullId = this.anchorIdOf(w.block);
          id = fullId ? this.syncBlock(w.block, fullId) : undefined;
          if (!id) throw new Error("a block could not be committed");
        }
        // (formatting keeps the text's length, so the other hits' offsets stay true in any order)
        const res = this.parseEdit(bridge.ApplyFormat(this.handle, id, JSON.stringify(w.span), JSON.stringify(w.format)));
        if (!res.success) throw new Error("the engine refused the format");
        ids.set(w.block, res.modified?.[0]?.id ?? id);
        results.set(w.block, res);
        made++;
      }
    } catch {
      ok = false;
      made = 0;
    } finally {
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
      redrawLater?.();
    }
    if (!ok) {
      // Without a transaction, part of the work may be in the session: show what it holds.
      if (!tx) this.remount(Math.max(0, firstIndex));
      return 0;
    }
    if (made === 0) return 0;
    this.finishMultiBlockOp(Array.from(results, ([block, res]) => ({
      block, unid: block.getAttribute("data-anchor"), span: null, res,
    })), false);
    const back = keepUnid ? this.editableList().find((b) => b.getAttribute("data-anchor") === keepUnid) : undefined;
    if (back) {
      this.activeBlock = back;
      if (keepSpan) selectRange(back, keepSpan.start, keepSpan.length);
      else placeCaretAtOffset(back, keepCaret ?? 0);
      this.snapshotLiveSelection();
    }
    const target = this.editableList()[Math.max(0, firstIndex)];
    if (target) this.options.onEdit?.({ anchorId: this.anchorIdOf(target) ?? "", unid: target.getAttribute("data-anchor") ?? "" });
    return made;
  }

  /**
   * (dAHKxodus fork) Put new paragraphs in before or after several body paragraphs as ONE undo step (a response
   * heading and an empty answer after each discovery request, say): each item's paragraphs, in order, with their own
   * text, style, run formatting (the whole text) and paragraph formatting. An item whose paragraph isn't found, or
   * one with a paragraph holding a line break, is left out. With Track Changes on, the new paragraphs are tracked
   * insertions. The caret stays where it was. Returns how many paragraphs were put in (0 when the engine refused one:
   * then nothing changed).
   */
  insertParagraphs(items: InsertParagraphsItem[]): number {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || !Array.isArray(items) || items.length === 0 || typeof bridge.InsertParagraph !== "function") return 0;
    const work: Array<{ block: HTMLElement; before: boolean; paragraphs: InsertedParagraph[] }> = [];
    for (const item of items) {
      if (!item?.anchorId || !Array.isArray(item.paragraphs) || item.paragraphs.length === 0) continue;
      if (item.paragraphs.some((p) => !p || typeof p.text !== "string" || /[\r\n\v]/.test(p.text))) continue;
      const block = this.blockOfAnchor(item.anchorId);
      if (block) work.push({ block, before: item.position === "before", paragraphs: item.paragraphs });
    }
    if (work.length === 0) return 0;
    let redrawLater: (() => void) | undefined;
    if (!this.flushActiveBlock((redraw) => { redrawLater = redraw; })) return 0;
    // (the caret, put back afterwards in its paragraph: new paragraphs move no offset in it)
    const active = this.activeBlock;
    const keepUnid = active?.getAttribute("data-anchor") ?? null;
    const keepSpan = active ? selectionSpanIn(active) : null;
    const keepCaret = active && !keepSpan ? caretOffsetIn(active) : null;
    const list = this.editableList();
    const firstIndex = Math.max(0, Math.min(...work.map((w) => list.indexOf(w.block)).filter((i) => i >= 0)));
    const ids = new Map<HTMLElement, string>();
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true;
    let made = 0;
    try {
      const step = (json: string) => {
        const res = this.parseEdit(json, { expectRejection: true });
        if (!res.success) throw new Error("the engine refused the edit");
        return res;
      };
      for (const w of work) {
        if (!w.block.isConnected) continue;
        let id = ids.get(w.block);
        if (!id) {
          const fullId = this.anchorIdOf(w.block);
          id = fullId ? this.syncBlock(w.block, fullId) : undefined;
          if (!id) throw new Error("a block could not be committed");
          ids.set(w.block, id);
        }
        // (the first before or after the block, each next one after the one before it)
        let at = id;
        let where: "before" | "after" = w.before ? "before" : "after";
        for (const p of w.paragraphs) {
          // (the engine takes no empty paragraph: one letter, formatted, then replaced by the text)
          let newId = step(bridge.InsertParagraph(this.handle, at, where, "x")).created?.[0]?.id;
          if (!newId) throw new Error("no paragraph");
          if (p.style) newId = step(bridge.SetParagraphStyle(this.handle, newId, p.style)).modified?.[0]?.id ?? newId;
          if (p.format && Object.keys(p.format).length > 0)
            newId = step(bridge.SetParagraphFormat(this.handle, newId, JSON.stringify(p.format))).modified?.[0]?.id ?? newId;
          newId = step(bridge.ReplaceTextAtSpan(this.handle, newId, 0, 1, p.text, "")).modified?.[0]?.id ?? newId;
          if (p.run && p.text.length > 0 && Object.keys(p.run).length > 0)
            newId = step(bridge.ApplyFormat(this.handle, newId, JSON.stringify({ start: 0, length: p.text.length }), JSON.stringify(p.run))).modified?.[0]?.id ?? newId;
          at = newId;
          where = "after";
          made++;
        }
      }
    } catch {
      ok = false;
      made = 0;
    } finally {
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
      redrawLater?.();
    }
    if (!ok) {
      // Without a transaction, part of the work may be in the session: show what it holds.
      if (!tx) this.remount(firstIndex);
      return 0;
    }
    if (made === 0) return 0;
    this.remount();
    const back = keepUnid ? this.editableList().find((b) => b.getAttribute("data-anchor") === keepUnid) : undefined;
    if (back) {
      this.activeBlock = back;
      if (keepSpan) selectRange(back, keepSpan.start, keepSpan.length);
      else placeCaretAtOffset(back, Math.min(keepCaret ?? 0, blockContentText(back).length));
      this.snapshotLiveSelection();
    }
    const target = this.editableList()[firstIndex];
    if (target) this.options.onEdit?.({ anchorId: this.anchorIdOf(target) ?? "", unid: target.getAttribute("data-anchor") ?? "" });
    return made;
  }

  /** A block's paragraph style id, asked of the session once per block (`cache`); null when it can't be read. */
  private paragraphStyleOf(block: HTMLElement, cache: Map<HTMLElement, string | null>): string | null {
    if (cache.has(block)) return cache.get(block)!;
    const bridge = this.exports.DocxSessionBridge;
    const id = this.anchorIdOf(block);
    let style: string | null = null;
    try {
      const info = id && typeof bridge.GetFormatting === "function"
        ? JSON.parse(bridge.GetFormatting(this.handle, id)) as FormattingInspection | null : null;
      style = info?.effectiveParagraph?.styleId ?? info?.directParagraph?.styleId ?? null;
    } catch {
      style = null;
    }
    cache.set(block, style);
    return style;
  }

  /**
   * Make `items` (hits in document order, each with its text in stream characters) in the session
   * as ONE transaction — one undo step — working from the last to the first so the offsets of the
   * earlier ones stay true; then show the result: the blocks swapped in place when every hit stayed
   * in its paragraph, else the document again. Returns how many were made (0 when the engine
   * refused one: then none is).
   */
  private replaceMatches(items: Array<{ match: EditorMatch; text: string }>): number {
    const bridge = this.exports.DocxSessionBridge;
    this.commitTyping();
    const live = items.filter((it) => it.match.block.isConnected && (!it.match.endBlock || it.match.endBlock.isConnected));
    if (live.length === 0) return 0;
    if (live.some((it) => it.match.endBlock && [it.match.block, it.match.endBlock].some((b) => b.closest("table"))
      && it.match.block.closest("td, th") !== it.match.endBlock!.closest("td, th"))) return 0;
    const structural = live.some((it) => it.match.endBlock || it.text.includes("\r"));
    const ids = new Map<HTMLElement, string>();
    const results = new Map<HTMLElement, EditResultLite>();
    const tracked = this.options.trackedChanges === TrackedChangeMode.RenderInline;
    const firstIndex = this.editableList().indexOf(live[0].match.block);
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true;
    let made = 0;
    try {
      const step = (json: string) => {
        const res = this.parseEdit(json);
        if (!res.success) throw new Error("the engine refused the edit");
        return res;
      };
      // Typing not yet committed goes in first, so the offsets match the session.
      const idOf = (block: HTMLElement): string => {
        const known = ids.get(block);
        if (known) return known;
        const fullId = this.anchorIdOf(block);
        const synced = fullId ? this.syncBlock(block, fullId) : undefined;
        if (!synced) throw new Error("a block could not be committed");
        ids.set(block, synced);
        return synced;
      };
      for (const it of live.slice().reverse()) {
        const m = it.match;
        const lines = it.text.split("\r").map(streamToRunText);
        const firstSpan = trimmedSpan(m.block, { start: m.start, length: m.length });
        let current = idOf(m.block);
        if (!m.endBlock) {
          if (firstSpan.length === 0 && m.length > 0) continue;
          if (firstSpan.length === 0 && !lines[0] && lines.length === 1) continue;
          const res = step(bridge.ReplaceTextAtSpan(this.handle, current, firstSpan.start, firstSpan.length, lines[0], ""));
          current = res.modified?.[0]?.id ?? current;
          results.set(m.block, res);
        } else {
          const last = m.endBlock;
          let lastId = idOf(last);
          const between = (m.between ?? []).map(idOf);
          if (firstSpan.length > 0 || lines[0]) {
            current = step(bridge.ReplaceTextAtSpan(this.handle, current, firstSpan.start, firstSpan.length, lines[0], ""))
              .modified?.[0]?.id ?? current;
          }
          const lastSpan = trimmedSpan(last, { start: 0, length: m.endOffset ?? 0 });
          if (lastSpan.length > 0) {
            lastId = step(bridge.ReplaceTextAtSpan(this.handle, lastId, 0, lastSpan.length, "", "")).modified?.[0]?.id ?? lastId;
          }
          if (between.length > 0) {
            if (typeof bridge.DeleteRange === "function") step(bridge.DeleteRange(this.handle, between[0], lastId));
            else for (const id of between) step(bridge.DeleteBlock(this.handle, id));
          }
          current = step(bridge.MergeParagraphs(this.handle, current, lastId)).modified?.[0]?.id ?? current;
          // MergeParagraphs puts a space between the two when neither side has one; a replaced
          // paragraph mark joins the two sides as they are (Word's ^p -> nothing).
          const kept = blockContentText(m.block).slice(0, firstSpan.start) + lines[0];
          const rest = blockContentText(last).slice(lastSpan.start + lastSpan.length);
          if (!tracked && kept && rest && !/\s$/.test(kept) && !/^\s/.test(rest)) {
            current = step(bridge.ReplaceTextAtSpan(this.handle, current, kept.length, 1, "", "")).modified?.[0]?.id ?? current;
          }
          ids.delete(last);
        }
        // Lines after the first become paragraphs of their own.
        let head = current;
        let offset = firstSpan.start + lines[0].length;
        for (const line of lines.slice(1)) {
          const split = step(bridge.SplitParagraph(this.handle, current, offset));
          if (current === head) head = split.modified?.[0]?.id ?? head;
          const second = split.created?.[0]?.id;
          if (!second) throw new Error("the engine made no new paragraph");
          current = line ? step(bridge.ReplaceTextAtSpan(this.handle, second, 0, 0, line, "")).modified?.[0]?.id ?? second : second;
          offset = line.length;
        }
        // The hits before this one in the same paragraph go on in its head.
        ids.set(m.block, head);
        made++;
      }
    } catch {
      ok = false;
      made = 0;
    } finally {
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
    }
    if (!ok) {
      // Without a transaction, part of the work may be in the session: show what it holds.
      if (!tx) this.remount(firstIndex);
      return 0;
    }
    if (structural) {
      this.remount(firstIndex);
    } else {
      const targets = Array.from(results, ([block, res]) => ({
        block, unid: block.getAttribute("data-anchor"), span: null, res,
      }));
      this.finishMultiBlockOp(targets, false);
    }
    const target = this.editableList()[firstIndex];
    if (target) this.options.onEdit?.({ anchorId: this.anchorIdOf(target) ?? "", unid: target.getAttribute("data-anchor") ?? "" });
    return made;
  }

  // ─── View ────────────────────────────────────────────────────────────

  /** Set the author-pinned zoom (1 = 100%). Fit-to-width still caps it on narrow hosts. */
  setZoom(scale: number): void {
    this.assertOpen();
    this.viewport.setScale(scale);
    this.gutter?.schedule();
  }

  /** The zoom the user asked for (what a zoom control shows), before fit-to-width caps it; in
   *  page width, the zoom that fits. */
  get requestedZoom(): number {
    return this.viewport.requestedScale;
  }

  /**
   * Word's Page Width: zoom so the widest page fills the editor's width, and keep it filling it
   * as the width changes (window resized, view switched), until `setZoom` sets a zoom again.
   */
  fitPageWidth(): void {
    this.assertOpen();
    this.viewport.fitPageWidth();
    this.gutter?.schedule();
  }

  /** Whether the zoom follows the editor's width (fitPageWidth). */
  get fitsPageWidth(): boolean {
    return this.viewport.fitsPageWidth;
  }

  /**
   * Word's One Page: zoom so a whole page shows (its width and its height), and keep it so as
   * the editor's size changes, until `setZoom` sets a zoom again.
   */
  fitOnePage(): void {
    this.assertOpen();
    this.viewport.fitOnePage();
    this.gutter?.schedule();
  }

  /** Whether the zoom keeps one whole page in view (fitOnePage). */
  get fitsOnePage(): boolean {
    return this.viewport.fitsOnePage;
  }

  /** Each block's word count, with the text (`textContent`) it was counted from, and whether it is a
   *  note's (see wordCount). */
  private readonly blockWords = new WeakMap<HTMLElement, { text: string; words: number; inNotes: boolean }>();

  /** Word count over the body's editable text. The status bar asks after every edit and typing pause:
   *  counting every paragraph of a long document afresh each time was a few hundred milliseconds
   *  on a slow PC (a pause after each Undo and each burst of typing), so a block is counted again
   *  only when its text changed. */
  wordCount(): number {
    let count = 0;
    const active = this.activeBlock;
    for (const block of this.editableList()) {
      let known = this.blockWords.get(block);
      // Notes are not body words in either view (the paginator's per-page note block carries
      // the "page-footnotes" class; the continuous view's sections are ".footnotes"/".endnotes").
      // A block is in a note or not for as long as it lives: asked once.
      if (known?.inNotes) continue;
      // The same element with the same text has the same words: a paragraph the session changed is
      // rendered as a new element, and the one being typed in is counted every time (typing can
      // change its words without changing its text, a line break between two words).
      const text = block.textContent ?? "";
      if (block === active || !known || known.text !== text) {
        const inNotes = known?.inNotes ?? !!block.closest('.footnotes, .endnotes, [class$="-footnotes"], [class$="-endnotes"]');
        const words = inNotes ? null : blockContentText(block).match(/[\p{L}\p{N}][\p{L}\p{N}'’.-]*/gu);
        known = { text, words: words ? words.length : 0, inNotes };
        this.blockWords.set(block, known);
        if (inNotes) continue;
      }
      count += known.words;
    }
    return count;
  }

  /** In page view, the active block's page and the page total; null in continuous view. */
  pageInfo(): { page: number; total: number } | null {
    if (!this.options.paginated) return null;
    const boxes = this.editRoot.querySelectorAll<HTMLElement>(".page-box:not([data-section-filler])");
    const total = boxes.length;
    const box = this.pageBoxOf(this.activeBlock);
    const page = box ? parseInt(box.dataset.pageNumber || "1", 10) : 1;
    return { page, total };
  }

  // ─── Layout: section page setup ──────────────────────────────────────

  /** The section governing the active block (or the first body block). */
  sectionInfo(): SectionInfo | null {
    if (this.closed) return null;
    const block =
      this.activeBlock && !this.isBandBlock(this.activeBlock) ? this.activeBlock : this.editableList()[0];
    const unid = block?.getAttribute("data-anchor");
    const fullId = unid ? this.unidToFullId.get(unid) : undefined;
    if (!fullId) return null;
    try {
      const parsed = JSON.parse(this.exports.DocxSessionBridge.GetSectionInfo(this.handle, fullId)) as SectionInfo | null;
      return parsed && typeof parsed.sectionUnid === "string" ? parsed : null;
    } catch {
      return null;
    }
  }

  /** Word's Page Setup on the section holding the caret: size, orientation, margins. */
  setPageSetup(op: EditorPageSetup): boolean {
    this.assertOpen();
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetPageSetup !== "function") return false;
    const info = this.sectionInfo();
    if (!info) return false;
    const res = this.parseEdit(bridge.SetPageSetup(this.handle, info.anchorId, JSON.stringify(op)));
    if (!res.success) return false;
    // Geometry is whole-document context (sheet width, page boxes).
    this.remount(this.activeBlock ? this.blockIndex(this.activeBlock) : -1, false);
    return true;
  }

  /**
   * Word's Layout > Columns: set the text columns ({@link ColumnsOp}). `applyTo` is Word's
   * "Apply to"; left out, it is `selection` when text is selected (continuous section breaks go
   * in around it, as Word does) and `section` (the caret's) otherwise. `forward` puts a
   * continuous break at the caret. False, changing nothing, where the engine refuses: columns
   * narrower than half an inch, a header, footer or text box, or a new section while changes
   * are tracked.
   */
  setColumns(op: ColumnsOp, applyTo?: ColumnsApplyTo): boolean {
    this.assertOpen();
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetColumns !== "function") return false;
    const blocks = this.selectedBlocks();
    const first = blocks[0];
    if (!first || this.isBandBlock(first)) return false;
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    const selected = !!sel && sel.rangeCount > 0 && !sel.isCollapsed
      && blocks.some((b) => b.contains(sel.getRangeAt(0).startContainer) || b.contains(sel.getRangeAt(0).endContainer));
    const scope: ColumnsApplyTo = applyTo ?? (selected ? "selection" : "section");
    const last = blocks[blocks.length - 1];

    // Offsets are measured before the blocks are synced (syncing re-renders nothing here, but
    // the spans read the live DOM).
    const firstSpan = selected ? this.blockSpanForSelection(first) : null;
    const lastSpan = selected && last !== first ? this.blockSpanForSelection(last) : firstSpan;
    const caret = trimmedSplitOffset(first, caretOffsetIn(first) ?? 0);
    let startId = this.anchorIdOf(first);
    if (!startId) return false;
    startId = this.syncBlock(first, startId);
    if (!startId) return false;
    let endId = startId;
    if (last !== first) {
      const id = this.anchorIdOf(last);
      endId = id ? this.syncBlock(last, id) ?? "" : "";
      if (!endId) return false;
    }

    let startOffset = 0, endAnchor = "", endOffset = 0;
    if (scope === "forward") startOffset = caret;
    else if (scope === "selection") {
      if (!selected) return false;
      startOffset = firstSpan?.start ?? 0;
      endAnchor = endId;
      endOffset = last === first
        ? (firstSpan ? firstSpan.start + firstSpan.length : 0)
        : (lastSpan ? lastSpan.start + lastSpan.length : 0);
    }
    const res = this.parseEdit(bridge.SetColumns(this.handle, startId, startOffset, JSON.stringify(op),
      scope, endAnchor, endOffset));
    if (!res.success) return false;
    // Columns and any new sections are section wrappers, which only the full render lays out.
    this.remount(this.blockIndex(first), false);
    return true;
  }

  /** Which body section a block is in: page view stamps it on the block or on the column wrapper
   *  around it (a page box carries only its first section's index); the continuous view keeps blocks
   *  inside their section's element. */
  private sectionKeyOf(block: HTMLElement): string {
    return block.closest<HTMLElement>("[data-pagination-section]")?.dataset.paginationSection
      ?? block.closest<HTMLElement>("[data-section-index]")?.dataset.sectionIndex ?? "0";
  }

  /** The section-break anchor that ends the section `block` is in (`sec:body:<unid>`), or null in
   *  the last section (its properties end the body, not a break). */
  private sectionBreakAfter(block: HTMLElement): string | null {
    const id = this.anchorIdOf(block);
    if (!id) return null;
    try {
      const info = JSON.parse(this.exports.DocxSessionBridge.GetSectionInfo(this.handle, id)) as SectionInfo | null;
      if (!info?.sectionUnid) return null;
      const last = this.editableList().filter((b) => !this.isBandBlock(b)).pop();
      if (last && this.sectionKeyOf(last) === this.sectionKeyOf(block)) return null;
      return `sec:body:${info.sectionUnid}`;
    } catch {
      return null;
    }
  }

  /** Remove the section break `breakAnchor` (Word's Delete on a section-break mark) and re-render;
   *  the caret stays in `focusBlock`'s place. */
  private removeBreak(breakAnchor: string, focusBlock: HTMLElement | null): boolean {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.RemoveSectionBreak !== "function") return false;
    const idx = focusBlock ? this.blockIndex(focusBlock) : -1;
    const caret = focusBlock ? caretOffsetIn(focusBlock) ?? 0 : 0;
    if (focusBlock) {
      const id = this.anchorIdOf(focusBlock);
      if (id && !this.syncBlock(focusBlock, id)) return false;
    }
    const res = this.parseEdit(bridge.RemoveSectionBreak(this.handle, breakAnchor));
    if (!res.success) return false;
    const removedFocus = !!focusBlock && (res.removed ?? []).some((a) => a.unid === focusBlock.getAttribute("data-anchor"));
    this.remount(removedFocus ? Math.max(0, idx - 1) : idx, false);
    const target = this.editableList()[removedFocus ? Math.max(0, idx - 1) : idx];
    if (target) placeCaretAtOffset(target, removedFocus ? blockContentText(target).length : caret);
    return true;
  }

  /**
   * Layout > Breaks > Remove section break: remove the break that ends the caret's section (in the
   * last section, the break before it). As in Word, the text before the break joins the section
   * after it and takes that section's layout. False (nothing changed) when there is no break.
   */
  removeSectionBreak(): boolean {
    this.assertOpen();
    const block = this.activeBlock && !this.isBandBlock(this.activeBlock) ? this.activeBlock : null;
    if (!block) return false;
    let breakAnchor = this.sectionBreakAfter(block);
    if (!breakAnchor) {
      // The last section: the break before it ends the section before.
      const body = this.editableList().filter((b) => !this.isBandBlock(b));
      const key = this.sectionKeyOf(block);
      const first = body.findIndex((b) => this.sectionKeyOf(b) === key);
      const before = first > 0 ? body[first - 1] : null;
      breakAnchor = before ? this.sectionBreakAfter(before) : null;
    }
    return breakAnchor ? this.removeBreak(breakAnchor, block) : false;
  }

  /** The line numbering of the section holding the caret, or null when it has none. */
  lineNumbering(): LineNumbering | null {
    return this.sectionInfo()?.lineNumbering ?? null;
  }

  /**
   * Word's Line Numbers: `lineNumbering` (`countBy: 0` turns them off) for the caret's section, or
   * with `applyTo: "document"` for every section, as one edit. They show in the page view.
   */
  setLineNumbering(lineNumbering: LineNumbering, applyTo: "section" | "document" = "section"): boolean {
    this.assertOpen();
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.SetPageSetup !== "function") return false;
    let anchors: string[];
    if (applyTo === "document") {
      // The first body block of each section stands for it: page view stamps a block's section on
      // it, the continuous view keeps blocks inside their section's element.
      const seen = new Map<string, string>();
      for (const block of this.editableList()) {
        if (this.isBandBlock(block) || block.closest("td, th")) continue;
        const key = this.sectionKeyOf(block);
        const id = this.anchorIdOf(block);
        if (id && !seen.has(key)) seen.set(key, id);
      }
      anchors = [...seen.values()];
    } else {
      const info = this.sectionInfo();
      anchors = info ? [info.anchorId] : [];
    }
    if (!anchors.length) return false;
    const op = JSON.stringify({ lineNumbering });
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let ok = true;
    for (const anchor of anchors) {
      if (!this.parseEdit(bridge.SetPageSetup(this.handle, anchor, op)).success) { ok = false; break; }
    }
    if (tx) {
      if (ok) bridge.CommitTransaction!(tx);
      else bridge.RollbackTransaction?.(tx);
    }
    if (!ok) return false;
    this.remount(this.activeBlock ? this.blockIndex(this.activeBlock) : -1, false);
    return true;
  }

  // ─── Header & footer (extended) ──────────────────────────────────────

  /** Word's "Different first page" (`first`) / "Different odd & even pages" (`even`). Under
   *  tracked changes `even` is refused (reported through `onEditFailed`, returns false). */
  setHeaderFooterKindEnabled(kind: "first" | "even", enabled: boolean): boolean {
    this.assertOpen();
    return this.region?.setKindEnabled(kind, enabled) ?? false;
  }

  headerFooterKindEnabled(kind: "first" | "even"): boolean {
    return this.region?.kindEnabled(kind) ?? false;
  }

  /** "First Page Header", "Footer", … for the story a band (or the active page area) shows. */
  headerFooterStoryLabel(which: BandWhich): string {
    return this.region?.storyLabel(which) ?? (which === "header" ? "Header" : "Footer");
  }

  /** Put the caret in the header or footer (Word's "Go to Header / Go to Footer"). */
  goToHeaderFooter(which: BandWhich): boolean {
    this.assertOpen();
    return this.region?.focusStory(which, this.pageBoxOf(this.activeBlock) ?? this.activeBlock) ?? false;
  }

  /** Leave the header/footer and put the caret back in the body. */
  closeHeaderFooter(): void {
    this.assertOpen();
    this.region?.close();
    const body = this.editableList();
    const target =
      this.activeBlock && !this.isBandBlock(this.activeBlock) && this.activeBlock.isConnected
        ? this.activeBlock
        : body[0];
    if (target) placeCaretAtOffset(target, 0);
  }

  /** Which story the caret is in, or null in the body. */
  get activeStoryKind(): BandWhich | null {
    return this.activeStory;
  }

  // ─── Introspection for chrome ────────────────────────────────────────

  /** The document's style definitions (for a styles gallery); empty on older bundles. */
  styles(): StyleInfo[] {
    const bridge = this.exports.DocxSessionBridge;
    if (this.closed || typeof bridge.ListStyles !== "function") return [];
    try {
      const parsed = JSON.parse(bridge.ListStyles(this.handle)) as StyleInfo[] | { error?: string };
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  }

  /** The active block's paragraph style id (from the render), or null. */
  styleAtCaret(): string | null {
    const info = this.paragraphFormatting();
    return info?.effectiveParagraph.styleId ?? info?.directParagraph.styleId ?? null;
  }

  /** Which inline formats the current selection carries — for ribbon button highlighting. */
  queryFormatState(): Record<FormatKey, boolean> {
    const block = this.activeBlock ?? this.editRoot;
    return {
      bold: selectionHasFormat("bold", block),
      italic: selectionHasFormat("italic", block),
      underline: selectionHasFormat("underline", block),
      strike: selectionHasFormat("strike", block),
      code: selectionHasFormat("code", block),
      superscript: selectionHasFormat("superscript", block),
      subscript: selectionHasFormat("subscript", block),
    };
  }

  // ─── Commands by name (editor-commands.ts) ───────────────────────────

  /**
   * Run an editing command by name, with its arguments as a plain object, e.g.
   * `exec("fontSize", { pts: 14 })` or `exec("insertText", { text: "Dear Sir,\n" })`. Returns the
   * command's result (a count, some text; null for most). For hosts that drive the editor from
   * outside: a scripting bridge, a command palette, a macro recorder. Throws an
   * `EditorCommandError` (`unknown_command`, `bad_arguments`, `closed`, `refused`).
   */
  exec(name: string, args: EditorCommandArgs = {}): unknown {
    if (this.closed) throw new EditorCommandError("closed", name, `${name}: the editor is closed`);
    return runEditorCommand(this, name, args);
  }

  /** The commands `exec` knows: name, group, description, arguments and result. */
  static commands(): EditorCommandInfo[] {
    return editorCommands();
  }

  /**
   * Type `text` at the caret in the active block, replacing the selection there, through the
   * engine (one undo step, not simulated keystrokes). Each line break ("\n", "\r\n") starts a
   * new paragraph, as Enter does. With no caret in the active block the text goes at its end.
   * False when there is no active block, the selection spans paragraphs, or the engine refused.
   */
  insertText(text: string): boolean {
    if (this.closed || !this.activeBlock) return false;
    const lines = text.replace(/\r\n?/g, "\n").split("\n");
    for (let i = 0; i < lines.length; i++) {
      if (i > 0) {
        const el: HTMLElement | null = this.activeBlock;
        if (!el?.isConnected) return false;
        if (caretOffsetIn(el) === null) placeCaretAtOffset(el, blockContentText(el).length);
        this.splitAtCaret(el);
        // (the split leaves the caret at the start of the new paragraph, which is now the active one)
        const next = this.focusedBlock();
        if (!next || next === el) return false;
        this.activeBlock = next;
      }
      if (lines[i] !== "" && !this.insertInBlock(lines[i])) return false;
    }
    return true;
  }

  // ─── Own lines and wraps (template tags, markers) ───────────────────

  /** `edit` as one undo step (a session transaction, when the bundle has them). Committed even when
   *  it stops part-way: what was done shows, and one undo takes it all back (as a paste over a
   *  selection across paragraphs). */
  private asOneStep(edit: () => boolean): boolean {
    const bridge = this.exports.DocxSessionBridge;
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    try {
      return edit();
    } finally {
      if (tx) bridge.CommitTransaction!(tx);
    }
  }

  /** The caret at `offset` in `el`'s committed text (the offsets a session op and selectionSpanIn use). */
  private caretAtCommitted(el: HTMLElement, offset: number): void {
    // (focused too: insertText follows the focus to the paragraph a split makes)
    if (el.ownerDocument.activeElement !== el) el.focus({ preventScroll: true });
    this.activeBlock = el;
    placeCaretAtOffset(el, trimBounds(el).leading + offset);
  }

  /** The selection (or the caret) in the active block, in its committed text, and that text's length;
   *  null with no active block or a selection across blocks. */
  private spanInActive(): { block: HTMLElement; start: number; length: number; total: number } | null {
    const block = this.activeBlock;
    if (this.closed || !block?.isConnected || this.selectedBlocks().length > 1) return null;
    const total = trimBounds(block).trimmedLen;
    const span = selectionSpanIn(block)
      ?? { start: trimmedSplitOffset(block, caretOffsetIn(block) ?? blockContentText(block).length), length: 0 };
    return { block, start: span.start, length: span.length, total };
  }

  /**
   * Put `text` in as a paragraph of its own at the caret (at the selection's start), as one undo
   * step: the paragraph is split there when the caret is inside it; at its start or end only the
   * new paragraph is added, and an empty paragraph takes the text. Each line break starts another
   * paragraph. The caret ends after it (the start of the paragraph that follows, if any). False
   * when there is no caret in the document or the engine refused.
   */
  insertOwnLine(text: string): boolean {
    const at = this.spanInActive();
    if (!at) return false;
    return this.asOneStep(() => {
      this.caretAtCommitted(at.block, at.start);
      return this.insertText((at.start > 0 ? "\n" : "") + text + (at.start < at.total ? "\n" : ""));
    });
  }

  /**
   * Put `before` and `after` around the selection, as one undo step. Whole paragraphs (a selection
   * across paragraphs, or all of one): each on a paragraph of its own, before the first and after
   * the last, the caret at the end of the last paragraph wrapped. Part of a paragraph: around it in
   * the line, the caret after it. Nothing selected: `before`, `body` and `after` each on a
   * paragraph of its own at the caret (as insertOwnLine), the caret at the end of `body`'s. False
   * when there is no caret, the selection runs out of a table cell or into one, or the engine
   * refused.
   */
  wrapSelection(before: string, after: string, body = ""): boolean {
    if (this.closed) return false;
    const blocks = this.crossBlockSelection();
    if (blocks) {
      const first = blocks[0], last = blocks[blocks.length - 1];
      if (first.closest("td, th") !== last.closest("td, th")) return false;
      return this.asOneStep(() => this.ownLinesAround(first, last, before, after));
    }
    const at = this.spanInActive();
    if (!at) return false;
    if (at.length > 0 && at.start === 0 && at.start + at.length >= at.total)
      return this.asOneStep(() => this.ownLinesAround(at.block, at.block, before, after));
    if (at.length > 0) {
      return this.asOneStep(() => {
        this.caretAtCommitted(at.block, at.start + at.length);
        if (!this.insertInBlock(after) || !this.activeBlock) return false;
        this.caretAtCommitted(this.activeBlock, at.start);
        if (!this.insertInBlock(before) || !this.activeBlock) return false;
        this.caretAtCommitted(this.activeBlock, at.start + before.length + at.length);
        return true;
      });
    }
    return this.asOneStep(() => {
      const story = this.storyBlocks(at.block);
      const index = story.indexOf(at.block) + (at.start > 0 ? 1 : 0);    // (where `before`'s paragraph will be)
      this.caretAtCommitted(at.block, at.start);
      if (!this.insertText((at.start > 0 ? "\n" : "") + before + "\n" + body + "\n" + after + (at.start < at.total ? "\n" : ""))) return false;
      const bodyBlock = this.activeBlock ? this.storyBlocks(this.activeBlock)[index + 1] : undefined;
      if (bodyBlock) this.caretAtCommitted(bodyBlock, trimBounds(bodyBlock).trimmedLen);
      return true;
    });
  }

  // `before` on a paragraph of its own before `first`, `after` on one after `last` (both of one story;
  // the same block when one paragraph is wrapped); the caret at the end of `last`.
  private ownLinesAround(first: HTMLElement, last: HTMLElement, before: string, after: string): boolean {
    const story = this.storyBlocks(first);
    const firstIndex = story.indexOf(first), lastIndex = story.indexOf(last);
    if (firstIndex < 0 || lastIndex < firstIndex) return false;
    // (the selection let go first, or a caret placed would bring it back; then the end: the blocks
    // before it keep their places)
    this.lastCrossBlockSelection = null;
    this.extendedSelection = null;
    window.getSelection()?.removeAllRanges();
    this.caretAtCommitted(last, trimBounds(last).trimmedLen);
    if (!this.insertText("\n" + after) || !this.activeBlock) return false;
    const start = this.storyBlocks(this.activeBlock)[firstIndex];
    if (!start) return false;
    this.caretAtCommitted(start, 0);
    if (!this.insertText(before + "\n") || !this.activeBlock) return false;
    const end = this.storyBlocks(this.activeBlock)[lastIndex + 1];
    if (end) this.caretAtCommitted(end, trimBounds(end).trimmedLen);
    return true;
  }

  /** The table, row and column of the caret's cell (the row's cells as the DOM has them), or null. */
  private caretCell(): { table: HTMLTableElement; row: number; column: number } | null {
    const cell = this.activeBlock?.closest<HTMLTableCellElement>("td, th");
    const tr = cell?.parentElement as HTMLTableRowElement | null;
    const table = tr?.closest("table");
    if (!cell || !tr || !table) return null;
    return { table, row: Array.from(table.rows).indexOf(tr), column: Array.from(tr.cells).indexOf(cell) };
  }

  /** The first editable paragraph of a cell. */
  private cellBlock(cell: HTMLTableCellElement | undefined): HTMLElement | null {
    return cell ? Array.from(cell.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'))
      .find((b) => b.closest("td, th") === cell) ?? null : null;
  }

  /** `text` put at the start of a cell's first paragraph. */
  private putInCell(cell: HTMLTableCellElement | undefined, text: string): boolean {
    const block = this.cellBlock(cell);
    if (!block) return false;
    this.caretAtCommitted(block, 0);
    return this.insertInBlock(text);
  }

  // After the caret's cell (row, column) is put back: `body` in it when it is empty, the caret at its end.
  private finishInCell(table: HTMLTableElement, row: number, column: number, body: string): void {
    const block = this.cellBlock(table.rows[row]?.cells[column]);
    if (!block) return;
    this.caretAtCommitted(block, 0);
    if (body !== "" && plainBlockText(block).trim() === "") this.insertInBlock(body);
    else this.caretAtCommitted(block, trimBounds(block).trimmedLen);
  }

  /**
   * Put a new row above the caret's table row with `before` in its first cell, and one below it
   * with `after` (a template's row tags: the row between is what is repeated or kept), as one undo
   * step; `body` goes in the caret's cell when it is empty, and the caret ends there. False when
   * the caret is not in a table or a row could not be added.
   */
  wrapTableRow(before: string, after: string, body = ""): boolean {
    const at = this.caretCell();
    if (this.closed || !at) return false;
    const rows = at.table.rows.length;
    const now = this.tableAgain(at.table);
    return this.asOneStep(() => {
      // (after each new row the caret is put back in its own cell: a re-render places it by the
      // paragraph's index, which the new cells before it have moved)
      this.insertTableRow("above");
      if (!this.caretInCell(now(), at.row + 1, at.column)) return false;
      this.insertTableRow("below");
      if (now()?.rows.length !== rows + 2) return false;
      if (!this.putInCell(now()?.rows[at.row + 2]?.cells[0], after)) return false;
      if (!this.putInCell(now()?.rows[at.row]?.cells[0], before)) return false;
      const table = now();
      if (table) this.finishInCell(table, at.row + 1, at.column, body);
      return true;
    });
  }

  /** Finds `table` again after edits (a re-render may draw it anew): the table at its place in the document. */
  private tableAgain(table: HTMLTableElement): () => HTMLTableElement | undefined {
    const index = Array.from(this.container.querySelectorAll("table")).indexOf(table);
    return () => this.container.querySelectorAll("table")[index] ?? undefined;
  }

  /** The caret at the start of a cell's first paragraph; false when there is no such cell. */
  private caretInCell(table: HTMLTableElement | undefined, row: number, column: number): boolean {
    const block = this.cellBlock(table?.rows[row]?.cells[column]);
    if (!block) return false;
    this.caretAtCommitted(block, 0);
    return true;
  }

  /**
   * Put a new column left of the caret's table column with `before` in each row's cell, and one
   * right of it with `after` (a template's cell tags: the column between is what is repeated or
   * kept), as one undo step; a row whose cells are merged across them is left as it is. `body` goes
   * in the caret's cell when it is empty, and the caret ends there. False when the caret is not in
   * a table or a column could not be added.
   */
  wrapTableColumn(before: string, after: string, body = ""): boolean {
    const at = this.caretCell();
    if (this.closed || !at) return false;
    const width = at.table.rows[at.row].cells.length;
    const now = this.tableAgain(at.table);
    return this.asOneStep(() => {
      this.insertTableColumn("left");
      if (!this.caretInCell(now(), at.row, at.column + 1)) return false;    // (as in wrapTableRow)
      this.insertTableColumn("right");
      const rows = now()?.rows.length ?? 0;
      if (now()?.rows[at.row]?.cells.length !== width + 2) return false;
      for (let r = 0; r < rows; r++) {
        if ((now()?.rows[r]?.cells.length ?? 0) <= at.column + 2) continue;
        if (!this.putInCell(now()?.rows[r].cells[at.column + 2], after) || !this.putInCell(now()?.rows[r].cells[at.column], before)) return false;
      }
      const table = now();
      if (table) this.finishInCell(table, at.row, at.column + 1, body);
      return true;
    });
  }

  // ─── Paste ───────────────────────────────────────────────────────────

  /**
   * Paste `content` at the caret in the active block, replacing the selection there, as one undo
   * step: its HTML through the engine (paragraphs, headings, lists, tables, links and pictures, as
   * Word pastes them), else its text, else its picture. `formatting` defaults to
   * `options.pasteFormatting` ("merge"); "text" pastes the text only. A selection across
   * paragraphs is replaced too: deleted, then pasted over, the two one undo step (as Word does),
   * unless typing could not replace it either (into a table or a band): that one is refused.
   * Resolves false when nothing was pasted.
   */
  async pasteContent(content: PasteContent, formatting?: PasteFormatting): Promise<boolean> {
    if (this.closed) return false;
    const cross = this.crossBlockSelection();
    if (cross && this.crossBlockEditable(cross)) {
      const bridge = this.exports.DocxSessionBridge;
      const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
      try {
        if (!this.replaceCrossBlockSelection("")) return false;
        return await this.pasteContent(content, formatting);
      } finally {
        // (committed even when the paste is refused: the deletion shows, and one undo restores all)
        if (tx) bridge.CommitTransaction!(tx);
      }
    }
    const mode = formatting ?? this.options.pasteFormatting ?? "merge";
    const bridge = this.exports.DocxSessionBridge;
    const at = this.pasteTarget();
    if (!at) return false;
    let html = mode === "text" ? "" : content.html ?? "";
    // (merge fields in it, the editor's own or Word's, paste as fields: markers now, fields once it is in)
    let fieldCodes: string[] = [];
    if (html && typeof bridge.InsertField === "function") ({ html, codes: fieldCodes } = extractPastedFields(html));
    // What the paste could not keep (a link, a picture), reported once it is in: a host handler that throws then leaves
    // the paste made (upstream #1911).
    const notKept: EditResultLite["error"][] = [];
    const report = () => { for (const error of notKept.splice(0)) this.reportEditFailure(error); };
    if (html && typeof bridge.InsertHtml === "function") {
      const cleaned = cleanPastedHtml(html, GENERATED_CHROME_SELECTOR);
      if (!cleaned.empty) {
        const images = new Map<string, string | null>();
        if (cleaned.pendingImages.length) {
          // A picture copied from a page comes as its file as well: a lone picture takes those bytes.
          const lone = content.image && cleaned.pendingImages.length === 1 && !(cleaned.doc.body.textContent ?? "").trim()
            ? await blobToDataUrl(content.image) : null;
          for (const src of cleaned.pendingImages) images.set(src, lone ?? await this.fetchPasteImage(src));
          if (!this.stillAt(at)) return false;
        }
        this.settlePastedPictures(cleaned.doc.body, images, at.fullId, notKept);
        this.settlePastedLinks(cleaned.doc.body, at, notKept);
        if (mode !== "keep") this.giveLandingEmphasis(cleaned.doc.body, at);
        this.keepEdgeSpaces(cleaned.doc.body, at);
        const tx = fieldCodes.length && typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
        let res = this.parseEdit(bridge.InsertHtml(this.handle, at.fullId, at.start, at.length, serializePaste(cleaned, images),
          JSON.stringify({ formatting: mode === "keep" ? "keep" : "merge", css: cleaned.css, picturesBefore: at.pictures })),
          { expectRejection: !!content.text });
        if (res.success && fieldCodes.length && !this.restorePastedFields(res, fieldCodes)) {
          // (a field the engine would not take: the paste is undone, and its text pastes instead)
          res = { success: false, error: { code: "invalid_field_code", message: "A pasted merge field could not be put back" } as EditResultLite["error"] };
        }
        if (tx) {
          if (res.success) bridge.CommitTransaction!(tx);
          else bridge.RollbackTransaction?.(tx);
        }
        if (res.success) {
          const done = this.finishPaste(at, res, !!cleaned.doc.body.querySelector("img"));
          report();
          return done;
        }
        // The engine could not take this HTML: its text still pastes, and the host hears why.
        notKept.length = 0;
        if (content.text) this.reportEditFailure(res.error);
      }
    }
    if (content.text && typeof bridge.InsertPastedText === "function") {
      const res = this.parseEdit(bridge.InsertPastedText(this.handle, at.fullId, at.start, at.length, pastedPlainText(content.text)));
      return res.success && this.finishPaste(at, res, false);
    }
    if (content.image && at.length === 0) {
      this.activeBlock = at.block;
      return await this.insertImageFile(content.image);
    }
    return false;
  }

  /**
   * (dAHKxodus fork, upstream #1911's rules for the fork's own paste) Each picture of a paste the session can insert: its
   * image the clipboard held, or found (`images`), a PNG, JPEG, GIF, BMP, TIFF or WebP image (`insertableImage`). The
   * others are taken out and reported in `notKept`, once; the rest of the paste stays.
   */
  private settlePastedPictures(body: HTMLElement, images: ReadonlyMap<string, string | null>, anchorId: string,
    notKept: EditResultLite["error"][]): void {
    let dropped = 0;
    for (const img of Array.from(body.querySelectorAll("img"))) {
      const src = img.getAttribute("src") ?? "";
      const data = /^data:/i.test(src) ? src : images.get(src) ?? null;
      if (data) img.setAttribute("src", data);
      if (!data || insertableImage(img) === null) {
        img.remove();
        dropped++;
      }
    }
    if (dropped) {
      notKept.push({ code: "image_insert_not_supported", anchorId,
        message: `${dropped} pasted picture${dropped > 1 ? "s were" : " was"} not kept: the editor can insert only a picture `
          + "whose image it can read, as a PNG, JPEG, GIF, BMP, TIFF or WebP image" } as EditResultLite["error"]);
    }
  }

  /**
   * (dAHKxodus fork, upstream #1911's rules for the fork's own paste) Each link of a paste as the session can take it
   * (`pastedLinkTarget`): a web or mail address stays, a link to a bookmark of the document becomes `#name`, and any other
   * (a relative address the browser resolved against the host page, a script) is left out, its text kept, and reported.
   * Pasted into a link the paragraph has, a link is left out too, reported where its address is another.
   */
  private settlePastedLinks(body: HTMLElement, at: PasteTarget, notKept: EditResultLite["error"][]): void {
    const links = Array.from(body.querySelectorAll<HTMLAnchorElement>("a[href]"));
    if (!links.length) return;
    const bridge = this.exports.DocxSessionBridge;
    let within: HyperlinkInfo | undefined;
    try {
      const end = at.start + at.length;
      within = typeof bridge.ListHyperlinks === "function"
        ? (JSON.parse(bridge.ListHyperlinks(this.handle, 63)) as HyperlinkInfo[]).find((link) => link.anchorId === at.fullId
          && (at.length > 0 ? link.span.start < end && at.start < link.span.start + link.span.length
            : link.span.start < at.start && at.start < link.span.start + link.span.length))
        : undefined;
    } catch { within = undefined; }
    const unwrap = (a: Element) => a.replaceWith(...Array.from(a.childNodes));
    for (const a of links) {
      const href = a.getAttribute("href") ?? "";
      const target = pastedLinkTarget(href, this.container.ownerDocument);
      if (within) {
        unwrap(a);
        if (!sameAddress(target?.target, within.target)) {
          notKept.push({ code: "invalid_hyperlink_target", anchorId: at.fullId, message: `The pasted link to ${href} `
            + `was not kept: its text is in a link to ${within.target ?? "another place"}` } as EditResultLite["error"]);
        }
      } else if (!target) {
        unwrap(a);
        notKept.push({ code: "invalid_hyperlink_target", anchorId: at.fullId, message: `The pasted link to ${href} `
          + "was not kept: only links to web and mail addresses, and to bookmarks of the document, are" } as EditResultLite["error"]);
      } else a.setAttribute("href", target.kind === "internal" ? `#${target.target}` : target.target);
    }
  }

  /**
   * (dAHKxodus fork) Merge Formatting: text a paste leaves plain takes the bold and italic of the text where it lands, as
   * typed text does (upstream #1911), where it goes into the paragraph's text (one plain paragraph). Given as the
   * paragraph's style, so text the paste sets upright or in normal weight stays so.
   */
  private giveLandingEmphasis(body: HTMLElement, at: PasteTarget): void {
    const blocks = Array.from(body.children);
    if (blocks.length !== 1 || blocks[0].tagName !== "P") return;
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.GetFormatting !== "function") return;
    let runs: FormattingInspection["runs"];
    try {
      runs = (JSON.parse(bridge.GetFormatting(this.handle, at.fullId)) as FormattingInspection).runs ?? [];
    } catch { return; }
    // (the run before the paste, else the one after it, as the engine's landing look)
    const landing = [...runs].reverse().find((r) => r.span.start < at.start)
      ?? runs.find((r) => r.span.start >= at.start + at.length);
    if (!landing) return;
    const p = blocks[0] as HTMLElement;
    if (landing.effective.bold) p.style.fontWeight = "bold";
    if (landing.effective.italic) p.style.fontStyle = "italic";
  }

  /**
   * (dAHKxodus fork) A paste that goes into the paragraph's text (one plain paragraph) keeps the spaces at its ends where
   * text stands beside them: the converter trims a paragraph's first and last text as a page's HTML (upstream #1911,
   * "Bold " pasted before "tail"). Each such space goes in a span of its own, which the converter does not trim. Into an
   * empty paragraph, or at its start or end, they go as before.
   */
  private keepEdgeSpaces(body: HTMLElement, at: PasteTarget): void {
    const blocks = Array.from(body.children);
    if (blocks.length !== 1 || blocks[0].tagName !== "P") return;
    const p = blocks[0];
    const length = this.sessionTextOf(at.fullId)?.length ?? at.text.length;
    const doc = p.ownerDocument;
    const split = (node: ChildNode | null, end: boolean) => {
      if (!node || node.nodeType !== Node.TEXT_NODE) return;
      const text = node as Text;
      const m = (end ? /[ \t\r\n]+$/ : /^[ \t\r\n]+/).exec(text.data);
      if (!m || m[0].length === text.data.length) {
        if (m) { const span = doc.createElement("span"); text.replaceWith(span); span.append(" "); }
        return;
      }
      const span = doc.createElement("span");
      span.append(" ");
      text.data = end ? text.data.slice(0, m.index) : text.data.slice(m[0].length);
      if (end) text.after(span); else text.before(span);
    };
    if (at.start + at.length < length) split(p.lastChild, true);
    if (at.start > 0) split(p.firstChild, false);
  }

  /** Paste HTML at the caret (as `pasteContent`). */
  pasteHtml(html: string, formatting?: PasteFormatting): Promise<boolean> {
    return this.pasteContent({ html }, formatting);
  }

  /** Paste plain text at the caret, taking the formatting where it lands; each line a paragraph. */
  pasteText(text: string): Promise<boolean> {
    return this.pasteContent({ text }, "text");
  }

  /**
   * Paste what the system clipboard holds (the ribbon's Paste): read with the async Clipboard
   * API, which the page must be allowed to use (a WebView2 host grants "clipboard-read").
   */
  async pasteFromClipboard(formatting?: PasteFormatting): Promise<boolean> {
    if (this.closed) return false;
    const clip = typeof navigator !== "undefined" ? navigator.clipboard : undefined;
    const content: PasteContent = {};
    try {
      if (clip && typeof clip.read === "function") {
        for (const item of await clip.read()) {
          if (content.html === undefined && item.types.includes("text/html")) content.html = await (await item.getType("text/html")).text();
          if (content.text === undefined && item.types.includes("text/plain")) content.text = await (await item.getType("text/plain")).text();
          const imageType = item.types.find((t) => t.startsWith("image/"));
          if (!content.image && imageType) content.image = await item.getType(imageType);
        }
      } else if (clip) content.text = await clip.readText();
    } catch (error) {
      this.reportEditFailure({ message: `The clipboard could not be read: ${(error as Error)?.message ?? error}` } as EditResultLite["error"]);
      return false;
    }
    return this.pasteContent(content, formatting);
  }

  /** Where a paste lands: the block holding the selection (else the active one), its typing
   *  committed, the selection measured in the engine's offsets. */
  private pasteTarget(): PasteTarget | null {
    const selection = this.container.ownerDocument.defaultView?.getSelection();
    const block = (selection?.anchorNode ? this.editableBlockOf(selection.anchorNode) : null) ?? this.activeBlock;
    if (!block?.isConnected) return null;
    // (the live selection decides: the remembered cross-block one may be stale once the caret moved)
    const crossBlock = !!selection && !selection.isCollapsed && selection.focusNode
      && this.editableBlockOf(selection.focusNode) !== block;
    if (crossBlock) {
      this.reportEditFailure({ message: "Pasting over a selection that spans paragraphs is not supported yet: select within one paragraph, or delete the selection first" } as EditResultLite["error"]);
      return null;
    }
    const unid = block.getAttribute("data-anchor");
    let fullId = unid ? this.anchorIdOf(block) : undefined;
    if (!unid || !fullId) return null;
    const caret = caretOffsetIn(block);
    const span = selectionSpanIn(block)
      ?? { start: trimmedSplitOffset(block, caret ?? blockContentText(block).length), length: 0 };
    const range = selection?.rangeCount ? selection.getRangeAt(0) : null;
    const pictures = range?.collapsed && block.contains(range.startContainer) ? picturesBefore(block, range) : undefined;
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return null;
    const live = block.isConnected ? block : this.blockForAnchorId(fullId);
    if (!live) return null;
    return { block: live, unid: live.getAttribute("data-anchor") ?? unid, fullId, start: span.start, length: span.length,
      text: blockContentText(live), pictures };
  }

  /**
   * The pasted paragraphs' field markers (see paste-fields.ts) made fields again: each marker
   * deleted and field `codes[i]` put in its place. `res` is brought up to date (the paragraphs'
   * ids, the caret past the same text). False when the engine refused one.
   */
  private restorePastedFields(res: EditResultLite, codes: string[]): boolean {
    const bridge = this.exports.DocxSessionBridge;
    const refs: Array<{ id: string }> = [...(res.modified ?? []), ...(res.created ?? [])];
    // A table pasted is one block whose text is its cells': its paragraphs, which take the fields, are found by
    // their markers (private-use characters only this paste put there).
    let kinds: Record<string, AnchorTargetLite> | null = null;
    try {
      if (typeof bridge.ListAnchors === "function") kinds = (JSON.parse(bridge.ListAnchors(this.handle)) as { anchorIndex: Record<string, AnchorTargetLite> }).anchorIndex;
    } catch { kinds = null; }
    const grid = (id: string) => /^(tbl|tr|tc|col)$|table|row|cell/i.test(kinds?.[id]?.kind ?? "");
    if (kinds && refs.some((r) => grid(r.id))) {
      for (const [id, target] of Object.entries(kinds)) {
        if (target.scope !== "body" || grid(id) || refs.some((r) => r.id === id)) continue;
        const text = this.sessionTextOf(id);
        FIELD_MARK_PATTERN.lastIndex = 0;
        if (text !== null && FIELD_MARK_PATTERN.test(text)) refs.push({ id });
      }
    }
    for (const ref of refs) {
      if (grid(ref.id)) continue;
      let id = ref.id;
      for (;;) {
        const text = this.sessionTextOf(id);
        if (text === null) break;
        // The last marker first: a field then goes in before the ones made already, never at the end of one's
        // result, where the engine would put it inside that field ("«Next Record»«Name»" became Name in NEXT).
        FIELD_MARK_PATTERN.lastIndex = 0;
        let m: RegExpExecArray | null = null;
        for (let x = FIELD_MARK_PATTERN.exec(text); x; x = FIELD_MARK_PATTERN.exec(text)) m = x;
        if (!m) break;
        const code = codes[Number(m[1])];
        const before = text.length;
        const cut = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, id, m.index, m[0].length, "", ""), { expectRejection: true });
        if (!cut.success) return false;
        const cutId = cut.modified?.[0]?.id ?? id;
        const put = code ? this.parseEdit(bridge.InsertField!(this.handle, cutId, m.index, code, ""), { expectRejection: true }) : cut;
        if (!put.success) return false;
        const nextId = put.modified?.[0]?.id ?? cutId;
        const delta = (this.sessionTextOf(nextId)?.length ?? before) - before;
        if (res.caret && res.caret.anchorId === id) {
          res.caret = { anchorId: nextId, offset: res.caret.offset > m.index ? res.caret.offset + delta : res.caret.offset };
        }
        id = nextId;
      }
      ref.id = id;
    }
    return true;
  }

  /**
   * Word-style «Name» text made merge fields: each «Name» in the selected paragraphs (all the
   * document's shown paragraphs when nothing is selected) that is plain text — not a field's
   * result — becomes `MERGEFIELD Name`. For text that was pasted before paste kept fields. One
   * undo step; the number of fields made.
   */
  convertMergeText(): number {
    if (this.closed || typeof this.exports.DocxSessionBridge.InsertField !== "function") return 0;
    const bridge = this.exports.DocxSessionBridge;
    const selected = this.selectedBlocks();
    const sel = this.container.ownerDocument.defaultView?.getSelection();
    const blocks = sel && !sel.isCollapsed && selected.length ? selected : this.editableList();
    const tx = typeof bridge.BeginTransaction === "function" ? bridge.BeginTransaction(this.handle) : 0;
    let made = 0, ok = true;
    try {
      for (const block of blocks) {
        if (!block.isConnected || !blockContentText(block).includes("«")) continue;
        const fullId = this.anchorIdOf(block);
        if (!fullId) continue;
        let id = this.syncBlock(block, fullId);
        if (!id) continue;
        // (the fields' own results, in the session's offsets: «Name» there is a field already)
        const startOf = (f: HTMLElement) => contentOffsetOf(block, f.parentNode!, Array.prototype.indexOf.call(f.parentNode!.childNodes, f));
        const taken = Array.from(block.querySelectorAll<HTMLElement>("[data-field]"))
          .filter((f) => !f.parentElement?.closest("[data-field]"))
          .map((f) => this.sessionSpanOf(block, id!, { start: startOf(f), length: stripBidi(atomText(f) ?? "").length }));
        const text = this.sessionTextOf(id) ?? "";
        const found = Array.from(text.matchAll(/\u00ab([^\u00ab\u00bb{}\\"\n\t]{1,60})\u00bb/g))
          .filter((m) => m[1].trim() && !taken.some((t) => m.index! < t.start + t.length && m.index! + m[0].length > t.start));
        // (last first: the earlier offsets stay as they were)
        for (const m of found.reverse()) {
          const name = m[1].trim();
          const code = `MERGEFIELD ${/[\s]/.test(name) ? `"${name}"` : name}`;
          const cut = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, id, m.index!, m[0].length, "", ""), { expectRejection: true });
          if (!cut.success) { ok = false; break; }
          id = cut.modified?.[0]?.id ?? id;
          const put = this.parseEdit(bridge.InsertField!(this.handle, id, m.index!, code, ""), { expectRejection: true });
          if (!put.success) { ok = false; break; }
          id = put.modified?.[0]?.id ?? id;
          made++;
        }
        if (!ok) break;
      }
    } finally {
      if (tx) {
        if (ok) bridge.CommitTransaction!(tx);
        else bridge.RollbackTransaction?.(tx);
      }
    }
    if (!ok) return 0;
    if (made) this.remount();
    return made;
  }

  /** True when the paste's block is as it was when the paste began (pictures took a while). */
  private stillAt(at: PasteTarget): boolean {
    return at.block.isConnected && blockContentText(at.block) === at.text;
  }

  /** Show the pasted content and put the caret at its end. */
  private finishPaste(at: PasteTarget, res: EditResultLite, pictures: boolean): boolean {
    const caret = res.caret;
    if (!res.created?.length && !pictures) {
      const fresh = this.swapBlock(at.block, at.unid, res.modified?.[0]) ?? (at.block.isConnected ? at.block : null);
      if (fresh) {
        this.activeBlock = fresh;
        placeCaretAtOffset(fresh, caret?.offset ?? 0);
      }
    } else {
      // Image parts are not in the block-render shell: only a full render shows pasted pictures.
      this.refreshAfter(at.block, this.blockIndex(at.block), false, pictures);
      const el = caret ? this.blockForAnchorId(caret.anchorId) : null;
      if (el) {
        this.activeBlock = el;
        placeCaretAtOffset(el, caret!.offset);
      }
    }
    const first = res.modified?.[0];
    this.options.onEdit?.({ anchorId: first?.id ?? at.fullId, unid: first?.unid ?? at.unid });
    return true;
  }

  /** The editable block an anchor id names, after a render. */
  private blockForAnchorId(anchorId: string): HTMLElement | null {
    const unid = anchorId.slice(anchorId.lastIndexOf(":") + 1);
    return this.editableList().find((el) => el.getAttribute("data-anchor") === unid || this.anchorIdOf(el) === anchorId) ?? null;
  }

  /** A pasted picture's bytes as a `data:` URL: fetched from the web, else from the host. */
  private async fetchPasteImage(src: string): Promise<string | null> {
    if (/^https?:/i.test(src)) {
      const abort = new AbortController();
      const timer = setTimeout(() => abort.abort(), 5000);
      try {
        const response = await fetch(src, { signal: abort.signal });
        const blob = response.ok ? await response.blob() : null;
        if (blob?.type.startsWith("image/")) return await blobToDataUrl(blob);
      } catch {
        /* a page that does not allow it (CORS): the host may still fetch it */
      } finally {
        clearTimeout(timer);
      }
    }
    try {
      return (await this.options.resolvePasteImage?.(src)) ?? null;
    } catch {
      return null;
    }
  }

  /** One line of insertText: replace the selection, or insert at the caret, in the active block. */
  private insertInBlock(text: string): boolean {
    const block = this.activeBlock;
    if (!block?.isConnected || this.selectedBlocks().length > 1) return false;
    const unid = block.getAttribute("data-anchor");
    if (!unid) return false;
    let fullId = this.anchorIdOf(block);
    if (!fullId) return false;
    // (measured before the sync, which commits pending typing; both in the committed text's offsets)
    const caret = caretOffsetIn(block);
    const span = selectionSpanIn(block)
      ?? { start: trimmedSplitOffset(block, caret ?? blockContentText(block).length), length: 0 };
    const { leading } = trimBounds(block);
    const committed = blockContentText(block).slice(leading);
    fullId = this.syncBlock(block, fullId);
    if (!fullId) return false;
    const bridge = this.exports.DocxSessionBridge;
    let start = span.start;
    let res = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, fullId, span.start, span.length, text),
      span.length === 0 ? { expectRejection: true } : undefined);
    if (!res.success && span.length === 0 && committed.length > 0) {
      // The engine inserts only at a run boundary or inside a plain run (not inside a link or a
      // field): replace a neighbouring character with itself plus the text, as typing does.
      if (start > 0) {
        start -= 1;
        res = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, fullId, start, 1, committed[start] + text));
        start += 1;
      } else {
        res = this.parseEdit(bridge.ReplaceTextAtSpan(this.handle, fullId, 0, 1, text + committed[0]));
      }
    } else if (!res.success && span.length === 0) {
      this.reportEditFailure(res.error);
    }
    if (!res.success) return false;
    const fresh = this.swapBlock(block, unid, res.modified?.[0]) ?? (block.isConnected ? block : null);
    if (!fresh) return false;
    this.activeBlock = fresh;
    placeCaretAtOffset(fresh, start + text.length);
    return true;
  }

  /** The editable block holding the focus, if any (after a command that moved it). */
  private focusedBlock(): HTMLElement | null {
    const active = this.container.ownerDocument.activeElement;
    return active instanceof HTMLElement && active.isContentEditable && active.hasAttribute("data-anchor")
      && this.container.contains(active) ? active : null;
  }

  /**
   * The body's text: a line for each paragraph and table cell (in document order; notes, headers
   * and footers left out). An empty paragraph is an empty line.
   */
  documentText(): string {
    if (this.closed) return "";
    return this.editableList()
      .filter((b) => !b.closest('.footnotes, .endnotes, [class$="-footnotes"], [class$="-endnotes"]'))
      .map((b) => plainBlockText(b))
      .join("\n");
  }

  /** The text of the paragraph (or cell) at the caret; "" when there is none. */
  paragraphText(): string {
    return this.closed || !this.activeBlock ? "" : plainBlockText(this.activeBlock);
  }

  /** The selected text, a line for each paragraph it covers; "" when nothing is selected in the
   *  document. */
  selectedText(): string {
    if (this.closed) return "";
    const cells = this.serializeCellSelection();
    if (cells) return cells.text;
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return "";
    const range = sel.getRangeAt(0);
    if (!this.container.contains(range.commonAncestorContainer)) return "";
    return this.selectedBlocks().map((b) => {
      const text = blockContentText(b);
      const from = b.contains(range.startContainer) ? contentOffsetOf(b, range.startContainer, range.startOffset) : 0;
      const to = b.contains(range.endContainer) ? contentOffsetOf(b, range.endContainer, range.endOffset) : text.length;
      return text.slice(Math.min(from, to), Math.max(from, to)).replace(/\u00a0/g, " ");
    }).join("\n");
  }

  /** Put the caret at the start or end of the body or of the active paragraph. False when there
   *  is no paragraph to go to. */
  moveCaret(to: "documentStart" | "documentEnd" | "paragraphStart" | "paragraphEnd"): boolean {
    if (this.closed) return false;
    const blocks = this.editableList();
    const target = to === "documentStart" ? blocks[0]
      : to === "documentEnd" ? blocks[blocks.length - 1]
        : this.activeBlock;
    if (!target?.isConnected) return false;
    this.activeBlock = target;
    const { leading } = trimBounds(target);
    placeCaretAtOffset(target, to.endsWith("Start") ? leading : blockContentText(target).length);
    return true;
  }

  /** Re-render one block from the live session by EditResult ref, swapping it in place. */
  /** The drawings page view lifted out of `block` into its page box, in their paragraph order. */
  private liftedDrawingsOf(block: HTMLElement): HTMLElement[] {
    const doc = block.ownerDocument;
    const point = (el: HTMLElement): Range => {
      const home = liftedDrawingHomes.get(el)!;
      const r = doc.createRange();
      r.setStart(home.parent, Math.min(home.index, home.parent.childNodes.length));
      return r;
    };
    return (this.liftedDrawingsDuringWiring
      ?? Array.from(this.container.querySelectorAll<HTMLElement>("[data-docx-drawing-anchor]")))
      .filter((el) => { const home = liftedDrawingHomes.get(el); return !!home && block.contains(home.parent) && !block.contains(el); })
      .sort((a, b) => point(a).compareBoundaryPoints(Range.START_TO_START, point(b)));
  }

  /**
   * A block re-rendered in page view brings its floating drawings back inside it, while the copies
   * page view lifted out of the old block stay in the page box. Put the fresh drawings where the old
   * ones stood (the next full layout places them exactly) and drop the old ones; when they no longer
   * pair up, lay the page out again.
   */
  private reliftDrawings(lifted: HTMLElement[], fresh: Node[]): void {
    const drawings = fresh.flatMap((node) => node.nodeType === 1
      ? Array.from((node as HTMLElement).querySelectorAll<HTMLElement>("[data-docx-drawing-anchor]")) : [])
      .filter((el) => !el.parentElement?.closest("[data-docx-drawing-anchor]"));
    // Same drawings, same placement (a text edit): reuse where page view put them (the host it
    // records is page view's own note, not placement). Anything else
    // (undo of a move, a new wrap) needs the layout run again.
    const placement = (el: HTMLElement): string => Array.from(el.attributes)
      .filter((a) => a.name.startsWith("data-docx-anchor-") && a.name !== "data-docx-anchor-host").map((a) => `${a.name}=${a.value}`).sort().join(";");
    if (drawings.length !== lifted.length || drawings.some((d, i) => placement(d) !== placement(lifted[i]))) {
      for (const old of lifted) old.remove();
      if (!this.pendingDrawingLayout) {
        this.pendingDrawingLayout = true;
        queueMicrotask(() => {
          this.pendingDrawingLayout = false;
          if (this.closed) return;
          // Lay the pages out again, the caret staying where it was.
          const block = this.activeBlock?.isConnected ? this.activeBlock : null;
          const anchorId = block ? this.anchorIdOf(block) : null;
          const offset = block ? caretOffsetIn(block) : null;
          this.remount(-1, false);
          const back = anchorId ? this.blockForAnchorId(anchorId) : null;
          if (back) {
            this.activeBlock = back;
            back.focus({ preventScroll: true });
            placeCaretAtOffset(back, offset ?? 0);
          }
        });
      }
      return;
    }
    drawings.forEach((drawing, i) => {
      const old = lifted[i];
      const parent = drawing.parentNode!;
      liftedDrawingHomes.set(drawing, { parent, index: Array.prototype.indexOf.call(parent.childNodes, drawing) });
      for (const attr of Array.from(old.attributes)) drawing.setAttribute(attr.name, attr.value);
      old.replaceWith(drawing);
    });
  }
  private pendingDrawingLayout = false;

  /** Show `el` again from the session where its page could not be given the addresses the session kept
   *  (`keepAddressesTheSessionKept`): `swapBlock`, or, where the session gives no render of the block alone, the whole
   *  story again (`refreshAfter`), so the page keeps no text the session does not hold. The block is then found again by
   *  its anchor in that story: a header's or footer's blocks are not the body's. */
  private showAgain(el: HTMLElement, ref: AnchorRef | undefined, focus: boolean, caret: number | null, announce = true): void {
    const anchorId = ref?.id ?? this.anchorIdOf(el) ?? "";
    const oldUnid = el.getAttribute("data-anchor") ?? "", unid = ref?.unid ?? oldUnid;
    if (this.swapBlock(el, oldUnid, ref, focus, caret, announce)) return;
    // (the block the remount takes away commits nothing as it loses the focus, as in `remountSplitParagraph`)
    const band = this.region?.bandOf(el), index = focus ? this.editableList().indexOf(el) : -1, replacing = this.replacing;
    this.replacing = true;
    try { this.refreshAfter(el, index, false, true); }
    finally { this.replacing = replacing; }
    const blocks = band ? Array.from(this.region!.blockRootOf(band)?.querySelectorAll<HTMLElement>("[data-anchor]") ?? [])
      : this.editableList();
    const shown = blocks.find((block) => this.anchorIdOf(block) === anchorId);
    if (focus && shown && caret !== null) selectRange(shown, caret, 0);
    if (announce) this.options.onEdit?.({ anchorId, unid });
  }

  /** Re-render one block from the live session by EditResult ref, swapping it in place; with `caret`, a caret offset in
   *  its text (past the first `islands` of the islands there, `placeCaretPast`), the caret goes there before the host
   *  hears of the edit, so a host that moves the focus keeps it. Without `announce`, the host does not hear of it here:
   *  the edit is a flush the command announces itself (`syncBlock`). */
  private swapBlock(oldEl: HTMLElement, oldUnid: string, ref?: AnchorRef, focus = true, caret: number | null = null,
    announce = true, islands?: number): HTMLElement | null {
    const inBand = this.isBandBlock(oldEl);
    const anchorId = ref?.id ?? this.anchorIdOf(oldEl);
    const newUnid = ref?.unid ?? oldUnid;
    if (!anchorId) return null;
    const fresh = this.renderInto(anchorId);
    if (fresh && this.remountSplitParagraph(oldEl, fresh, focus ? oldEl : null)) {
      // Unfocused, the block is still the one edited (`replaceAll` follows it), not the one the caret was in.
      if (!focus) this.activeBlock = this.editableList().find((block) => block.getAttribute("data-anchor") === newUnid) ?? null;
      if (caret !== null && this.activeBlock) placeCaretPast(this.activeBlock, caret, islands);
      if (announce) this.options.onEdit?.({ anchorId, unid: newUnid });
      return this.activeBlock;
    }
    if (!fresh || !this.replaceNode(oldEl, fresh)) return null;
    // A band block resolves through its stamped `data-hf-anchor`, never the unid map — and its
    // unid can collide with another part's, so writing it here would corrupt that entry.
    if (!inBand) {
      this.unidToFullId.delete(oldUnid);
      this.unidToFullId.set(newUnid, anchorId);
    }
    // Stamp BEFORE wiring so wireBlock's own resolution sees the authoritative id.
    if (inBand) this.region!.adoptBlock(fresh, anchorId);
    this.wireBlock(fresh);
    this.activeBlock = fresh;
    // The throwaway render numbers citation markers from 1 — repair in place.
    this.maybeRenumberNotes(fresh);
    if (inBand) this.region!.afterStoryEdit(fresh);
    if (caret !== null) placeCaretPast(fresh, caret, islands);
    if (announce) this.options.onEdit?.({ anchorId, unid: newUnid });
    return fresh;
  }

  /**
   * Full-document HTML from the live session. Prefers the session-attached
   * `RenderHtml` bridge — the saved bytes never cross the JS/WASM boundary
   * (two multi-MB copies per remount on a large doc) — and falls back to
   * Save + ConvertDocxToHtmlComplete for older WASM bundles. Both paths use
   * the same option profile, so the rendered HTML is identical.
   */
  /** The editor's render profile, as the comment-aware bridge endpoints take it. */
  private editorRenderProfile(): string {
    return JSON.stringify({
      cssPrefix: this.options.cssPrefix,
      fabricateClasses: this.options.fabricateClasses,
      paginated: this.options.paginated,
      scale: this.options.scale,
      renderTrackedChanges: this.renderTrackedChanges,
      comments: this.options.comments,
      // (cross-references come marked, so they stay whole and Ctrl+click follows them)
      referenceFields: true,
      // (and page breaks, so the continuous view's Ctrl+PgUp / Ctrl+PgDn can find the pages)
      pageBreaks: true,
    });
  }

  /**
   * Full-document HTML from the live session. Prefers the session-attached
   * `RenderEditorHtml` (comment-aware) or `RenderHtml` bridge — the saved bytes never cross the
   * JS/WASM boundary — and falls back to `ConvertDocxToHtmlComplete` over `bytes` (the opened
   * document on first paint, else a fresh save) for older WASM bundles. Every path uses the
   * same option profile, so the rendered HTML is identical.
   */
  private renderFullHtml(bytes?: Uint8Array): string {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.RenderEditorHtml === "function") {
      const html = bridge.RenderEditorHtml(this.handle, this.editorRenderProfile());
      if (html.charCodeAt(0) !== 0x7b) return html;
    }
    if (this.options.comments) {
      // Only the bytes path can render comment markup on a bundle without RenderEditorHtml.
      const source =
        bytes ??
        (typeof bridge.SaveWithAnchorIds === "function"
          ? bridge.SaveWithAnchorIds(this.handle)
          : bridge.Save(this.handle));
      return this.exports.DocumentConverter.ConvertDocxToHtmlComplete(
        ...completeArgs(
          source, this.options.cssPrefix, this.options.fabricateClasses,
          this.options.paginated, this.options.scale, this.renderTrackedChanges, true,
        ),
      );
    }
    if (typeof bridge.RenderHtmlForReview === "function") {
      const html = bridge.RenderHtmlForReview(
        this.handle,
        this.options.cssPrefix,
        this.options.fabricateClasses,
        this.options.paginated,
        this.options.scale,
        this.renderTrackedChanges,
      );
      if (html.charCodeAt(0) !== 0x7b) return html;
    }
    if (typeof bridge.RenderHtml === "function") {
      const html = bridge.RenderHtml(
        this.handle,
        this.options.cssPrefix,
        this.options.fabricateClasses,
        this.options.paginated,
        this.options.scale,
      );
      if (html.charCodeAt(0) !== 0x7b /* not an error object */) return html;
    }
    // Fallback only (no RenderHtml on this bridge, or it errored). These bytes are re-rendered and
    // discarded, and the re-render has to resolve to the SAME anchors the live session holds — a
    // content change re-derives a block's content-hashed unid, which would leave it unwired. So ask
    // for the Unid-bearing save here, and here only; DocxEditor.save() stays clean.
    const source =
      bytes ??
      (typeof bridge.SaveWithAnchorIds === "function"
        ? bridge.SaveWithAnchorIds(this.handle)
        : bridge.Save(this.handle));
    return this.exports.DocumentConverter.ConvertDocxToHtmlComplete(
      ...completeArgs(
        source, this.options.cssPrefix, this.options.fabricateClasses,
        this.options.paginated, this.options.scale, this.renderTrackedChanges, false,
      ),
    );
  }

  /** Editable BODY blocks in document order (band blocks are enumerated by `ownerRoot`). In page
   *  view a live story sits INSIDE a page box, so it is excluded here explicitly — a remount
   *  rebuilds the pages without it, and a focus index that counted it would land one block off. */
  private editableList(): HTMLElement[] {
    const all = Array.from(this.editRoot.querySelectorAll<HTMLElement>('[data-anchor][contenteditable="true"]'));
    // (the few blocks in a header or footer band, found once: a closest() per block was most of
    // this list's cost on a long document, and an Undo asks for it several times)
    const inBands = this.editRoot.querySelectorAll<HTMLElement>(
      '[data-hf-band][data-anchor][contenteditable="true"], [data-hf-band] [data-anchor][contenteditable="true"]');
    if (inBands.length === 0) return all;
    const skip = new Set(Array.from(inBands));
    return all.filter((el) => !skip.has(el));
  }

  /** `el`'s index among its story's blocks (`storyBlocks`): for a body block, without the blocks of a story page view
   *  shows live inside a page box. A remount restores the focus by that index among the body's blocks, so counting such a
   *  story's blocks in it put the caret as many blocks on. */
  private blockIndex(el: HTMLElement): number {
    return this.storyBlocks(el).indexOf(el);
  }

  /**
   * True when an edit produced or touched a list item (kind "li"). List markers and
   * numbering CONTINUATION need whole-document context, which a single-block render lacks
   * (every item would render as "1."), so such edits re-render the whole document.
   */
  private affectsList(res: EditResultLite): boolean {
    return [...(res.modified ?? []), ...(res.created ?? [])].some((r) => r.kind === "li");
  }

  // ─── Incremental structural reconcile ─────────────────────────────────
  //
  // After a structural op (insert table/row/col, footnote, delete block, undo/redo)
  // the DOM is patched from a unit-sequence diff against the session's render plan
  // instead of remounting the whole document (~3 s of full-document conversion on a
  // 350-block file). Full remount remains the universal FALLBACK: any ambiguity,
  // unsupported bridge, paginated mode, list-membership change, or thrown error
  // lands there — correctness never depends on the diff being right.

  /** True when the bridge carries the reconcile trio and the mode allows patching. */
  private canReconcile(): boolean {
    const b = this.exports.DocxSessionBridge;
    return (
      !this.options.paginated &&
      typeof b.ListBlocks === "function" &&
      typeof b.RenderBlocksHtml === "function" &&
      typeof b.ListNotes === "function"
    );
  }

  /** The body's top-level unit nodes in document order: `[data-anchor]` elements not
   *  nested in another unit (cell paragraphs collapse into their table) and not in the
   *  notes sections. */
  private bodyUnitNodes(): HTMLElement[] {
    const root = this.editRoot;
    const all = Array.from(root.querySelectorAll<HTMLElement>("[data-anchor]"));
    // (the nested and the notes' units, found once: two closest() per unit were a good part of
    // a long document's Undo; :scope keeps an anchored element above the root out of it)
    const skip = new Set(Array.from(root.querySelectorAll<HTMLElement>(
      ":scope [data-anchor] [data-anchor], :scope section.footnotes [data-anchor], :scope section.endnotes [data-anchor], "
      + ":scope section.footnotes[data-anchor], :scope section.endnotes[data-anchor]")));
    return skip.size === 0 ? all : all.filter((el) => !skip.has(el));
  }

  /** The DOM diff token for a body unit node (see editor-reconcile.tokenOf). */
  private static domTokenOf(el: HTMLElement): string {
    const unid = el.getAttribute("data-anchor") ?? "";
    const sig = el.getAttribute("data-render-sig");
    return sig ? `${unid}|${sig}` : unid;
  }

  /** The kind a body unit node would have in the plan (only 'li'/'tbl' matter to the
   *  remount guard). */
  private static domKindOf(el: HTMLElement): string {
    if (el.tagName === "TABLE") return "tbl";
    return listMarkerOf(el) ? "li" : "p";
  }

  private static listMarkerText(el: Element | null): string | null {
    const m = el ? listMarkerOf(el) : null;
    return m ? m.textContent : null;
  }

  /**
   * Incrementally patch the DOM from the session's render plan; falls back to
   * {@link remount} whenever it cannot prove the patch correct. Same focus contract
   * as remount.
   */
  private reconcile(focusIndex = -1, caretAtEnd = false,
    head: { unid: string; text: string; islands: number } | null = null): void {
    this.clearCellSelection();
    // The body block the ribbon and caret are on, and where the caret is in it: a repaint that rebuilds that block (a
    // table re-rendered around the active cell, any remount) puts both back, so the next key still reaches the editor.
    const active = this.activeBlock;
    const before = active && focusIndex < 0 ? this.editableList() : [];
    const index = active ? before.indexOf(active) : -1;
    const caret = index >= 0 && active!.ownerDocument.activeElement === active ? caretOffsetIn(active!) ?? 0 : null;
    const putBack = (): void => {
      if (index < 0 || active!.isConnected) return;
      const target = this.blockAfterRepaint(before, index, head);
      this.activeBlock = target?.block ?? null;
      // Focus elsewhere (a ribbon button) stays there.
      if (target && caret !== null)
        target.islands === undefined ? placeCaretAtOffset(target.block, target.offset ?? caret)
          : placeCaretPast(target.block, target.offset!, target.islands);
    };
    const remount = (): void => {
      this.remount(focusIndex, caretAtEnd);
      putBack();
      if (index >= 0) this.syncRegionToBody(this.activeBlock ?? undefined);
    };
    // (dAHKxodus fork) page view reconciles in place where it can (reconcileInPlace)
    const inPlace = !this.canReconcile();
    if (inPlace && !this.canReconcileInPlace()) {
      remount();
      return;
    }
    try {
      if (!(inPlace ? this.reconcileInPlace() : this.reconcileCore())) {
        remount();
        return;
      }
    } catch (err) {
      this.lastReconcileFallback = `threw: ${err instanceof Error ? err.message : String(err)}`;
      remount();
      return;
    }
    if (focusIndex >= 0) {
      const blocks = this.editableList();
      const target = blocks[Math.min(focusIndex, blocks.length - 1)];
      if (target) {
        this.activeBlock = target;
        placeCaretAtOffset(target, caretAtEnd ? (target.textContent ?? "").length : 0);
      }
    } else if (this.activeBlock === active) {
      putBack();
    }
    timed("reconcile:region", () => this.syncRegionToBody(this.activeBlock ?? undefined));
    this.gutter?.schedule();
  }

  /** Page view's reconcile needs the plan and the single-block render. */
  private canReconcileInPlace(): boolean {
    const b = this.exports.DocxSessionBridge;
    return !!this.options.paginated && typeof b.ListBlocks === "function";
  }

  /** The notes as the last full render or reconcile in page view saw them (their tokens). */
  private planNotesKey: string | null = null;

  private static notesKeyOf(plan: RenderPlan): string {
    return JSON.stringify([plan.footnotes.map(tokenOf), plan.endnotes.map(tokenOf)]);
  }

  /**
   * Page view's reconcile (after Undo or Redo, or an op that re-renders): when every change is
   * a body paragraph changed in place — an undone format or case change, say — swap those
   * paragraphs where they are, as an edit in one paragraph does in page view (the pages are not
   * laid out again). Anything a swap cannot show asks for the full render: paragraphs added,
   * removed or moved, a table or a list item changed, a paragraph split across two pages, the
   * notes changed, or very many paragraphs changed.
   */
  private reconcileInPlace(): boolean {
    // A paragraph whose text the session refused (`restoreBlock`) keeps its plan signature: kept in place, it would keep the
    // refused text, and every later commit would make that edit again. The pages are laid out anew, as upstream's page
    // view always does.
    if (this.activeBlock?.isConnected && holdsUncommittedEdit(this.activeBlock)) return this.bail("page view: the active paragraph holds an edit the session does not");
    timed("reconcile:anchors", () => this.refreshAnchorMap());
    const plan = timed("reconcile:plan", () => JSON.parse(this.renderPlanJson()) as RenderPlan & { error?: string });
    if (plan.error) return this.bail(`plan error: ${plan.error}`);
    const notesKey = DocxEditor.notesKeyOf(plan);
    if (this.planNotesKey === null || notesKey !== this.planNotesKey) return this.bail("page view: notes changed (or not known)");
    // A paragraph split across pages is there twice (one piece on each page): count it once.
    const count = new Map<string, number>();
    const oldNodes: HTMLElement[] = [];
    timed("reconcile:nodes", () => {
      for (const el of this.bodyUnitNodes()) {
        const unid = el.getAttribute("data-anchor") ?? "";
        const n = (count.get(unid) ?? 0) + 1;
        count.set(unid, n);
        if (n === 1) oldNodes.push(el);
      }
    });
    const diff = timed("reconcile:diff", () => diffUnits(oldNodes.map(DocxEditor.domTokenOf), plan.body));
    const n = diff.substituted.length;
    const shape = `+${diff.added.length} -${diff.removed.length} ~${n} moved=${diff.moved.length}`;
    if (diff.moved.length > 0) return this.bail(`page view: ${shape}`);
    if (diff.added.length !== n || diff.removed.length !== n) return this.reconcileStructural(plan, oldNodes, count, diff, shape);
    if (n > 200) return this.bail(`page view: ${n} paragraphs changed`);
    const swaps: Array<{ old: HTMLElement; fresh: HTMLElement; sig?: string }> = [];
    const endRender = startSpan("reconcile:render");
    try {
      for (const { oldIndex, newIndex } of diff.substituted) {
        const old = oldNodes[oldIndex]!;
        if ((count.get(old.getAttribute("data-anchor") ?? "") ?? 0) > 1) return this.bail("page view: a changed paragraph is split across pages");
        if (DocxEditor.domKindOf(old) !== "p" || ["li", "tbl", "tr", "tc"].includes(plan.body[newIndex]!.kind)) return this.bail("page view: a table or list item changed");
        const fresh = this.renderInto(plan.body[newIndex]!.id);
        if (!fresh || !fresh.hasAttribute("data-anchor")) return this.bail(`page view: unrenderable ${plan.body[newIndex]!.id}`);
        fresh.removeAttribute("xmlns");
        swaps.push({ old, fresh, sig: plan.body[newIndex]!.sig });
      }
    } finally { endRender(); }
    const endSwap = startSpan("reconcile:swap");
    try {
      for (const { old, fresh, sig } of swaps) {
        const wasActive = this.activeBlock === old;
        if (!this.replaceNode(old, fresh)) return this.bail("page view: swap failed");
        // The plan's signature, as a mount stamps it: without one the paragraph never matches
        // the plan again and every later Undo or Redo renders it once more (and, pages apart
        // from the one that changed, widens the diff).
        if (sig) fresh.setAttribute("data-render-sig", sig);
        this.wireBlock(fresh);
        this.maybeRenumberNotes(fresh);
        if (wasActive) this.activeBlock = fresh;
      }
    } finally { endSwap(); }
    if (this.activeBlock && !this.activeBlock.isConnected) this.activeBlock = null;
    this.lastReconcileFallback = null;
    return true;
  }

  /**
   * Page view's reconcile when paragraphs were added or removed (an undone Enter or paste, a
   * redone delete): the removed ones leave the pages, then the pages from the first one touched
   * are laid out again from the session, as after an edit that overfills a page (refitSlice), so
   * the pages fill up or spill over as Word's do. False (the whole document) when the slice
   * cannot, when a list item came or went (its siblings' numbers move), when a unit's section
   * changed (a section break), or for many changes.
   */
  private reconcileStructural(plan: RenderPlan, oldNodes: HTMLElement[], count: ReadonlyMap<string, number>,
    diff: ReturnType<typeof diffUnits>, shape: string): boolean {
    const pageRoot = this.editRoot;
    if (diff.added.length + diff.removed.length > 400) return this.bail(`page view: ${shape}`);
    const subOld = new Set(diff.substituted.map((s) => s.oldIndex));
    const subNew = new Set(diff.substituted.map((s) => s.newIndex));
    const pureAdded = diff.added.filter((j) => !subNew.has(j));
    const pureRemoved = diff.removed.filter((i) => !subOld.has(i));
    if (pureAdded.some((j) => plan.body[j]!.kind === "li") || pureRemoved.some((i) => DocxEditor.domKindOf(oldNodes[i]!) === "li")) {
      return this.bail(`page view: a list item came or went (${shape})`);
    }
    for (const { oldIndex, newIndex } of diff.substituted) {
      if (DocxEditor.domKindOf(oldNodes[oldIndex]!) === "li" || plan.body[newIndex]!.kind === "li") return this.bail(`page view: a list item changed (${shape})`);
    }
    // A kept unit in another section than it was: a section break came or went.
    for (const [j, i] of diff.keep) {
      const was = oldNodes[i]!.closest<HTMLElement>("[data-pagination-section]")?.dataset.paginationSection;
      if (was !== undefined && Number(was) !== (plan.body[j]!.section ?? 0)) return this.bail(`page view: sections changed (${shape})`);
    }
    const boxes = Array.from(pageRoot.querySelectorAll<HTMLElement>(":scope > .page-box"));
    const pageOf = (el: Element | null | undefined) => el ? boxes.indexOf(el.closest<HTMLElement>(".page-box") as HTMLElement) : -1;
    // The DOM node shown for each plan index that keeps or swaps one.
    const nodeOfNew = new Map<number, HTMLElement>();
    for (const [j, i] of diff.keep) nodeOfNew.set(j, oldNodes[i]!);
    for (const { oldIndex, newIndex } of diff.substituted) nodeOfNew.set(newIndex, oldNodes[oldIndex]!);
    const touched: number[] = [];
    const touch = (page: number) => { if (page >= 0) touched.push(page); };
    // A new unit's page: where the unit before it (or after it) is shown.
    for (const j of pureAdded) {
      let k = j - 1;
      while (k >= 0 && !nodeOfNew.has(k)) k--;
      if (k >= 0) { touch(pageOf(nodeOfNew.get(k))); continue; }
      k = j + 1;
      while (k < plan.body.length && !nodeOfNew.has(k)) k++;
      touch(pageOf(nodeOfNew.get(k)));
    }
    // A removed or changed unit leaves its page (both pieces of a table across two pages); the
    // slice renders the changed ones afresh.
    const removedEls: HTMLElement[] = [];
    for (const i of diff.removed) {
      const unid = oldNodes[i]!.getAttribute("data-anchor") ?? "";
      const pieces = (count.get(unid) ?? 0) > 1
        ? Array.from(pageRoot.querySelectorAll<HTMLElement>(".page-content [data-anchor]"))
          .filter((el) => el.getAttribute("data-anchor") === unid && !el.parentElement?.closest("[data-anchor]"))
        : [oldNodes[i]!];
      for (const el of pieces) { touch(pageOf(el)); removedEls.push(el); }
    }
    if (touched.length === 0) return this.bail(`page view: changes on no page (${shape})`);
    const first = Math.min(...touched), last = Math.max(...touched);
    const replacing = this.replacing;
    this.replacing = true;    // (a focused block going away must not commit again)
    try {
      for (const el of removedEls) {
        // (its generated wrapper too: a bordered paragraph's box, a table's alignment div)
        let n: HTMLElement = el;
        while (n.parentElement && n.parentElement.tagName === "DIV" && !n.parentElement.classList.contains("page-content")
          && !n.parentElement.hasAttribute("data-anchor") && !n.parentElement.hasAttribute("data-section-index")
          && n.parentElement.childElementCount === 1) n = n.parentElement;
        n.remove();
      }
    } finally { this.replacing = replacing; }
    if (this.activeBlock && !this.activeBlock.isConnected) this.activeBlock = null;
    let sliced = false;
    try { sliced = timed("reconcile:slice", () => this.refitSlice(pageRoot, first, last, plan)); }
    catch (err) { this.lastPageSliceSkip = `threw: ${err instanceof Error ? err.message : String(err)}`; }
    if (!sliced) return this.bail(`page view: ${shape}; slice: ${this.lastPageSliceSkip}`);
    this.verifySlice(pageRoot);
    this.notePageFit();
    this.lastReconcileFallback = null;
    return true;
  }

  /** With `globalThis.docxodusVerifyPageSlice`, lay the whole document out after a slice and
   *  list how its pages differ (`lastPageSliceVerify`). */
  private verifySlice(pageRoot: HTMLElement): void {
    if ((globalThis as { docxodusVerifyPageSlice?: boolean }).docxodusVerifyPageSlice !== true) return;
    const sliceMap = DocxEditor.pageMapOf(pageRoot);
    this.remount();
    this.lastPageSliceVerify = DocxEditor.comparePageMaps(sliceMap, DocxEditor.pageMapOf(this.editRoot));
  }

  /**
   * The live block that stands for `before[index]` once a repaint has rebuilt it: the block with its unid (kept across
   * edits, undo and remounts), else, when the repaint took it away, the end of the nearest earlier block still there.
   * After an undo or redo that joined the caret's paragraph to the one before (`head`, read before it: an undone Enter),
   * the caret goes where that paragraph's text ended instead, where the Enter split it, as Word puts it back (issue
   * #1940), past the note citations and shown deletions the caret was after there (`islands`), which take no room in the
   * text. Else the block now at its position. No `offset`: the caret keeps its own.
   */
  private blockAfterRepaint(before: HTMLElement[], index: number,
    head: { unid: string; text: string; islands: number } | null = null):
    { block: HTMLElement; offset?: number; islands?: number } | null {
    const blocks = this.editableList();
    const byUnid = new Map<string, HTMLElement>();
    for (const el of blocks) {
      const unid = el.getAttribute("data-anchor");
      if (unid && !byUnid.has(unid)) byUnid.set(unid, el); // (a split paragraph's head comes first)
    }
    for (let i = index; i >= 0; i--) {
      const live = byUnid.get(before[i].getAttribute("data-anchor") ?? "");
      if (live && i === index) return { block: live };
      if (!live) continue;
      const joined = i === index - 1 && head?.unid === before[i].getAttribute("data-anchor")
        && this.sessionTextOf(this.anchorIdOf(live) ?? "")?.startsWith(head.text);
      return joined ? { block: live, offset: head!.text.length, islands: head!.islands }
        : { block: live, offset: blockContentText(live).length };
    }
    const at = blocks[Math.min(index, blocks.length - 1)];
    return at ? { block: at } : null;
  }

  /** The patch itself. Returns false to request the remount fallback. */
  private reconcileCore(): boolean {
    const bridge = this.exports.DocxSessionBridge;
    // Refresh the unid → anchor map FIRST: wiring freshly rendered nodes (wireBlock)
    // resolves through it, and the map must reflect the post-op session.
    this.refreshAnchorMap();
    const plan = JSON.parse(this.renderPlanJson()) as RenderPlan & { error?: string };
    if (plan.error) return this.bail(`plan error: ${plan.error}`);

    const oldNodes = this.bodyUnitNodes();
    const oldTokens = oldNodes.map(DocxEditor.domTokenOf);
    const oldKinds = oldNodes.map(DocxEditor.domKindOf);
    const bodyDiff = diffUnits(oldTokens, plan.body);
    // A section break added or taken away (Undo of Layout > Breaks, a merge across a break)
    // changes the section wrappers, which only the full render lays out.
    if (plan.body.some((u) => u.section !== undefined)) {
      const planSections = new Set(plan.body.map((u) => u.section ?? 0)).size;
      const shownSections = this.editRoot.querySelectorAll("[data-section-index]").length;
      if (shownSections > 0 && planSections !== shownSections) {
        return this.bail(`sections changed: ${shownSections} shown, ${planSections} in the document`);
      }
    }
    if (needsRemount(bodyDiff, plan.body, oldKinds)) {
      // Name the shape, not just the verdict: "churn" and "a list item moved in or out" are very
      // different findings when a repaint unexpectedly costs a whole-document render.
      return this.bail(
        `needsRemount (li change or churn): +${bodyDiff.added.length} -${bodyDiff.removed.length} ` +
          `~${bodyDiff.substituted.length} moved=${bodyDiff.moved.length} of ${plan.body.length}`,
      );
    }

    const fnState = this.notesDiff("footnotes", plan.footnotes);
    const enState = this.notesDiff("endnotes", plan.endnotes);
    if (fnState === null || enState === null) return this.bail("notes container unstampable/missing");

    // One batch render for everything that needs fresh HTML.
    const movedBodyNew = new Set(bodyDiff.moved.map((m) => m.newIndex));
    const addedBodyIds = bodyDiff.added
      .filter((j) => !movedBodyNew.has(j))
      .map((j) => plan.body[j].id);
    const addedNoteIds = fnState.diff.added
      .map((j) => plan.footnotes[j].id)
      .concat(enState.diff.added.map((j) => plan.endnotes[j].id));
    const allIds = addedBodyIds.concat(addedNoteIds);
    let rendered: Record<string, string | null> = {};
    if (allIds.length > 0) {
      const idsJson = JSON.stringify(allIds);
      const renderedJson = this.renderBlocksJson(idsJson);
      rendered = JSON.parse(renderedJson);
      if ((rendered as { error?: string }).error) return this.bail(`render error: ${(rendered as { error?: string }).error}`);
      for (const id of allIds) if (!rendered[id]) return this.bail(`unrenderable: ${id}`);
    }

    // A substituted list item may only swap in place if its rendered marker matches
    // the old node's — a marker change (level/membership/numbering) means sibling
    // numbers shifted too, which only a remount repaints.
    const parse = (html: string): HTMLElement | null => {
      const el = new DOMParser().parseFromString(html, "text/html").body
        .firstElementChild as HTMLElement | null;
      // Per-block converter output carries the XHTML xmlns; a full render only has it
      // on the document root, so drop it to keep reconciled DOM ≡ remounted DOM.
      el?.removeAttribute("xmlns");
      return el;
    };
    const freshBody = new Map<number, HTMLElement>();
    for (const j of bodyDiff.added.filter((j) => !movedBodyNew.has(j))) {
      const el = parse(rendered[plan.body[j].id]!);
      if (!el) return this.bail(`unparseable render: ${plan.body[j].id}`);
      freshBody.set(j, el);
    }
    for (const { oldIndex, newIndex } of bodyDiff.substituted) {
      const freshRoot = freshBody.get(newIndex);
      const oldMarker = DocxEditor.listMarkerText(oldNodes[oldIndex]);
      const newMarker = DocxEditor.listMarkerText(
        freshRoot ? DocxEditor.anchorElOf(freshRoot) : null,
      );
      if (oldMarker !== newMarker) return this.bail("substituted li marker drift");
    }

    const bodyApply = this.applyBodyDiff(oldNodes, plan.body, bodyDiff, freshBody);
    if (bodyApply !== true) return this.bail(`applyBodyDiff bail: ${bodyApply}`);
    this.applyNotesDiff("footnotes", plan.footnotes, fnState, rendered);
    this.applyNotesDiff("endnotes", plan.endnotes, enState, rendered);

    // Note chrome (marker sup text / hrefs / li values) is position-derived and NOT
    // covered by the unit diff — renumber whenever notes changed or any fresh body
    // node carries a citation marker.
    const freshHasMarker = [...freshBody.values()].some((el) =>
      el.querySelector("a.footnote-ref, a.endnote-ref"),
    );
    if (fnState.diff.added.length + fnState.diff.removed.length > 0 || freshHasMarker)
      this.renumberNoteChrome("footnote");
    if (enState.diff.added.length + enState.diff.removed.length > 0 || freshHasMarker)
      this.renumberNoteChrome("endnote");
    this.lastReconcileFallback = null;
    return true;
  }

  private bail(reason: string): false {
    this.lastReconcileFallback = reason;
    return false;
  }

  /** The generated single-child wrapper chain around a unit node (a table's alignment
   *  <div>). Climbs while the parent is an anchor-less DIV whose ONLY element child is
   *  the current node — never a section div (multi-child) or the edit root. */
  private unitWrapperOf(el: HTMLElement): HTMLElement {
    let n: HTMLElement = el;
    while (
      n.parentElement &&
      n.parentElement !== this.editRoot &&
      n.parentElement.tagName === "DIV" &&
      !n.parentElement.hasAttribute("data-section-index") &&
      !n.parentElement.hasAttribute("data-anchor") &&
      n.parentElement.childElementCount === 1
    ) {
      n = n.parentElement;
    }
    return n;
  }

  /** The `[data-anchor]` element of a fresh render root (the root itself for a leaf
   *  block, its descendant for a wrapper-shaped render like a table's align div). */
  private static anchorElOf(root: HTMLElement): HTMLElement | null {
    return root.hasAttribute("data-anchor")
      ? root
      : root.querySelector<HTMLElement>("[data-anchor]");
  }

  /** Insert/remove/swap body unit nodes per the diff. Returns `true` on success or a
   *  bail-reason string (parent ambiguity, order violation, wrapper semantics) — the
   *  session is already correct, so bailing just means a full repaint. */
  private applyBodyDiff(
    oldNodes: HTMLElement[],
    units: RenderUnit[],
    diff: UnitDiff,
    fresh: Map<number, HTMLElement>,
  ): true | string {
    // In-place substitutions first: replace at WRAPPER level so a table swaps with its
    // alignment div. A LEAF render replacing a wrapped node would break the wrapper's
    // semantics (border <div> grouping) — that is remount territory.
    const subOldByNew = new Map(diff.substituted.map((s) => [s.newIndex, s.oldIndex]));
    for (const [nj, oi] of subOldByNew) {
      const freshRoot = fresh.get(nj)!;
      const oldWrapper = this.unitWrapperOf(oldNodes[oi]);
      // A render that differs from the live node ONLY in <img> attributes (a host replacing
      // an image's media through the session — the arcade's Doom cartridge does it every
      // frame) patches those attributes on the elements already on screen instead of
      // swapping nodes. Firefox and WebKit paint a freshly inserted <img> as an empty box
      // until its data URI is decoded, so a per-frame swap strobes white between frames;
      // an in-place src change keeps the previous bitmap up until the new one is ready.
      // The live node stays wired, so only its signature stamp needs refreshing. Any
      // other difference (or a border-wrapper change) falls through to the swap below.
      const leaf = freshRoot.hasAttribute("data-anchor");
      // A live field keeps its counted text off the DOM, under a key equal texts share: take the render's the same way,
      // so an unchanged field is no difference.
      freshRoot.querySelectorAll<HTMLElement>("[data-field]").forEach(this.fieldTexts.keep);
      const imagePairs = imageOnlyDelta(leaf ? oldNodes[oi] : oldWrapper, freshRoot);
      if (imagePairs) {
        for (const [live, next] of imagePairs) patchImageAttributes(live, next);
        const sig = units[nj].sig;
        if (sig) oldNodes[oi].setAttribute("data-render-sig", sig);
        continue;
      }
      if (!freshRoot.hasAttribute("data-anchor")) {
        oldWrapper.replaceWith(freshRoot); // wrapper-shaped render (table) ⇄ wrapper
      } else if (oldWrapper === oldNodes[oi]) {
        oldNodes[oi].replaceWith(freshRoot);
      } else if (
        !oldNodes[oi].hasAttribute("data-render-sig") &&
        unidOf(units[nj].id) === oldNodes[oi].getAttribute("data-anchor")
      ) {
        // Same block, leaf render, wrapped slot, and the old node carries NO signature:
        // a sig-less node is one a SINGLE-BLOCK swap placed (mount and reconcile both
        // stamp signatures), and those swaps never change border grouping — every
        // border-changing op forces a full remount. The wrapper is therefore still
        // valid; swap the leaf inside it, exactly as the single-block path itself does
        // for a bordered paragraph. A STAMPED wrapped slot whose content changed stays
        // remount territory — the change could be the border itself.
        oldNodes[oi].replaceWith(freshRoot);
      } else {
        // border-div semantics, remount
        return `leaf render into wrapped slot (unit ${units[nj].id.slice(0, 24)})`;
      }
      this.wireUnit(freshRoot, units[nj]);
    }

    const movedOldByNew = new Map(diff.moved.map((m) => [m.newIndex, m.oldIndex]));
    const movedNew = new Set(diff.moved.map((m) => m.newIndex));
    const movedOld = new Set(diff.moved.map((m) => m.oldIndex));
    const pureAdded = diff.added.filter((j) => !subOldByNew.has(j) && !movedNew.has(j));
    const pureRemoved = diff.removed.filter(
      (i) => !diff.substituted.some((s) => s.oldIndex === i) && !movedOld.has(i),
    );
    // DOMParser roots report isConnected=true because they belong to their detached
    // HTMLDocument. Track only fresh additions actually inserted into the live editor;
    // otherwise a later not-yet-applied sibling looks like a neighbor in another parent.
    const appliedFresh = new Set<number>();
    const nodeAt = (j: number): HTMLElement | null => {
      const oi = diff.keep.get(j);
      if (oi !== undefined) return oldNodes[oi];
      const movedOi = movedOldByNew.get(j);
      if (movedOi !== undefined) return oldNodes[movedOi];
      if (subOldByNew.has(j)) return fresh.get(j)!;
      const f = fresh.get(j);
      return f && appliedFresh.has(j) ? f : null;
    };

    // A block move changes one exact-token unit's slot. Move only that existing
    // wrapper beside its final neighbor; this preserves identity without disturbing
    // unrelated nodes or assuming every rendered unit shares one DOM parent. Before the
    // insertions, which find their place by neighbors that may be moved ones.
    for (const { newIndex } of [...diff.moved].sort((a, b) => a.newIndex - b.newIndex)) {
      const moving = nodeAt(newIndex);
      if (!moving?.isConnected) return "move source is not connected";
      const movingW = this.unitWrapperOf(moving);
      let prevW: HTMLElement | null = null;
      for (let k = newIndex - 1; k >= 0 && !prevW; k--) {
        const n = nodeAt(k);
        if (n?.isConnected) prevW = this.unitWrapperOf(n);
      }
      let nextW: HTMLElement | null = null;
      for (let k = newIndex + 1; k < units.length && !nextW; k++) {
        const n = nodeAt(k);
        if (n?.isConnected) nextW = this.unitWrapperOf(n);
      }
      if (prevW && prevW !== movingW && prevW.parentElement === movingW.parentElement) {
        prevW.after(movingW);
      } else if (nextW && nextW !== movingW && nextW.parentElement === movingW.parentElement) {
        nextW.before(movingW);
      } else {
        return "move neighbors in different parents";
      }
    }

    // Preserve the established incremental insertion path: body render output may
    // legitimately use several wrapper parents (for example border groups), so it is
    // not valid to normalize the whole body against one common parent.
    for (const j of pureAdded) {
      const el = fresh.get(j)!;
      let prev: HTMLElement | null = null;
      for (let k = j - 1; k >= 0 && !prev; k--) prev = nodeAt(k);
      let next: HTMLElement | null = null;
      for (let k = j + 1; k < units.length && !next; k++) next = nodeAt(k);
      const prevW = prev ? this.unitWrapperOf(prev) : null;
      const nextW = next ? this.unitWrapperOf(next) : null;
      if (prevW && nextW && prevW.parentElement !== nextW.parentElement)
        return "insert neighbors in different parents";
      if (prevW) prevW.after(el);
      else if (nextW) nextW.before(el);
      else return "insert with no anchored neighbor";
      appliedFresh.add(j);
      this.wireUnit(el, units[j]);
    }

    // Pure removals take their now-empty generated wrappers with them. Exact-token
    // move sources remain live even though the LCS also reports them as removed.
    for (const i of pureRemoved) {
      this.unitWrapperOf(oldNodes[i]).remove();
    }
    return true;
  }

  /** Wire a freshly rendered unit root (and its nested blocks) and stamp the unit's
   *  content signature on its `[data-anchor]` element — the element the next
   *  reconcile's DOM walk reads tokens from. */
  private wireUnit(root: HTMLElement, unit: RenderUnit): void {
    const anchorEl = DocxEditor.anchorElOf(root);
    if (anchorEl && unit.sig) anchorEl.setAttribute("data-render-sig", unit.sig);
    if (anchorEl) this.wireBlock(anchorEl);
    root.querySelectorAll<HTMLElement>("[data-anchor]").forEach((b) => this.wireBlock(b));
  }

  /** Old-sequence diff state for one notes section. `null` requests remount when an
   *  existing list is not stampable; an absent list is the valid first-note case. */
  private notesDiff(
    sectionClass: "footnotes" | "endnotes",
    units: RenderUnit[],
  ): { lis: HTMLElement[]; diff: UnitDiff } | null {
    const ol = this.editRoot.querySelector<HTMLElement>(`section.${sectionClass} > ol`);
    const lis = ol ? (Array.from(ol.children).filter((c) => c.tagName === "LI") as HTMLElement[]) : [];
    if (units.length === 0 && lis.length === 0) return { lis, diff: diffUnits([], []) };
    // Full render omits empty note sections. Treat the first note as an insertion into
    // an empty list; applyNotesDiff creates the converter-equivalent section + list.
    if (!ol) return { lis, diff: diffUnits([], units) };
    const tokens: string[] = [];
    for (const li of lis) {
      const unid = li.getAttribute("data-note-anchor");
      if (!unid) return null; // unstamped DOM (older mount) — remount restamps
      const sig = li.getAttribute("data-render-sig");
      tokens.push(sig ? `${unid}|${sig}` : unid);
    }
    return { lis, diff: diffUnits(tokens, units) };
  }

  /** Apply a notes-section diff: rebuild the `<ol>`'s li list, preserving kept nodes. */
  private applyNotesDiff(
    sectionClass: "footnotes" | "endnotes",
    units: RenderUnit[],
    state: { lis: HTMLElement[]; diff: UnitDiff },
    rendered: Record<string, string | null>,
  ): void {
    if (state.diff.added.length === 0 && state.diff.removed.length === 0) return;
    // Removing the LAST note removes the whole section — a full render emits no
    // section for a document without notes, and equivalence with remount is the pin.
    if (units.length === 0) {
      this.editRoot.querySelector(`section.${sectionClass}`)?.remove();
      return;
    }
    let section = this.editRoot.querySelector<HTMLElement>(`:scope > section.${sectionClass}`);
    let ol = section?.querySelector<HTMLOListElement>(`:scope > ol`) ?? null;
    if (!ol) {
      if (!section) {
        section = document.createElement("section");
        section.className = sectionClass;
        const following = sectionClass === "footnotes"
          ? this.editRoot.querySelector<HTMLElement>(`:scope > section.endnotes`)
          : null;
        if (following) following.before(section);
        else this.editRoot.append(section);
      }
      if (!section.querySelector(":scope > hr")) section.prepend(document.createElement("hr"));
      ol = document.createElement("ol");
      section.append(ol);
    }
    const prefix = sectionClass === "footnotes" ? "fn" : "en";
    const nodes: HTMLElement[] = [];
    for (let j = 0; j < units.length; j++) {
      const oi = state.diff.keep.get(j);
      if (oi !== undefined) {
        nodes.push(state.lis[oi]);
        continue;
      }
      nodes.push(this.buildNoteLi(prefix, units[j], rendered[units[j].id]!));
    }
    ol.replaceChildren(...nodes);
  }

  /** Build a notes-section `<li>` for a freshly rendered note — replicating the
   *  converter's chrome (id/value are re-stamped by the renumber pass; the backref
   *  goes inside the last paragraph, matching RenderFootnoteItem). */
  private buildNoteLi(prefix: "fn" | "en", unit: RenderUnit, html: string): HTMLElement {
    const li = document.createElement("li");
    li.setAttribute("data-note-anchor", unidOf(unit.id));
    if (unit.sig) li.setAttribute("data-render-sig", unit.sig);
    li.innerHTML = html;
    const paras = li.querySelectorAll<HTMLElement>(":scope > p");
    const last = paras[paras.length - 1];
    if (last) {
      const backref = document.createElement("a");
      backref.setAttribute("class", `${prefix}-backref`);
      backref.setAttribute("contenteditable", "false");
      // The separator space must live INSIDE the chrome element. As a bare text
      // node in the paragraph it was counted by blockContentText, giving the
      // committed baseline a phantom trailing character the session's flat text
      // does not have — every later span commit then computed offsets one past
      // the session text and died with offset_out_of_range, silently reverting
      // the user's note edit (#583).
      backref.textContent = " ↩";
      last.append(backref);
    }
    li.querySelectorAll<HTMLElement>("[data-anchor]").forEach((b) => this.wireBlock(b));
    return li;
  }

  /**
   * Rewrite position-derived note chrome from the session's citation-ordered note
   * list: the k-th marker in document order IS note k (ids ascend in reference
   * order), so marker sup text, hrefs/ids, li ids/values and backref hrefs are all
   * re-derived positionally. Pure attribute/text patching of generated chrome.
   */
  private renumberNoteChrome(kind: "footnote" | "endnote"): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.ListNotes !== "function") return;
    const prefix = kind === "footnote" ? "fn" : "en";
    let notes: Array<{ id: string; defAnchorId: string; ordinal: number }>;
    try {
      notes = JSON.parse(bridge.ListNotes(this.handle, kind === "endnote"));
    } catch {
      return;
    }
    if (!Array.isArray(notes)) return;
    const markers = Array.from(
      this.editRoot.querySelectorAll<HTMLElement>(`a.${kind}-ref`),
    ).filter((a) => !a.closest("section.footnotes, section.endnotes"));
    markers.forEach((a, k) => {
      const n = notes[k];
      if (!n) return;
      a.setAttribute("href", `#${prefix}-${n.id}`);
      a.id = `${prefix}-ref-${n.id}`;
      if (kind === "footnote") a.setAttribute("data-footnote-id", n.id);
      // (ordinal 0: a note with its own mark, which draws no number)
      const sup = a.querySelector("sup");
      if (sup && n.ordinal > 0) sup.textContent = String(n.ordinal);
    });
    // Match list items by their stamped note anchor, NOT position: the section can
    // hold rendered-but-never-cited notes (Word's continuationNotice) that ListNotes
    // — a citation walk — does not list; positional pairing would relabel them.
    const byUnid = new Map(notes.map((n) => [unidOf(n.defAnchorId), n]));
    const lis = this.editRoot.querySelectorAll<HTMLElement>(`section.${kind}s > ol > li`);
    lis.forEach((li) => {
      const unid = li.getAttribute("data-note-anchor");
      const n = unid ? byUnid.get(unid) : undefined;
      if (!n) return;
      li.id = `${prefix}-${n.id}`;
      if (n.ordinal > 0) li.setAttribute("value", String(n.ordinal));
      li.querySelectorAll<HTMLElement>(`a.${prefix}-backref`).forEach((b) =>
        b.setAttribute("href", `#${prefix}-ref-${n.id}`),
      );
    });
  }

  /** After an incremental block swap, stale marker chrome in the swapped node (the
   *  throwaway render numbers citations from 1) is repaired in place. */
  private maybeRenumberNotes(fresh: HTMLElement): void {
    if (fresh.querySelector("a.footnote-ref")) this.renumberNoteChrome("footnote");
    if (fresh.querySelector("a.endnote-ref")) this.renumberNoteChrome("endnote");
  }

  /**
   * A block's text was committed: the render signatures of the block and of every container around it (a table, a
   * note) describe the content BEFORE the edit. Undo gives the session that content back, so the repaint's diff would
   * match them and leave the edit on screen: undoing a table cell's typing changed nothing on the page. Without a
   * signature a unit reads as changed and is rendered again. A container split across pages has a piece on each, each
   * with the signature: all of them lose it.
   */
  private dropStaleSignatures(el: HTMLElement): void {
    el.removeAttribute("data-render-sig");
    for (let box = el.parentElement; box && box !== this.editRoot; box = box.parentElement) {
      if (!box.hasAttribute("data-render-sig")) continue;
      box.removeAttribute("data-render-sig");
      // (a body table's id is data-anchor; a note's, data-note-anchor)
      const key = box.hasAttribute("data-anchor") ? "data-anchor" : box.hasAttribute("data-note-anchor") ? "data-note-anchor" : null;
      if (!key) continue;
      for (const piece of Array.from(this.editRoot.querySelectorAll(`[${key}="${CSS.escape(box.getAttribute(key)!)}"][data-render-sig]`)))
        piece.removeAttribute("data-render-sig");
    }
  }

  /** Stamp the DOM state the reconciler diffs against: container signatures on body
   *  tables and `data-note-anchor` + signature on notes-section items. Called after
   *  every full mount; reconcile stamps its own insertions. `planJson`: a render plan the
   *  caller has already read at the session's current version (the windowed mount's). */
  private stampPlanState(planJson?: string): void {
    const bridge = this.exports.DocxSessionBridge;
    if (typeof bridge.ListBlocks !== "function") return;
    try {
      const plan = JSON.parse(planJson ?? this.renderPlanJson()) as RenderPlan & { error?: string };
      if (plan.error) { this.planNotesKey = null; return; }
      this.planNotesKey = DocxEditor.notesKeyOf(plan);
      // Positional pairing: a fresh full mount renders exactly the plan's units in
      // order (verified invariant). On any mismatch, leave unstamped — an unstamped
      // unit just diffs as changed and re-renders once.
      const nodes = this.bodyUnitNodes();
      if (nodes.length === plan.body.length) {
        nodes.forEach((el, k) => {
          if (plan.body[k].sig && el.getAttribute("data-anchor") === unidOf(plan.body[k].id))
            el.setAttribute("data-render-sig", plan.body[k].sig!);
        });
      }
      const stampNotes = (sectionClass: string, units: RenderUnit[]): void => {
        const lis = this.editRoot.querySelectorAll<HTMLElement>(`section.${sectionClass} > ol > li`);
        if (lis.length !== units.length) return; // inconsistent — leave unstamped (reconcile will remount)
        lis.forEach((li, k) => {
          li.setAttribute("data-note-anchor", unidOf(units[k].id));
          if (units[k].sig) li.setAttribute("data-render-sig", units[k].sig!);
        });
      };
      stampNotes("footnotes", plan.footnotes);
      stampNotes("endnotes", plan.endnotes);
    } catch {
      /* stamping is best-effort; unstamped DOM just falls back to remount */
    }
  }

  /**
   * Full re-render from current session state (after undo/redo, and after list edits where
   * single-block rendering can't compute numbering). Optionally focus the editable block at
   * `focusIndex` (caret at start, or end if `caretAtEnd`) — addressed by index because a
   * block's content-hashed unid changes across the save/reproject a remount performs.
   */
  private remount(focusIndex = -1, caretAtEnd = false): void {
    // (a host profiling edits sees each whole-document remount as docx:remount, its parts inside)
    timed("remount", () => this.remountNow(focusIndex, caretAtEnd));
  }

  private remountNow(focusIndex: number, caretAtEnd: boolean): void {
    this.clearCellSelection();
    this.container.classList.toggle("docx-paginated", !!this.options.paginated);
    this.teardownBlockDrag();
    this.refreshAnchorMap();
    // Page view renders only the units that changed since the open or the last rebuild (the unit
    // cache); the whole document when the engine cannot, or the cache fails.
    let planJson: string | undefined;
    let fullHtml: string | null = null;
    if (this.options.paginated) {
      planJson = this.renderPlanJson();
      try {
        fullHtml = timed("remount:from-cache", () => this.renderPagedHtmlFromCache(planJson!));
      } catch (err) {
        this.unitCache.clear();
        this.lastReconcileFallback = `unit cache threw: ${err instanceof Error ? err.message : String(err)}`;
      }
      if (fullHtml === null) this.lastPageRebuild = { units: 0, rendered: 0, whole: true };
    }
    fullHtml ??= timed("remount:render", () => this.renderFullHtml());
    this.activeBlock = null;
    // (the plan read for the rebuild is the document's: nothing commits in between)
    if (this.options.paginated) this.mountPaginated(fullHtml, planJson);
    else this.mountHtml(fullHtml);
    if (focusIndex >= 0) {
      const blocks = this.editableList();
      const target = blocks[Math.min(focusIndex, blocks.length - 1)];
      if (target) {
        this.activeBlock = target;
        placeCaretAtOffset(target, caretAtEnd ? (target.textContent ?? "").length : 0);
      }
    }
    // A remount rebuilds the body from the live session; re-resolve the section so undo/redo of a
    // section-affecting edit (or a pagination toggle) leaves the bands describing the right one.
    this.syncRegionToBody(this.activeBlock ?? undefined);
    this.setupBlockDrag();
    this.gutter?.schedule();
    if (this.selectedPictureId && !this.pictureOverlay?.picture?.isConnected) this.deselectPicture();
    if (this.boxElement && !this.boxElement.isConnected) this.refollowTextBox();
  }

  /** Re-append the gutter after a mount emptied the container (mounts replace `innerHTML`). */
  private readoptGutter(): void {
    this.gutter?.reattach();
  }
}

const commentGutterStyledDocuments = new WeakSet<Document>();
function ensureCommentGutterStyles(doc: Document): void {
  if (commentGutterStyledDocuments.has(doc)) return;
  commentGutterStyledDocuments.add(doc);
  const style = doc.createElement("style");
  style.dataset.docxodusCommentGutter = "true";
  style.textContent = COMMENT_GUTTER_CSS;
  (doc.head ?? doc.documentElement).appendChild(style);
}
