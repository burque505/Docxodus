import type { ConversionOptions, DocxodusWasmExports } from "./types.js";

/** `DocumentConverter.ConvertDocxToHtmlComplete`'s arguments, in order. */
export type CompleteConversionArgs = Parameters<DocxodusWasmExports["DocumentConverter"]["ConvertDocxToHtmlComplete"]>;

/**
 * The arguments `DocumentConverter.ConvertDocxToHtmlComplete` takes for `options`, each left-out
 * option at its default. The worker and an export's supplied runtime (`exportRuntimeFromBridges`)
 * both call the entry point with these, so the two convert alike.
 */
export function completeConversionArgs(
  documentBytes: Uint8Array,
  options: ConversionOptions | undefined,
): CompleteConversionArgs {
  return [
    documentBytes,
    options?.pageTitle ?? "Document",
    options?.cssPrefix ?? "docx-",
    options?.fabricateClasses ?? true,
    options?.additionalCss ?? "",
    options?.commentRenderMode ?? -1,
    options?.commentCssClassPrefix ?? "comment-",
    options?.paginationMode ?? 0,
    options?.paginationScale ?? 1.0,
    options?.paginationCssClassPrefix ?? "page-",
    options?.renderAnnotations ?? false,
    options?.annotationLabelMode ?? 0,
    options?.annotationCssClassPrefix ?? "annot-",
    options?.renderFootnotesAndEndnotes ?? false,
    options?.renderHeadersAndFooters ?? false,
    options?.renderTrackedChanges ?? false,
    options?.showDeletedContent ?? true,
    options?.renderMoveOperations ?? true,
    options?.renderUnsupportedContentPlaceholders ?? false,
    options?.documentLanguage ?? null,
    options?.stampAnchors ?? false,
    options?.revisionPresentation ?? 0,
    options?.semanticLists ?? false,
    hiddenRevisionKinds(options),
    options?.stampPageNumberFields ?? false,
    options?.renderHeaderFooterRegistry ?? false,
    options?.normalizeBulletMarkers ?? false,
    options?.markupTexts ? JSON.stringify(options.markupTexts) : null,
  ];
}

/** The UTF-8 length of `text` when it is over `maximumBytes`, else undefined (counted without encoding it). */
export function utf8LengthOver(text: string, maximumBytes: number): number | undefined {
  let byteLength = 0;
  for (let index = 0; index < text.length; index++) {
    const unit = text.charCodeAt(index);
    if (unit < 0x80) byteLength++;
    else if (unit < 0x800) byteLength += 2;
    else if (unit >= 0xd800 && unit <= 0xdbff
      && text.charCodeAt(index + 1) >= 0xdc00
      && text.charCodeAt(index + 1) <= 0xdfff) {
      byteLength += 4;
      index++;
    } else byteLength += 3;
    if (byteLength > maximumBytes) return byteLength;
  }
  return undefined;
}

/**
 * The conversion options only the complete WASM entry point
 * (`DocumentConverter.ConvertDocxToHtmlComplete`) accepts. Setting any of them, even to its
 * default, routes a conversion there; the plain and pagination entry points would drop it.
 *
 * The main-thread `convertDocxToHtml` and the worker's both read this list, so a new
 * complete-only option is added here once rather than to two copies that can drift.
 */
export const COMPLETE_ONLY_CONVERSION_OPTIONS = [
  "renderFootnotesAndEndnotes",
  "renderHeadersAndFooters",
  "renderTrackedChanges",
  "showFormattingChanges",
  "showInsertionsAndDeletions",
  "showDeletedContent",
  "renderMoveOperations",
  "renderUnsupportedContentPlaceholders",
  "documentLanguage",
  "stampAnchors",
  "revisionPresentation",
  "semanticLists",
  "normalizeBulletMarkers",
  "stampPageNumberFields",
  "renderHeaderFooterRegistry",
  "markupTexts",
] as const satisfies readonly (keyof ConversionOptions)[];

/** Appended WASM mask: zero keeps the default display, including for older callers. */
export function hiddenRevisionKinds(options: ConversionOptions | undefined): number {
  return (options?.showFormattingChanges === false ? 1 : 0)
    | (options?.showInsertionsAndDeletions === false ? 2 : 0);
}

/**
 * Whether a conversion must use the complete entry point: any complete-only option is set,
 * or annotations are rendered.
 */
export function needsCompleteConversion(options: ConversionOptions | undefined): boolean {
  if (!options) return false;
  return options.renderAnnotations === true ||
    COMPLETE_ONLY_CONVERSION_OPTIONS.some(key => options[key] !== undefined);
}
