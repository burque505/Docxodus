/**
 * A conversion runtime the caller supplies to the browser export (`PaginatedHtmlOptions.runtime`),
 * in place of the WASM worker the export otherwise starts.
 *
 * A desktop host that runs Docxodus natively (`tools/native-bridge`) and talks to its page over a
 * text channel can hand the export its own engine: the export then loads no WASM at all — neither
 * the worker nor the ~26 MB runtime asset graph it hashes — and only lays out and paginates in the
 * page. `exportRuntimeFromBridges` builds the runtime from the bridges' own calls, as the WASM
 * export or a host proxy of it offers them, and calls them as the worker does, so both convert alike.
 */

import { completeConversionArgs, utf8LengthOver, type CompleteConversionArgs } from "./conversion-options.js";
import { WorkerOperationError } from "./worker-proxy.js";
import type { ConversionOptions, PackageManifestInspectionLimits, VersionInfo } from "./types.js";

/** The four calls the export makes on its conversion runtime, and the runtime's name for the report. */
export interface ExportConversionRuntime {
  /**
   * Names the runtime in the render report's renderer fingerprint (its `runtimeAssets`), which
   * otherwise names the verified WASM asset graph. Use one name per engine build.
   */
  readonly identity: string;
  getVersion(): Promise<VersionInfo>;
  generatePackageManifestJson(
    documentBytes: Uint8Array,
    limits: PackageManifestInspectionLimits,
  ): Promise<string>;
  /**
   * The document with every tracked change accepted ("final") or rejected ("original"). Over
   * `maximumOutputBytes`, it rejects with a `WorkerOperationError` whose code is "resource_limit".
   */
  projectReviewProfile(
    documentBytes: Uint8Array,
    profile: "final" | "original",
    maximumOutputBytes?: number,
  ): Promise<Uint8Array>;
  /** Over `maximumOutputBytes` (UTF-8), it rejects with a "resource_limit" `WorkerOperationError`. */
  convertDocxToHtml(
    documentBytes: Uint8Array,
    options: ConversionOptions,
    maximumOutputBytes?: number,
  ): Promise<string>;
}

type Awaitable<T> = T | PromiseLike<T>;

/**
 * The bridge calls `exportRuntimeFromBridges` uses, as the WASM exports name them. Each may
 * answer at once or with a promise (a host's asynchronous proxy); bytes left empty or null mean
 * the call failed, as the WASM bridge reports it.
 */
export interface ExportRuntimeBridges {
  DocumentConverter: {
    GetVersion(): Awaitable<string>;
    GeneratePackageManifestWithOptions(
      bytes: Uint8Array,
      maxEntryCount: number,
      maxTotalUncompressedBytes: number,
      maxXmlPartBytes: number,
      maxCompressionRatio: number,
      maxUriLength: number,
    ): Awaitable<string>;
    ConvertDocxToHtmlComplete(...args: CompleteConversionArgs): Awaitable<string>;
  };
  DocxDiffBridge: {
    AcceptRevisions(bytes: Uint8Array): Awaitable<Uint8Array | null>;
    RejectRevisions(bytes: Uint8Array): Awaitable<Uint8Array | null>;
  };
}

/** The message of the `{"Error": ...}` JSON the converter answers with instead of HTML when it fails (as the worker reads it). */
function conversionError(result: string): string | undefined {
  if (!result.trimStart().startsWith("{")) return undefined;
  try {
    const parsed: unknown = JSON.parse(result);
    if (parsed === null || typeof parsed !== "object" || Array.isArray(parsed) || !("Error" in parsed)) return undefined;
    const { Error: error, error: lower } = parsed as { Error?: unknown; error?: unknown };
    return String(error || lower || "Unknown error");
  } catch {
    return undefined;
  }
}

/**
 * A conversion runtime over Docxodus's bridges: `DocumentConverter`'s version, manifest and
 * complete conversion, and `DocxDiffBridge`'s accept and reject. Pass the WASM exports' own
 * objects, or a host's proxy that calls the native bridge (`NativeSessionBridge.Call`).
 */
export function exportRuntimeFromBridges(
  bridges: ExportRuntimeBridges,
  identity: string,
): ExportConversionRuntime {
  const converter = bridges?.DocumentConverter;
  const diff = bridges?.DocxDiffBridge;
  if (!converter || !diff
    || typeof converter.GetVersion !== "function"
    || typeof converter.GeneratePackageManifestWithOptions !== "function"
    || typeof converter.ConvertDocxToHtmlComplete !== "function"
    || typeof diff.AcceptRevisions !== "function"
    || typeof diff.RejectRevisions !== "function") {
    throw new TypeError("exportRuntimeFromBridges needs DocumentConverter's GetVersion, "
      + "GeneratePackageManifestWithOptions and ConvertDocxToHtmlComplete, and DocxDiffBridge's "
      + "AcceptRevisions and RejectRevisions.");
  }
  if (typeof identity !== "string" || identity.length === 0) {
    throw new TypeError("exportRuntimeFromBridges needs a non-empty identity.");
  }
  const runtime: ExportConversionRuntime = {
    identity,
    async getVersion(): Promise<VersionInfo> {
      const parsed = JSON.parse(await converter.GetVersion()) as Record<string, string>;
      return {
        library: parsed.Library || parsed.library,
        dotnetVersion: parsed.DotnetVersion || parsed.dotnetVersion,
        platform: parsed.Platform || parsed.platform,
      };
    },
    async generatePackageManifestJson(documentBytes, limits): Promise<string> {
      return await converter.GeneratePackageManifestWithOptions(
        documentBytes,
        limits.opcEntries,
        limits.expandedOpcBytes,
        limits.xmlPartBytes,
        limits.opcCompressionRatio,
        limits.opcUriCharacters,
      );
    },
    async projectReviewProfile(documentBytes, profile, maximumOutputBytes): Promise<Uint8Array> {
      const result = profile === "final"
        ? await diff.AcceptRevisions(documentBytes)
        : await diff.RejectRevisions(documentBytes);
      if (!result || result.byteLength === 0) {
        throw new WorkerOperationError(`Failed to derive the ${profile} review profile`);
      }
      if (maximumOutputBytes !== undefined && result.byteLength > maximumOutputBytes) {
        throw new WorkerOperationError(
          `Derived ${profile} package exceeds compressedDocxBytes (${result.byteLength} > ${maximumOutputBytes})`,
          "resource_limit",
        );
      }
      return result;
    },
    async convertDocxToHtml(documentBytes, options, maximumOutputBytes): Promise<string> {
      const html = await converter.ConvertDocxToHtmlComplete(...completeConversionArgs(documentBytes, options));
      if (typeof html !== "string") throw new WorkerOperationError("The conversion returned no HTML");
      const error = conversionError(html);
      if (error !== undefined) throw new WorkerOperationError(error);
      const over = maximumOutputBytes === undefined ? undefined : utf8LengthOver(html, maximumOutputBytes);
      if (over !== undefined) {
        throw new WorkerOperationError(
          `Converted HTML exceeds htmlOutputBytes (${over} > ${maximumOutputBytes})`,
          "resource_limit",
        );
      }
      return html;
    },
  };
  return Object.freeze(runtime);
}
