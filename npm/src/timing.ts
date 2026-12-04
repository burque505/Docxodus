/**
 * Phase timings for profiling a document's open and layout. Off unless a host sets
 * `globalThis.docxodusTiming = true` (around the open it profiles); then each span is a
 * `performance.measure` named `docx:<phase>`, which the host reads with
 * `performance.getEntriesByType("measure")` and clears with `performance.clearMeasures`.
 * Phases that repeat (one per window, per page run, per pass) record one entry each; the host
 * sums by name. Off, a span costs one property read.
 */
const perf: Performance | undefined = typeof performance !== "undefined" && typeof performance.measure === "function"
  ? performance : undefined;

const none = (): void => {};

/** Starts a span; the returned function ends it. */
export function startSpan(phase: string): () => void {
  if (!perf || (globalThis as { docxodusTiming?: boolean }).docxodusTiming !== true) return none;
  const start = perf.now();
  return () => {
    try { perf.measure(`docx:${phase}`, { start, end: perf.now() }); } catch { /* (an engine without measure options) */ }
  };
}

/** Runs `fn` inside a span named `phase`. */
export function timed<T>(phase: string, fn: () => T): T {
  const end = startSpan(phase);
  try { return fn(); } finally { end(); }
}
