/**
 * A table as the document has it, for the commands that work on the cells selected (dAHKxodus fork).
 *
 * The page shows a table in pieces (one on each page it runs over, a merged cell once), so what a
 * command does to rows and columns is worked out from the engine's own list of the table's cells:
 * every row of the table, each cell's place on the grid, and the rows a merged cell takes.
 */
import type { TableCellMetadata, TableMetadata } from "./types.js";
import { TableGrid } from "./cell-selection.js";

/** Rows r0..r1 and grid columns c0..c1 (inclusive) of a table in the document. */
export interface TableArea {
  r0: number;
  r1: number;
  c0: number;
  c1: number;
}

export class TableModel {
  private readonly byId = new Map<string, TableCellMetadata>();

  constructor(readonly meta: TableMetadata) {
    for (const row of meta.rows) for (const cell of row.cells) this.byId.set(cell.anchor.id, cell);
  }

  get rows(): number {
    return this.meta.rows.length;
  }

  get columns(): number {
    return this.meta.columns.length;
  }

  cell(id: string): TableCellMetadata | undefined {
    return this.byId.get(id);
  }

  /** The smallest rectangle that holds the cells, a merged one with all its rows. */
  areaOf(ids: readonly string[]): TableArea | null {
    let area: TableArea | null = null;
    for (const id of ids) {
      const cell = this.byId.get(id);
      if (!cell) continue;
      const r1 = cell.rowIndex + Math.max(1, cell.rowSpan) - 1, c1 = cell.columnIndex + cell.columnSpan - 1;
      area = area
        ? { r0: Math.min(area.r0, cell.rowIndex), r1: Math.max(area.r1, r1), c0: Math.min(area.c0, cell.columnIndex), c1: Math.max(area.c1, c1) }
        : { r0: cell.rowIndex, r1, c0: cell.columnIndex, c1 };
    }
    return area;
  }

  /** The row's cells within the area, left to right (parts of a merged cell among them). */
  inRow(area: TableArea, row: number): TableCellMetadata[] {
    return (this.meta.rows[row]?.cells ?? []).filter((c) => c.columnIndex >= area.c0 && c.columnIndex + c.columnSpan - 1 <= area.c1);
  }

  /** A cell of the row, by which a command names the row. */
  ofRow(row: number): string | undefined {
    return this.meta.rows[row]?.cells[0]?.anchor.id;
  }

  /** A cell that starts at the grid column, by which a command names the column. */
  startingAt(column: number): string | undefined {
    for (const row of this.meta.rows) for (const cell of row.cells) if (cell.columnIndex === column) return cell.anchor.id;
    return undefined;
  }

  /** A cell that ends at the grid column. */
  endingAt(column: number): string | undefined {
    for (const row of this.meta.rows)
      for (const cell of row.cells) if (cell.columnIndex + cell.columnSpan - 1 === column) return cell.anchor.id;
    return undefined;
  }

  /** The most cells the area has side by side: how many columns a user sees selected. */
  cellsAcross(area: TableArea): number {
    let most = 1;
    for (let r = area.r0; r <= area.r1; r++) most = Math.max(most, this.inRow(area, r).length);
    return most;
  }

  /** Whether the area takes every cell of its rows. */
  isWholeRows(area: TableArea): boolean {
    for (let r = area.r0; r <= area.r1; r++) if (this.inRow(area, r).length !== this.meta.rows[r]?.cells.length) return false;
    return true;
  }

  /** Whether the area is all of the table. */
  isWhole(area: TableArea): boolean {
    return area.r0 === 0 && area.r1 === this.rows - 1 && this.isWholeRows(area);
  }

  /** Every cell shown (a merged one once). */
  allIds(): string[] {
    return this.meta.rows.flatMap((row) => row.cells.filter((c) => c.verticalMerge !== "continue").map((c) => c.anchor.id));
  }
}

const TWIPS_PER_PIXEL = 15;

/** How much larger the table shows than it is laid out (a zoomed view). */
function scaleOf(table: HTMLTableElement): number {
  const scale = table.getBoundingClientRect().width / table.offsetWidth;
  return scale > 0 && Math.abs(scale - 1) > 0.005 ? scale : 1; // (offsetWidth is a whole number)
}

/**
 * The width of each of the table's grid columns as drawn, in twips, whatever scales the view. A grid
 * line no cell of `table` ends at is placed in proportion to `stated`, the widths the document
 * states. Null when the table is not laid out.
 */
export function drawnColumnWidths(table: HTMLTableElement, stated: readonly number[]): number[] | null {
  if (!(table.offsetWidth > 0) || !stated.length) return null;
  const scale = scaleOf(table);
  const lines = new Map<number, number>();
  for (const placed of new TableGrid(table).cells) {
    const rect = placed.cell.getBoundingClientRect();
    if (!lines.has(placed.col)) lines.set(placed.col, rect.left / scale);
    if (!lines.has(placed.col + placed.colSpan)) lines.set(placed.col + placed.colSpan, rect.right / scale);
  }
  if (!lines.has(0) || !lines.has(stated.length)) return null;
  const widths: number[] = [];
  for (let from = 0; from < stated.length;) {
    let to = from + 1;
    while (!lines.has(to)) to++;
    const width = (lines.get(to)! - lines.get(from)!) * TWIPS_PER_PIXEL;
    const share = stated.slice(from, to), total = share.reduce((sum, w) => sum + Math.max(1, w), 0);
    for (const w of share) widths.push(Math.max(1, Math.round((width * Math.max(1, w)) / total)));
    from = to;
  }
  return widths;
}

/**
 * The width of each grid column, in twips, once the table is fitted to its text (`contents`) or to the
 * text around it (`window`: each column in proportion): measured on a copy, out of sight, of all the
 * table's rows. `pieces` are the table's parts on the pages. Null when it is not laid out.
 */
export function fittedColumnWidths(pieces: readonly HTMLTableElement[], fit: "contents" | "window",
  stated: readonly number[]): number[] | null {
  const parent = pieces[0]?.parentElement;
  if (!parent) return null;
  const holder = parent.ownerDocument.createElement("div");
  holder.style.cssText = "height:0;overflow:hidden;visibility:hidden;margin:0;padding:0;border:0;display:block";
  const copy = pieces[0].cloneNode(true) as HTMLTableElement;
  const body = copy.tBodies[copy.tBodies.length - 1] ?? copy;
  for (const piece of pieces.slice(1)) for (const row of Array.from(piece.rows)) body.append(row.cloneNode(true));
  const total = stated.reduce((sum, w) => sum + Math.max(1, w), 0) || 1;
  copy.style.width = fit === "window" ? "100%" : "auto";
  copy.style.maxWidth = "none";
  copy.style.tableLayout = fit === "window" ? "fixed" : "auto";
  copy.querySelectorAll<HTMLElement>(":scope > colgroup > col").forEach((col, i) => {
    col.style.width = fit === "window" ? `${(Math.max(1, stated[i] ?? 1) / total) * 100}%` : "auto";
  });
  for (const row of Array.from(copy.rows)) for (const cell of Array.from(row.cells)) cell.style.width = "";
  holder.append(copy);
  parent.insertBefore(holder, pieces[0]);
  try {
    // (a hair more than the text needs, so that rounding never breaks a line)
    return drawnColumnWidths(copy, stated)?.map((w) => fit === "contents" ? w + 2 : w) ?? null;
  } finally {
    holder.remove();
  }
}

/**
 * The height Word's Distribute Rows gives each of `rows` (each as the pieces of it on the pages), in
 * twips: their average, or what the tallest one's text needs when that is more. As a row's stated
 * height, which cell margins and borders are added to. Null when a row is not laid out.
 */
export function evenRowHeight(rows: readonly (readonly HTMLTableRowElement[])[]): number | null {
  const all = rows.flat();
  const table = all[0]?.closest("table");
  if (!table || rows.some((pieces) => !pieces.length)) return null;
  const scale = scaleOf(table);
  const heights = (): number[] =>
    rows.map((pieces) => pieces.reduce((sum, tr) => sum + tr.getBoundingClientRect().height / scale, 0));
  const drawn = heights();
  // What the text needs: the heights with none stated (put back before anything is painted).
  const held = all.map((tr) => tr.style.height);
  for (const tr of all) tr.style.height = "0";
  const needed = heights();
  all.forEach((tr, i) => { tr.style.height = held[i]; });
  const px = (value: string): number => Number.parseFloat(value) || 0;
  const extra = Math.max(...all.map((tr) => {
    const styles = Array.from(tr.cells).map((cell) => getComputedStyle(cell));
    const most = (pick: (s: CSSStyleDeclaration) => number): number => Math.max(0, ...styles.map(pick));
    return most((s) => px(s.paddingTop)) + most((s) => px(s.paddingBottom))
      + (most((s) => px(s.borderTopWidth)) + most((s) => px(s.borderBottomWidth))) / 2;
  }));
  const height = Math.max(drawn.reduce((sum, h) => sum + h, 0) / rows.length, ...needed);
  return height > 0 ? Math.max(1, Math.round((height - extra) * TWIPS_PER_PIXEL)) : null;
}

/** What the table's right-click menu shows for the cells it is opened on. */
export interface TableMenuState {
  /** How many cells are selected; 1 for the caret's cell. */
  cells: number;
  /** Whether they are selected as cells (else it is the caret's). */
  selected: boolean;
  tableRows: number;
  tableColumns: number;
  /** The first cell's vertical alignment and text direction. */
  align: "top" | "center" | "bottom";
  direction: "horizontal" | "down" | "up";
  /** Whether the first cell's row repeats as a header row, and whether the cells start in the first row. */
  headerRow: boolean;
  atTop: boolean;
  /** Changes are being tracked: cells cannot be merged, split, inserted or deleted alone. */
  tracking: boolean;
}

/** What the Split Cells dialog opens with. */
export interface SplitCellsState {
  cells: number;
  /** The rows and columns to suggest: those the cells take. */
  rows: number;
  columns: number;
  /** How many rows each of the cells is merged over (1 when it is not): such a cell splits only into
   *  a number of rows that divides them. */
  rowSpans: number[];
}
