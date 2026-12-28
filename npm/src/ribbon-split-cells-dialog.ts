/**
 * The ribbon's Split Cells dialog — Word's: the number of columns and rows, and whether several
 * cells selected are merged into one before it is split. OK is one `splitCells`.
 */
import type { SplitCellsState } from "./table-model.js";
import { makeDialogMovable, restoreDialogPlace } from "./ribbon-paragraph-dialog.js";

export const SPLIT_CELLS_DIALOG_CSS = `
.dxr-scdialog { width: min(320px, calc(100vw - 32px)); }
.dxr-scdialog .dxr-scbody { padding: 10px 16px 4px; }
.dxr-scdialog .dxr-dgrid input[type="number"] { width: 5em; }
`;

export const SPLIT_CELLS_DIALOG_HTML = `
<dialog class="dxr-dialog dxr-scdialog" data-dxr="splitcellsdialog" data-docx-keep-cells>
  <form method="dialog" novalidate>
    <h2 data-sc-title>Split Cells</h2>
    <div class="dxr-scbody">
      <div class="dxr-dgrid">
        <label>Number of columns</label><input type="number" min="1" max="63" step="1" data-sc="columns" aria-label="Number of columns" />
        <label>Number of rows</label><input type="number" min="1" max="200" step="1" data-sc="rows" aria-label="Number of rows" />
      </div>
      <label class="dxr-dcheck"><input type="checkbox" data-sc="merge" /> Merge cells before split</label>
    </div>
    <div class="dxr-derror" role="alert"><span data-sc-msg="columns" hidden>Type a number of columns from 1 to 63.</span><span data-sc-msg="rows" hidden>Type a number of rows from 1 to 200.</span><span data-sc-msg="divisor" hidden><span>A cell merged over several rows splits only into a number of rows that divides them evenly. Rows here:</span> <span data-sc-n></span></span></div>
    <div class="dxr-dfoot">
      <button type="submit" value="ok">OK</button>
      <button type="submit" value="cancel" formnovalidate>Cancel</button>
    </div>
  </form>
</dialog>
`;

export interface SplitCellsDialogHost {
  /** The cells to split, or null when the caret is not in a table. */
  read(): SplitCellsState | null;
  apply(rows: number, columns: number, merge: boolean): void;
}

/** The Split Cells dialog over its markup (`SPLIT_CELLS_DIALOG_HTML`, already in the page). */
export class SplitCellsDialog {
  private state: SplitCellsState | null = null;
  private typed = false;

  constructor(private readonly dialog: HTMLDialogElement, private readonly host: SplitCellsDialogHost) {
    makeDialogMovable(dialog, dialog.querySelector<HTMLElement>("[data-sc-title]")!);
    const form = dialog.querySelector("form")!;
    form.addEventListener("input", (event) => {
      if ((event.target as HTMLElement).dataset.sc !== "merge") this.typed = true;
      this.showError(null);
    });
    // Each cell on its own splits in two, all of them as one into what they were.
    this.input("merge").addEventListener("change", () => { if (!this.typed) this.suggest(); });
    form.addEventListener("submit", (event) => {
      event.preventDefault();
      const submitter = (event as SubmitEvent).submitter as HTMLButtonElement | null;
      if (submitter?.value === "cancel") { this.dialog.close("cancel"); return; }
      const result = this.collect();
      if (!result) return;
      this.dialog.close("ok");
      // (one cell into one: nothing to do)
      if (result.rows * result.columns > 1 || (result.merge && this.state!.cells > 1))
        this.host.apply(result.rows, result.columns, result.merge);
    });
    dialog.addEventListener("cancel", (event) => { event.preventDefault(); this.dialog.close("cancel"); });
  }

  get open(): boolean {
    return this.dialog.open;
  }

  /** Open on the cells selected or the caret's cell. False (nothing opened) outside a table. */
  show(): boolean {
    this.state = this.host.read();
    if (!this.state) return false;
    this.typed = false;
    this.input("merge").disabled = this.state.cells === 1;
    this.input("merge").checked = this.state.cells > 1;
    this.suggest();
    this.showError(null);
    this.dialog.returnValue = "";
    this.dialog.showModal();
    restoreDialogPlace(this.dialog);
    this.input("columns").focus();
    this.input("columns").select();
    return true;
  }

  private suggest(): void {
    const each = this.state!.cells > 1 && !this.input("merge").checked;
    this.input("columns").value = String(each ? 2 : this.state!.columns);
    this.input("rows").value = String(each ? 1 : this.state!.rows);
  }

  private collect(): { rows: number; columns: number; merge: boolean } | null {
    const columns = Number(this.input("columns").value), rows = Number(this.input("rows").value);
    const merge = this.input("merge").checked;
    if (!Number.isInteger(columns) || columns < 1 || columns > 63) return this.invalid("columns", "columns");
    if (!Number.isInteger(rows) || rows < 1 || rows > 200) return this.invalid("rows", "rows");
    const over = merge ? [this.state!.rows] : this.state!.rowSpans;
    const bad = over.find((n) => n > 1 && n % rows !== 0);
    if (bad !== undefined) {
      this.dialog.querySelector("[data-sc-n]")!.textContent = String(bad);
      return this.invalid("rows", "divisor");
    }
    return { rows, columns, merge };
  }

  private invalid(field: string, message: string): null {
    this.showError(message);
    this.input(field).setAttribute("aria-invalid", "true");
    this.input(field).focus();
    this.input(field).select();
    return null;
  }

  private showError(message: string | null): void {
    for (const el of Array.from(this.dialog.querySelectorAll<HTMLElement>("[data-sc-msg]"))) el.hidden = el.dataset.scMsg !== message;
    if (!message) for (const name of ["columns", "rows"]) this.input(name).removeAttribute("aria-invalid");
  }

  private input(name: string): HTMLInputElement {
    return this.dialog.querySelector<HTMLInputElement>(`[data-sc="${name}"]`)!;
  }
}
