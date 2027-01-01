/**
 * Choosing what a content control shows (dAHKxodus fork): the arrow button at the end of a drop-down list, a combo box or a
 * date control that the caret is in, the list of its items and the calendar it opens, as Word 16 has them (measured:
 * docs/architecture/native_content_controls.md, "Picking").
 *
 * All of it is fixed-position in the page's own document, over the text, and follows the control through scrolling and
 * resizing. Nothing in it takes the focus: the caret stays in the document, and while a list or calendar is open the keys go
 * to it first. So closing it leaves everything as it was.
 */

/** The picker's own phrases; a host translates them (`DocxEditorOptions.controlText`). */
export const CONTROL_PICKER_TEXTS = {
  openList: "Choose an item (Alt+Down)",
  openCalendar: "Pick a date (Alt+Down)",
  list: "Items",
  calendar: "Calendar",
  today: "Today",
  previousMonth: "Previous month",
  nextMonth: "Next month",
} as const;

// (no `button` elements: the ribbon the picker is put in has rules of its own for those. The layers: over the page, under the
// ribbon's menus, and its dialogs; what is open also over the ribbon.)
const CSS = `
.docx-control-button { position: fixed; z-index: 2; display: flex; align-items: center; justify-content: center;
  box-sizing: border-box; border: 1px solid #8a8a8a; background: #e1e1e1; color: #333; cursor: default; user-select: none; }
.docx-control-button:hover { background: #cfe3f7; }
.docx-control-button[aria-expanded="true"] { background: #a8a8a8; }
.docx-control-button::before { content: ""; border: 4px solid transparent; border-top: 5px solid currentColor; border-bottom: 0; }
.docx-control-button[hidden], .docx-control-popup[hidden] { display: none; }
.docx-control-popup { position: fixed; z-index: 35; box-sizing: border-box; overflow: auto;
  border: 1px solid var(--dxr-rule-strong, #8a8a8a); background: var(--dxr-sheet, #fff); color: var(--dxr-ink, #1a1a1a);
  box-shadow: 0 4px 12px rgba(0, 0, 0, .18); font: 14px/1.4 var(--dxr-ui, "Segoe UI", system-ui, sans-serif); cursor: default; user-select: none; }
.docx-control-popup [role="option"] { padding: 2px 8px; white-space: pre; min-height: calc(1.4em + 4px); }
.docx-control-popup [role="option"][aria-selected="true"] { background: var(--dxr-accent-active, #0f5fb8); color: var(--dxr-on-ink, #fff); }
.docx-control-calendar { width: 252px; padding: 4px; }
.docx-control-calendar [role="button"]:hover, .docx-control-days [role="gridcell"]:hover { background: var(--dxr-wash, #dbe9f7); }
.docx-control-month { display: flex; align-items: center; justify-content: space-between; font-size: 15px;
  background: var(--dxr-chrome-sunk, #f0f0f0); }
.docx-control-month [role="button"] { width: 30px; line-height: 30px; text-align: center; color: var(--dxr-accent, #0f5fb8); }
.docx-control-days { display: grid; grid-template-columns: repeat(7, 1fr); text-align: center; }
.docx-control-days [role="columnheader"] { padding: 5px 0; border-bottom: 1px solid var(--dxr-rule, #c8c8c8); margin-bottom: 4px; }
.docx-control-days [role="gridcell"] { box-sizing: border-box; height: 27px; line-height: 25px; border: 1px solid transparent; }
.docx-control-days [data-other] { color: var(--dxr-muted, #767676); opacity: .75; }
.docx-control-days [aria-selected="true"] { background: var(--dxr-wash-on, #cfe3f7); }
.docx-control-days [aria-current="date"] { border-color: var(--dxr-accent, #0f5fb8); }
.docx-control-today { border-top: 1px solid var(--dxr-rule, #c8c8c8); margin-top: 4px; padding: 6px 0 4px; text-align: center; }
.docx-control-today [role="button"] { display: inline-block; border: 1px solid var(--dxr-rule-strong, #c8c8c8); border-radius: 4px; padding: 3px 14px; }
.docx-control-today [data-at] { border-color: var(--dxr-accent, #0f5fb8); background: var(--dxr-wash, #eef5fc); }
.docx-control-today u { text-underline-offset: 2px; }
@media print { .docx-control-button, .docx-control-popup { display: none !important; } }
`;

/** The control the button is for. */
export interface PickTarget {
  /** Its unid. */
  id: string;
  /** What it opens. */
  opens: "list" | "calendar";
  /** The paragraph that shows it. */
  block: HTMLElement;
  /** The first and the last element of the page that hold its text. */
  first: HTMLElement;
  last: HTMLElement;
}

export interface ControlPickerHost {
  /** The button was pressed: open the list or the calendar of `target`. */
  open(target: PickTarget): void;
  /** One of {@link CONTROL_PICKER_TEXTS} in the user's language. */
  text(phrase: string): string;
  /** The language for the months and the days of the week; undefined for the browser's. */
  locale(): string | undefined;
  /** The part of the window the document is seen in. */
  view(): { top: number; left: number; bottom: number; right: number };
}

/** A day of the calendar. */
export interface Day { year: number; month: number; day: number }

const utc = ({ year, month, day }: Day): Date => {
  const date = new Date(Date.UTC(2000, month - 1, day));
  date.setUTCFullYear(year, month - 1, day);    // (a year before 100 is not one of the 1900s)
  return date;
};
const dayOf = (date: Date): Day => ({ year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate() });

/** The day `days` after `from` (before it, when negative). */
export function addDays(from: Day, days: number): Day {
  const date = utc(from);
  date.setUTCDate(date.getUTCDate() + days);
  return dayOf(date);
}

/** The same day of the month `months` later, or that month's last. */
export function addMonths(from: Day, months: number): Day {
  const first = utc({ ...from, day: 1 });
  first.setUTCMonth(first.getUTCMonth() + months + 1);
  const last = addDays(dayOf(first), -1);
  return { ...last, day: Math.min(from.day, last.day) };
}

/** yyyy-MM-dd, and back. */
export const dayText = ({ year, month, day }: Day): string =>
  `${String(year).padStart(4, "0")}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
export function dayFrom(text: string | undefined): Day | null {
  const [, year, month, day] = /^(\d{4})-(\d\d)-(\d\d)$/.exec(text ?? "") ?? [];
  return year ? { year: Number(year), month: Number(month), day: Number(day) } : null;
}

/** The day it is, on this computer. */
export function today(): Day {
  const now = new Date();
  return { year: now.getFullYear(), month: now.getMonth() + 1, day: now.getDate() };
}

/** The first and last year a calendar shows. */
const YEARS = [1601, 9999];
const inRange = ({ year }: Day): boolean => year >= YEARS[0] && year <= YEARS[1];

/** The first day of the week in `locale`, 0 for Sunday. */
export function firstWeekday(locale: string | undefined): number {
  try {
    const named = new Intl.Locale(locale ?? navigator.language) as Intl.Locale & { weekInfo?: { firstDay: number }; getWeekInfo?(): { firstDay: number } };
    return (named.getWeekInfo?.() ?? named.weekInfo)?.firstDay! % 7 || 0;
  } catch {
    return 0;
  }
}

/** What is open: how it takes a key (false: not one of its own), and what shows it again. */
interface OpenPopup { key(ev: KeyboardEvent): boolean }

export class ControlPicker {
  private readonly button: HTMLDivElement;
  private readonly popup: HTMLDivElement;
  private target: PickTarget | null = null;
  private opened: OpenPopup | null = null;
  private frame = 0;
  /** Tells when the control's paragraph takes other room, or is gone from the page. */
  private readonly sized = typeof ResizeObserver === "function" ? new ResizeObserver(() => this.place()) : null;

  /** `layer`: the element the button and what it opens are put in. */
  constructor(private readonly doc: Document, layer: HTMLElement, private readonly host: ControlPickerHost) {
    ensureStyles(doc);
    this.button = doc.createElement("div");
    this.button.className = "docx-control-button";
    this.button.hidden = true;
    this.button.setAttribute("role", "button");
    this.button.setAttribute("aria-haspopup", "true");
    this.button.setAttribute("aria-expanded", "false");
    // (a press here is not a click in the document: the focus and the caret stay)
    this.button.addEventListener("mousedown", (ev) => {
      ev.preventDefault();
      if (ev.button !== 0 || !this.target) return;
      if (this.opened) this.close();
      else this.host.open(this.target);
    });
    this.popup = doc.createElement("div");
    this.popup.className = "docx-control-popup";
    this.popup.hidden = true;
    this.popup.addEventListener("mousedown", (ev) => ev.preventDefault());
    layer.append(this.button, this.popup);
    doc.addEventListener("scroll", this.onScroll, true);
    doc.addEventListener("mousemove", this.onMove, { passive: true });
    doc.defaultView?.addEventListener("resize", this.place);
  }

  /** Whether a list or a calendar is open. */
  get isOpen(): boolean { return this.opened !== null; }

  /** The control the button is for, or null. */
  get shownFor(): PickTarget | null { return this.target; }

  /** Show the button for `target`; null takes it away. An open list or calendar stays only for the same control. */
  show(target: PickTarget | null): void {
    if (this.opened && target?.id !== this.target?.id) this.close();
    if (target?.block !== this.target?.block) {
      this.sized?.disconnect();
      if (target) this.sized?.observe(target.block);
    }
    this.target = target;
    if (!target) {
      this.button.hidden = true;
      return;
    }
    const label = this.host.text(target.opens === "list" ? CONTROL_PICKER_TEXTS.openList : CONTROL_PICKER_TEXTS.openCalendar);
    if (this.button.title !== label) {
      this.button.title = label;
      this.button.setAttribute("aria-label", label);
    }
    this.follow();
  }

  /** Close what is open; nothing is picked. */
  close(): void {
    if (!this.opened) return;
    this.opened = null;
    const view = this.doc.defaultView;
    view?.removeEventListener("keydown", this.onKey, true);
    view?.removeEventListener("mousedown", this.onPress, true);
    view?.removeEventListener("blur", this.onBlur);
    this.popup.hidden = true;
    this.popup.textContent = "";
    this.button.setAttribute("aria-expanded", "false");
  }

  destroy(): void {
    this.close();
    this.show(null);
    cancelAnimationFrame(this.frame);
    this.doc.removeEventListener("scroll", this.onScroll, true);
    this.doc.removeEventListener("mousemove", this.onMove);
    this.doc.defaultView?.removeEventListener("resize", this.place);
    this.button.remove();
    this.popup.remove();
  }

  /** Open the list of `items`, the one at `current` marked; `pick` is told which was chosen. */
  openList(items: string[], current: number, pick: (index: number) => void): void {
    const { doc, popup } = this;
    if (!this.target || items.length === 0) return;
    this.close();
    popup.className = "docx-control-popup";
    popup.setAttribute("role", "listbox");
    popup.setAttribute("aria-label", this.host.text(CONTROL_PICKER_TEXTS.list));
    const options = items.map((text, i) => {
      const option = doc.createElement("div");
      option.setAttribute("role", "option");
      option.textContent = text;
      option.addEventListener("mousemove", () => mark(i, false));
      option.addEventListener("click", () => choose(i));
      return option;
    });
    popup.append(...options);
    let at = Math.min(Math.max(current, 0), items.length - 1);
    const mark = (index: number, scroll = true): void => {
      options[at].setAttribute("aria-selected", "false");
      at = index;
      options[at].setAttribute("aria-selected", "true");
      if (scroll) options[at].scrollIntoView({ block: "nearest" });
    };
    const choose = (index: number): void => {
      this.close();
      pick(index);
    };
    const key = (ev: KeyboardEvent): boolean => {
      const page = Math.max(1, Math.floor(popup.clientHeight / Math.max(1, options[0].offsetHeight)) - 1);
      const steps: Record<string, number> = { ArrowDown: at + 1, ArrowUp: at - 1, Home: 0, End: items.length - 1, PageDown: at + page, PageUp: at - page };
      if (ev.key in steps) mark(Math.min(Math.max(steps[ev.key], 0), items.length - 1));
      else if (ev.key === "Enter" || ev.key === "Tab") choose(at);
      else if (ev.key.length === 1) {
        // (the next item that starts with the letter, round past the last)
        const next = items.map((_, i) => (at + 1 + i) % items.length)
          .find((i) => items[i].toLocaleLowerCase().startsWith(ev.key.toLocaleLowerCase()));
        if (next !== undefined) mark(next);
      }
      return true;
    };
    this.start({ key });
    mark(at);
  }

  /** Open the calendar on `day`, today when that is null; `pick` is told which was chosen. */
  openCalendar(day: Day | null, pick: (day: Day) => void): void {
    const { doc, popup, host } = this;
    if (!this.target) return;
    this.close();
    const locale = host.locale(), weekStart = firstWeekday(locale), now = today();
    const names = (options: Intl.DateTimeFormatOptions) => {
      try { return new Intl.DateTimeFormat(locale, { ...options, timeZone: "UTC", calendar: "gregory" }); }
      catch { return new Intl.DateTimeFormat("en-US", { ...options, timeZone: "UTC", calendar: "gregory" }); }
    };
    const title = names({ month: "long", year: "numeric" }), weekday = names({ weekday: "short" }), full = names({ dateStyle: "full" });
    let at = day && inRange(day) ? day : now, onToday = false;
    const choose = (chosen: Day): void => {
      this.close();
      pick(chosen);
    };
    const go = (to: Day): void => {
      onToday = false;
      if (inRange(to)) at = to;
      draw();
    };
    const make = (text: string, attributes: Record<string, string>): HTMLElement => {
      const el = doc.createElement("div");
      el.textContent = text;
      for (const [name, value] of Object.entries(attributes)) el.setAttribute(name, value);
      return el;
    };
    popup.className = "docx-control-popup docx-control-calendar";
    popup.setAttribute("role", "dialog");
    popup.setAttribute("aria-label", host.text(CONTROL_PICKER_TEXTS.calendar));
    const month = (by: number, sign: string, phrase: string): HTMLElement => {
      const button = make(sign, { role: "button", title: host.text(phrase), "aria-label": host.text(phrase) });
      button.addEventListener("click", () => go(addMonths(at, by)));
      return button;
    };
    const header = make("", { class: "docx-control-month" }), name = make("", { "aria-live": "polite" });
    header.append(month(-1, "\u25C1", CONTROL_PICKER_TEXTS.previousMonth), name, month(1, "\u25B7", CONTROL_PICKER_TEXTS.nextMonth));
    const days = make("", { class: "docx-control-days", role: "grid" });
    // (its first letter, underlined, is its key)
    const words = host.text(CONTROL_PICKER_TEXTS.today), footer = make("", { class: "docx-control-today" }), button = make("", { role: "button" });
    const letter = doc.createElement("u");
    letter.textContent = words.slice(0, 1);
    button.append(letter, words.slice(1));
    button.addEventListener("click", () => choose(now));
    footer.append(button);
    popup.append(header, days, footer);
    const draw = (): void => {
      name.textContent = title.format(utc(at));
      const first = { ...at, day: 1 }, lead = (utc(first).getUTCDay() - weekStart + 7) % 7;
      // (six weeks, always, so that the calendar keeps its size)
      const shown = Array.from({ length: 42 }, (_, i) => addDays(first, i - lead));
      days.replaceChildren(...shown.slice(0, 7).map((day) => make(weekday.format(utc(day)).replace(/\.$/, ""), { role: "columnheader" })), ...shown.map((day) => {
        const text = dayText(day), cell = make(String(day.day), { role: "gridcell", "data-day": text, "aria-label": full.format(utc(day)) });
        cell.setAttribute("aria-selected", String(text === dayText(at)));
        if (text === dayText(now)) cell.setAttribute("aria-current", "date");
        if (day.month !== at.month) cell.setAttribute("data-other", "");
        cell.addEventListener("click", () => choose(day));
        return cell;
      }));
      button.toggleAttribute("data-at", onToday);
    };
    draw();
    const key = (ev: KeyboardEvent): boolean => {
      const steps: Record<string, number> = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: 7, ArrowUp: -7, PageDown: 28, PageUp: -28 };
      if (ev.key in steps) go(addDays(at, steps[ev.key]));
      else if (ev.key === "Tab") {
        onToday = !onToday;
        draw();
      } else if (ev.key === "Enter" || (ev.key === " " && onToday)) choose(onToday ? now : at);
      else if (ev.key.toLocaleLowerCase() === words.slice(0, 1).toLocaleLowerCase()) choose(now);
      return true;
    };
    this.start({ key });
  }

  private start(opened: OpenPopup): void {
    const view = this.doc.defaultView;
    this.opened = opened;
    view?.addEventListener("keydown", this.onKey, true);
    view?.addEventListener("mousedown", this.onPress, true);
    view?.addEventListener("blur", this.onBlur);
    this.popup.hidden = false;
    this.popup.scrollTop = 0;
    this.button.setAttribute("aria-expanded", "true");
    this.place();
  }

  /** The keys go to what is open; a command of the program closes it first, and is carried out. */
  private readonly onKey = (ev: KeyboardEvent): void => {
    if (!this.opened || /^(Shift|Control|Alt|AltGraph|Meta|CapsLock)$/.test(ev.key)) return;
    const toggles = ev.altKey && !ev.ctrlKey && (ev.key === "ArrowDown" || ev.key === "ArrowUp");
    if (!toggles && (ev.ctrlKey || ev.altKey || ev.metaKey || ev.isComposing || ev.key === "Process" || /^F\d+$/.test(ev.key))) {
      this.close();
      return;
    }
    ev.preventDefault();
    ev.stopImmediatePropagation();
    if (toggles || ev.key === "Escape") this.close();
    else this.opened.key(ev);
  };

  /** A press elsewhere closes what is open, and does what it does there. */
  private readonly onPress = (ev: MouseEvent): void => {
    const at = ev.target instanceof Node ? ev.target : null;
    if (!this.popup.contains(at) && !this.button.contains(at)) this.close();
  };

  private readonly onBlur = (): void => this.close();

  private readonly onScroll = (ev: Event): void => {
    if (ev.target !== this.popup) this.place();
  };

  /** (Text laid out again since can have moved the control: the button is where it should be before it is pressed.) */
  private readonly onMove = (): void => {
    if (this.target && !this.opened) this.place();
  };

  /** Put the button at the end of the control, over what follows it, and what is open below it; neither shows while the
   *  control is scrolled out of sight. */
  readonly place = (): void => {
    const { target, button, popup } = this;
    if (!target) return;
    const rects = target.last.isConnected && target.first.isConnected ? target.last.getClientRects() : [];
    const end = rects[rects.length - 1], view = this.host.view();
    if (!end || end.bottom <= view.top || end.top >= view.bottom || end.right < view.left || end.right >= view.right) {
      if (!button.hidden) button.hidden = true;
      if (!end || this.opened) this.close();
      return;
    }
    button.hidden = false;
    const rtl = this.doc.defaultView!.getComputedStyle(target.block).direction === "rtl", height = Math.max(end.height, 12);
    const width = Math.min(Math.max(height * 0.8, 15), 24), left = rtl ? end.left - width : end.right;
    Object.assign(button.style, { left: `${left}px`, top: `${end.top}px`, width: `${width}px`, height: `${height}px` });
    if (!this.opened) return;
    const win = this.doc.defaultView!, start = target.first.getClientRects()[0] ?? end, list = target.opens === "list";
    // (a list as wide as the control and its button at least; a control that runs over lines starts further right than it ends)
    const from = Math.min(start.left, end.left);
    Object.assign(popup.style, { minWidth: list ? `${Math.min(left + width - from, 480)}px` : "", maxWidth: list ? "480px" : "", maxHeight: "" });
    const below = win.innerHeight - end.bottom - 4, above = end.top - 4, size = popup.getBoundingClientRect();
    const wanted = list ? Math.min(size.height, 320) : size.height, up = wanted > below && above > below;
    const room = Math.min(wanted, Math.max(up ? above : below, 60));
    const across = list ? from : left + width - size.width;
    Object.assign(popup.style, {
      maxHeight: `${Math.ceil(room)}px`,
      left: `${Math.max(4, Math.min(across, win.innerWidth - size.width - 4))}px`,
      top: `${up ? end.top - room - 1 : end.bottom + 1}px`,
    });
  };

  /** Keep the button on the control while the page settles. */
  private follow(): void {
    cancelAnimationFrame(this.frame);
    let frames = 0;
    const tick = (): void => {
      this.place();
      if (++frames < 12 && this.target) this.frame = requestAnimationFrame(tick);
    };
    tick();
  }
}

const styled = new WeakSet<Document>();
function ensureStyles(doc: Document): void {
  if (styled.has(doc)) return;
  styled.add(doc);
  const style = doc.createElement("style");
  style.dataset.docxodusControls = "true";
  style.textContent = CSS;
  (doc.head ?? doc.documentElement).appendChild(style);
}
