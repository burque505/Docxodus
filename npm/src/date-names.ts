/**
 * The names of months and days for the engine (dAHKxodus fork). Its browser build has no culture data but English, so a date
 * control in another language showed a day as 2032-03-04; the browser knows the names. The engine asks for a language once,
 * when a date control first needs it (wasm/DocxodusWasm/DateNames.cs).
 */

type Ask = (language: string) => string | null;

/** One line each: the months, their short forms, the days from Sunday on, their short forms, the short date as a .NET format. */
export const dateNames: Ask = (language) => {
  try {
    if (!Intl.DateTimeFormat.supportedLocalesOf(language).length) return null;
    const parts = (options: Intl.DateTimeFormatOptions, year: number, month: number, day: number) =>
      new Intl.DateTimeFormat(language, { ...options, timeZone: "UTC", calendar: "gregory", numberingSystem: "latn" })
        .formatToParts(Date.UTC(year, month, day));
    const named = (options: Intl.DateTimeFormatOptions, type: string, month: number, day: number) =>
      parts(options, 2023, month, day).find((part) => part.type === type)?.value ?? "";
    // (a month beside its day: some languages write it in another form there than alone)
    const months = (month: "long" | "short") => Array.from({ length: 12 }, (_, i) => named({ day: "numeric", month }, "month", i, 15));
    const days = (weekday: "long" | "short") => Array.from({ length: 7 }, (_, i) => named({ weekday }, "weekday", 0, i + 1));
    const short = parts({ year: "numeric", month: "numeric", day: "numeric" }, 2032, 2, 4).map(({ type, value }) =>
      type === "year" ? "yyyy" : type === "month" ? "M".repeat(value.length) : type === "day" ? "d".repeat(value.length)
        : value.replace(/[\u200e\u200f]/g, "").replace(/[^\s]+/g, "'$&'")).join("");
    return [...months("long"), ...months("short"), ...days("long"), ...days("short"), short].join("\n");
  } catch {
    return null;
  }
};

/** Let the engine ask this page. */
export function offerDateNames(): void {
  (globalThis as { docxodusDateNames?: Ask }).docxodusDateNames ??= dateNames;
}
