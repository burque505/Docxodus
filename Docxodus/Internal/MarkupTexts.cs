using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

namespace Docxodus.Internal;

/// <summary>
/// The words Word prints with All Markup — a formatting balloon's wording (<see cref="WordFormatWording"/>)
/// and the comment list's heading, badge and dates — in the language of a host's table
/// (<see cref="WmlToHtmlConverterSettings.MarkupTexts"/>). The table is keyed by the English, with
/// <c>{0}</c>-style placeholders; a text it lacks stays English. Three keys are settings, not texts:
/// <c>unit</c> (<c>cm</c> gives lengths in centimetres; inches otherwise), <c>decimal</c> (the decimal
/// separator, "." by default) and <c>MMM d, yyyy</c> (the comment list's date pattern, a .NET custom
/// format: month names stay English, the runtime having no culture data, so a numeric one suits
/// another language).
/// </summary>
internal sealed class MarkupTexts
{
    /// <summary>Word's own English.</summary>
    internal static readonly MarkupTexts English = new(null);

    private static readonly Regex Placeholder = new(@"\{(\d+)\}", RegexOptions.CultureInvariant);

    private readonly IReadOnlyDictionary<string, string>? table;
    private readonly bool centimetres;
    private readonly string decimalSeparator;

    private MarkupTexts(IReadOnlyDictionary<string, string>? table)
    {
        this.table = table;
        centimetres = Lookup("unit") == "cm";
        decimalSeparator = Lookup("decimal") is { Length: > 0 } separator ? separator : ".";
    }

    /// <summary>The texts of <paramref name="table"/>; English when it is null or empty.</summary>
    internal static MarkupTexts From(IReadOnlyDictionary<string, string>? table) =>
        table == null || table.Count == 0 ? English : new MarkupTexts(table);

    private string? Lookup(string key) => table != null && table.TryGetValue(key, out var text) ? text : null;

    /// <summary>The text in the table's language.</summary>
    internal string T(string english) => Lookup(english) ?? english;

    /// <summary>The template in the table's language, its {0}, {1}, ... replaced by <paramref name="args"/>.</summary>
    internal string T(string english, params string[] args) =>
        Placeholder.Replace(T(english), m => int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture) is var i && i < args.Length
            ? args[i]
            : m.Value);

    /// <summary>A number in the given .NET format, with the table's decimal separator.</summary>
    internal string Number(double value, string format)
    {
        // Adding 0.0 turns a negative zero into a plain "0".
        var text = (value + 0.0).ToString(format, CultureInfo.InvariantCulture);
        return decimalSeparator == "." ? text : text.Replace(".", decimalSeparator, StringComparison.Ordinal);
    }

    /// <summary>A length in the table's unit, as Word words it: <c>0.5"</c>, or <c>1.27 cm</c>.</summary>
    internal string Length(double twips) => centimetres
        ? T("{0} cm", Number(Math.Round(twips / 1440 * 2.54, 2), "0.##"))
        : T("{0}\"", Number(Math.Round(twips / 1440, 2), "0.##"));

    /// <summary>A size in points: <c>9 pt</c>.</summary>
    internal string Points(double points) => T("{0} pt", Number(points, "0.#"));

    /// <summary>A comment's date in the comment list.</summary>
    internal string Date(DateTimeOffset date) => date.ToString(T("MMM d, yyyy"), CultureInfo.InvariantCulture);
}
