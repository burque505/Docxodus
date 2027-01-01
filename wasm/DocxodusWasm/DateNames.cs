using System.Runtime.CompilerServices;
using System.Runtime.InteropServices.JavaScript;
using System.Runtime.Versioning;
using Docxodus.Internal;

namespace DocxodusWasm;

/// <summary>
/// The names of months and days in other languages than English, which this build has no culture data for: the page gives
/// them, from the browser's (npm/src/date-names.ts). A page that offers none leaves them unknown.
/// </summary>
[SupportedOSPlatform("browser")]
internal static partial class DateNames
{
    [JSImport("globalThis.docxodusDateNames")]
    private static partial string? Of(string language);

    [ModuleInitializer]
    internal static void Use() => ContentControlDateText.NamesOf = language =>
    {
        try { return Of(language)?.Split('\n'); }
        catch (JSException) { return null; }
    };
}
