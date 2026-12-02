using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace Docxodus.Internal;

/// <summary>
/// What Word prints in an All Markup balloon for a tracked formatting change (issue #1300): the text
/// after "Formatted:", naming each property that differs between the two sides by its new value,
/// for example <c>Font: Bold</c> or <c>Indent: Left: 0.5"</c> (or another language's, through
/// <see cref="MarkupTexts"/>).
///
/// <see cref="Stamp"/> runs before formatting assembly, while each change still holds direct
/// properties. Both sides go through the assembler's own read-only resolvers, so whatever styles
/// and document defaults give both sides alike drops out of the comparison. The results are
/// written as attributes in <see cref="BalloonData"/> onto the change element, which assembly
/// carries to the converter; the converter publishes each as <c>data-</c> plus its local name.
/// </summary>
internal static class WordFormatWording
{
    /// <summary>The namespace of the balloon data stamped on change elements.</summary>
    internal static readonly XNamespace BalloonData = "urn:docxodus:rendering:balloon";

    /// <summary>
    /// Stamps every <c>w:rPrChange</c> and <c>w:pPrChange</c> of the content phrases with Word's
    /// wording (<c>format-description</c>) and its author's colour (<c>author-color</c>, from
    /// <paramref name="authorColor"/>). A run's change also gets <c>format-key</c>: changes that
    /// recorded the same properties share it, which is how runs of one revision are recognised.
    /// </summary>
    internal static void Stamp(WordprocessingDocument wDoc, Func<string?, string?> authorColor, MarkupTexts? texts = null)
    {
        texts ??= MarkupTexts.English;
        var recordedSets = new Dictionary<string, int>(StringComparer.Ordinal);
        // Runs repeat the same change many times over; resolving styles is the costly part.
        var runWordings = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var part in wDoc.ContentParts())
        {
            foreach (var change in part.GetXDocument().Descendants()
                .Where(e => e.Name == W.rPrChange || e.Name == W.pPrChange))
            {
                var properties = change.Parent;
                var paragraph = change.Ancestors(W.p).FirstOrDefault();
                if (properties == null || paragraph == null)
                    continue;
                string wording;
                if (change.Name == W.pPrChange)
                    wording = DescribeParagraph(wDoc, paragraph, change, texts);
                else
                {
                    // The wording depends only on the paragraph's properties and the run's two sides.
                    string Text(IEnumerable<XElement>? elements) =>
                        string.Concat((elements ?? Enumerable.Empty<XElement>()).Select(e => e.ToXmlString(SaveOptions.DisableFormatting)));
                    var signature = string.Join("\u0001", Text(paragraph.Element(W.pPr)?.Elements().Where(e => e.Name != W.pPrChange)),
                        Text(properties.Elements().Where(e => e.Name != W.rPrChange)), Text(change.Element(W.rPr)?.Elements()));
                    if (!runWordings.TryGetValue(signature, out var known))
                        runWordings[signature] = known = DescribeRun(EffectiveRun(wDoc, paragraph, properties),
                            EffectiveRun(wDoc, paragraph, change.Element(W.rPr)), texts);
                    wording = known;
                    if (properties.Parent?.Name == W.r)
                    {
                        var recorded = RecordedSet(change.Element(W.rPr));
                        if (!recordedSets.TryGetValue(recorded, out var ordinal))
                            recordedSets[recorded] = ordinal = recordedSets.Count;
                        change.SetAttributeValue(BalloonData + "format-key", ordinal);
                    }
                }
                change.SetAttributeValue(BalloonData + "format-description", wording);
                change.SetAttributeValue(BalloonData + "author-color", authorColor((string?)change.Attribute(W.author)));
            }
        }
    }

    /// <summary>
    /// The text of a change's balloon, "Formatted:" and its wording (or a bare "Formatted"), which the
    /// Word presentation also uses as the change's tooltip. Null when <see cref="Stamp"/> did not run.
    /// </summary>
    internal static string? BalloonText(XElement change, MarkupTexts? texts = null) =>
        change.Attribute(BalloonData + "format-description")?.Value is { } wording
            ? wording.Length == 0 ? (texts ?? MarkupTexts.English).T("Formatted") : (texts ?? MarkupTexts.English).T("Formatted: {0}", wording)
            : null;

    /// <summary>
    /// The family and size of Word's balloon text: the document's Balloon Text paragraph style,
    /// or Word's own default, Segoe UI 9 pt.
    /// </summary>
    internal static (string Family, double SizePt) BalloonTextFont(WordprocessingDocument wDoc)
    {
        var hasStyle = wDoc.MainDocumentPart?.StyleDefinitionsPart?.GetXDocument().Root?.Elements(W.style)
            .Any(s => (string?)s.Attribute(W.type) == "paragraph" && (string?)s.Attribute(W.styleId) == "BalloonText") == true;
        if (!hasStyle)
            return ("Segoe UI", 9);
        var probe = new XElement(W.p, new XElement(W.pPr, new XElement(W.pStyle, new XAttribute(W.val, "BalloonText"))));
        var effective = EffectiveRun(wDoc, probe, null);
        var halfPoints = Number(Get(effective, W.sz));
        return (Get(effective, W.rFonts, W.ascii) ?? "Segoe UI", halfPoints > 0 ? halfPoints / 2 : 9);
    }

    /// <summary>The font family of a comment's text: that of its first run with text.</summary>
    internal static string? CommentTextFont(WordprocessingDocument wDoc, XElement comment)
    {
        var run = comment.Descendants(W.t).Select(t => t.Parent).FirstOrDefault(r => r?.Element(W.annotationRef) == null);
        var paragraph = run?.Ancestors(W.p).FirstOrDefault();
        return paragraph == null ? null : Get(EffectiveRun(wDoc, paragraph, run!.Element(W.rPr)), W.rFonts, W.ascii);
    }

    private static readonly (XName Property, string Name)[] FontToggles =
    {
        (W.b, "Bold"), (W.i, "Italic"), (W.caps, "All caps"), (W.smallCaps, "Small caps"), (W.vanish, "Hidden"),
    };

    internal static string DescribeRun(XElement now, XElement was, MarkupTexts? texts = null)
    {
        var t = texts ?? MarkupTexts.English;
        var fontPhrases = new List<string>();
        Changed(fontPhrases, now, was, p => Get(p, W.rFonts, W.ascii), v => t.T("(Default) {0}", v));
        Changed(fontPhrases, now, was, p => Get(p, W.rFonts, W.eastAsia), v => t.T("(Asian) {0}", v));
        Changed(fontPhrases, now, was, p => Get(p, W.sz), v => t.Points(Number(v) / 2));
        foreach (var (property, name) in FontToggles)
            Toggled(fontPhrases, now, was, property, t.T(name), t.T("Not {0}", t.T(name)));
        Changed(fontPhrases, now, was, p => Get(p, W.vertAlign) ?? "baseline", v => v switch
        {
            "superscript" => t.T("Superscript"),
            "subscript" => t.T("Subscript"),
            _ => t.T("Not Superscript/ Subscript"),
        });

        var phrases = fontPhrases.Count == 0 ? new List<string>() : new List<string> { t.T("Font: {0}", string.Join(", ", fontPhrases)) };
        Changed(phrases, now, was, p => ColorName(p, t), v => t.T("Font color: {0}", v));
        Changed(phrases, now, was, p => Get(p, W.u) ?? "none",
            v => t.T(v == "none" ? "No underline" : v == "double" ? "Double underline" : "Underline"));
        Toggled(phrases, now, was, W.strike, t.T("Strikethrough"), t.T("Not {0}", t.T("Strikethrough")));
        Toggled(phrases, now, was, W.dstrike, t.T("Double strikethrough"), t.T("Not {0}", t.T("Double strikethrough")));
        Changed(phrases, now, was, p => Get(p, W.highlight) is null or "none" ? t.T("Not {0}", t.T("Highlight")) : t.T("Highlight"), v => v);
        return string.Join(", ", phrases);
    }

    private static string DescribeParagraph(WordprocessingDocument wDoc, XElement paragraph, XElement change, MarkupTexts t)
    {
        var now = EffectiveParagraph(wDoc, paragraph.Element(W.pPr));
        var was = EffectiveParagraph(wDoc, change.Element(W.pPr));
        var styles = wDoc.MainDocumentPart?.StyleDefinitionsPart?.GetXDocument().Root?.Elements(W.style)
            .Where(s => (string?)s.Attribute(W.type) == "paragraph").ToList() ?? new List<XElement>();
        var defaultStyle = (string?)styles.FirstOrDefault(s => s.Attribute(W._default).ToBoolean() == true)?.Attribute(W.styleId);
        string? StyleName(XElement pPr)
        {
            var id = Get(pPr, W.pStyle) ?? defaultStyle;
            return id == null ? null
                : (string?)styles.FirstOrDefault(s => (string?)s.Attribute(W.styleId) == id)?.Element(W.name)?.Attribute(W.val) ?? id;
        }

        var phrases = new List<string>(4);
        Changed(phrases, now, was, StyleName, v => v);
        Changed(phrases, now, was, p => t.T(Alignments.GetValueOrDefault(Get(p, W.jc) ?? "left", "Left")), v => v);

        var nowList = ListLevel(now);
        var wasList = ListLevel(was);
        // New numbering, or a new level, brings its own indentation; Word names only the numbering.
        var indentComesWithList = nowList != null && nowList != wasList && paragraph.Element(W.pPr)?.Element(W.ind) == null;
        if (!indentComesWithList)
            Changed(phrases, now, was, p => Indent(p, t), v => t.T("Indent: {0}", v));

        var spacing = new List<string>();
        Changed(spacing, now, was, p => Get(p, W.spacing, W.before) ?? "0", v => t.T("Before: {0}", t.Points(Number(v) / 20)));
        Changed(spacing, now, was, p => Get(p, W.spacing, W.after) ?? "0", v => t.T("After: {0}", t.Points(Number(v) / 20)));
        if (spacing.Count > 0)
            phrases.Add(t.T("Space {0}", string.Join(", ", spacing)));
        Changed(phrases, now, was, p => LineSpacing(p, t), v => t.T("Line spacing: {0}", v));

        if (nowList == null && wasList != null)
            phrases.Add(t.T("No bullets or numbering"));
        else if (nowList is { } list && list.NumId != wasList?.NumId)
            phrases.Add(DescribeList(wDoc, paragraph, list, t));

        Toggled(phrases, now, was, W.contextualSpacing, t.T("Don't add space between paragraphs of the same style"),
            t.T("Add space between paragraphs of the same style"));
        Toggled(phrases, now, was, W.keepNext, t.T("Keep with next"), t.T("Don't keep with next"));
        Toggled(phrases, now, was, W.keepLines, t.T("Keep lines together"), t.T("Don't keep lines together"));
        Toggled(phrases, now, was, W.pageBreakBefore, t.T("Page break before"), t.T("No page break before"));
        return string.Join(", ", phrases);
    }

    private static readonly Dictionary<string, string> Alignments = new(StringComparer.Ordinal)
    {
        ["left"] = "Left", ["start"] = "Left", ["center"] = "Centered", ["right"] = "Right", ["end"] = "Right",
        ["both"] = "Justified", ["distribute"] = "Distributed",
    };

    /// <summary>Word gives the whole new indent; its Left is where a hanging first line starts.</summary>
    private static string Indent(XElement pPr, MarkupTexts t)
    {
        double Twips(params XName[] names) => Number(names.Select(n => Get(pPr, W.ind, n)).FirstOrDefault(v => v != null));
        var (left, hanging, firstLine, right) = (Twips(W.left, W.start), Twips(W.hanging), Twips(W.firstLine), Twips(W.right, W.end));
        var parts = new List<string> { t.T("Left: {0}", t.Length(left - hanging)) };
        if (hanging != 0)
            parts.Add(t.T("Hanging: {0}", t.Length(hanging)));
        else if (firstLine != 0)
            parts.Add(t.T("First line: {0}", t.Length(firstLine)));
        if (right != 0)
            parts.Add(t.T("Right: {0}", t.Length(right)));
        return string.Join(", ", parts);
    }

    private static string LineSpacing(XElement pPr, MarkupTexts t)
    {
        var line = Number(Get(pPr, W.spacing, W.line) ?? "240");
        return Get(pPr, W.spacing, W.lineRule) switch
        {
            "atLeast" => t.T("At least {0}", t.Points(line / 20)),
            "exact" => t.T("Exactly {0}", t.Points(line / 20)),
            _ when line == 240 => t.T("single"),
            _ when line == 360 => t.T("1.5 lines"),
            _ when line == 480 => t.T("Double"),
            _ => t.T("Multiple {0} li", t.Number(line / 240, "0.##")),
        };
    }

    private static (string NumId, int Level)? ListLevel(XElement pPr)
    {
        var numId = Get(pPr.Element(W.numPr), W.numId);
        return numId is null or "0" ? null : (numId, (int)Number(Get(pPr.Element(W.numPr), W.ilvl)));
    }

    private static readonly Dictionary<string, string> NumberingStyles = new(StringComparer.Ordinal)
    {
        ["decimal"] = "1, 2, 3, …", ["lowerLetter"] = "a, b, c, …", ["upperLetter"] = "A, B, C, …",
        ["lowerRoman"] = "i, ii, iii, …", ["upperRoman"] = "I, II, III, …",
    };

    /// <summary>A list level as Word describes it, found through the list-item resolver on a probe paragraph.</summary>
    private static string DescribeList(WordprocessingDocument wDoc, XElement paragraph, (string NumId, int Level) list, MarkupTexts t)
    {
        var level = t.T("Level: {0}", (list.Level + 1).ToString(CultureInfo.InvariantCulture));
        var numbering = wDoc.MainDocumentPart?.NumberingDefinitionsPart?.GetXDocument();
        var styles = wDoc.MainDocumentPart?.StyleDefinitionsPart?.GetXDocument();
        var probe = new XElement(W.p, new XElement(W.pPr, paragraph.Element(W.pPr)?.Element(W.pStyle),
            new XElement(W.numPr, new XElement(W.ilvl, new XAttribute(W.val, list.Level)),
                new XElement(W.numId, new XAttribute(W.val, list.NumId)))));
        if (numbering != null && styles != null)
            ListItemRetriever.InitListItemInfo(numbering, styles, probe);
        var lvl = probe.Annotation<ListItemRetriever.ListItemInfo>() is { IsListItem: true } info ? info.Lvl(list.Level) : null;
        if (lvl == null)
            return t.T("Numbered + {0}", level);

        var ind = lvl.Element(W.pPr)?.Element(W.ind);
        double Twips(XName name) => Number((string?)ind?.Attribute(name));
        var indentAt = ind?.Attribute(W.left) != null ? Twips(W.left) : Twips(W.start);
        var placement = t.T("Aligned at: {0} + Indent at: {1}", t.Length(indentAt - Twips(W.hanging) + Twips(W.firstLine)), t.Length(indentAt));
        var format = Get(lvl, W.numFmt) ?? "decimal";
        return format == "bullet"
            ? t.T("Bulleted + {0} + {1}", level, placement)
            : t.T("Numbered + {0} + Numbering Style: {1} + Start at: {2} + Alignment: {3} + {4}", level,
                t.T(NumberingStyles.GetValueOrDefault(format, format)), Get(lvl, W.start) ?? "1",
                t.T(Alignments.GetValueOrDefault(Get(lvl, W.lvlJc) ?? "left", "Left")), placement);
    }

    private static readonly Dictionary<string, string> ThemeColors = new(StringComparer.Ordinal)
    {
        ["text1"] = "Text 1", ["dark1"] = "Text 1", ["text2"] = "Text 2", ["dark2"] = "Text 2",
        ["background1"] = "Background 1", ["light1"] = "Background 1", ["background2"] = "Background 2",
        ["light2"] = "Background 2", ["hyperlink"] = "Hyperlink", ["followedHyperlink"] = "Followed Hyperlink",
    };

    /// <summary>Word's names for its standard colours.</summary>
    private static readonly Dictionary<string, string> StandardColors = new(StringComparer.OrdinalIgnoreCase)
    {
        ["auto"] = "Auto", ["000000"] = "Black", ["FFFFFF"] = "White", ["C00000"] = "Dark Red", ["FF0000"] = "Red",
        ["FFC000"] = "Orange", ["FFFF00"] = "Yellow", ["92D050"] = "Light Green", ["00B050"] = "Green",
        ["00B0F0"] = "Light Blue", ["0070C0"] = "Blue", ["002060"] = "Dark Blue", ["7030A0"] = "Purple",
    };

    private static string ColorName(XElement rPr, MarkupTexts t)
    {
        if (Get(rPr, W.color, W.themeColor) is { } theme)
        {
            var themeName = ThemeColors.TryGetValue(theme, out var known) ? t.T(known)
                : theme.StartsWith("accent", StringComparison.Ordinal) ? t.T("Accent {0}", theme.Substring(6)) : theme;
            // A shade or tint keeps that fraction of the colour (hex 00-FF): Word names the rest.
            int Percent(string hex) => int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var kept)
                ? (int)Math.Round(100 - kept / 2.55)
                : 0;
            string Kept(string hex) => Percent(hex).ToString(CultureInfo.InvariantCulture);
            if (Get(rPr, W.color, W.themeShade) is { Length: 2 } shade && Percent(shade) > 0)
                return t.T("{0}, Darker {1}%", themeName, Kept(shade));
            if (Get(rPr, W.color, W.themeTint) is { Length: 2 } tint && Percent(tint) > 0)
                return t.T("{0}, Lighter {1}%", themeName, Kept(tint));
            return themeName;
        }
        var value = Get(rPr, W.color) ?? "auto";
        if (StandardColors.TryGetValue(value, out var name))
            return t.T(name);
        string Channel(int c) => c.ToString(CultureInfo.InvariantCulture);
        return value.Length == 6 && int.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb)
            ? t.T("Custom Color(RGB({0},{1},{2}))", Channel((rgb >> 16) & 255), Channel((rgb >> 8) & 255), Channel(rgb & 255))
            : value;
    }

    /// <summary>
    /// The effective properties of a run carrying <paramref name="rPr"/>, resolved inside a detached
    /// paragraph with <paramref name="paragraph"/>'s properties so that its paragraph style applies.
    /// </summary>
    private static XElement EffectiveRun(WordprocessingDocument wDoc, XElement paragraph, XElement? rPr)
    {
        var context = new XElement(W.p,
            new XElement(W.pPr, paragraph.Element(W.pPr)?.Elements().Where(e => e.Name != W.pPrChange)),
            new XElement(W.r, new XElement(W.rPr, rPr?.Elements().Where(e => e.Name != W.rPrChange)), new XElement(W.t, "x")));
        return FormattingAssembler.ResolveEffectiveRunProperties(wDoc, context.Element(W.r)!);
    }

    private static XElement EffectiveParagraph(WordprocessingDocument wDoc, XElement? pPr) =>
        FormattingAssembler.ResolveEffectiveParagraphProperties(wDoc,
            new XElement(W.p, new XElement(W.pPr, pPr?.Elements().Where(e => e.Name != W.pPrChange))));

    /// <summary>Properties Word records per script or proofing pass; they never split a revision.</summary>
    private static readonly HashSet<XName> PerScript = new() { W.szCs, W.bCs, W.iCs, W.lang, W.noProof, W.rtl };

    /// <summary>The recorded properties in a canonical text form: attribute order, rsids and per-script properties do not count.</summary>
    private static string RecordedSet(XElement? rPr)
    {
        var canonical = (rPr?.Elements() ?? Enumerable.Empty<XElement>())
            .Where(property => !PerScript.Contains(property.Name))
            .Select(property => new XElement(property.Name.LocalName, property.Attributes()
                .Where(a => a.Name.Namespace == W.w)
                .Where(a => !a.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal))
                .Select(a => new XAttribute(a.Name.LocalName, a.Value))
                .OrderBy(a => a.Name.LocalName, StringComparer.Ordinal)).ToXmlString(SaveOptions.DisableFormatting))
            .ToList();
        canonical.Sort(StringComparer.Ordinal);
        return string.Concat(canonical);
    }

    private static void Changed(List<string> phrases, XElement now, XElement was, Func<XElement, string?> read, Func<string, string> word)
    {
        var value = read(now);
        if (value != null && value != read(was))
            phrases.Add(word(value));
    }

    private static void Toggled(List<string> phrases, XElement now, XElement was, XName property, string on, string off)
    {
        bool IsOn(XElement p) => p.Element(property) is { } e && e.Attribute(W.val).ToBoolean() != false;
        if (IsOn(now) != IsOn(was))
            phrases.Add(IsOn(now) ? on : off);
    }

    private static string? Get(XElement? properties, XName element, XName? attribute = null) =>
        properties?.Element(element)?.Attribute(attribute ?? W.val)?.Value;

    private static double Number(string? value) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;
}
