// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Docxodus;
using Xunit;

namespace Docxodus.Tests;

/// <summary>DocxSession.InsertHtml: pasting the clipboard's HTML at a caret.</summary>
public class DocxSessionPasteHtmlTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private const string Rich = "<html><body><h2>Title here</h2><p style=\"font-family: Arial; font-size: 20pt; color: red\">Some <b>bold</b> and "
        + "<a href=\"https://example.com/\">a link</a>.</p><ul><li>one</li><li>two<ul><li>inner</li></ul></li></ul>"
        + "<ol><li>first</li></ol><table><tr><td>a</td><td>b</td></tr></table></body></html>";

    /// <summary>"First paragraph." in Georgia 14 pt (direct formatting), "Second paragraph." plain.</summary>
    private static byte[] Fixture()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body(
                new Paragraph(new Run(
                    new RunProperties(new RunFonts { Ascii = "Georgia", HighAnsi = "Georgia" }, new FontSize { Val = "28" }),
                    new Text("First paragraph."))),
                new Paragraph(new Run(new Text("Second paragraph.")))));
            main.AddNewPart<StyleDefinitionsPart>().Styles = DocxSessionTests.BuildHeadingStyles();
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            main.Document.Save();
        }
        return ms.ToArray();
    }

    private static string[] Blocks(DocxSession session) =>
        session.Project().AnchorIndex.Values.Where(t => t.Anchor.Scope == "body" && t.Anchor.Kind is "p" or "h" or "li")
            .Select(t => t.Anchor.Id).Distinct().ToArray();

    private static XElement Body(DocxSession session)
    {
        using var stream = new MemoryStream(session.Save(false));
        using var doc = WordprocessingDocument.Open(stream, false);
        return XDocument.Load(doc.MainDocumentPart!.GetStream()).Root!.Element(W + "body")!;
    }

    private static string Text(XElement p) =>
        string.Concat(p.Descendants().Where(e => e.Name == W + "t").Select(e => e.Value));

    private static XElement[] Paragraphs(DocxSession session) =>
        Body(session).Elements(W + "p").ToArray();

    [Fact]
    public void PH001_SinglePlainParagraph_GoesIntoTheText()
    {
        using var session = new DocxSession(Fixture());
        var first = Blocks(session)[0];
        var result = session.InsertHtml(first, 6, 0, "<html><body><p>pasted <b>bold</b>, </p></body></html>");
        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal("First pasted bold,paragraph.", Text(Paragraphs(session)[0]));
        Assert.Equal(2, Paragraphs(session).Length);
        Assert.Equal(6 + "pasted bold,".Length, result.Caret!.Offset);
        Assert.Equal(first, result.Caret.AnchorId);
    }

    [Fact]
    public void PH002_SeveralBlocks_SplitTheParagraph_FirstAndLastJoinIt()
    {
        using var session = new DocxSession(Fixture());
        var result = session.InsertHtml(Blocks(session)[0], 6, 0,
            "<html><body><p>one</p><h2>Two</h2><p>three</p></body></html>");
        Assert.True(result.Success, result.Error?.Message);
        var texts = Paragraphs(session).Select(Text).ToArray();
        Assert.Equal(new[] { "First one", "Two", "threeparagraph.", "Second paragraph." }, texts);
        Assert.Equal("Heading2", (string?)Paragraphs(session)[1].Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val"));
        Assert.Equal("three".Length, result.Caret!.Offset);
    }

    [Fact]
    public void PH003_ListsTablesAndLinks_Arrive_WithTheirOwnNumbering()
    {
        using var session = new DocxSession(Fixture());
        var result = session.InsertHtml(Blocks(session)[1], 0, 0, Rich);
        Assert.True(result.Success, result.Error?.Message);
        var body = Body(session);
        Assert.Single(body.Elements(W + "tbl"));
        var numIds = body.Descendants(W + "numId").Select(n => (string)n.Attribute(W + "val")!).Distinct().ToArray();
        Assert.Equal(2, numIds.Length);   // the bulleted list and the numbered one

        using var stream = new MemoryStream(session.Save(false));
        using var doc = WordprocessingDocument.Open(stream, false);
        var numbering = XDocument.Load(doc.MainDocumentPart!.NumberingDefinitionsPart!.GetStream()).Root!;
        foreach (var id in numIds)
            Assert.Single(numbering.Elements(W + "num"), n => (string?)n.Attribute(W + "numId") == id);
        var link = Assert.Single(body.Descendants(W + "hyperlink"));
        var rel = doc.MainDocumentPart.HyperlinkRelationships.Single(r => r.Id == (string?)link.Attribute(R + "id"));
        Assert.Equal("https://example.com/", rel.Uri.OriginalString);
        // Pasted at the start of "Second paragraph.": it stays, after the table.
        Assert.Equal("Second paragraph.", Text(body.Elements(W + "p").Last()));
    }

    [Fact]
    public void PH004_Merge_DropsTheSourceLook_AndTakesTheLandingRunsLook()
    {
        using var session = new DocxSession(Fixture());
        var result = session.InsertHtml(Blocks(session)[0], 16, 0,
            "<html><body><p style=\"font-family: Arial; font-size: 20pt; color: red\">A <b>B</b></p><p>C</p></body></html>");
        Assert.True(result.Success, result.Error?.Message);
        var runs = Paragraphs(session).Take(2).SelectMany(p => p.Descendants(W + "r")).ToArray();
        Assert.All(runs, r => Assert.Equal("Georgia", (string?)r.Element(W + "rPr")?.Element(W + "rFonts")?.Attribute(W + "ascii")));
        Assert.All(runs, r => Assert.Equal("28", (string?)r.Element(W + "rPr")?.Element(W + "sz")?.Attribute(W + "val")));
        Assert.DoesNotContain(runs, r => r.Element(W + "rPr")?.Element(W + "color") is not null);
        Assert.Contains(runs, r => Text(r) == "B" && r.Element(W + "rPr")?.Element(W + "b") is not null);
    }

    [Fact]
    public void PH005_Keep_KeepsTheSourceLook()
    {
        using var session = new DocxSession(Fixture());
        var result = session.InsertHtml(Blocks(session)[1], 0, 0,
            "<html><body><p style=\"font-family: Arial; color: red\">A</p></body></html>",
            new HtmlInsertOptions { Formatting = HtmlPasteFormatting.Keep });
        Assert.True(result.Success, result.Error?.Message);
        var run = Paragraphs(session)[1].Descendants(W + "r").First(r => Text(r) == "A");
        Assert.Equal("FF0000", (string?)run.Element(W + "rPr")?.Element(W + "color")?.Attribute(W + "val"), ignoreCase: true);
    }

    [Theory]
    // A font list keeps its first family, as Word's and a browser's clipboard write it.
    [InlineData("&quot;Book Antiqua&quot;, serif", "Book Antiqua")]
    // (the converter's own theme font: written all the same, the document's theme is not its)
    [InlineData("&quot;Times New Roman&quot;, serif", "Times New Roman")]
    [InlineData("\"Calibri\",sans-serif", "Calibri")]
    [InlineData("Garamond Premier Pro, serif", "Garamond Premier Pro")]
    [InlineData("-apple-system, Georgia, serif", "Georgia")]
    [InlineData("monospace", "Courier New")]
    [InlineData("Courier New", "Courier New")]
    public void PH005b_Keep_KeepsTheFirstFontOfAList(string css, string expected)
    {
        using var session = new DocxSession(Fixture());
        var style = css.Contains('"') ? $"style='font-family: {css}'" : $"style=\"font-family: {css}\"";
        var result = session.InsertHtml(Blocks(session)[1], 0, 0,
            $"<html><body><p><span {style}>A</span></p></body></html>",
            new HtmlInsertOptions { Formatting = HtmlPasteFormatting.Keep });
        Assert.True(result.Success, result.Error?.Message);
        var run = Paragraphs(session)[1].Descendants(W + "r").First(r => Text(r) == "A");
        Assert.Equal(expected, (string?)run.Element(W + "rPr")?.Element(W + "rFonts")?.Attribute(W + "ascii"));
    }

    [Fact]
    public void PH006_OneUndoStep_EvenOverASelection()
    {
        using var session = new DocxSession(Fixture());
        var before = session.Project().Markdown;
        var result = session.InsertHtml(Blocks(session)[0], 0, 5, Rich);
        Assert.True(result.Success, result.Error?.Message);
        Assert.DoesNotContain("First", Text(Body(session)));
        Assert.True(session.Undo());
        Assert.Equal(before, session.Project().Markdown);
        Assert.False(session.Undo());
    }

    [Fact]
    public void PH007_Pictures_GetPartsAndFreeIds()
    {
        using var session = new DocxSession(Fixture());
        Assert.True(session.InsertImage(Blocks(session)[1], 0, DocxSessionImageTests.Png(2, 2)).Success);
        const string png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";   // a real 1x1 PNG: the converter decodes it
        var result = session.InsertHtml(Blocks(session)[0], 0, 0,
            $"<html><body><p>x<img src=\"data:image/png;base64,{png}\"/></p><p>y</p></body></html>");
        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal(2, session.ListImages().Count);
        var ids = Body(session).Descendants(WP + "docPr").Select(d => (string)d.Attribute("id")!).ToArray();
        Assert.Equal(ids.Length, ids.Distinct().Count());
        PackageValidation.AssertValid(session.Save(true), DocumentFormat.OpenXml.FileFormatVersions.Office2007,
            e => !e.Description.Contains("powertools.codeplex.com", StringComparison.Ordinal));
    }

    // (dAHKxodus fork) a pasted picture's description is its alt text, never its data: URL a second time; a link to
    // "#name" is a link to the document's bookmark; PicturesBefore puts the paste before a picture at its offset.
    [Fact]
    public void PH016_PastedPicture_IsDescribedByItsAlt_AndALinkToANameIsABookmarkLink()
    {
        using var session = new DocxSession(Fixture());
        const string png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";
        var result = session.InsertHtml(Blocks(session)[0], 6, 0,
            $"<html><body><p><img alt=\"dot\" src=\"data:image/png;base64,{png}\"/><a href=\"#_Toc1\">see</a></p></body></html>");
        Assert.True(result.Success, result.Error?.Message);
        var p = Paragraphs(session)[0];
        Assert.Equal(new[] { "dot" }, p.Descendants(WP + "docPr").Select(d => (string?)d.Attribute("descr")).ToArray());
        Assert.DoesNotContain(p.Descendants().Attributes(), a => a.Value.StartsWith("data:", StringComparison.Ordinal));
        var link = Assert.Single(p.Descendants(W + "hyperlink"));
        Assert.Equal("_Toc1", (string?)link.Attribute(W + "anchor"));
        Assert.Equal("see", Text(link));
    }

    [Fact]
    public void PH017_PicturesBefore_PutsTheTextBeforeThePictureAtItsOffset()
    {
        foreach (var (before, expected) in new[] { ((int?)null, "PX"), (0, "XP"), (1, "PX") })
        {
            using var session = new DocxSession(Fixture());
            var first = Blocks(session)[0];
            Assert.True(session.InsertImage(first, 5, DocxSessionImageTests.Png(2, 2)).Success);
            var result = session.InsertHtml(Blocks(session)[0], 5, 0, "<html><body><p>X</p></body></html>",
                new HtmlInsertOptions { PicturesBefore = before });
            Assert.True(result.Success, result.Error?.Message);
            var order = string.Concat(Paragraphs(session)[0].Elements().Select(e =>
                e.Descendants(W + "drawing").Any() ? "P" : Text(e).Contains('X') ? "X" : ""));
            Assert.Equal(expected, order);
        }
    }

    [Fact]
    public void PH008_EmptyParagraph_BecomesTheLastPastedParagraph()
    {
        using var session = new DocxSession(Fixture());
        var created = session.InsertParagraph(Blocks(session)[0], Position.After, "x");
        var empty = created.Created[0].Id;
        Assert.True(session.ReplaceTextAtSpan(empty, 0, 1, "").Success);
        var result = session.InsertHtml(Blocks(session)[1], 0, 0, "<html><body><p>one</p><h2>Two</h2></body></html>");
        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal(new[] { "First paragraph.", "one", "Two", "Second paragraph." }, Paragraphs(session).Select(Text).ToArray());
    }

    [Theory]
    [InlineData("merge")]
    [InlineData("keep")]
    public void PH014_TabStops_ComeAlong_InBothModes(string mode)
    {
        // Word's HTML and the editor's copy write a paragraph's tab stops as `tab-stops`; Word's list stops are left out.
        using var session = new DocxSession(Fixture());
        var result = session.InsertHtml(Blocks(session)[1], 0, 0,
            "<html><body><p style=\"tab-stops: right 432pt\">Title<span style=\"white-space: pre\">\t</span>Name</p>"
            + "<p style=\"margin-left: 0; tab-stops: center dotted 3.0in -36pt list 18pt decimal 2.54cm\">two</p><p>three</p></body></html>",
            new HtmlInsertOptions { Formatting = mode == "keep" ? HtmlPasteFormatting.Keep : HtmlPasteFormatting.Merge });
        Assert.True(result.Success, result.Error?.Message);
        var paragraphs = Paragraphs(session);
        string Stops(XElement p) => string.Join(" ", p.Element(W + "pPr")?.Element(W + "tabs")?.Elements(W + "tab")
            .Select(t => $"{(string?)t.Attribute(W + "val")}/{(string?)t.Attribute(W + "leader") ?? "-"}/{(string?)t.Attribute(W + "pos")}")
            ?? Array.Empty<string>());
        Assert.Equal(new[] { "First paragraph.", "TitleName", "two", "threeSecond paragraph." }, paragraphs.Select(Text).ToArray());
        Assert.True(paragraphs[1].Descendants(W + "r").Elements(W + "tab").Count() == 1, paragraphs[1].ToString());
        Assert.Equal("right/-/8640", Stops(paragraphs[1]));
        Assert.Equal("center/dot/4320 left/-/-720 decimal/-/1440", Stops(paragraphs[2]));
        Assert.Equal("", Stops(paragraphs[3]));
    }

    [Fact]
    public void PH015_Keep_TextInTheEditorsTabLayoutSpans_KeepsItsFont()
    {
        // The editor's copy of a line with a tab: its text in spans inside a layout span. The converter gave
        // text in such spans the document's default font (a theme font) in place of its own. This is what the
        // editor sent for its copy of three lines, the first with a right tab: "Name Here", tab, "About words".
        const string html = """
<html xmlns="http://www.w3.org/1999/xhtml"><head></head><body><p dir="ltr" style="tab-stops: right 432pt; font-family: &quot;Times New Roman&quot;, serif; font-size: 16px; margin-top: 0px; margin-right: 0px; margin-bottom: 0.001pt; margin-left: 0px; direction: ltr; font-weight: 400; font-style: normal; text-decoration-line: none; text-transform: none; vertical-align: baseline"><span style="text-decoration-line: none; text-indent: 0px; direction: ltr; font-family: &quot;Times New Roman&quot;, serif; font-size: 16px; font-weight: 400; font-style: normal; text-transform: none; vertical-align: baseline"><span style="text-decoration-line: none; direction: ltr; font-family: &quot;Times New Roman&quot;, serif; font-size: 16px; font-weight: 400; font-style: normal; text-transform: none; vertical-align: baseline"><span style="color: rgb(0, 0, 0); font-family: &quot;Times New Roman&quot;, serif; font-size: 16px; font-style: normal; font-weight: 400; margin-top: 0px; margin-right: 0px; margin-bottom: 0px; margin-left: 0px; padding-top: 0px; padding-right: 0px; padding-bottom: 0px; padding-left: 0px; direction: ltr; text-decoration-line: none; text-transform: none; vertical-align: baseline">Name Here</span></span><span style="color: rgb(0, 0, 0); font-size: 16px; font-style: normal; font-weight: 400; margin-top: 0px; margin-right: 0px; margin-bottom: 0px; margin-left: 0px; padding-top: 0px; padding-right: 0px; padding-bottom: 0px; padding-left: 0px; direction: ltr; font-family: &quot;Times New Roman&quot;, serif; text-decoration-line: none; text-transform: none; vertical-align: baseline"><span>	</span></span><span style="text-decoration-line: none; direction: ltr; font-family: &quot;Times New Roman&quot;, serif; font-size: 16px; font-weight: 400; font-style: normal; text-transform: none; vertical-align: baseline"><span style="color: rgb(0, 0, 0); font-family: &quot;Times New Roman&quot;, serif; font-size: 16px; font-style: normal; font-weight: 400; margin-top: 0px; margin-right: 0px; margin-bottom: 0px; margin-left: 0px; padding-top: 0px; padding-right: 0px; padding-bottom: 0px; padding-left: 0px; direction: ltr; text-decoration-line: none; text-transform: none; vertical-align: baseline">About words</span></span></span></p><p dir="ltr" style="font-family: &quot;Times New Roman&quot;, serif; font-size: 16px; margin-top: 0px; margin-right: 0px; margin-bottom: 0.001pt; margin-left: 0px; direction: ltr; font-weight: 400; font-style: normal; text-decoration-line: none; text-transform: none; vertical-align: baseline"><span style="color: rgb(0, 0, 0); font-family: &quot;Times New Roman&quot;, serif; font-size: 16px; font-style: normal; font-weight: 400; margin-top: 0px; margin-right: 0px; margin-bottom: 0px; margin-left: 0px; padding-top: 0px; padding-right: 0px; padding-bottom: 0px; padding-left: 0px; direction: ltr; text-decoration-line: none; text-transform: none; vertical-align: baseline">Street line</span></p><p dir="ltr" style="font-family: &quot;Times New Roman&quot;, serif; font-size: 16px; margin-top: 0px; margin-right: 0px; margin-bottom: 0.001pt; margin-left: 0px; direction: ltr; font-weight: 400; font-style: normal; text-decoration-line: none; text-transform: none; vertical-align: baseline"><span style="color: rgb(0, 0, 0); font-family: &quot;Times New Roman&quot;, serif; font-size: 16px; font-style: normal; font-weight: 400; margin-top: 0px; margin-right: 0px; margin-bottom: 0px; margin-left: 0px; padding-top: 0px; padding-right: 0px; padding-bottom: 0px; padding-left: 0px; direction: ltr; text-decoration-line: none; text-transform: none; vertical-align: baseline">City line</span></p></body></html>
""";
        // (the document's default font is the theme's, as in a new Word document: the converter wrote that in)
        byte[] bytes;
        using (var ms = new MemoryStream())
        {
            ms.Write(Fixture());
            using (var doc = WordprocessingDocument.Open(ms, true))
            {
                var styles = doc.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
                styles.PrependChild(new DocDefaults(new RunPropertiesDefault(new RunPropertiesBaseStyle(new RunFonts
                {
                    AsciiTheme = ThemeFontValues.MinorHighAnsi, HighAnsiTheme = ThemeFontValues.MinorHighAnsi,
                    EastAsiaTheme = ThemeFontValues.MinorHighAnsi, ComplexScriptTheme = ThemeFontValues.MinorBidi,
                }))));
                styles.Save();
            }
            bytes = ms.ToArray();
        }
        using var session = new DocxSession(bytes);
        var result = session.InsertHtml(Blocks(session)[1], 0, 0, html,
            new HtmlInsertOptions { Formatting = HtmlPasteFormatting.Keep });
        Assert.True(result.Success, result.Error?.Message);
        var runs = Body(session).Descendants(W + "r").Where(r => r.Element(W + "t") is { } t && t.Value is "Name Here" or "About words" or "Street line").ToList();
        Assert.Equal(3, runs.Count);
        foreach (var run in runs)
        {
            var fonts = run.Element(W + "rPr")?.Element(W + "rFonts");
            Assert.True((string?)fonts?.Attribute(W + "ascii") == "Times New Roman" && fonts?.Attribute(W + "asciiTheme") is null, run.ToString());
        }
    }

    [Fact]
    public void PH009_Tracked_IsAnInsertion()
    {
        using var session = new DocxSession(Fixture());
        session.SetTrackedChanges(TrackedChangeMode.RenderInline);
        var result = session.InsertHtml(Blocks(session)[0], 6, 0, Rich);
        Assert.True(result.Success, result.Error?.Message);
        var body = Body(session);
        Assert.All(body.Descendants(W + "r").Where(r => Text(r) is "Title here" or "one" or "a"),
            r => Assert.Contains(r.Ancestors(), a => a.Name == W + "ins"));
        Assert.All(body.Elements(W + "tbl").Descendants(W + "trPr"), trPr => Assert.NotNull(trPr.Element(W + "ins")));
        PackageValidation.AssertValid(session.Save(true), DocumentFormat.OpenXml.FileFormatVersions.Office2007,
            e => !e.Description.Contains("powertools.codeplex.com", StringComparison.Ordinal));
    }

    [Fact]
    public void PH011_PlainText_LinesAreParagraphs_TabsAreTabs_OneUndoStep()
    {
        using var session = new DocxSession(Fixture());
        var before = session.Project().Markdown;
        var result = session.InsertPastedText(Blocks(session)[0], 6, 0, "one\ttwo\r\nthree\n");
        Assert.True(result.Success, result.Error?.Message);
        var paragraphs = Paragraphs(session);
        Assert.Equal(new[] { "First onetwo", "three", "paragraph.", "Second paragraph." }, paragraphs.Select(Text).ToArray());
        Assert.Single(paragraphs[0].Descendants(W + "tab"));
        // The pasted text takes the look where it lands (Georgia 14 pt).
        Assert.All(paragraphs[1].Descendants(W + "r"),
            r => Assert.Equal("Georgia", (string?)r.Element(W + "rPr")?.Element(W + "rFonts")?.Attribute(W + "ascii")));
        Assert.Equal(0, result.Caret!.Offset);   // the caret ends before "paragraph."
        Assert.True(session.Undo());
        Assert.Equal(before, session.Project().Markdown);
    }

    [Fact]
    public void PH012_PlainText_OneLine_GoesIntoTheText()
    {
        using var session = new DocxSession(Fixture());
        var result = session.InsertPastedText(Blocks(session)[1], 0, 6, "Other");
        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal("Other paragraph.", Text(Paragraphs(session)[1]));
        Assert.Equal(5, result.Caret!.Offset);
    }

    /// <summary>(dAHKxodus fork) "Loan Agreement, page 1" in a paragraph of style <paramref name="style"/> (none when null)
    /// in the body, the header or the footer.</summary>
    private static byte[] StyledFixture(string where, string? style)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            Paragraph Line() => new(
                style is null ? new ParagraphProperties() : new ParagraphProperties(new ParagraphStyleId { Val = style }),
                new Run(new Text("Loan Agreement, ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }), new Run(new Text("page 1")));
            var body = new Body(where == "body" ? Line() : new Paragraph(new Run(new Text("Text."))), new Paragraph(new Run(new Text("End."))));
            var sectPr = new SectionProperties();
            if (where == "header")
            {
                var part = main.AddNewPart<HeaderPart>();
                part.Header = new Header(Line());
                sectPr.Append(new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(part) });
            }
            if (where == "footer")
            {
                var part = main.AddNewPart<FooterPart>();
                part.Footer = new Footer(Line());
                sectPr.Append(new FooterReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(part) });
            }
            body.Append(sectPr);
            main.Document = new Document(body);
            var styles = DocxSessionTests.BuildHeadingStyles();
            foreach (var id in new[] { "BodyText", "Header", "Footer" })
                styles.Append(new Style(new StyleName { Val = id }) { Type = StyleValues.Paragraph, StyleId = id });
            main.AddNewPart<StyleDefinitionsPart>().Styles = styles;
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            main.Document.Save();
        }
        return ms.ToArray();
    }

    /// <summary>The paragraphs of the body, or of the header or footer, as saved.</summary>
    private static XElement[] StoryParagraphs(DocxSession session, string where)
    {
        using var stream = new MemoryStream(session.Save(false));
        using var doc = WordprocessingDocument.Open(stream, false);
        var main = doc.MainDocumentPart!;
        OpenXmlPart part = where switch { "header" => main.HeaderParts.Single(), "footer" => main.FooterParts.Single(), _ => main };
        var root = XDocument.Load(part.GetStream()).Root!;
        return (where == "body" ? root.Element(W + "body")! : root).Elements(W + "p").ToArray();
    }

    private static string StyledLine(DocxSession session) =>
        session.Project().AnchorIndex.Values.First(t => t.Anchor.Kind == "p" && (session.GetAnchorInfo(t.Anchor.Id)?.TextPreview ?? "").StartsWith("Loan", StringComparison.Ordinal)).Anchor.Id;

    private static string? StyleOf(XElement p) => (string?)p.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val");

    public static TheoryData<string, string?, string> StyledPlaces()
    {
        var data = new TheoryData<string, string?, string>();
        foreach (var (where, style) in new[] { ("body", null), ("body", "BodyText"), ("header", "Header"), ("footer", "Footer"), ("footer", null) })
            foreach (var how in new[] { "merge", "keep", "text" })
                data.Add(where, style, how);
        return data;
    }

    private static EditResult Paste(DocxSession session, string id, int offset, int length, string how, params string[] lines) =>
        how == "text" ? session.InsertPastedText(id, offset, length, string.Join("\n", lines))
            : session.InsertHtml(id, offset, length, $"<html><body>{string.Concat(lines.Select(l => $"<p>{l}</p>"))}</body></html>",
                new HtmlInsertOptions { Formatting = how == "keep" ? HtmlPasteFormatting.Keep : HtmlPasteFormatting.Merge });

    // (dAHKxodus fork) a word pasted into a paragraph that has a style (Body Text, and every header and footer) goes into
    // its text, as into one that has none: the style it took from there made it a paragraph of its own, and split the line.
    [Theory]
    [MemberData(nameof(StyledPlaces))]
    public void PH018_OneParagraph_GoesIntoTheText_WhateverTheParagraphsStyle(string where, string? style, string how)
    {
        foreach (var (offset, length, expected) in new[]
        {
            (0, 0, "newLoan Agreement, page 1"), (5, 0, "Loan newAgreement, page 1"), (5, 9, "Loan new, page 1"),
            (16, 0, "Loan Agreement, newpage 1"), (22, 0, "Loan Agreement, page 1new"), (0, 22, "new"),
        })
            foreach (var tracked in new[] { false, true })
            {
                if (tracked && length > 0) continue;   // (what is replaced stays, as a deletion)
                using var session = new DocxSession(StyledFixture(where, style));
                var count = StoryParagraphs(session, where).Length;
                if (tracked) session.SetTrackedChanges(TrackedChangeMode.RenderInline);
                var id = StyledLine(session);
                var before = session.Project().Markdown;
                var result = Paste(session, id, offset, length, how, "new");
                Assert.True(result.Success, result.Error?.Message);
                var paragraphs = StoryParagraphs(session, where);
                Assert.Equal(expected, Text(paragraphs[0]));
                Assert.Equal(count, paragraphs.Length);
                Assert.Equal(style, StyleOf(paragraphs[0]));
                Assert.Empty(result.Created);
                Assert.Equal(offset + 3, result.Caret!.Offset);
                Assert.Equal(result.Modified[0].Id, result.Caret.AnchorId);
                Assert.True(session.Undo());
                Assert.Equal(before, session.Project().Markdown);
                Assert.False(session.Undo());
            }
    }

    [Theory]
    [MemberData(nameof(StyledPlaces))]
    public void PH019_SeveralParagraphs_FirstAndLastJoinTheText_WhateverTheParagraphsStyle(string where, string? style, string how)
    {
        foreach (var (offset, expected) in new[]
        {
            (0, new[] { "one", "two", "threeLoan Agreement, page 1" }),
            (5, new[] { "Loan one", "two", "threeAgreement, page 1" }),
            (22, new[] { "Loan Agreement, page 1one", "two", "three" }),
        })
        {
            using var session = new DocxSession(StyledFixture(where, style));
            var result = Paste(session, StyledLine(session), offset, 0, how, "one", "two", "three");
            Assert.True(result.Success, result.Error?.Message);
            var paragraphs = StoryParagraphs(session, where).Take(3).ToArray();
            Assert.Equal(expected, paragraphs.Select(Text).ToArray());
            // (what stays a paragraph takes the style it lands in, but for the source's own look)
            if (how != "keep") Assert.All(paragraphs, p => Assert.Equal(style, StyleOf(p)));
        }
    }

    [Theory]
    [InlineData("merge")]
    [InlineData("text")]
    public void PH020_AnEmptyParagraph_KeepsItsStyle_AndIsFilled(string how)
    {
        foreach (var lines in new[] { new[] { "one" }, new[] { "one", "two" } })
        {
            using var session = new DocxSession(StyledFixture("body", "BodyText"));
            var id = StyledLine(session);
            var emptied = session.ReplaceTextAtSpan(id, 0, 22, "");
            Assert.True(emptied.Success);
            var result = Paste(session, emptied.Modified[0].Id, 0, 0, how, lines);
            Assert.True(result.Success, result.Error?.Message);
            var paragraphs = StoryParagraphs(session, "body");
            Assert.Equal(lines.Append("End.").ToArray(), paragraphs.Select(Text).ToArray());
            Assert.All(paragraphs.Take(lines.Length), p => Assert.Equal("BodyText", StyleOf(p)));
        }
    }

    [Fact]
    public void PH013_BrowserCopyColors_RgbaAndFunctions_DoNotFailThePaste()
    {
        // A browser's copy writes computed styles on every element: transparent rgba() backgrounds, rgb() colors.
        using var session = new DocxSession(Fixture());
        var result = session.InsertHtml(Blocks(session)[1], 0, 0,
            "<html><body><p style=\"color: rgb(0, 0, 0); background-color: rgba(0, 0, 0, 0)\">A <span style=\"color: rgba(255, 0, 0, 0.5); "
            + "background-color: hsl(0, 0%, 50%)\">B</span></p><p>C</p></body></html>",
            new HtmlInsertOptions { Formatting = HtmlPasteFormatting.Keep });
        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal("A B", Text(Paragraphs(session)[1]));
        var b = Paragraphs(session)[1].Descendants(W + "r").First(r => Text(r) == "B");
        Assert.Equal("ff0000", (string?)b.Element(W + "rPr")?.Element(W + "color")?.Attribute(W + "val"), ignoreCase: true);
    }

    [Fact]
    public void PH010_NotXml_IsRefused_AndChangesNothing()
    {
        using var session = new DocxSession(Fixture());
        var before = session.Project().Markdown;
        var result = session.InsertHtml(Blocks(session)[0], 0, 0, "<p>unclosed");
        Assert.False(result.Success);
        Assert.Equal(before, session.Project().Markdown);
        Assert.False(session.Undo());
    }
}
