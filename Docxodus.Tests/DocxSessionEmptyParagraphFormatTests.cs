// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Text put into an empty paragraph takes the formatting of the paragraph's mark, spaces and all, as Word 16 gives it to text
/// typed there, with changes tracked or not (docs/ooxml_corner_cases.md, "Text typed in an empty paragraph").
/// </summary>
public sealed class DocxSessionEmptyParagraphFormatTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Change = "w:id=\"90\" w:author=\"Someone\" w:date=\"2026-01-02T03:04:05Z\"";

    private static DocxSession Open(string paragraph, bool tracked)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            using var writer = new StreamWriter(doc.AddMainDocumentPart().GetStream(FileMode.Create));
            writer.Write($"<w:document xmlns:w=\"{W}\"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p>{paragraph}" +
                "<w:p><w:r><w:t>After</w:t></w:r></w:p><w:sectPr/></w:body></w:document>");
        }
        return new DocxSession(stream.ToArray(), new DocxSessionSettings
        {
            TrackedChanges = tracked ? TrackedChangeMode.RenderInline : TrackedChangeMode.Accept, RevisionAuthor = "Me",
        });
    }

    private static string Second(DocxSession session) => session.Project().AnchorIndex.Values
        .Where(target => target.Anchor.Kind == "p" && target.Anchor.Scope == "body").ElementAt(1).Anchor.Id;

    /// <summary>The second paragraph's runs: the names and values of each one's formatting, then its text; + before an added one.</summary>
    private static string Runs(DocxSession session)
    {
        var bytes = session.Save();
        PackageValidation.AssertValid(bytes, FileFormatVersions.Office2019);
        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        using var reader = new StreamReader(doc.MainDocumentPart!.GetStream());
        var p = XDocument.Parse(reader.ReadToEnd()).Descendants(W + "p").ElementAt(1);
        return string.Concat(p.Descendants(W + "r").Select(r => (r.Parent!.Name == W + "ins" ? "+" : "")
            + string.Join(",", (r.Element(W + "rPr")?.Elements() ?? Enumerable.Empty<XElement>())
                .Select(e => e.Name.LocalName + ((string?)e.Attribute(W + "val") is { } v ? "=" + v : ""))) + $"[{(string?)r.Element(W + "t")}]"));
    }

    [Theory]
    [InlineData("EF001", "<w:b/>", "b")]
    [InlineData("EF002", "<w:b/><w:i/><w:color w:val=\"C00000\"/><w:sz w:val=\"36\"/><w:u w:val=\"single\"/>", "b,i,color=C00000,sz=36,u=single")]
    [InlineData("EF003", "<w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:highlight w:val=\"yellow\"/>", "rFonts,highlight=yellow")]
    [InlineData("EF004", "", "")]
    [InlineData("EF005", "<w:b/><w:vanish/>", "b")]
    public void TextInAnEmptyParagraphTakesItsMarksFormatting(string id, string mark, string expected)
    {
        Assert.NotEmpty(id);
        foreach (var tracked in new[] { false, true })
        {
            using var session = Open($"<w:p><w:pPr><w:rPr>{mark}</w:rPr></w:pPr></w:p>", tracked);
            var result = session.ReplaceTextAtSpan(Second(session), 0, 0, "  two words ");
            Assert.True(result.Success, result.Error?.Message);
            Assert.Equal($"{(tracked ? "+" : "")}{expected}[  two words ]", Runs(session));
        }
    }

    [Fact]
    public void EF006_TheMarksOfTrackedChangesAreNoFormatting()
    {
        foreach (var tracked in new[] { false, true })
        {
            using var session = Open($"<w:p><w:pPr><w:rPr><w:ins {Change}/><w:b/><w:rPrChange {Change}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr></w:pPr></w:p>", tracked);
            Assert.True(session.ReplaceTextAtSpan(Second(session), 0, 0, "x").Success);
            Assert.Equal((tracked ? "+" : "") + "b[x]", Runs(session));
        }
    }

    [Fact]
    public void EF007_BesideTextTheTextsFormattingIsTaken()
    {
        using var session = Open("<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>one</w:t></w:r></w:p>", tracked: true);
        Assert.True(session.ReplaceTextAtSpan(Second(session), 3, 0, " two").Success);
        Assert.True(session.ReplaceTextAtSpan(Second(session), 0, 0, "x ").Success);
        Assert.Equal("+i[x ]i[one]+i[ two]", Runs(session));
    }

    [Fact]
    public void EF008_UndoLeavesTheParagraphEmpty()
    {
        using var session = Open("<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>", tracked: false);
        Assert.True(session.ReplaceTextAtSpan(Second(session), 0, 0, " x").Success);
        Assert.Equal("b[ x]", Runs(session));
        Assert.True(session.Undo());
        Assert.Equal("", Runs(session));
    }

    [Theory]
    [InlineData("EF009", "<w:b/>", true, true)]
    [InlineData("EF010", "<w:b/>", false, false)]
    [InlineData("EF011", "", true, false)]
    [InlineData("EF012", "<w:ins w:id=\"91\" w:author=\"Me\" w:date=\"2026-01-02T03:04:05Z\"/><w:b/>", true, true)]
    public void AnEmptyListItemWithFormattingHasAPlaceholderForAnEditor(string id, string mark, bool forEditor, bool expected)
    {
        Assert.NotEmpty(id);
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            using (var writer = new StreamWriter(main.GetStream(FileMode.Create)))
                writer.Write($"<w:document xmlns:w=\"{W}\"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:rPr>{mark}</w:rPr></w:pPr></w:p><w:sectPr/></w:body></w:document>");
            using (var writer = new StreamWriter(main.AddNewPart<StyleDefinitionsPart>().GetStream(FileMode.Create)))
                writer.Write($"<w:styles xmlns:w=\"{W}\"><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style></w:styles>");
            using (var writer = new StreamWriter(main.AddNewPart<NumberingDefinitionsPart>().GetStream(FileMode.Create)))
                writer.Write($"<w:numbering xmlns:w=\"{W}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/><w:lvlJc w:val=\"left\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
        }
        var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("made-up.docx", stream.ToArray()), new WmlToHtmlConverterSettings
        {
            StampContentControls = forEditor, RenderTrackedChanges = true, FabricateCssClasses = false,
        });
        XNamespace x = "http://www.w3.org/1999/xhtml";
        var spans = html.Descendants(x + "p").Single().Descendants(x + "span").Where(s => s.Value == "\u00A0"
            && !s.AncestorsAndSelf().Any(a => a.Attribute("data-list-marker") != null)).ToList();
        Assert.True(!expected || spans.Count > 0, html.Descendants(x + "p").Single().ToString());
        Assert.Equal(expected, spans.Any(s => ((string?)s.Attribute("style"))?.Contains("bold") == true));
        if (!expected) Assert.Empty(spans);
    }

    // Formatting no text at a paragraph's end formats its mark, as Ctrl+B there does in Word (docs/ooxml_corner_cases.md,
    // "Formatting with nothing selected").

    private static string Mark(DocxSession session, int paragraph = 1)
    {
        var bytes = session.Save();
        PackageValidation.AssertValid(bytes, FileFormatVersions.Office2019);
        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        using var reader = new StreamReader(doc.MainDocumentPart!.GetStream());
        return string.Join(",", XDocument.Parse(reader.ReadToEnd()).Descendants(W + "p").ElementAt(paragraph).Element(W + "pPr")?.Element(W + "rPr")
            ?.Elements().Select(e => e.Name.LocalName + ((string?)e.Attribute(W + "val") is { } v ? "=" + v : "")) ?? Enumerable.Empty<string>());
    }

    [Theory]
    [InlineData("EF013", "", "", "b,i,sz=36,szCs=36")]
    [InlineData("EF014", "", "<w:pPr><w:jc w:val=\"center\"/><w:rPr><w:u w:val=\"single\"/></w:rPr></w:pPr>", "b,i,sz=36,szCs=36,u=single")]
    [InlineData("EF015", "Words", "", "b,i,sz=36,szCs=36")]
    [InlineData("EF016", "Words", "<w:pPr><w:rPr><w:b/><w:color w:val=\"C00000\"/></w:rPr></w:pPr>", "b,i,color=C00000,sz=36,szCs=36")]
    public void FormattingNoTextAtTheEndFormatsTheMark(string id, string text, string pPr, string expected)
    {
        Assert.NotEmpty(id);
        var op = new FormatOp { Bold = true, Italic = true, FontSizePts = 18 };
        var runs = text.Length > 0 ? $"<w:r><w:t>{text}</w:t></w:r>" : "";
        foreach (var tracked in new[] { false, true })
        {
            using var session = Open($"<w:p>{pPr}{runs}</w:p>", tracked);
            var before = Mark(session);
            Assert.True(session.ApplyFormat(Second(session), new CharSpan(text.Length, 0), op).Success);
            Assert.Equal(expected + (tracked ? ",rPrChange" : ""), Mark(session));
            Assert.Equal(text.Length > 0 ? $"[{text}]" : "", Runs(session));
            Assert.Equal(tracked ? 1 : 0, session.ListRevisions().Count);
            // the next paragraph has it, and what is typed in an empty one
            Assert.True(session.SplitParagraph(Second(session), text.Length).Success);
            var third = session.Project().AnchorIndex.Values.Where(t => t.Anchor.Kind == "p" && t.Anchor.Scope == "body").ElementAt(2).Anchor.Id;
            Assert.True(session.ReplaceTextAtSpan(third, 0, 0, "next").Success);
            Assert.StartsWith(expected.Split(',')[0], Mark(session, 2).Replace("ins,", ""));
            Assert.True(session.Undo() && session.Undo() && session.Undo());
            Assert.Equal(before, Mark(session));
            if (!tracked) continue;
            Assert.True(session.Redo());
            Assert.True(session.RejectAllRevisions().Success);
            Assert.Equal(before, Mark(session));
        }
    }

    [Fact]
    public void EF017_TheMarkOfAnAddedParagraphIsFormattedWithoutAChangeOfItsOwn()
    {
        using var session = Open($"<w:p><w:pPr><w:rPr><w:ins {Change}/></w:rPr></w:pPr></w:p>", tracked: true);
        Assert.True(session.ApplyFormat(Second(session), (CharSpan?)null, new FormatOp { Bold = true }).Success);
        Assert.Equal("ins,b", Mark(session));
        Assert.Single(session.ListRevisions());
        Assert.True(session.ApplyFormat(Second(session), (CharSpan?)null, new FormatOp { Bold = false }).Success);
        Assert.Equal("ins", Mark(session));
    }

    [Fact]
    public void EF018_FormattingNoTextBeforeTheEndOrAllTheTextLeavesTheMark()
    {
        using var session = Open("<w:p><w:r><w:t>Words</w:t></w:r></w:p>", tracked: false);
        Assert.True(session.ApplyFormat(Second(session), new CharSpan(2, 0), new FormatOp { Bold = true }).Success);
        Assert.Equal("", Mark(session));
        Assert.True(session.ApplyFormat(Second(session), (CharSpan?)null, new FormatOp { Bold = true }).Success);
        Assert.Equal("", Mark(session));
        Assert.Equal("b[Words]", Runs(session).Replace("]b[", ""));
    }
}
