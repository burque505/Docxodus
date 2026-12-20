#nullable enable

using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// A format applied over a field's whole shown result goes to the whole field, as Word formats a selected field: its
/// begin, code, separator and end runs too. They hold no text, so a span never reached them, and Word formats an updated
/// result from the code's run: a page number made smaller came back at its old size when Word updated it (F9, printing).
/// A span over part of the result, or beside the field, leaves those runs alone.
/// </summary>
public class DocxSessionFieldFormatTests
{
    private static string R(string inner) => $"<w:r>{inner}</w:r>";

    /// <summary>"Page", a tab, then a PAGE field showing <paramref name="shown"/>, in one paragraph.</summary>
    private static string PageParagraph(string shown) =>
        "<w:p>" + R("<w:t>Page</w:t>") + R("<w:tab/>")
        + R("<w:fldChar w:fldCharType=\"begin\"/>") + R("<w:instrText xml:space=\"preserve\"> PAGE </w:instrText>")
        + R("<w:fldChar w:fldCharType=\"separate\"/>") + R($"<w:t>{shown}</w:t>") + R("<w:fldChar w:fldCharType=\"end\"/>")
        + "</w:p>";

    /// <summary>Each run's content and its size in half-points ("" when none), in order.</summary>
    private static string[] Sizes(DocxSession session)
    {
        using var doc = WordprocessingDocument.Open(new MemoryStream(session.Save()), false);
        var body = doc.MainDocumentPart!.GetXDocument().Root!.Element(W.body)!;
        return body.Descendants(W.r).Select(r =>
        {
            var what = r.Elements().Where(e => e.Name != W.rPr).Select(e =>
                e.Name == W.fldChar ? (string)e.Attribute(W.fldCharType)! : e.Name == W.t ? e.Value : e.Name.LocalName).First();
            return $"{what}:{(string?)r.Element(W.rPr)?.Element(W.sz)?.Attribute(W.val) ?? ""}";
        }).ToArray();
    }

    private static string Paragraph(DocxSession session) =>
        session.Project().AnchorIndex.Values.Select(v => v.Anchor).First(a => a.Kind is "p" or "h").Id;

    [Fact]
    public void FF001_SizingAPageNumbersWholeResultSizesItsCodeAndEndRunsToo()
    {
        using var session = new DocxSession(Build(PageParagraph("7")));
        // "Page" (4) and the tab (1): the result "7" is the sixth character
        Assert.True(session.ApplyFormat(Paragraph(session), new CharSpan(5, 1), new FormatOp { FontSizePts = 9 }).Success);
        Assert.Equal(new[] { "Page:", "tab:", "begin:18", "instrText:18", "separate:18", "7:18", "end:18" }, Sizes(session));
    }

    [Fact]
    public void FF002_PartOfTheResultSizesThatTextAlone()
    {
        using var session = new DocxSession(Build(PageParagraph("12")));
        Assert.True(session.ApplyFormat(Paragraph(session), new CharSpan(5, 1), new FormatOp { FontSizePts = 9 }).Success);
        var sizes = Sizes(session);
        Assert.Contains("1:18", sizes);
        Assert.Contains("2:", sizes);
        Assert.Contains("begin:", sizes);
        Assert.Contains("instrText:", sizes);
        Assert.Contains("end:", sizes);
    }

    [Fact]
    public void FF003_TextBesideTheFieldLeavesTheFieldAlone()
    {
        using var session = new DocxSession(Build(PageParagraph("7")));
        Assert.True(session.ApplyFormat(Paragraph(session), new CharSpan(0, 5), new FormatOp { FontSizePts = 9 }).Success);
        Assert.Equal(new[] { "Page:18", "tab:18", "begin:", "instrText:", "separate:", "7:", "end:" }, Sizes(session));
    }

    [Fact]
    public void FF004_TheWholeParagraphSizesTheFieldWhole()
    {
        using var session = new DocxSession(Build(PageParagraph("7")));
        Assert.True(session.ApplyFormat(Paragraph(session), null, new FormatOp { FontSizePts = 9 }).Success);
        Assert.All(Sizes(session), s => Assert.EndsWith(":18", s));
    }

    [Fact]
    public void FF005_UndoTakesTheFieldsSizeBackWhole()
    {
        using var session = new DocxSession(Build(PageParagraph("7")));
        Assert.True(session.ApplyFormat(Paragraph(session), new CharSpan(5, 1), new FormatOp { FontSizePts = 9 }).Success);
        Assert.True(session.Undo());
        Assert.All(Sizes(session), s => Assert.EndsWith(":", s));
    }

    [Fact]
    public void FF006_AnInsertedFieldTakesTheSizeOfTheTextBeforeIt()
    {
        using var session = new DocxSession(Build("<w:p>" + R("<w:rPr><w:sz w:val=\"16\"/></w:rPr><w:t>NDA</w:t>") + "</w:p>"));
        Assert.True(session.InsertField(Paragraph(session), 3, "PAGE", "1").Success);
        Assert.Equal(new[] { "NDA:16", "begin:16", "instrText:16", "separate:16", "1:16", "end:16" }, Sizes(session));
    }

    [Fact]
    public void FF007_AtTheParagraphsStartItTakesTheSizeOfTheTextAfterIt()
    {
        using var session = new DocxSession(Build("<w:p>" + R("<w:rPr><w:sz w:val=\"16\"/></w:rPr><w:t>NDA</w:t>") + "</w:p>"));
        Assert.True(session.InsertField(Paragraph(session), 0, "PAGE", "1").Success);
        Assert.All(Sizes(session), s => Assert.EndsWith(":16", s));
    }

    private static byte[] Build(string bodyXml)
    {
        var xml = $"<w:document xmlns:w=\"{W.w.NamespaceName}\"><w:body>{bodyXml}"
            + "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr></w:body></w:document>";
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.PutXDocument(XDocument.Parse(xml));
            main.AddNewPart<StyleDefinitionsPart>().PutXDocument(new XDocument(new XElement(W.styles)));
            main.AddNewPart<DocumentSettingsPart>().PutXDocument(new XDocument(new XElement(W.settings)));
        }
        return stream.ToArray();
    }
}
