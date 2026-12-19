#nullable enable

using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus;
using Xunit;

/// <summary>
/// A header or footer the session writes names Word's Header or Footer style; a document without that style (a new one
/// has only Normal) gets Word's definition, with a centre and a right tab stop at the text's middle and right edge, so
/// "text, tab, tab, page number" puts the number at the right margin. A document's own definition is left as it is.
/// </summary>
public class DocxSessionHeaderFooterStyleTests
{
    static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    static XElement? Style(byte[] docx, string id)
    {
        using var doc = WordprocessingDocument.Open(new MemoryStream(docx), false);
        using var stream = doc.MainDocumentPart!.StyleDefinitionsPart!.GetStream();
        return XDocument.Load(stream).Root!.Elements(W + "style").FirstOrDefault(s => (string?)s.Attribute(W + "styleId") == id);
    }

    static string Tabs(XElement style) => string.Join(" ", style.Element(W + "pPr")!.Element(W + "tabs")!.Elements(W + "tab")
        .Select(t => $"{(string?)t.Attribute(W + "val")}@{(string?)t.Attribute(W + "pos")}"));

    static string BodyAnchor(DocxSession session) =>
        session.Project().AnchorIndex.Values.First(v => v.Anchor.Scope == "body" && v.Anchor.Kind == "p").Anchor.Id;

    [Fact]
    public void HF_STYLE01_ANewDocumentsFooterGetsWordsFooterStyleWithCentreAndRightTabs()
    {
        using var session = new DocxSession(DocxSession.CreateBlankDocxBytes());
        Assert.Null(Style(session.Save(), "Footer"));
        Assert.True(session.SetFooterText(BodyAnchor(session), HeaderFooterKind.Default, "Made-up case").Success);
        var footer = Style(session.Save(), "Footer");
        Assert.NotNull(footer);
        // (a Letter page with 1-inch margins: 6.5 inches of text)
        Assert.Equal("center@4680 right@9360", Tabs(footer!));
        Assert.Equal("Normal", (string?)footer!.Element(W + "basedOn")?.Attribute(W + "val"));
        Assert.Equal("0", (string?)footer.Element(W + "pPr")!.Element(W + "spacing")?.Attribute(W + "after"));
        Assert.Null(Style(session.Save(), "Header"));

        Assert.True(session.SetHeaderText(BodyAnchor(session), HeaderFooterKind.Default, "Made-up head").Success);
        Assert.Equal("center@4680 right@9360", Tabs(Style(session.Save(), "Header")!));
    }

    [Fact]
    public void HF_STYLE02_UndoTakesTheMadeStyleBackWithTheFooter()
    {
        using var session = new DocxSession(DocxSession.CreateBlankDocxBytes());
        Assert.True(session.SetFooterText(BodyAnchor(session), HeaderFooterKind.Default, "Made-up case").Success);
        Assert.True(session.Undo());
        Assert.Null(Style(session.Save(), "Footer"));
    }

    [Fact]
    public void HF_STYLE03_ADocumentsOwnFooterStyleIsLeftAsItIs()
    {
        using var first = new DocxSession(DocxSession.CreateBlankDocxBytes());
        Assert.True(first.SetFooterText(BodyAnchor(first), HeaderFooterKind.Default, "One").Success);
        // the document's own Footer style: one right tab at 5 inches
        var bytes = first.Save();
        using (var stream = new MemoryStream())
        {
            stream.Write(bytes);
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var part = doc.MainDocumentPart!.StyleDefinitionsPart!;
                XDocument x;
                using (var read = part.GetStream()) x = XDocument.Load(read);
                var tabs = x.Root!.Elements(W + "style").First(s => (string?)s.Attribute(W + "styleId") == "Footer").Element(W + "pPr")!.Element(W + "tabs")!;
                tabs.ReplaceNodes(new XElement(W + "tab", new XAttribute(W + "val", "right"), new XAttribute(W + "pos", "7200")));
                using var write = part.GetStream(FileMode.Create);
                x.Save(write);
            }
            bytes = stream.ToArray();
        }
        using var session = new DocxSession(bytes);
        Assert.True(session.SetFooterText(BodyAnchor(session), HeaderFooterKind.Default, "Two").Success);
        Assert.Equal("right@7200", Tabs(Style(session.Save(), "Footer")!));
    }

    [Fact]
    public void HF_STYLE04_TheStopsFollowTheDocumentsTextWidth()
    {
        // an A4 page (11906 twips) with 1-inch margins: 9026 twips of text
        using var first = new DocxSession(DocxSession.CreateBlankDocxBytes());
        var bytes = first.Save();
        using (var stream = new MemoryStream())
        {
            stream.Write(bytes);
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var main = doc.MainDocumentPart!;
                XDocument x;
                using (var read = main.GetStream()) x = XDocument.Load(read);
                x.Root!.Element(W + "body")!.Element(W + "sectPr")!.Element(W + "pgSz")!.SetAttributeValue(W + "w", "11906");
                using var write = main.GetStream(FileMode.Create);
                x.Save(write);
            }
            bytes = stream.ToArray();
        }
        using var session = new DocxSession(bytes);
        Assert.True(session.SetFooterText(BodyAnchor(session), HeaderFooterKind.Default, "A4").Success);
        Assert.Equal("center@4513 right@9026", Tabs(Style(session.Save(), "Footer")!));
    }
}
