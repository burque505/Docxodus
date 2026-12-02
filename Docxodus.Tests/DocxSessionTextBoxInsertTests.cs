using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Xunit;

namespace Docxodus.Tests;

// (dAHKxodus fork) Word's Insert > Text Box: a floating DrawingML text box at the caret, written as Word
// writes one, whose paragraphs are editable at once.
public class DocxSessionTextBoxInsertTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly XNamespace WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

    private static (DocxSession Session, string Anchor) Blank(DocxSessionSettings? settings = null)
    {
        var session = new DocxSession(DocxSession.CreateBlankDocxBytes(), settings ?? new DocxSessionSettings());
        var anchor = session.Project().AnchorIndex.Keys.First(k => k.StartsWith("p:"));
        Assert.True(session.ReplaceText(anchor, "Body text").Success);
        return (session, anchor);
    }

    private static XElement Saved(DocxSession session)
    {
        using var stream = new MemoryStream(session.Save());
        using var package = WordprocessingDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019).Validate(package));
        return new XElement(package.MainDocumentPart!.GetXDocument().Root!);
    }

    [Fact]
    public void InsertTextBox_WritesWordsTextBoxAndItsParagraphIsEditable()
    {
        var (session, anchor) = Blank();
        using var _ = session;
        var result = session.InsertTextBox(anchor, 4);
        Assert.True(result.Success, result.Error?.Message);
        var created = Assert.Single(result.Created!);
        Assert.Equal(anchor, Assert.Single(result.Modified!).Id);

        var root = Saved(session);
        var choice = Assert.Single(root.Descendants(MC + "Choice"));
        Assert.Equal("wps", (string?)choice.Attribute("Requires"));
        Assert.Equal(WPS, choice.GetNamespaceOfPrefix("wps"));
        var anchorElement = Assert.Single(choice.Descendants(WP + "anchor"));
        Assert.NotNull(anchorElement.Element(WP + "wrapSquare"));
        Assert.StartsWith("Text Box ", (string?)anchorElement.Element(WP + "docPr")!.Attribute("name"));
        Assert.Equal("1", (string?)choice.Descendants(WPS + "cNvSpPr").Single().Attribute("txBox"));
        // The anchoring paragraph's text is as it was, the box between "Body" and " text".
        var host = root.Descendants(W + "p").First(p => !p.Ancestors(W + "txbxContent").Any());
        Assert.Equal("Body text", string.Concat(host.Elements(W + "r").Elements(W + "t").Select(t => t.Value)));
        Assert.Equal("Body", host.Elements(W + "r").First().Value);

        // The created paragraph is the box's: text typed there lands in the box.
        var typed = session.ReplaceText(created.Id, "In the box");
        Assert.True(typed.Success, typed.Error?.Message);
        Assert.Equal("In the box", Assert.Single(Saved(session).Descendants(W + "txbxContent")).Value);

        // One undo step each: the typing, then the box.
        Assert.True(session.Undo());
        Assert.True(session.Undo());
        Assert.Empty(Saved(session).Descendants(W + "txbxContent"));
    }

    [Fact]
    public void InsertTextBox_TextBecomesItsParagraphs_AndTheBoxRenders()
    {
        var (session, anchor) = Blank();
        using var _ = session;
        var result = session.InsertTextBox(anchor, 0, new TextBoxInsertOptions { Text = "First\nSecond", WidthPoints = 144 });
        Assert.True(result.Success, result.Error?.Message);
        var box = Assert.Single(Saved(session).Descendants(W + "txbxContent"));
        Assert.Equal(new[] { "First", "Second" }, box.Elements(W + "p").Select(p => p.Value));
        Assert.Equal("1828800", (string?)Saved(session).Descendants(WP + "extent").Single().Attribute("cx"));
        var html = Docxodus.Internal.HtmlConversionOps.ConvertToHtml(session.Save(),
            new Docxodus.Internal.HtmlConversionOptions { FabricateCssClasses = false });
        Assert.Contains("data-docx-textbox", html);
        Assert.Contains("Second", html);
    }

    [Fact]
    public void InsertTextBox_UnderTrackedChanges_IsAnInsertion()
    {
        var (session, anchor) = Blank(new DocxSessionSettings
        {
            TrackedChanges = TrackedChangeMode.RenderInline, RevisionAuthor = "Reviewer",
        });
        using var _ = session;
        Assert.True(session.InsertTextBox(anchor, 9).Success);
        // (the body's text was typed under tracking too: an insertion of its own)
        var box = Assert.Single(Saved(session).Descendants(MC + "AlternateContent"));
        Assert.Equal(W + "ins", box.Parent!.Parent!.Name);
        Assert.True(session.RejectAllRevisions().Success);
        Assert.Empty(Saved(session).Descendants(W + "txbxContent"));
    }

    [Fact]
    public void InsertTextBox_IsRefusedInsideATextBox()
    {
        var (session, anchor) = Blank();
        using var _ = session;
        var created = Assert.Single(session.InsertTextBox(anchor, 0).Created!);
        var nested = session.InsertTextBox(created.Id, 0);
        Assert.False(nested.Success);
        Assert.Equal(EditErrorCode.UnsupportedInlineBoundary, nested.Error!.Code);
        Assert.Single(Saved(session).Descendants(W + "txbxContent"));
    }

    [Fact]
    public void InsertTextBox_RejectsBadSizes()
    {
        var (session, anchor) = Blank();
        using var _ = session;
        var before = session.Save();
        Assert.False(session.InsertTextBox(anchor, 0, new TextBoxInsertOptions { WidthPoints = 0 }).Success);
        Assert.Equal(before, session.Save());
    }
}
