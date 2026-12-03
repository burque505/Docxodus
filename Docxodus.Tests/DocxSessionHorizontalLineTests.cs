using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Xunit;

namespace Docxodus.Tests;

// (dAHKxodus fork) Word's horizontal lines (a VML rectangle marked o:hr, as Insert > Horizontal Line and a pasted
// <hr> leave them) have no text, so typing cannot remove them: RemoveHorizontalLine does, as Backspace beside one.
public class DocxSessionHorizontalLineTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
    private static readonly XNamespace O = "urn:schemas-microsoft-com:office:office";

    private static XElement Line(string color) => new(W + "r", new XElement(W + "pict",
        new XElement(V + "rect", new XAttribute("style", "width:0;height:1.5pt"), new XAttribute(O + "hralign", "center"),
            new XAttribute(O + "hrstd", "t"), new XAttribute(O + "hr", "t"), new XAttribute("fillcolor", color),
            new XAttribute("stroked", "f"))));

    // A paragraph with three lines (told apart by colour), then its text; then a plain paragraph.
    private static byte[] ThreeLines()
    {
        using var stream = new MemoryStream();
        var blank = DocxSession.CreateBlankDocxBytes();
        stream.Write(blank, 0, blank.Length);
        using (var package = WordprocessingDocument.Open(stream, true))
        {
            var part = package.MainDocumentPart!;
            var document = part.GetXDocument();
            var body = document.Root!.Element(W + "body")!;
            body.Elements(W + "p").Remove();
            body.AddFirst(
                new XElement(W + "p", Line("#a0a0a0"), Line("#b0b0b0"), Line("#c0c0c0"),
                    new XElement(W + "r", new XElement(W + "t", "Parties named above."))),
                new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", "Closing paragraph."))));
            part.PutXDocument();
        }
        return stream.ToArray();
    }

    private static XElement Saved(DocxSession session)
    {
        using var stream = new MemoryStream(session.Save());
        using var package = WordprocessingDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019).Validate(package));
        return new XElement(package.MainDocumentPart!.GetXDocument().Root!);
    }

    private static string FirstParagraph(DocxSession session) =>
        session.Project().AnchorIndex.Keys.First(k => k.StartsWith("p:"));

    private static string[] Colors(XElement root, bool deleted = false) => root.Descendants(V + "rect")
        .Where(r => r.Ancestors(W + "del").Any() == deleted)
        .Select(r => (string)r.Attribute("fillcolor")!).ToArray();

    [Fact]
    public void RemoveHorizontalLine_TakesOutTheLineAtTheIndex_AsOneUndoStep()
    {
        using var session = new DocxSession(ThreeLines(), new DocxSessionSettings());
        var paragraph = FirstParagraph(session);
        Assert.True(session.RemoveHorizontalLine(paragraph, 1).Success);
        var root = Saved(session);
        Assert.Equal(new[] { "#a0a0a0", "#c0c0c0" }, Colors(root));
        Assert.Equal("Parties named above.", root.Descendants(W + "p").First().Value);
        Assert.True(session.RemoveHorizontalLine(FirstParagraph(session), 1).Success);
        Assert.True(session.RemoveHorizontalLine(FirstParagraph(session), 0).Success);
        Assert.Empty(Colors(Saved(session)));
        Assert.True(session.Undo());
        Assert.Equal(new[] { "#a0a0a0" }, Colors(Saved(session)));
    }

    [Fact]
    public void RemoveHorizontalLine_UnderTrackedChanges_IsADeletion_AndTheIndexPassesDeletedLines()
    {
        var tracked = new DocxSessionSettings { TrackedChanges = TrackedChangeMode.RenderInline, RevisionAuthor = "Reviewer" };
        using var session = new DocxSession(ThreeLines(), tracked);
        Assert.True(session.RemoveHorizontalLine(FirstParagraph(session), 2).Success);
        // (the line deleted is no longer counted: index 1 is still the second line)
        Assert.True(session.RemoveHorizontalLine(FirstParagraph(session), 1).Success);
        var root = Saved(session);
        Assert.Equal(new[] { "#a0a0a0" }, Colors(root));
        Assert.Equal(new[] { "#b0b0b0", "#c0c0c0" }, Colors(root, deleted: true));
        Assert.Equal("Reviewer", (string)root.Descendants(W + "del").First().Attribute(W + "author")!);
        Assert.True(session.RejectAllRevisions().Success);
        Assert.Equal(new[] { "#a0a0a0", "#b0b0b0", "#c0c0c0" }, Colors(Saved(session)));
    }

    [Fact]
    public void RemoveHorizontalLine_RefusesAMissingLineOrAnchor()
    {
        using var session = new DocxSession(ThreeLines(), new DocxSessionSettings());
        var before = session.Save();
        Assert.Equal(EditErrorCode.AnchorNotFound, session.RemoveHorizontalLine(FirstParagraph(session), 3).Error!.Code);
        Assert.Equal(EditErrorCode.AnchorNotFound, session.RemoveHorizontalLine(FirstParagraph(session), -1).Error!.Code);
        Assert.Equal(EditErrorCode.AnchorNotFound, session.RemoveHorizontalLine("p:nope", 0).Error!.Code);
        var closing = session.Project().AnchorIndex.Keys.Where(k => k.StartsWith("p:")).ElementAt(1);
        Assert.False(session.RemoveHorizontalLine(closing, 0).Success);
        Assert.Equal(before, session.Save());
    }
}
