using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Xunit;

namespace Docxodus.Tests;

// (dAHKxodus fork) Word's Shape Format tab on a text box: list the document's boxes, size, fit, place,
// fill, outline, inner margins and vertical alignment, and delete one.
public class DocxSessionTextBoxFormatTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly XNamespace WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

    private static (DocxSession Session, string BoxParagraph) WithBox(DocxSessionSettings? settings = null, int offset = 4)
    {
        var session = new DocxSession(DocxSession.CreateBlankDocxBytes(), settings ?? new DocxSessionSettings());
        var anchor = session.Project().AnchorIndex.Keys.First(k => k.StartsWith("p:"));
        Assert.True(session.ReplaceText(anchor, "Body text").Success);
        var result = session.InsertTextBox(anchor, offset, new TextBoxInsertOptions { Text = "Boxed" });
        Assert.True(result.Success, result.Error?.Message);
        return (session, result.Created![0].Id);
    }

    private static XElement Saved(DocxSession session)
    {
        using var stream = new MemoryStream(session.Save());
        using var package = WordprocessingDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019).Validate(package));
        return new XElement(package.MainDocumentPart!.GetXDocument().Root!);
    }

    [Fact]
    public void ListTextBoxes_ReportsAnInsertedBox()
    {
        var (session, boxParagraph) = WithBox();
        using var _ = session;
        var box = Assert.Single(session.ListTextBoxes());
        Assert.StartsWith("tbx:", box.Id);
        Assert.True(box.CanMutate, box.UnsupportedReason);
        Assert.Equal(4, box.Span.Start);
        Assert.Equal(boxParagraph, box.FirstParagraphAnchorId);
        Assert.Equal(ImagePlacement.Floating, box.Placement);
        Assert.Equal(180, box.WidthPoints);
        Assert.True(box.AutoFit);
        Assert.NotNull(box.FloatingLayout);
        Assert.Equal("FFFFFF", box.FillColor);
        Assert.Equal("000000", box.LineColor);
        Assert.Equal(0.75, box.LineWidthPoints);
        Assert.Equal(7.2, box.LeftInsetPoints, 3);
        Assert.Equal(3.6, box.TopInsetPoints, 3);
        Assert.Equal(TextBoxVerticalAnchor.Top, box.VerticalAnchor);
        Assert.False(box.HasFallback);
    }

    [Fact]
    public void SetTextBoxFormat_WritesEveryPropertyAsOneUndoStep()
    {
        var (session, _) = WithBox();
        using var __ = session;
        var box = session.ListTextBoxes()[0];
        var before = session.Save();
        var result = session.SetTextBoxFormat(box.Id, new TextBoxFormat
        {
            WidthPoints = 144, HeightPoints = 72, AutoFit = false,
            FloatingLayout = box.FloatingLayout! with
            {
                HorizontalRelativeFrom = ImageHorizontalReference.Page, HorizontalOffsetEmu = 914400,
                HorizontalAlignment = null, VerticalOffsetEmu = 12700 * 36, WrapMode = ImageWrapMode.TopAndBottom,
            },
            FillColor = "none", LineColor = "c00000", LineWidthPoints = 2,
            LeftInsetPoints = 0, TopInsetPoints = 9, RightInsetPoints = 0, BottomInsetPoints = 9,
            VerticalAnchor = TextBoxVerticalAnchor.Center,
        });
        Assert.True(result.Success, result.Error?.Message);

        var after = Assert.Single(session.ListTextBoxes());
        Assert.Equal(box.Id, after.Id);
        Assert.Equal((144.0, 72.0), (after.WidthPoints!.Value, after.HeightPoints!.Value));
        Assert.False(after.AutoFit);
        Assert.Equal(ImageHorizontalReference.Page, after.FloatingLayout!.HorizontalRelativeFrom);
        Assert.Equal(914400, after.FloatingLayout.HorizontalOffsetEmu);
        Assert.Equal(ImageWrapMode.TopAndBottom, after.FloatingLayout.WrapMode);
        Assert.Equal(("none", "C00000", 2.0), (after.FillColor, after.LineColor, after.LineWidthPoints!.Value));
        Assert.Equal((0.0, 9.0), (after.LeftInsetPoints, after.TopInsetPoints));
        Assert.Equal(TextBoxVerticalAnchor.Center, after.VerticalAnchor);

        // Valid markup, in the schema's order; the box's text is as it was.
        var root = Saved(session);
        var shape = root.Descendants(WPS + "wsp").Single();
        Assert.Equal(new[] { "xfrm", "prstGeom", "noFill", "ln" },
            shape.Element(WPS + "spPr")!.Elements().Select(e => e.Name.LocalName));
        Assert.NotNull(shape.Element(WPS + "bodyPr")!.Element(A + "noAutofit"));
        Assert.Equal("Boxed", root.Descendants(W + "txbxContent").Single().Value);

        Assert.True(session.Undo());
        Assert.Equal(before, session.Save());
    }

    [Fact]
    public void SetTextBoxFormat_DropsWordsOlderCopy_AndTheBoxStaysEditable()
    {
        var bytes = File.ReadAllBytes(Path.Combine("../../../../TestFiles/WC", "WC065-Textbox.docx"));
        using var session = new DocxSession(bytes);
        var box = Assert.Single(session.ListTextBoxes());
        Assert.True(box.HasFallback);
        Assert.True(box.CanMutate, box.UnsupportedReason);
        Assert.True(session.SetTextBoxFormat(box.Id, new TextBoxFormat { WidthPoints = 200 }).Success);
        var root = Saved(session);
        Assert.Empty(root.Descendants(MC + "Fallback"));
        Assert.False(Assert.Single(session.ListTextBoxes()).HasFallback);

        // Typing in the box reaches its one copy.
        var paragraph = session.ListTextBoxes()[0].FirstParagraphAnchorId!;
        Assert.True(session.ReplaceText(paragraph, "Changed").Success);
        Assert.Equal("Changed", Assert.Single(Saved(session).Descendants(W + "txbxContent")).Elements(W + "p").First().Value);
    }

    [Fact]
    public void SetTextBoxFormat_RefusesBadValues()
    {
        var (session, _) = WithBox();
        using var __ = session;
        var id = session.ListTextBoxes()[0].Id;
        var before = session.Save();
        Assert.False(session.SetTextBoxFormat(id, new TextBoxFormat { FillColor = "red" }).Success);
        Assert.False(session.SetTextBoxFormat(id, new TextBoxFormat { WidthPoints = 0 }).Success);
        Assert.False(session.SetTextBoxFormat(id, new TextBoxFormat { LeftInsetPoints = -1 }).Success);
        Assert.Equal(EditErrorCode.AnchorNotFound, session.SetTextBoxFormat("tbx:body:nope", new TextBoxFormat()).Error!.Code);
        Assert.Equal(before, session.Save());
    }

    [Fact]
    public void RemoveTextBox_DeletesItAndItsText()
    {
        var (session, _) = WithBox();
        using var __ = session;
        Assert.True(session.RemoveTextBox(session.ListTextBoxes()[0].Id).Success);
        var root = Saved(session);
        Assert.Empty(root.Descendants(W + "txbxContent"));
        Assert.Equal("Body text", root.Descendants(W + "p").Single().Value);
        Assert.Empty(session.ListTextBoxes());
        Assert.True(session.Undo());
        Assert.Single(session.ListTextBoxes());
    }

    [Fact]
    public void RemoveTextBox_UnderTrackedChanges_IsADeletion_UnlessItWasYourOwnInsertion()
    {
        var tracked = new DocxSessionSettings { TrackedChanges = TrackedChangeMode.RenderInline, RevisionAuthor = "Reviewer" };
        // Inserted under tracking, by the same author: removing it takes it out altogether.
        var (own, _) = WithBox(tracked, 9); // (inside the tracked typing a box is refused, as a picture is)
        using (own)
        {
            Assert.True(own.RemoveTextBox(own.ListTextBoxes()[0].Id).Success);
            Assert.Empty(Saved(own).Descendants(W + "txbxContent"));
        }
        // Already in the document: removing it is a tracked deletion that rejecting brings back.
        var (session, _) = WithBox();
        using var __ = session;
        using var reopened = new DocxSession(session.Save(), tracked);
        Assert.True(reopened.RemoveTextBox(reopened.ListTextBoxes()[0].Id).Success);
        var deleted = Saved(reopened).Descendants(MC + "AlternateContent").Single();
        Assert.Equal(W + "del", deleted.Parent!.Parent!.Name);
        Assert.True(reopened.RejectAllRevisions().Success);
        Assert.Single(Saved(reopened).Descendants(W + "txbxContent"));
    }
}
