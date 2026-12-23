using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus;
using Xunit;
using static Docxodus.Tests.DocxSessionUpdateFieldsTests;

namespace Docxodus.Tests;

/// <summary>Word's Insert Caption (<see cref="DocxSession.InsertCaption"/>), the captions a document
/// holds (<see cref="DocxSession.ListCaptions"/>), cross-reference bookmarks over part of a caption,
/// and a table of figures that <see cref="DocxSession.UpdateFields"/> fills.</summary>
public class DocxSessionCaptionsTests
{
    private static readonly XNamespace W = DocxSessionUpdateFieldsTests.W;

    private static string TableXml(string cellText) =>
        "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>"
        + $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>{P(R(cellText))}</w:tc></w:tr></w:tbl>";

    private static string Anchor(DocxSession session, string kind, int index = 0) =>
        session.Project().AnchorIndex.Values.Where(t => t.Anchor.Kind == kind && t.Anchor.Scope == "body")
            .Select(t => t.Anchor.Id).ElementAt(index);

    private static XElement Styles(DocxSession session)
    {
        using var stream = new MemoryStream(session.Save());
        using var doc = WordprocessingDocument.Open(stream, false);
        return XDocument.Parse(new StreamReader(doc.MainDocumentPart!.StyleDefinitionsPart!.GetStream()).ReadToEnd()).Root!;
    }

    private static string? StyleOf(XElement paragraph) =>
        (string?)paragraph.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val");

    private static string Caption(string label, string number, string text = "") =>
        P(R(label + " ") + Field($" SEQ {label} \\* ARABIC ", number) + (text.Length > 0 ? R(text) : ""), "Caption");

    [Fact]
    public void CP001_BelowAParagraph_InWordsCaptionStyle_OneUndo()
    {
        using var session = Open(P(R("A picture")) + P(R("After")));
        var before = Body(session).ToString();

        var result = session.InsertCaption(BodyParagraphs(session)[0], new CaptionOptions { Text = ": A cat" });

        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal(new[] { "A picture", "Figure 1: A cat", "After" }, Lines(session));
        var caption = Body(session).Elements(W + "p").ElementAt(1);
        Assert.Equal("Caption", StyleOf(caption));
        Assert.Contains(" SEQ Figure \\* ARABIC ", caption.Descendants(W + "instrText").Single().Value);
        Assert.Null(caption.Element(W + "pPr")!.Element(W + "keepNext"));
        var style = Styles(session).Elements(W + "style").Single(s => (string?)s.Attribute(W + "styleId") == "Caption");
        Assert.Equal("caption", (string?)style.Element(W + "name")!.Attribute(W + "val"));
        Assert.Single(result.Created);

        Assert.True(session.Undo());
        Assert.Equal(before, Body(session).ToString());
    }

    [Fact]
    public void CP002_ATable_TakesItsCaptionAbove_KeptWithIt()
    {
        using var session = Open(P(R("Intro")) + TableXml("Cell"));

        Assert.True(session.InsertCaption(Anchor(session, "tbl"), new CaptionOptions { Label = "Table" }).Success);

        var blocks = Body(session).Elements().Where(e => e.Name != W + "sectPr").ToList();
        Assert.Equal(W + "p", blocks[1].Name);
        Assert.Equal("Table 1", Text(blocks[1]));
        Assert.NotNull(blocks[1].Element(W + "pPr")!.Element(W + "keepNext"));
        Assert.Equal(W + "tbl", blocks[2].Name);
    }

    [Fact]
    public void CP003_ACaptionBeforeOthers_NumbersThemAgain()
    {
        using var session = Open(P(R("Picture")) + Caption("Figure", "1", ": Old") + Caption("Table", "1"));

        Assert.True(session.InsertCaption(BodyParagraphs(session)[0], new CaptionOptions { Position = CaptionPosition.Above }).Success);

        Assert.Equal(new[] { "Figure 1", "Picture", "Figure 2: Old", "Table 1" }, Lines(session));
    }

    [Fact]
    public void CP004_ExcludedLabel_NumberFormat_AndALabelWithSpaces()
    {
        using var session = Open(P(R("One")) + P(R("Two")));
        var ps = BodyParagraphs(session);

        Assert.True(session.InsertCaption(ps[0], new CaptionOptions { Label = "My Plate", NumberFormat = "ROMAN" }).Success);
        Assert.True(session.InsertCaption(ps[1], new CaptionOptions { Label = "My Plate", NumberFormat = "ROMAN", ExcludeLabel = true, Text = ". Two" }).Success);

        Assert.Equal(new[] { "One", "My Plate I", "Two", "II. Two" }, Lines(session));
        Assert.All(Body(session).Descendants(W + "instrText"), i => Assert.Contains("SEQ My_Plate \\* ROMAN", i.Value));
    }

    [Theory]
    [InlineData("Fig\"ure", "ARABIC")]
    [InlineData("  ", "ARABIC")]
    [InlineData("Figure", "Ordinal")]
    public void CP005_ABadLabelOrFormat_IsRefused(string label, string format)
    {
        using var session = Open(P(R("One")));
        var before = Body(session).ToString();

        var result = session.InsertCaption(BodyParagraphs(session)[0], new CaptionOptions { Label = label, NumberFormat = format });

        Assert.False(result.Success);
        Assert.Equal(EditErrorCode.InvalidReferenceField, result.Error!.Code);
        Assert.Equal(before, Body(session).ToString());
    }

    [Fact]
    public void CP006_TheDocumentsOwnCaptionStyle_FoundByItsName()
    {
        using var session = Open(P(R("One")),
            "<w:style w:type=\"paragraph\" w:styleId=\"Beschriftung\"><w:name w:val=\"caption\"/></w:style>");

        Assert.True(session.InsertCaption(BodyParagraphs(session)[0]).Success);

        Assert.Equal("Beschriftung", StyleOf(Body(session).Elements(W + "p").ElementAt(1)));
        Assert.DoesNotContain(Styles(session).Elements(W + "style"), s => (string?)s.Attribute(W + "styleId") == "Caption");
    }

    [Fact]
    public void CP007_BelowTheParagraphThatEndsASection_TheSectionEndsAfterTheCaption()
    {
        using var session = Open(P(R("Picture"), null, "<w:sectPr/>") + P(R("Next section")));

        Assert.True(session.InsertCaption(BodyParagraphs(session)[0]).Success);

        var ps = Body(session).Elements(W + "p").ToList();
        Assert.Null(ps[0].Element(W + "pPr")?.Element(W + "sectPr"));
        Assert.NotNull(ps[1].Element(W + "pPr")!.Element(W + "sectPr"));
        Assert.Equal("Figure 1", Text(ps[1]));
    }

    [Fact]
    public void CP008_ListCaptions_GivesLabelNumberAndText_NotATablesEntries()
    {
        using var session = Open(Caption("Figure", "1", ": A cat") + P(R("Body")) + Caption("Table", "4", " Prices"));
        Assert.True(session.InsertTableOfFigures(BodyParagraphs(session)[0], Position.Before).Success);
        Assert.True(session.UpdateFields().Success);

        var captions = session.ListCaptions();

        Assert.Equal(new[] { ("Figure", "1", "Figure 1: A cat"), ("Table", "1", "Table 1 Prices") },
            captions.Select(c => (c.Label, c.Number, c.Text)).ToArray());
    }

    [Fact]
    public void CP009_ReferenceBookmarks_OverLabelAndNumber_OrTheTextAlone_Reused()
    {
        using var session = Open(Caption("Figure", "1", ": A cat"));
        var caption = BodyParagraphs(session)[0];

        var number = session.AddReferenceBookmark(caption, ReferenceTargetPart.LabelAndNumber);
        var text = session.AddReferenceBookmark(caption, ReferenceTargetPart.CaptionText);
        var whole = session.AddReferenceBookmark(caption, ReferenceTargetPart.Paragraph);

        Assert.True(number.Success, number.Error?.Message); Assert.True(text.Success, text.Error?.Message); Assert.True(whole.Success, whole.Error?.Message);
        var bookmarks = session.ListBookmarks().ToDictionary(b => b.Name, b => b.Text);
        Assert.Equal("Figure 1", bookmarks[number.BookmarkName!]);
        Assert.Equal("A cat", bookmarks[text.BookmarkName!]);
        Assert.Equal("Figure 1: A cat", bookmarks[whole.BookmarkName!]);
        Assert.Equal(number.BookmarkName, session.AddReferenceBookmark(caption, ReferenceTargetPart.LabelAndNumber).BookmarkName);
        Assert.Equal(text.BookmarkName, session.AddReferenceBookmark(caption, ReferenceTargetPart.CaptionText).BookmarkName);
        // (the label-and-number bookmark holds the whole field)
        var body = Body(session);
        var end = body.Descendants(W + "bookmarkEnd").Single(e => (string?)e.Attribute(W + "id") ==
            (string?)body.Descendants(W + "bookmarkStart").Single(s => (string?)s.Attribute(W + "name") == number.BookmarkName).Attribute(W + "id"));
        Assert.Equal("end", (string?)((XElement)end.PreviousNode!).Element(W + "fldChar")?.Attribute(W + "fldCharType"));
    }

    private static string Request(string number, string text) =>
        P(R("INTERROGATORY NO. ") + Field(" SEQ Interrogatory ", number) + R(": " + text));

    [Fact]
    public void CP009b_ANumberBookmark_HoldsTheSeqFieldAlone_AndAReferenceFollowsTheNumber()
    {
        using var session = Open(Request("1", "Name.") + Request("2", "Address.") + P(R("See ")));
        var second = BodyParagraphs(session)[1];

        var number = session.AddReferenceBookmark(second, ReferenceTargetPart.Number);

        Assert.True(number.Success, number.Error?.Message);
        Assert.Equal("2", session.ListBookmarks().Single(b => b.Name == number.BookmarkName).Text);
        Assert.Equal(number.BookmarkName, session.AddReferenceBookmark(second, ReferenceTargetPart.Number).BookmarkName);
        var body = Body(session);
        var start = body.Descendants(W + "bookmarkStart").Single(s => (string?)s.Attribute(W + "name") == number.BookmarkName);
        var end = body.Descendants(W + "bookmarkEnd").Single(e => (string?)e.Attribute(W + "id") == (string?)start.Attribute(W + "id"));
        Assert.Equal("begin", (string?)((XElement)start.NextNode!).Element(W + "fldChar")?.Attribute(W + "fldCharType"));
        Assert.Equal("end", (string?)((XElement)end.PreviousNode!).Element(W + "fldChar")?.Attribute(W + "fldCharType"));

        Assert.True(session.InsertCrossReference(BodyParagraphs(session)[2], 4, number.BookmarkName!,
            new CrossReferenceOptions { Hyperlink = true }).Success);
        Assert.Equal("See 2", Lines(session)[2]);

        // A request put in before it: the numbers and the reference follow.
        Assert.True(session.SetFieldCode(BodyParagraphs(session)[0], 18, "SEQ Interrogatory \\r 5").Success);
        Assert.True(session.UpdateFields().Success);
        Assert.Equal(new[] { "INTERROGATORY NO. 5: Name.", "INTERROGATORY NO. 6: Address.", "See 6" }, Lines(session));

        // The bookmarked field's own code changed: the bookmark still holds it.
        Assert.True(session.SetFieldCode(BodyParagraphs(session)[1], 18, "SEQ Interrogatory \\r 9").Success);
        Assert.True(session.UpdateFields().Success);
        Assert.Equal("See 9", Lines(session)[2]);
        Assert.Equal("9", session.ListBookmarks().Single(b => b.Name == number.BookmarkName).Text);
    }

    [Fact]
    public void CP009e_ARequestDeleted_ItsReferencesSayTheirSourceIsGone_AsWords()
    {
        using var session = Open(Request("1", "Name.") + Request("2", "Address.") + P(R("Other.")) + P(R("See ")) + P(R("Also ")));
        var ps = BodyParagraphs(session);
        var first = session.AddReferenceBookmark(ps[0], ReferenceTargetPart.Number);
        var second = session.AddReferenceBookmark(ps[1], ReferenceTargetPart.Number);
        Assert.True(session.InsertCrossReference(BodyParagraphs(session)[3], 4, second.BookmarkName!, new CrossReferenceOptions { Hyperlink = true }).Success);
        Assert.True(session.InsertCrossReference(BodyParagraphs(session)[4], 5, first.BookmarkName!).Success);

        // The second request deleted as the editor deletes a paragraph: its text, then the paragraph joined to the next
        // (the bookmark's markers are kept, with nothing between them).
        Assert.True(session.ReplaceTextAtSpan(BodyParagraphs(session)[1], 0, Lines(session)[1].Length, "").Success);
        Assert.True(session.MergeParagraphs(BodyParagraphs(session)[1], BodyParagraphs(session)[2]).Success);
        session.RepairFields(BodyParagraphs(session)[1]);
        Assert.Equal("Other.", Lines(session)[1].Trim());
        Assert.Contains(session.ListBookmarks(), b => b.Name == second.BookmarkName);

        Assert.True(session.UpdateFields().Success);

        Assert.Equal(new[] { "See Error! Reference source not found.", "Also 1" }, Lines(session)[2..]);
        Assert.DoesNotContain(session.ListBookmarks(), b => b.Name == second.BookmarkName);
        Assert.Contains(session.ListBookmarks(), b => b.Name == first.BookmarkName);
        // One undo step takes it back, the bookmark too.
        Assert.True(session.Undo());
        Assert.Equal("See 2", Lines(session)[2]);
        Assert.Contains(session.ListBookmarks(), b => b.Name == second.BookmarkName);
    }

    [Fact]
    public void CP009c_SetFieldCode_KeepsTheResult_OneUndo_NoneForTheSameCode()
    {
        using var session = Open(Request("1", "Name."));
        var first = BodyParagraphs(session)[0];
        var before = Body(session).ToString();

        var same = session.SetFieldCode(first, 18, "  SEQ   Interrogatory ");
        Assert.True(same.Success, same.Error?.Message);
        Assert.False(session.Undo());

        var none = session.SetFieldCode(first, 3, "SEQ Interrogatory");
        Assert.False(none.Success);
        Assert.Equal(EditErrorCode.OffsetOutOfRange, none.Error!.Code);

        Assert.True(session.SetFieldCode(first, 18, "SEQ Interrogatory \\r 26 \\* ARABIC").Success);
        Assert.Equal("INTERROGATORY NO. 1: Name.", Lines(session)[0]);
        Assert.Equal("SEQ Interrogatory \\r 26 \\* ARABIC", string.Concat(Body(session).Descendants(W + "instrText").Select(i => i.Value)).Trim());
        Assert.True(session.Undo());
        Assert.Equal(before, Body(session).ToString());

        // A code with a nested field.
        Assert.True(session.SetFieldCode(first, 18, "SEQ Interrogatory \\r { = 2 + 3 }").Success);
        Assert.Equal(2, Body(session).Descendants(W + "fldChar").Count(c => (string?)c.Attribute(W + "fldCharType") == "begin"));
        Assert.Equal("INTERROGATORY NO. 1: Name.", Lines(session)[0]);
    }

    [Fact]
    public void CP009d_SetFieldCode_OnASimpleField()
    {
        using var session = Open(P(R("No. ") + "<w:fldSimple w:instr=\" SEQ Item \"><w:r><w:t>1</w:t></w:r></w:fldSimple>"));
        var paragraph = BodyParagraphs(session)[0];

        Assert.True(session.SetFieldCode(paragraph, 4, "SEQ Item \\r 3").Success);
        Assert.Equal(" SEQ Item \\r 3 ", (string?)Body(session).Descendants(W + "fldSimple").Single().Attribute(W + "instr"));
        Assert.True(session.UpdateFields().Success);
        Assert.Equal("No. 3", Lines(session)[0]);
        var nested = session.SetFieldCode(BodyParagraphs(session)[0], 4, "SEQ Item \\r { = 1 }");
        Assert.False(nested.Success);
        Assert.Equal(EditErrorCode.InvalidFieldCode, nested.Error!.Code);
    }

    [Fact]
    public void CP010_ANotACaptionParagraph_HasNoLabelAndNumber()
    {
        using var session = Open(P(R("Plain")));

        var result = session.AddReferenceBookmark(BodyParagraphs(session)[0], ReferenceTargetPart.LabelAndNumber);

        Assert.False(result.Success);
        Assert.Equal(EditErrorCode.AnchorWrongKind, result.Error!.Code);
    }

    [Fact]
    public void CP011_ATableOfFigures_IsFilledWithTheLabelsCaptions_AndLinked()
    {
        using var session = Open(P(R("Intro"), "Heading1") + Caption("Figure", "9", ": A cat") + Caption("Table", "1")
            + Caption("figure", "9", ": A dog"));
        var captions = session.ListCaptions();
        Assert.True(session.InsertTableOfFigures(BodyParagraphs(session)[0], Position.Before,
            new TableOfFiguresOptions { CaptionLabel = "Figure", Hyperlinks = true }).Success);

        var result = session.UpdateFields(new UpdateFieldsOptions
        {
            Pages = new Dictionary<string, string> { [captions[0].AnchorId] = "2", [captions[2].AnchorId] = "3" },
        });

        Assert.True(result.Success, result.Error?.Message);
        var lines = Lines(session);
        Assert.Equal(new[] { "Figure 1: A cat\t2", "figure 2: A dog\t3", "Intro", "Figure 1: A cat", "Table 1", "figure 2: A dog" }, lines);
        var entries = Body(session).Elements(W + "p").Take(2).ToList();
        Assert.All(entries, e => Assert.Equal("TableofFigures", StyleOf(e)));
        Assert.All(entries, e => Assert.NotNull(e.Element(W + "hyperlink")));
        Assert.Contains(Styles(session).Elements(W + "style"),
            s => (string?)s.Element(W + "name")?.Attribute(W + "val") == "table of figures");

        // Updated again, nothing changes: no undo step.
        Assert.True(session.UpdateFields(new UpdateFieldsOptions
        {
            Pages = new Dictionary<string, string> { [captions[0].AnchorId] = "2", [captions[2].AnchorId] = "3" },
        }).Success);
        Assert.Equal(lines, Lines(session));
    }

    [Fact]
    public void CP012_WithoutLabelAndNumber_AndWithNoCaptions()
    {
        using var session = Open(Contents(" TOC \\h \\z \\a \"Figure\" ") + Caption("Figure", "1", ": A cat")
            + Contents(" TOC \\h \\z \\c \"Plate\" "));

        Assert.True(session.UpdateFields().Success);

        Assert.Equal(new[] { "A cat\t1", "Figure 1: A cat", "No table of figures entries found." }, Lines(session));
    }

    [Fact]
    public void CP013_InsertedWithoutLabelAndNumber_ListsTheTextAlone()
    {
        using var session = Open(P(R("Intro")) + Caption("Figure", "1", ": A cat"));
        Assert.True(session.InsertTableOfFigures(BodyParagraphs(session)[0], Position.Before,
            new TableOfFiguresOptions { IncludeLabelAndNumber = false, Hyperlinks = false }).Success);

        Assert.True(session.UpdateFields(new UpdateFieldsOptions { TablesOfContentsOnly = true }).Success);

        Assert.Equal("A cat", Lines(session)[0].Split('\t')[0]);
    }

    [Fact]
    public void CP014_DeletingACaptionsText_TakesItsNumberFieldToo()
    {
        using var session = Open(P(R("Intro")) + Caption("Figure", "1", ": A cat") + Caption("Figure", "2", ": A dog"));
        var first = session.ListCaptions()[0].AnchorId;

        var result = session.ReplaceTextAtSpan(first, 0, "Figure 1: A cat".Length, "");

        Assert.True(result.Success, result.Error?.Message);
        var paragraph = Body(session).Elements(W + "p").ElementAt(1);
        Assert.Equal("", Text(paragraph));
        Assert.Empty(paragraph.Descendants(W + "instrText"));
        Assert.Empty(paragraph.Descendants(W + "fldChar"));
        Assert.Single(session.ListCaptions());
    }

    // A number field whose begin character shares its run with the text before it goes alone: that text stays.
    [Fact]
    public void CP014b_DeletingANumberWhoseBeginSharesARun_KeepsTheTextBefore()
    {
        using var session = Open(P(R("Intro")) + P("<w:r><w:t xml:space=\"preserve\">Figure </w:t><w:fldChar w:fldCharType=\"begin\"/></w:r>"
            + "<w:r><w:instrText xml:space=\"preserve\"> SEQ Figure \\* ARABIC </w:instrText></w:r>"
            + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" + R("1") + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"
            + R(": A cat"), "Caption"));
        var anchor = session.ListCaptions()[0].AnchorId;

        var result = session.ReplaceTextAtSpan(anchor, "Figure ".Length, 1, "");

        Assert.True(result.Success, result.Error?.Message);
        var paragraph = Body(session).Elements(W + "p").ElementAt(1);
        Assert.Equal("Figure : A cat", Text(paragraph));
        Assert.Empty(paragraph.Descendants(W + "instrText"));
        Assert.Empty(paragraph.Descendants(W + "fldChar"));
    }

    [Fact]
    public void CP015_UpdateTable_NumbersTheCaptionsAgain_WithOrWithoutATableOfFigures()
    {
        using var session = Open(Caption("Figure", "7", ": A cat") + P(R("Body")) + Caption("Figure", "3", ": A dog"));

        Assert.True(session.UpdateFields(new UpdateFieldsOptions { TablesOfContentsOnly = true }).Success);

        Assert.Equal(new[] { "Figure 1: A cat", "Body", "Figure 2: A dog" }, Lines(session));
    }

    private static string Contents(string instr) =>
        P(Start(instr) + R("old entry") + Char("end"), "TableofFigures");
}
