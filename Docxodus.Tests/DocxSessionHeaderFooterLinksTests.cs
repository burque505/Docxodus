using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Docxodus;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Word's "Link to Previous" on <see cref="DocxSession"/>: SetHeaderFooterLinked and what SectionInfo says of it. The
/// expected stories are what Word 2024 shows after the same steps (2026-12-28). Test IDs use the HL0xx range.
/// </summary>
public class DocxSessionHeaderFooterLinksTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string Pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

    /// <summary>Three sections (One, Two, Three); the first has the footer "Loan Agreement" with a bookmark, a link and a
    /// picture, and the other two show it.</summary>
    private static byte[] Build(string firstSection = "", string secondSection = "")
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var footer = main.AddNewPart<FooterPart>("rFooter");
            var image = footer.AddNewPart<ImagePart>("image/png", "rImage");
            using (var bytes = new MemoryStream(Convert.FromBase64String(Pixel))) image.FeedData(bytes);
            footer.AddHyperlinkRelationship(new Uri("https://example.com/"), true, "rLink");
            Write(footer, $"""
                <w:ftr xmlns:w="{W}" xmlns:r="{R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <w:p><w:bookmarkStart w:id="7" w:name="Mark"/><w:r><w:t xml:space="preserve">Loan Agreement</w:t></w:r><w:bookmarkEnd w:id="7"/>
                <w:hyperlink r:id="rLink"><w:r><w:t>site</w:t></w:r></w:hyperlink>
                <w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="9525" cy="9525"/><wp:docPr id="3" name="Logo"/>
                <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Logo"/><pic:cNvPicPr/></pic:nvPicPr>
                <pic:blipFill><a:blip r:embed="rImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
                <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:ftr>
                """);
            Write(main, $"""
                <w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>
                <w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rFooter"/>{firstSection}</w:sectPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p>
                <w:p><w:pPr><w:sectPr>{secondSection}</w:sectPr></w:pPr><w:r><w:t>Two</w:t></w:r></w:p>
                <w:p><w:r><w:t>Three</w:t></w:r></w:p><w:sectPr/></w:body></w:document>
                """);
        }
        return ms.ToArray();

        static void Write(OpenXmlPart part, string xml)
        {
            using var writer = new StreamWriter(part.GetStream(FileMode.Create), new UTF8Encoding(false));
            writer.Write(XElement.Parse(xml).ToString(SaveOptions.DisableFormatting));
        }
    }

    private static string Text(DocxSession s, string anchor) => s.GetAnchorInfo(anchor)!.VisibleText;

    private static string Body(DocxSession s, string text) => s.Project().AnchorIndex.Values
        .First(t => t.Anchor.Scope == "body" && Text(s, t.Anchor.Id) == text).Anchor.Id;

    private static HeaderFooterRef? Footer(DocxSession s, string text, HeaderFooterKind kind = HeaderFooterKind.Default) =>
        s.GetSectionInfo(Body(s, text))!.FooterRefs.SingleOrDefault(r => r.Kind == kind);

    /// <summary>The words of each section's footer, as a reader shows them.</summary>
    private static string Footers(DocxSession s) => string.Join(" | ", new[] { "One", "Two", "Three" }.Select(name =>
        Footer(s, name) is { } story
            ? string.Join("/", s.Project().AnchorIndex.Values.Where(t => t.PartUri == story.PartUri && t.Anchor.Kind == "p").Select(t => Text(s, t.Anchor.Id)))
            : "-"));

    private static void AssertValid(DocxSession s) => Assert.Empty(PackageValidation.Errors(s.Save(), FileFormatVersions.Office2019)
        .Where(PackageValidation.IsSchemaError).Select(PackageValidation.Keys.Description));

    [Fact]
    public void HL001_SectionInfo_says_which_section_it_is_and_whose_footer_it_shows()
    {
        using var s = new DocxSession(Build());
        Assert.Equal(new[] { 0, 1, 2 }, new[] { "One", "Two", "Three" }.Select(t => s.GetSectionInfo(Body(s, t))!.SectionIndex));
        Assert.Equal(new[] { false, true, true }, new[] { "One", "Two", "Three" }.Select(t => Footer(s, t)!.SameAsPrevious));
        Assert.Equal(new[] { 0, 1, 2 }, s.ListSections().Select(i => i.SectionIndex));
    }

    [Fact]
    public void HL002_Unlinking_gives_the_section_a_copy_and_the_next_one_follows_it()
    {
        using var s = new DocxSession(Build());
        var before = Footers(s);
        var result = s.SetHeaderFooterLinked(Body(s, "Two"), isHeader: false, HeaderFooterKind.Default, linked: false);
        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal(before, Footers(s));
        Assert.False(Footer(s, "Two")!.SameAsPrevious);
        Assert.True(Footer(s, "Three")!.SameAsPrevious);
        Assert.NotEqual(Footer(s, "One")!.PartUri, Footer(s, "Two")!.PartUri);

        Assert.True(s.ReplaceText(Assert.Single(result.Created).Id, "Exhibit A").Success);
        Assert.StartsWith("Loan Agreement", Footers(s));
        Assert.EndsWith("| Exhibit A | Exhibit A", Footers(s));
        AssertValid(s);

        Assert.True(s.Undo());
        Assert.True(s.Undo());
        Assert.Equal(before, Footers(s));
        Assert.True(Footer(s, "Two")!.SameAsPrevious);
        Assert.True(s.Redo());
        Assert.False(Footer(s, "Two")!.SameAsPrevious);
        Assert.Equal(before, Footers(s));
        AssertValid(s);
    }

    [Fact]
    public void HL003_The_copy_keeps_its_picture_and_link_and_has_ids_of_its_own()
    {
        using var s = new DocxSession(Build());
        Assert.True(s.SetHeaderFooterLinked(Body(s, "Two"), false, HeaderFooterKind.Default, false).Success);
        using var doc = WordprocessingDocument.Open(new MemoryStream(s.Save()), false);
        var parts = doc.MainDocumentPart!.FooterParts.ToList();
        Assert.Equal(2, parts.Count);
        Assert.All(parts, p =>
        {
            var root = p.GetXDocument().Root!;
            Assert.IsType<ImagePart>(p.GetPartById((string)root.Descendants().Single(e => e.Name.LocalName == "blip").Attribute(R + "embed")!));
            var link = (string)root.Descendants(W + "hyperlink").Single().Attribute(R + "id")!;
            Assert.Equal("https://example.com/", p.HyperlinkRelationships.Single(r => r.Id == link).Uri.ToString());
        });
        Assert.Single(parts.SelectMany(p => p.GetXDocument().Descendants(W + "bookmarkStart")));
        Assert.Equal(2, parts.Select(p => (string)p.GetXDocument().Descendants().Single(e => e.Name.LocalName == "docPr").Attribute("id")!).Distinct().Count());
    }

    [Fact]
    public void HL004_Linking_again_shows_the_previous_footer_and_undo_brings_the_own_one_back()
    {
        using var s = new DocxSession(Build());
        var before = Footers(s);
        var own = s.SetHeaderFooterLinked(Body(s, "Two"), false, HeaderFooterKind.Default, false).Created.Single().Id;
        Assert.True(s.ReplaceText(own, "Exhibit A").Success);
        var separate = Footers(s);
        var result = s.SetHeaderFooterLinked(Body(s, "Two"), false, HeaderFooterKind.Default, true);
        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal(before, Footers(s));
        Assert.Contains(result.Removed, a => a.Id == own);
        using (var doc = WordprocessingDocument.Open(new MemoryStream(s.Save()), false))
            Assert.Single(doc.MainDocumentPart!.FooterParts);
        Assert.True(s.Undo());
        Assert.Equal(separate, Footers(s));
        AssertValid(s);
    }

    [Fact]
    public void HL005_After_a_section_break_inserted_here_both_sections_share_the_footer_until_unlinked()
    {
        using var s = new DocxSession(Build());
        Assert.True(s.InsertSectionBreak(Body(s, "One"), 0, "nextPage").Success);
        Assert.Equal(1, s.GetSectionInfo(Body(s, "One"))!.SectionIndex);
        Assert.True(Footer(s, "One")!.SameAsPrevious);
        Assert.False(Footer(s, "One")!.Inherited);
        Assert.True(s.SetHeaderFooterLinked(Body(s, "One"), false, HeaderFooterKind.Default, false).Success);
        Assert.False(Footer(s, "One")!.SameAsPrevious);
        Assert.Equal(2, s.ListSections().Select(i => i.FooterRefs.Single().PartUri).Distinct().Count());
        AssertValid(s);
    }

    [Fact]
    public void HL006_The_first_section_has_nothing_to_link_to_and_a_state_already_there_is_no_undo_step()
    {
        using var s = new DocxSession(Build());
        Assert.Equal(EditErrorCode.InvalidPageSetup, s.SetHeaderFooterLinked(Body(s, "One"), false, HeaderFooterKind.Default, true).Error!.Code);
        Assert.True(s.SetHeaderFooterLinked(Body(s, "One"), false, HeaderFooterKind.Default, false).Success);
        Assert.True(s.SetHeaderFooterLinked(Body(s, "Two"), false, HeaderFooterKind.Default, true).Success);
        Assert.False(s.Undo());
    }

    [Fact]
    public void HL007_With_tracked_changes_on_it_is_refused_and_nothing_changes()
    {
        using var s = new DocxSession(Build(), new DocxSessionSettings { TrackedChanges = TrackedChangeMode.RenderInline });
        var before = Footers(s);
        Assert.Equal(EditErrorCode.TrackedOperationUnsupported,
            s.SetHeaderFooterLinked(Body(s, "Two"), false, HeaderFooterKind.Default, false).Error!.Code);
        Assert.Equal(before, Footers(s));
        Assert.True(Footer(s, "Two")!.SameAsPrevious);
    }

    [Theory]
    [InlineData(HeaderFooterKind.First)]
    [InlineData(HeaderFooterKind.Default)]
    public void HL008_With_no_story_to_copy_the_section_gets_an_empty_one(HeaderFooterKind kind)
    {
        using var s = new DocxSession(Build());
        var result = s.SetHeaderFooterLinked(Body(s, "Two"), isHeader: true, kind, false);
        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal("", Text(s, Assert.Single(result.Created).Id));
        Assert.Contains(s.GetSectionInfo(Body(s, "Two"))!.HeaderRefs, r => r.Kind == kind && !r.SameAsPrevious);
        Assert.DoesNotContain(s.GetSectionInfo(Body(s, "One"))!.HeaderRefs, r => r.Kind == kind);
        AssertValid(s);
    }
}
