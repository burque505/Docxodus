using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;
using Wp = DocumentFormat.OpenXml.Wordprocessing;

namespace Docxodus.Tests;

/// <summary>
/// A note cited with its own mark (<c>w:customMarkFollows</c>: the reference is followed by the mark,
/// "*", in the same run) is drawn as Word draws it: the mark, no number, at the reference and in the
/// note; and the numbered notes after it count on without it (1, *, 2). The number used to be drawn
/// before the mark ("2*"), and the next note numbered 3.
/// </summary>
public class FootnoteCustomMarkTests
{
    private static byte[] Fixture()
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            Wp.Run Ref(long id, bool custom = false)
            {
                var run = new Wp.Run(new Wp.RunProperties(new Wp.VerticalTextAlignment { Val = Wp.VerticalPositionValues.Superscript }));
                run.Append(new Wp.FootnoteReference { Id = id, CustomMarkFollows = custom ? true : null });
                if (custom) run.Append(new Wp.Text("*"));
                return run;
            }
            main.Document = new Wp.Document(new Wp.Body(
                new Wp.Paragraph(new Wp.Run(new Wp.Text("One")), Ref(1), new Wp.Run(new Wp.Text(" two")), Ref(2, custom: true),
                    new Wp.Run(new Wp.Text(" three")), Ref(3), new Wp.Run(new Wp.Text("."))),
                new Wp.SectionProperties()));
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Wp.Styles();
            Wp.Footnote Note(long id, OpenXmlElement first, string text) => new(new Wp.Paragraph(
                new Wp.Run(new Wp.RunProperties(new Wp.VerticalTextAlignment { Val = Wp.VerticalPositionValues.Superscript }), first),
                new Wp.Run(new Wp.Text(text) { Space = SpaceProcessingModeValues.Preserve }))) { Id = id };
            main.AddNewPart<FootnotesPart>().Footnotes = new Wp.Footnotes(
                new Wp.Footnote(new Wp.Paragraph(new Wp.Run(new Wp.SeparatorMark()))) { Id = -1, Type = Wp.FootnoteEndnoteValues.Separator },
                new Wp.Footnote(new Wp.Paragraph(new Wp.Run(new Wp.ContinuationSeparatorMark()))) { Id = 0, Type = Wp.FootnoteEndnoteValues.ContinuationSeparator },
                Note(1, new Wp.FootnoteReferenceMark(), " First note."),
                Note(2, new Wp.Text("*"), " Marked note."),
                Note(3, new Wp.FootnoteReferenceMark(), " Third note."));
        }
        return stream.ToArray();
    }

    private static XElement Render(PaginationMode mode) =>
        WmlToHtmlConverter.ConvertToHtml(new WmlDocument("custom-mark.docx", Fixture()), new WmlToHtmlConverterSettings
        {
            RenderFootnotesAndEndnotes = true,
            RenderPagination = mode,
        });

    // (the first of an element's classes: the converter adds its style class after "footnote-ref")
    private static string Class(XElement e) => ((string?)e.Attribute("class") ?? "").Split(' ')[0];

    [Theory]
    [InlineData(PaginationMode.None)]
    [InlineData(PaginationMode.Paginated)]
    public void References_DrawTheMarkAndNumberTheOthersWithoutIt(PaginationMode mode)
    {
        var html = Render(mode);
        var refs = html.Descendants().Where(e => e.Name.LocalName == "a" && Class(e) == "footnote-ref").ToList();
        Assert.Equal(3, refs.Count);
        Assert.Equal("1", refs[0].Value);
        Assert.Equal("", refs[1].Value);    // (no number: the run's own "*" follows)
        Assert.Equal("2", refs[2].Value);
        Assert.Equal("2", (string?)refs[1].Attribute("data-footnote-id"));    // (still named for the paginator)
        var body = string.Concat(html.Descendants().First(e => e.Name.LocalName == "p" && e.Value.StartsWith("One"))
            .DescendantNodes().OfType<XText>().Select(t => t.Value));
        Assert.Equal("One1 two* three2.", body);
    }

    [Fact]
    public void WebNotes_ShowTheMarkedNoteWithoutANumber()
    {
        var items = Render(PaginationMode.None).Descendants().Where(e => e.Name.LocalName == "li" && ((string?)e.Attribute("id") ?? "").StartsWith("fn-")).ToList();
        Assert.Equal(new[] { "1", null, "2" }, items.Select(li => (string?)li.Attribute("value")));
        Assert.Contains("* Marked note.", items[1].Value);
    }

    [Fact]
    public void PageNotes_ShowTheMarkedNoteWithoutANumber()
    {
        var items = Render(PaginationMode.Paginated).Descendants().Where(e => Class(e) == "footnote-item").ToList();
        Assert.Equal(3, items.Count);
        Assert.Empty(items[1].Descendants().Where(e => Class(e) == "footnote-number"));
        Assert.Equal("2", items[2].Descendants().Single(e => Class(e) == "footnote-number").Value.Trim());
        Assert.StartsWith("* Marked note.", items[1].Value.Trim());
    }

    [Fact]
    public void ListNotes_GivesTheMarkedNoteNoOrdinal()
    {
        using var session = new DocxSession(Fixture());
        Assert.Equal(new[] { 1, 0, 2 }, session.ListNotes().Select(n => n.Ordinal));
    }
}
