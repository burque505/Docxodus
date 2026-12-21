using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Xunit;
using Wp = DocumentFormat.OpenXml.Wordprocessing;

namespace Docxodus.Tests;

/// <summary>
/// A tab right after a line break, as in a pleading's caption ("SHARON HERNDON,↵ → Plaintiffs,"):
/// the line it starts begins at the left indent, so the tab reaches the first stop from there. The
/// tab measurement used to skip the element after every break, so such a tab got no width and was
/// drawn back on the line before, its text on a line of its own at the margin.
/// </summary>
public class TabAfterLineBreakCaptionTests
{
    private static byte[] Fixture(bool carriageReturn = false, bool separateRuns = false)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Wp.Styles(new Wp.DocDefaults(
                new Wp.RunPropertiesDefault(new Wp.RunPropertiesBaseStyle(new Wp.FontSize { Val = "24" }))));
            main.AddNewPart<DocumentSettingsPart>().Settings = new Wp.Settings(new Wp.DefaultTabStop { Val = 720 });
            DocumentFormat.OpenXml.OpenXmlElement Break() => carriageReturn ? new Wp.CarriageReturn() : new Wp.Break();
            var paragraph = separateRuns
                ? new Wp.Paragraph(new Wp.Run(new Wp.Text("JEFFREY HERNDON and")), new Wp.Run(Break(), new Wp.Text("SHARON HERNDON,")),
                    new Wp.Run(Break()), new Wp.Run(new Wp.TabChar(), new Wp.Text("Plaintiffs,")))
                : new Wp.Paragraph(new Wp.Run(new Wp.Text("JEFFREY HERNDON and"), Break(), new Wp.Text("SHARON HERNDON,"), Break(),
                    new Wp.TabChar(), new Wp.Text("Plaintiffs,")));
            main.Document = new Wp.Document(new Wp.Body(paragraph,
                new Wp.SectionProperties(new Wp.PageSize { Width = 12240, Height = 15840 },
                    new Wp.PageMargin { Top = 1440, Right = 1440, Bottom = 1440, Left = 1440, Header = 720, Footer = 720, Gutter = 0 })));
        }
        return stream.ToArray();
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    public void TabAfterABreak_ReachesTheFirstStopFromTheLineStart(bool carriageReturn, bool separateRuns)
    {
        var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("caption.docx", Fixture(carriageReturn, separateRuns)),
            new WmlToHtmlConverterSettings { FabricateCssClasses = false });
        var tab = Assert.Single(html.Descendants(), e => e.Attribute("data-docx-tab") != null);
        // From the start of its line to the first automatic stop: half an inch.
        Assert.Equal(0.5m, decimal.Parse((string)tab.Attribute("data-docx-tab-width")!, CultureInfo.InvariantCulture));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    public void TheLinesBeforeTheTabLine_StayOutOfTheTabsBox(bool carriageReturn, bool separateRuns)
    {
        // Boxed with the tab, the earlier lines made one inline block whose first line the tab and
        // its text followed. Only the tab's own line may share a box with it.
        var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("caption.docx", Fixture(carriageReturn, separateRuns)),
            new WmlToHtmlConverterSettings { FabricateCssClasses = false });
        var tab = Assert.Single(html.Descendants(), e => e.Attribute("data-docx-tab") != null);
        var paragraph = tab.Ancestors().First(e => e.Name.LocalName == "p");
        foreach (var box in tab.Ancestors().TakeWhile(e => e != paragraph))
            Assert.DoesNotContain("HERNDON", box.Value);
        var text = paragraph.Value.Replace("‎", "");
        Assert.True(text.IndexOf("JEFFREY", System.StringComparison.Ordinal) < text.IndexOf("SHARON", System.StringComparison.Ordinal)
            && text.IndexOf("SHARON", System.StringComparison.Ordinal) < text.IndexOf("Plaintiffs", System.StringComparison.Ordinal), text);
        Assert.Equal(2, paragraph.Descendants().Count(e => e.Name.LocalName == "br"));
    }
}
