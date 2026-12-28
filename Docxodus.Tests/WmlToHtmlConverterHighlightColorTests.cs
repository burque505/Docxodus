using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using Xunit;
using Wp = DocumentFormat.OpenXml.Wordprocessing;

namespace Docxodus.Tests;

/// <summary>The highlight colors (ST_HighlightColor) as Word draws them (fork, dAHKxodus): "green" is its Bright Green.</summary>
public class WmlToHtmlConverterHighlightColorTests
{
    [Theory]
    [InlineData("yellow", "yellow")]
    [InlineData("green", "#00FF00")]
    [InlineData("cyan", "aqua")]
    [InlineData("magenta", "fuchsia")]
    [InlineData("blue", "blue")]
    [InlineData("red", "red")]
    [InlineData("darkBlue", "#000080")]
    [InlineData("darkCyan", "#008080")]
    [InlineData("darkGreen", "#008000")]
    [InlineData("darkMagenta", "#800080")]
    [InlineData("darkRed", "#800000")]
    [InlineData("darkYellow", "#808000")]
    [InlineData("darkGray", "#808080")]
    [InlineData("lightGray", "#C0C0C0")]
    [InlineData("black", "black")]
    public void AHighlightHasWordsColor(string highlight, string css)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new Wp.Document(new Wp.Body(new Wp.Paragraph(new Wp.Run(
                $"<w:r xmlns:w=\"{W.w.NamespaceName}\"><w:rPr><w:highlight w:val=\"{highlight}\"/></w:rPr><w:t>marked</w:t></w:r>"))));
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Wp.Styles();
            main.AddNewPart<DocumentSettingsPart>().Settings = new Wp.Settings();
            main.Document.Save();
        }
        var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("Marked.docx", stream.ToArray()),
            new WmlToHtmlConverterSettings { FabricateCssClasses = false });
        var styles = html.Descendants().Where(e => !e.HasElements && e.Value == "marked").Select(e => (string?)e.Attribute("style") ?? "");
        Assert.Contains(styles, style => style.Split(';').Select(s => s.Trim()).Contains($"background: {css}"));
    }
}
