using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// (dAHKxodus fork) Text before a tab, some of it in a tracked change: the box that ends at the tab's stop is as wide as
/// when all of it is plain text. It was too narrow by the text of the change, so with a word added before the tabs of a
/// signature line, or of a footer, the text after them was drawn too far left, over the text before.
/// </summary>
public class TabAfterTrackedTextTests
{
    private const string WNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Rev = "w:id='7' w:author='Someone' w:date='2026-01-01T00:00:00Z'";

    private static string Run(string inner) => $"<w:r>{inner}</w:r>";
    private static string Text(string text) => Run($"<w:t xml:space='preserve'>{text}</w:t>");

    public static TheoryData<string, string> Held => new()
    {
        { "a tracked insertion", $"<w:ins {Rev}>{Text("the made-up ")}</w:ins>" },
        { "a tracked deletion", $"<w:del {Rev}>{Run("<w:delText xml:space='preserve'>the made-up </w:delText>")}</w:del>" },
        { "a tracked insertion then deleted", $"<w:ins {Rev}><w:del {Rev.Replace("7", "8")}>{Run("<w:delText xml:space='preserve'>the made-up </w:delText>")}</w:del></w:ins>" },
        { "a smart tag", $"<w:smartTag w:uri='urn:x' w:element='place'>{Text("the made-up ")}</w:smartTag>" },
        { "a content control", $"<w:sdt><w:sdtContent>{Text("the made-up ")}</w:sdtContent></w:sdt>" },
    };

    [Theory]
    [MemberData(nameof(Held))]
    public void TextBeforeATab_TakesItsRoom_WhateverHoldsIt(string name, string held)
    {
        foreach (var stop in new[] { "center", "left" })
        {
            var plain = BoxWidth(stop, Text("By ") + Text("the made-up ") + Text("Company"));
            var actual = BoxWidth(stop, Text("By ") + held + Text("Company"));
            Assert.True(plain == "234pt", $"{stop}, plain: {plain}");
            Assert.True(actual == plain, $"{name}, {stop} tab: {actual}, plain {plain}");
        }
    }

    /// <summary>The width of the box that holds the text before the tab and the tab.</summary>
    private static string BoxWidth(string stop, string beforeTab)
    {
        var html = Html($"<w:p><w:pPr><w:tabs><w:tab w:val='{stop}' w:pos='4680'/></w:tabs></w:pPr>{beforeTab}{Run("<w:tab/>")}</w:p>");
        var box = html.Descendants().Single(e => ((string?)e.Attribute("style"))?.Contains("inline-flex") == true);
        return ((string)box.Attribute("style")!).Split(';').Select(d => d.Split(':', 2)).Where(d => d[0].Trim() == "width").Select(d => d[1].Trim()).Single();
    }

    private static XElement Html(string bodyXml)
    {
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var writer = new StreamWriter(main.GetStream(FileMode.Create));
            writer.Write($"<w:document xmlns:w='{WNs}'><w:body>{bodyXml}<w:sectPr><w:pgSz w:w='12240' w:h='15840'/>" +
                         "<w:pgMar w:top='1440' w:right='1440' w:bottom='1440' w:left='1440' w:header='720' w:footer='720' w:gutter='0'/>" +
                         "</w:sectPr></w:body></w:document>");
        }
        var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("tab.docx", stream.ToArray()),
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, RenderTrackedChanges = true });
        return XElement.Parse(html.ToString());
    }
}
