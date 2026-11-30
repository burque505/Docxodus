using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Internal;
using Xunit;

namespace Docxodus.Tests;

/// <summary>Layout Word measures on a document it wrote itself (drop cap, centred square-wrapped
/// picture, INDEX field, section-break paragraphs), where the renderer used to differ.</summary>
public class WordLayoutParityTests
{
    private const string Picture =
        "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAC0lEQVR4nGNgQAYAAA4AAamRc7EAAAAASUVORK5CYII=";

    private static XElement Render(string body, int paginationMode = 1, string sectPr =
        "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr>")
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var image = main.AddImagePart("image/png", "picture");
            using (var bytes = new MemoryStream(Convert.FromBase64String(Picture)))
                image.FeedData(bytes);
            main.PutXDocument(XDocument.Parse($"""
                <w:document xmlns:w="{W.w}" xmlns:r="{R.r}" xmlns:wp="{WP.wp}" xmlns:a="{A.a}" xmlns:pic="{Pic.pic}">
                  <w:body>{body}{sectPr}</w:body>
                </w:document>
                """));
            main.AddNewPart<DocumentSettingsPart>().PutXDocument(XDocument.Parse($"<w:settings xmlns:w=\"{W.w}\"/>"));
        }
        return XElement.Parse(HtmlConversionOps.ConvertToHtml(stream.ToArray(),
            new HtmlConversionOptions { FabricateCssClasses = false, PaginationMode = paginationMode }));
    }

    private static XElement ParagraphWith(XElement html, string text) =>
        html.Descendants().First(e => e.Name.LocalName == "p" && e.Value.Contains(text));

    private static string StyleOf(XElement element) => (string?)element.Attribute("style") ?? "";

    // ---- Drop cap ----

    [Theory]
    [InlineData("drop")]
    [InlineData("margin")]
    public void DropCapFloatsBesideTheNextParagraph(string kind)
    {
        var html = Render($"""
            <w:p><w:pPr><w:framePr w:dropCap="{kind}" w:lines="3" w:hSpace="144" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>
              <w:spacing w:after="0" w:line="959" w:lineRule="exact"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="125"/></w:rPr><w:t>P</w:t></w:r></w:p>
            <w:p><w:r><w:t>aragraph beside the initial.</w:t></w:r></w:p>
            """);
        var cap = html.Descendants().First(e => e.Name.LocalName == "p" && e.Value == "P");
        Assert.Contains("float: left", StyleOf(cap));
        Assert.Contains("margin-right: 7.2pt", StyleOf(cap));
        Assert.Equal(kind, (string?)cap.Attribute("data-docx-drop-cap"));
        Assert.DoesNotContain("float", StyleOf(ParagraphWith(html, "aragraph beside")));
    }

    [Fact]
    public void FrameWithoutDropCapIsNotFloatedAsOne()
    {
        var html = Render("""
            <w:p><w:pPr><w:framePr w:dropCap="none" w:w="1440" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/></w:pPr>
              <w:r><w:t>Framed</w:t></w:r></w:p>
            <w:p><w:r><w:t>Body</w:t></w:r></w:p>
            """);
        Assert.Null(html.Descendants().FirstOrDefault(e => e.Attribute("data-docx-drop-cap") != null));
    }

    // ---- Centred square-wrapped picture ----

    private static string AnchoredPicture(string relativeFrom) => $"""
        <w:p><w:r><w:drawing>
          <wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="0" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
            <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="{relativeFrom}"><wp:align>center</wp:align></wp:positionH>
            <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
            <wp:extent cx="914400" cy="457200"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="Picture 1"/>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="black.png"/><pic:cNvPicPr/></pic:nvPicPr>
                <pic:blipFill><a:blip r:embed="picture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
                <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
              </pic:pic>
            </a:graphicData></a:graphic>
          </wp:anchor>
        </w:drawing></w:r><w:r><w:t>Text wrapped around a centred picture.</w:t></w:r></w:p>
        """;

    /// <summary>Margins 1in left, 2in right: centred in the 396pt column the 72pt picture starts
    /// 162pt in; centred on the 612pt page it starts at 270pt, 198pt past the left margin.</summary>
    [Theory]
    [InlineData("margin", "162pt")]
    [InlineData("column", "162pt")]
    [InlineData("page", "198pt")]
    public void CentredSquareWrapFloatsAtTheCentreNotInlineAtTheLeftEdge(string relativeFrom, string before)
    {
        var html = Render(AnchoredPicture(relativeFrom), sectPr:
            "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"2880\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr>");
        var style = StyleOf(html.Descendants().Single(e => e.Name.LocalName == "img").Parent!);
        Assert.Contains("float: left", style);
        Assert.True(style.Contains("margin-left: " + before), style);
        Assert.Contains("Text wrapped around a centred picture.", html.Value);
    }

    // ---- Field instructions ----

    [Fact]
    public void TabInsideAFieldInstructionIsNotDrawn()
    {
        // Word writes INDEX's \e separator, a tab, as a w:tab in the instruction (00 DOC's index heading
        // drew it as a full-width dot leader). The document has no field the renderer resolves.
        var html = Render("""
            <w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs></w:pPr>
              <w:r><w:fldChar w:fldCharType="begin"/></w:r>
              <w:r><w:instrText xml:space="preserve"> INDEX \e "</w:instrText></w:r>
              <w:r><w:tab/><w:instrText xml:space="preserve">" \h " " </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/></w:r>
              <w:r><w:t>Heading</w:t></w:r></w:p>
            <w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs></w:pPr>
              <w:r><w:t>Entry</w:t></w:r><w:r><w:tab/><w:t>3</w:t></w:r>
              <w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
            """);
        Assert.DoesNotContain(ParagraphWith(html, "Heading").Descendants(), e => e.Attribute("data-docx-tab") != null);
        // The result's own tab still renders, with its leader.
        Assert.Equal("dot", (string?)ParagraphWith(html, "Entry").Descendants()
            .Single(e => e.Attribute("data-docx-tab") != null).Attribute("data-docx-tab-leader"));
    }

    // ---- Paragraphs that carry a section break ----

    private const string ContinuousBreak =
        "<w:sectPr><w:type w:val=\"continuous\"/><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr>";

    [Fact]
    public void EmptySectionMarkParagraphTakesNoLineAndIsAFlowRoot()
    {
        var html = Render($"""
            <w:p><w:pPr><w:spacing w:after="160"/></w:pPr><w:r><w:t>Before the break.</w:t></w:r></w:p>
            <w:p><w:pPr>{ContinuousBreak}</w:pPr></w:p>
            <w:p><w:r><w:t>After the break.</w:t></w:r></w:p>
            """);
        var mark = html.Descendants().Single(e => (string?)e.Attribute("data-section-mark") == "true");
        var style = StyleOf(mark);
        Assert.Contains("line-height: 0.05pt", style);
        // An empty block whose only height is min-height let the margin before it collapse through,
        // and Chrome then spaced the next paragraph by it a second time.
        Assert.Contains("display: flow-root", style);
    }

    [Fact]
    public void SectionBreakParagraphWithAFieldMarkKeepsItsLine()
    {
        // The paragraph that ends an INDEX result before a section break holds only the end mark: Word
        // gives it a line of its own (00 DOC: "Second entry" at 159.7pt, the mark's paragraph at 173.45pt).
        var html = Render($"""
            <w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> INDEX </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Second entry</w:t></w:r></w:p>
            <w:p><w:pPr>{ContinuousBreak}</w:pPr><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
            <w:p><w:r><w:t>After the index.</w:t></w:r></w:p>
            """);
        Assert.DoesNotContain("data-section-mark", html.ToString());
    }
}
