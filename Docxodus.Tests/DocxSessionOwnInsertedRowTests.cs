// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Table rows a tracked change added, deleted with changes tracked. The expected results are Word 16's for the same rows
/// (docs/ooxml_corner_cases.md, "Deleting a row a tracked change added").
/// </summary>
public sealed class DocxSessionOwnInsertedRowTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static int s_id = 100;

    private static string By(string author) => $"w:id=\"{++s_id}\" w:author=\"{author}\" w:date=\"2026-01-02T03:04:05Z\"";

    private static string Cell(string text, string? row = null, string? typed = null, string before = "", string props = "")
    {
        var run = text.Length == 0 ? "" : $"<w:r><w:t>{text}</w:t></w:r>";
        if (run.Length > 0 && typed is not null) run = $"<w:ins {By(typed)}>{run}</w:ins>";
        return $"<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/>{props}</w:tcPr>{before}<w:p>"
            + (row is null ? "" : $"<w:pPr><w:rPr><w:ins {By(row)}/></w:rPr></w:pPr>") + run + "</w:p></w:tc>";
    }

    private static string Row(string a, string b, string? row = null, string? typed = null) => Cells(row, Cell(a, row, typed), Cell(b, row, typed));

    private static string Cells(string? row, params string[] cells) =>
        "<w:tr>" + (row is null ? "" : $"<w:trPr><w:ins {By(row)}/></w:trPr>") + string.Concat(cells) + "</w:tr>";

    private static string Table(params string[] rows) => "<w:tbl><w:tblPr><w:tblW w:w=\"6000\" w:type=\"dxa\"/></w:tblPr>" +
        "<w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>" + string.Concat(rows) + "</w:tbl>";

    private static DocxSession Open(string table, string after = "", string author = "Me")
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            using var writer = new StreamWriter(main.GetStream(FileMode.Create));
            writer.Write($"<w:document xmlns:w=\"{W}\"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p>{table}" +
                $"<w:p><w:r><w:t>After</w:t></w:r>{after}</w:p><w:sectPr/></w:body></w:document>");
        }
        return new DocxSession(stream.ToArray(), new DocxSessionSettings
        {
            TrackedChanges = TrackedChangeMode.RenderInline, RevisionAuthor = author,
        });
    }

    private static XElement Body(DocxSession session)
    {
        var bytes = session.Save();
        PackageValidation.AssertValid(bytes, FileFormatVersions.Office2019);
        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        using var reader = new StreamReader(doc.MainDocumentPart!.GetStream());
        return XDocument.Parse(reader.ReadToEnd()).Root!.Element(W + "body")!;
    }

    /// <summary>The table's rows: each with its marks, then its text with what is struck in braces.</summary>
    private static string Rows(DocxSession session)
    {
        static string Marks(XElement? of) => of is null ? "" : string.Concat(of.Elements()
            .Where(e => e.Name == W + "ins" || e.Name == W + "del")
            .Select(e => (e.Name == W + "ins" ? "+" : "-") + (string?)e.Attribute(W + "author")));
        return string.Join(" / ", Body(session).Elements(W + "tbl").Take(1).Elements(W + "tr").Select(row => Marks(row.Element(W + "trPr"))
            + "[" + string.Join("|", row.Elements(W + "tc").Select(cell => string.Concat(cell.Descendants()
                .Where(e => e.Name == W + "t" || e.Name == W + "delText")
                .Select(e => e.Name == W + "delText" ? "{" + e.Value + "}" : e.Value)))) + "]"));
    }

    private static string CellOf(DocxSession session, int cell) =>
        session.Project().AnchorIndex.Values.Where(a => a.Anchor.Kind == "tc").Skip(cell).First().Anchor.Id;

    private static string TableOf(DocxSession session) =>
        session.Project().AnchorIndex.Values.First(a => a.Anchor.Kind == "tbl").Anchor.Id;

    private static EditResult Ok(EditResult result)
    {
        Assert.True(result.Success, result.Error?.Message);
        return result;
    }

    [Theory]
    [InlineData("Me", "Me", "[a|b] / [c|d]")]
    [InlineData("Me", null, "[a|b] / +Me-Me[{x}|{y}] / [c|d]")]
    [InlineData("Me", "Other", "[a|b] / +Me-Me[{x}|{y}] / [c|d]")]
    [InlineData("Other", "Other", "[a|b] / +Other-Me[{x}|{y}] / [c|d]")]
    [InlineData("Other", "Me", "[a|b] / +Other-Me[|] / [c|d]")]
    [InlineData(null, null, "[a|b] / -Me[{x}|{y}] / [c|d]")]
    public void OR001_OnlyARowThatIsWhollyTheAuthorsOwnInsertionGoes(string? row, string? typed, string expected)
    {
        using var session = Open(Table(Row("a", "b"), Row("x", "y", row, typed), Row("c", "d")));
        var before = Rows(session);
        Ok(session.DeleteTableRow(CellOf(session, 2)));
        Assert.Equal(expected, Rows(session));
        Assert.True(session.Undo());
        Assert.Equal(before, Rows(session));
        Assert.True(session.Redo());
        Assert.Equal(expected, Rows(session));
        Ok(session.AcceptAllRevisions());
        Assert.Equal("[a|b] / [c|d]", Rows(session));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OR002_ARowInsertedInTheSessionAndDeletedLeavesNoTrace(bool typed)
    {
        using var session = Open(Table(Row("a", "b"), Row("c", "d")));
        var made = Ok(session.InsertTableRow(CellOf(session, 0), Position.After)).Created.First(a => a.Kind == "tc").Id;
        if (typed)
        {
            var text = session.Project().AnchorIndex.Values.Where(a => a.Anchor.Kind == "p").Skip(3).First().Anchor.Id;
            Ok(session.ReplaceTextAtSpan(text, 0, 0, "typed"));
            Assert.Equal("[a|b] / +Me[typed|] / [c|d]", Rows(session));
        }
        var result = Ok(session.DeleteTableRow(made));
        Assert.Contains(result.Removed, a => a.Id == made);
        Assert.Equal("[a|b] / [c|d]", Rows(session));
        Assert.Empty(session.ListRevisions());
    }

    [Fact]
    public void OR003_AnOldRowAndANewOneDeletedTogether()
    {
        using var session = Open(Table(Row("a", "b"), Row("c", "d")));
        Ok(session.InsertTableRow(CellOf(session, 2), Position.After));
        Ok(session.DeleteTableRow(CellOf(session, 4)));
        Ok(session.DeleteTableRow(CellOf(session, 2)));
        Assert.Equal("[a|b] / -Me[{c}|{d}]", Rows(session));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void OR004_ATableThatIsWhollyTheAuthorsOwnGoes(bool block)
    {
        using var session = Open(Table(Row("a", "b", "Me", "Me"), Row("", "", "Me")));
        var table = TableOf(session);
        if (block) Assert.Contains(Ok(session.DeleteBlock(table)).Removed, a => a.Id == table);
        else
        {
            Ok(session.DeleteTableRow(CellOf(session, 2)));
            Ok(session.DeleteTableRow(CellOf(session, 0)));
        }
        Assert.Empty(Body(session).Elements(W + "tbl"));
        Assert.Empty(session.ListRevisions());
        Assert.True(session.Undo());
        Assert.Equal(block ? "+Me[a|b] / +Me[|]" : "+Me[a|b]", Rows(session));
    }

    [Fact]
    public void OR005_AnOldTableDeletedLosesTheAuthorsNewRow()
    {
        using var session = Open(Table(Row("a", "b"), Row("x", "", "Me", "Me"), Row("c", "d")));
        var cell = CellOf(session, 2);
        var result = Ok(session.DeleteBlock(TableOf(session)));
        Assert.Contains(result.Removed, a => a.Id == cell);
        Assert.Equal("-Me[{a}|{b}] / -Me[{c}|{d}]", Rows(session));
        Ok(session.RejectAllRevisions());
        Assert.Equal("[a|b] / [c|d]", Rows(session));
    }

    [Fact]
    public void OR006_ARowKeptForItsBookmarkIsMarked()
    {
        const string bookmark = "<w:bookmarkStart w:id=\"7\" w:name=\"Here\"/><w:bookmarkEnd w:id=\"7\"/>";
        string New() => Cells("Me", Cell("x", "Me", "Me").Replace("</w:p>", bookmark + "</w:p>"), Cell("y", "Me", "Me"));
        using var free = Open(Table(Row("a", "b"), New()));
        Ok(free.DeleteTableRow(CellOf(free, 2)));
        Assert.Equal("[a|b]", Rows(free));
        using var needed = Open(Table(Row("a", "b"), New()), "<w:hyperlink w:anchor=\"Here\"><w:r><w:t>see</w:t></w:r></w:hyperlink>");
        Ok(needed.DeleteTableRow(CellOf(needed, 2)));
        Assert.Equal("[a|b] / +Me-Me[|]", Rows(needed));
    }

    [Fact]
    public void OR007_ANewRowWithAChangeOfItsHeightGoesToo()
    {
        var row = Row("x", "y", "Me", "Me").Replace("</w:trPr>", $"<w:trPrChange {By("Me")}><w:trPr/></w:trPrChange></w:trPr>");
        using var session = Open(Table(Row("a", "b"), row));
        Ok(session.DeleteTableRow(CellOf(session, 2)));
        Assert.Equal("[a|b]", Rows(session));
    }

    [Fact]
    public void OR008_NewRowsThatShareAMergedCell()
    {
        string Lead(string? by) => Cells(by, Cell("m", by, by, props: "<w:vMerge w:val=\"restart\"/>"), Cell("x", by, by));
        string Rest(string? by) => Cells(by, Cell("", by, props: "<w:vMerge/>"), Cell("y", by, by));
        using var own = Open(Table(Row("a", "b"), Lead("Me"), Rest("Me")));
        Ok(own.DeleteTableRow(CellOf(own, 2)));
        Assert.Equal("[a|b] / +Me[|y]", Rows(own));
        Assert.Equal("restart", (string?)Body(own).Descendants(W + "vMerge").Single().Attribute(W + "val"));
        // (a row that stays would lead the merge from now on, with no trace of the change)
        using var other = Open(Table(Row("a", "b"), Lead("Me"), Rest(null)));
        Assert.Equal(EditErrorCode.TrackedOperationUnsupported, other.DeleteTableRow(CellOf(other, 2)).Error?.Code);
    }

    [Fact]
    public void OR009_ANestedTableAndAnEmptyControlInANewRowAreTheAuthorsToo()
    {
        const string empty = "<w:sdt><w:sdtPr><w:id w:val=\"5\"/><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Click here</w:t></w:r></w:sdtContent></w:sdt>";
        var row = Cells("Me", Cell("", "Me", before: Table(Row("n", "", "Me", "Me"))), Cell("", "Me").Replace("</w:p></w:tc>", empty + "</w:p></w:tc>"));
        using var session = Open(Table(Row("a", "b"), row));
        Ok(session.DeleteTableRow(CellOf(session, 2)));
        Assert.Equal("[a|b]", Rows(session));
    }

    [Theory]
    [InlineData("Other", "rev-row-ins rev-row-del", "Me")]
    [InlineData(null, "rev-row-del", "Me")]
    public void OR010_ADeletedRowIsDrawnAsDeletedWhoeverAddedIt(string? row, string css, string author)
    {
        using var session = Open(Table(Row("a", "b"), Row("x", "y", row, row), Row("c", "d", "Other", "Other")));
        Ok(session.DeleteTableRow(CellOf(session, 2)));
        using var stream = new MemoryStream();
        stream.Write(session.Save());
        using var doc = WordprocessingDocument.Open(stream, true);
        var html = WmlToHtmlConverter.ConvertToHtml(doc, new WmlToHtmlConverterSettings { RenderTrackedChanges = true, IncludeRevisionMetadata = true });
        var rows = html.Descendants().Where(e => e.Name.LocalName == "tr").ToList();
        Assert.Equal(css, (string?)rows[1].Attribute("class"));
        Assert.Equal(author, (string?)rows[1].Attribute("data-author"));
        Assert.Equal("rev-row-ins", (string?)rows[2].Attribute("class"));
    }
}
