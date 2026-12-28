using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus;
using Docxodus.Tests.Ir;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Single table cells on <see cref="DocxSession"/>: InsertCells, DeleteCells, SplitCell,
/// SetCellTextDirection and AutoFitTable. The expected tables are what Word 2024 writes for the same
/// steps (2026-12-28). Test IDs use the TC0xx range.
/// </summary>
public class DocxSessionTableCellsTests
{
    private static readonly XNamespace W =
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private static XElement DocumentXml(byte[] docxBytes)
    {
        using var ms = new MemoryStream(docxBytes);
        using var doc = WordprocessingDocument.Open(ms, false);
        return doc.MainDocumentPart!.GetXDocument().Root!;
    }

    private static byte[] Build(string tableXml)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var part = doc.AddMainDocumentPart();
            using var writer = new StreamWriter(part.GetStream(FileMode.Create));
            writer.Write($"<w:document xmlns:w=\"{W.NamespaceName}\"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p>{tableXml}"
                + "<w:p><w:r><w:t>After</w:t></w:r></w:p><w:sectPr/></w:body></w:document>");
        }
        return ms.ToArray();
    }

    /// <summary>A table from lines such as "A1 | B1*2 | C1^": *n spans n columns, ^ starts a vertical
    /// merge, v goes on with it, / separates paragraphs.</summary>
    private static string TableXml(string rows, params int[] widths)
    {
        var table = new XElement(W + "tbl",
            new XElement(W + "tblPr", new XElement(W + "tblW", new XAttribute(W + "w", widths.Sum()), new XAttribute(W + "type", "dxa")),
                new XElement(W + "tblLayout", new XAttribute(W + "type", "fixed"))),
            new XElement(W + "tblGrid", widths.Select(w => new XElement(W + "gridCol", new XAttribute(W + "w", w)))));
        foreach (var line in rows.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var row = new XElement(W + "tr");
            int at = 0;
            foreach (var cell in line.Split('|', StringSplitOptions.TrimEntries))
            {
                var text = cell;
                string? merge = null;
                if (text.EndsWith('^')) { merge = "restart"; text = text[..^1]; }
                else if (text == "v") { merge = "continue"; text = ""; }
                int span = 1;
                if (text.IndexOf('*') is > -1 and var star) { span = int.Parse(text[(star + 1)..]); text = text[..star]; }
                if (text == "_") text = "";
                row.Add(new XElement(W + "tc", new XElement(W + "tcPr",
                        new XElement(W + "tcW", new XAttribute(W + "w", widths.Skip(at).Take(span).Sum()), new XAttribute(W + "type", "dxa")),
                        span > 1 ? new XElement(W + "gridSpan", new XAttribute(W + "val", span)) : null,
                        merge is null ? null : new XElement(W + "vMerge", merge == "restart" ? new XAttribute(W + "val", "restart") : null)),
                    text.Split('/').Select(t => new XElement(W + "p", t.Length == 0 ? null : new XElement(W + "r", new XElement(W + "t", t))))));
                at += span;
            }
            table.Add(row);
        }
        return table.ToString(SaveOptions.DisableFormatting);
    }

    private const string Plain = "A1|B1|C1\nA2|B2|C2\nA3|B3|C3\nA4|B4|C4";

    private static DocxSession Open(string rows, params int[] widths) =>
        new(Build(TableXml(rows, widths.Length > 0 ? widths : new[] { 3120, 3120, 3120 })));

    private static DocxSession OpenTracked(string rows, params int[] widths) =>
        new(Build(TableXml(rows, widths.Length > 0 ? widths : new[] { 3120, 3120, 3120 })),
            new DocxSessionSettings { TrackedChanges = TrackedChangeMode.RenderInline, RevisionAuthor = "Tester" });

    private static string[] Cells(DocxSession session, params string[] texts)
    {
        var id = session.Project().AnchorIndex.Values.First(t => t.Anchor.Kind == "tbl").Anchor.Id;
        var metadata = session.GetTableMetadata(id).Metadata!;
        var written = Table(session).Elements(W + "tr").Select(row => row.Elements(W + "tc").Select(Text).ToList()).ToList();
        return texts.Select(text =>
        {
            int row = written.FindIndex(r => r.Contains(text));
            return metadata.Rows[row].Cells[written[row].IndexOf(text)].Anchor.Id;
        }).ToArray();
    }

    private static string Text(XElement tc) =>
        string.Join("/", tc.Elements(W + "p").Select(p => string.Concat(p.Descendants(W + "t").Select(t => t.Value))));

    private static XElement Table(DocxSession session) => DocumentXml(session.Save()).Descendants(W + "tbl").First();

    private static string? Val(XElement? e, string name, string attribute = "val") =>
        (string?)e?.Element(W + name)?.Attribute(W + attribute);

    /// <summary>The table in the same words as the Word measurements: grid, then each row's cells with
    /// text, width, span and merge, and the columns the row leaves out.</summary>
    private static string Dump(DocxSession session)
    {
        var table = Table(session);
        var lines = new List<string> { string.Join(" ", table.Element(W + "tblGrid")!.Elements(W + "gridCol").Select(c => (string?)c.Attribute(W + "w"))) };
        foreach (var row in table.Elements(W + "tr"))
        {
            var cells = row.Elements(W + "tc").Select(tc =>
            {
                var tcPr = tc.Element(W + "tcPr");
                var text = Text(tc);
                var merge = tcPr?.Element(W + "vMerge");
                return (text.Length == 0 ? "_" : text) + " " + Val(tcPr, "tcW", "w")
                    + (Val(tcPr, "gridSpan") is { } span ? "*" + span : "")
                    + (merge is null ? "" : (string?)merge.Attribute(W + "val") == "restart" ? "^" : "v");
            });
            var after = Val(row.Element(W + "trPr"), "gridAfter");
            lines.Add(string.Join(" | ", cells) + (after is null ? "" : $" +{after}={Val(row.Element(W + "trPr"), "wAfter", "w")}"));
        }
        return string.Join("\n", lines);
    }

    private static void AssertDump(string expected, DocxSession session)
    {
        Assert.Equal(expected.Replace("\r\n", "\n"), Dump(session));
        PackageValidation.AssertValid(session.Save(), DocumentFormat.OpenXml.FileFormatVersions.Office2007);
    }

    private static void Ok(EditResult result) => Assert.True(result.Success, result.Error?.Message);

    // ── Insert ──

    [Fact]
    public void TC001_InsertCellsRight_LengthensTheRow_AndOneUndoRestores()
    {
        var session = Open(Plain);
        var before = Dump(session);
        var result = session.InsertCells(Cells(session, "B2"), TableCellShift.Horizontal);
        Ok(result);
        Assert.Single(result.Created);
        AssertDump("""
            3120 3120 3120 3120
            A1 3120 | B1 3120 | C1 3120 +1=3120
            A2 3120 | _ 3120 | B2 3120 | C2 3120
            A3 3120 | B3 3120 | C3 3120 +1=3120
            A4 3120 | B4 3120 | C4 3120 +1=3120
            """, session);
        Assert.Equal("12480", Val(Table(session).Element(W + "tblPr"), "tblW", "w"));
        Assert.True(session.Undo());
        Assert.Equal(before, Dump(session));
    }

    [Fact]
    public void TC002_InsertCellsRight_AsManyAsSelected_InEachRow()
    {
        var session = Open(Plain);
        Ok(session.InsertCells(Cells(session, "A2", "B2", "A3", "B3"), TableCellShift.Horizontal));
        AssertDump("""
            3120 3120 3120 3120 3120
            A1 3120 | B1 3120 | C1 3120 +2=6240
            _ 3120 | _ 3120 | A2 3120 | B2 3120 | C2 3120
            _ 3120 | _ 3120 | A3 3120 | B3 3120 | C3 3120
            A4 3120 | B4 3120 | C4 3120 +2=6240
            """, session);
    }

    [Fact]
    public void TC003_InsertCellsRight_WorksTheGridOutAgain_FromUnequalColumns()
    {
        var session = Open("A1|B1|C1\nA2|B2|C2\nA3|B3|C3", 2000, 3000, 4000);
        Ok(session.InsertCells(Cells(session, "B2"), TableCellShift.Horizontal));
        AssertDump("""
            2000 3000 3000 1000 3000
            A1 2000 | B1 3000 | C1 4000*2 +1=3000
            A2 2000 | _ 3000 | B2 3000 | C2 4000*2
            A3 2000 | B3 3000 | C3 4000*2 +1=3000
            """, session);
    }

    [Fact]
    public void TC004_InsertCellsRight_BreaksUpAMergeThatNoLongerLinesUp()
    {
        var session = Open("A1|B1|C1/C2^\nA2|B2|v\nA3|B3|C3");
        Ok(session.InsertCells(Cells(session, "B2"), TableCellShift.Horizontal));
        AssertDump("""
            3120 3120 3120 3120
            A1 3120 | B1 3120 | C1/C2 3120 +1=3120
            A2 3120 | _ 3120 | B2 3120 | _ 3120
            A3 3120 | B3 3120 | C3 3120 +1=3120
            """, session);
    }

    [Fact]
    public void TC005_InsertCellsRight_MovesAWideCellWhole()
    {
        var session = Open("A1|B1|C1\nA2|B2*2\nA3|B3|C3");
        Ok(session.InsertCells(Cells(session, "A2"), TableCellShift.Horizontal));
        AssertDump("""
            3120 3120 3120 3120
            A1 3120 | B1 3120 | C1 3120 +1=3120
            _ 3120 | A2 3120 | B2 6240*2
            A3 3120 | B3 3120 | C3 3120 +1=3120
            """, session);
    }

    [Theory]
    [InlineData("B2", """
        3120 3120 3120
        A1 3120 | B1 3120 | C1 3120
        A2 3120 | _ 3120 | C2 3120
        A3 3120 | B2 3120 | C3 3120
        A4 3120 | B3 3120 | C4 3120
        _ 3120 | B4 3120 | _ 3120
        """)]
    [InlineData("A2,B2,A3,B3", """
        3120 3120 3120
        A1 3120 | B1 3120 | C1 3120
        _ 3120 | _ 3120 | C2 3120
        _ 3120 | _ 3120 | C3 3120
        A2 3120 | B2 3120 | C4 3120
        A3 3120 | B3 3120 | _ 3120
        A4 3120 | B4 3120 | _ 3120
        """)]
    [InlineData("B4", """
        3120 3120 3120
        A1 3120 | B1 3120 | C1 3120
        A2 3120 | B2 3120 | C2 3120
        A3 3120 | B3 3120 | C3 3120
        A4 3120 | _ 3120 | C4 3120
        _ 3120 | B4 3120 | _ 3120
        """)]
    public void TC006_InsertCellsDown_AddsRowsAtTheEnd(string cells, string expected)
    {
        var session = Open(Plain);
        Ok(session.InsertCells(Cells(session, cells.Split(',')), TableCellShift.Vertical));
        AssertDump(expected, session);
    }

    [Fact]
    public void TC007_InsertCellsDown_UsesEmptyCellsAtTheEnd()
    {
        var session = Open("A1|B1|C1\nA2|B2|C2\nA3|_|C3");
        Ok(session.InsertCells(Cells(session, "B1"), TableCellShift.Vertical));
        AssertDump("""
            3120 3120 3120
            A1 3120 | _ 3120 | C1 3120
            A2 3120 | B1 3120 | C2 3120
            A3 3120 | B2 3120 | C3 3120
            """, session);
    }

    [Fact]
    public void TC008_NewCells_AreFormattedLikeTheCellTheyStandBefore()
    {
        var xml = XElement.Parse(TableXmlWithNamespace(Plain));
        var cell = xml.Descendants(W + "tc").ElementAt(4); // B2
        cell.Element(W + "tcPr")!.Add(new XElement(W + "shd", new XAttribute(W + "val", "clear"), new XAttribute(W + "fill", "FFFF00")));
        cell.Element(W + "p")!.AddFirst(XElement.Parse($"<w:pPr xmlns:w=\"{W.NamespaceName}\"><w:jc w:val=\"center\"/><w:rPr><w:b/></w:rPr></w:pPr>"));
        foreach (var act in new Func<DocxSession, string, EditResult>[]
                 {
                     (s, id) => s.InsertCells(new[] { id }, TableCellShift.Horizontal),
                     (s, id) => s.InsertCells(new[] { id }, TableCellShift.Vertical),
                     (s, id) => s.SplitCell(id, 2, 2),
                     (s, id) => s.InsertTableRow(id, Position.After),
                     (s, id) => s.InsertTableColumn(id, Position.After),
                 })
        {
            var session = new DocxSession(Build(xml.ToString(SaveOptions.DisableFormatting)));
            var result = act(session, Cells(session, "B2")[0]);
            Ok(result);
            var centered = Table(session).Descendants(W + "tc").Where(tc => Val(tc.Element(W + "p")!.Element(W + "pPr"), "jc") == "center").ToList();
            Assert.True(centered.Count > 1);
            Assert.All(centered, tc => Assert.NotNull(tc.Element(W + "p")!.Element(W + "pPr")!.Element(W + "rPr")!.Element(W + "b")));
            Assert.Contains(centered, tc => !tc.Descendants(W + "t").Any());
            PackageValidation.AssertValid(session.Save(), DocumentFormat.OpenXml.FileFormatVersions.Office2007);
        }
    }

    private static string TableXmlWithNamespace(string rows) => TableXml(rows, 3120, 3120, 3120);

    // ── Delete ──

    [Theory]
    [InlineData("B2", """
        3120 3120 3120
        A1 3120 | B1 3120 | C1 3120
        A2 3120 | C2 3120 +1=3120
        A3 3120 | B3 3120 | C3 3120
        A4 3120 | B4 3120 | C4 3120
        """)]
    [InlineData("A2,B2,A3,B3", """
        3120 3120 3120
        A1 3120 | B1 3120 | C1 3120
        C2 3120 +2=6240
        C3 3120 +2=6240
        A4 3120 | B4 3120 | C4 3120
        """)]
    [InlineData("A2,B2,C2", """
        3120 3120 3120
        A1 3120 | B1 3120 | C1 3120
        A3 3120 | B3 3120 | C3 3120
        A4 3120 | B4 3120 | C4 3120
        """)]
    [InlineData("B1,B2,B3,B4", """
        3120 3120
        A1 3120 | C1 3120
        A2 3120 | C2 3120
        A3 3120 | C3 3120
        A4 3120 | C4 3120
        """)]
    public void TC010_DeleteCellsLeft(string cells, string expected)
    {
        var session = Open(Plain);
        var before = Dump(session);
        Ok(session.DeleteCells(Cells(session, cells.Split(',')), TableCellShift.Horizontal));
        AssertDump(expected, session);
        Assert.True(session.Undo());
        Assert.Equal(before, Dump(session));
    }

    [Fact]
    public void TC011_DeleteCellsLeft_WorksTheGridOutAgain_AndEveryCellTakesTheTable()
    {
        var session = Open("A1|B1|C1\nA2|B2|C2\nA3|B3|C3", 2000, 3000, 4000);
        Ok(session.DeleteCells(Cells(session, "B2"), TableCellShift.Horizontal));
        AssertDump("""
            2000 3000 1000 3000
            A1 2000 | B1 3000 | C1 4000*2
            A2 2000 | C2 4000*2 +1=3000
            A3 2000 | B3 3000 | C3 4000*2
            """, session);

        session = Open("A1|B1|C1");
        Ok(session.DeleteCells(Cells(session, "A1", "B1", "C1"), TableCellShift.Horizontal));
        Assert.Empty(DocumentXml(session.Save()).Descendants(W + "tbl"));
    }

    [Theory]
    [InlineData("B2", """
        3120 3120 3120
        A1 3120 | B1 3120 | C1 3120
        A2 3120 | B3 3120 | C2 3120
        A3 3120 | B4 3120 | C3 3120
        A4 3120 | _ 3120 | C4 3120
        """)]
    [InlineData("A2,B2,A3,B3", """
        3120 3120 3120
        A1 3120 | B1 3120 | C1 3120
        A4 3120 | B4 3120 | C2 3120
        _ 3120 | _ 3120 | C3 3120
        _ 3120 | _ 3120 | C4 3120
        """)]
    [InlineData("A2,B2,C2", """
        3120 3120 3120
        A1 3120 | B1 3120 | C1 3120
        A3 3120 | B3 3120 | C3 3120
        A4 3120 | B4 3120 | C4 3120
        _ 3120 | _ 3120 | _ 3120
        """)]
    public void TC012_DeleteCellsUp(string cells, string expected)
    {
        var session = Open(Plain);
        Ok(session.DeleteCells(Cells(session, cells.Split(',')), TableCellShift.Vertical));
        AssertDump(expected, session);
    }

    [Fact]
    public void TC013_AMergedCell_GoesWithAllItsRows()
    {
        var session = Open("A1|B1/B2^|C1\nA2|v|C2\nA3|B3|C3");
        Ok(session.DeleteCells(Cells(session, "B1/B2"), TableCellShift.Vertical));
        AssertDump("""
            3120 3120 3120
            A1 3120 | B3 3120 | C1 3120
            A2 3120 | _ 3120 | C2 3120
            A3 3120 | _ 3120 | C3 3120
            """, session);
    }

    [Fact]
    public void TC014_CellsThatDoNotLineUp_AreRefused_AndChangeNothing()
    {
        var session = Open("A1|B1|C1\nA2|B2*2\nA3|B3|C3");
        var before = Dump(session);
        long version = session.Version;
        var result = session.InsertCells(Cells(session, "B1"), TableCellShift.Vertical);
        Assert.False(result.Success);
        Assert.Equal(EditErrorCode.InvalidTableMerge, result.Error!.Code);
        Assert.Equal(version, session.Version);
        Assert.Equal(before, Dump(session));
    }

    // ── Split ──

    [Fact]
    public void TC020_SplitIntoColumns_WidensTheCellsAboveAndBelow()
    {
        var session = Open("A1|B1|C1\nA2|B2|C2\nA3|B3|C3");
        var result = session.SplitCell(Cells(session, "B2")[0], 1, 3);
        Ok(result);
        Assert.Equal(2, result.Created.Count);
        AssertDump("""
            3120 1040 1040 1040 3120
            A1 3120 | B1 3120*3 | C1 3120
            A2 3120 | B2 1040 | _ 1040 | _ 1040 | C2 3120
            A3 3120 | B3 3120*3 | C3 3120
            """, session);
        // The same split under it uses the columns there are.
        Ok(session.SplitCell(Cells(session, "B3")[0], 1, 3));
        AssertDump("""
            3120 1040 1040 1040 3120
            A1 3120 | B1 3120*3 | C1 3120
            A2 3120 | B2 1040 | _ 1040 | _ 1040 | C2 3120
            A3 3120 | B3 1040 | _ 1040 | _ 1040 | C3 3120
            """, session);
    }

    [Theory]
    [InlineData("1/2/3/4", 3, "1/2 1560 | 3 1560 | 4 1560")]
    [InlineData("1/2/3/4/5", 3, "1/2 1560 | 3/4 1560 | 5 1560")]
    [InlineData("1/2/3/4/5", 2, "1/2/3 2340 | 4/5 2340")]
    [InlineData("1/2/3/4/5/6/7", 3, "1/2/3 1560 | 4/5 1560 | 6/7 1560")]
    [InlineData("1", 2, "1 2340 | _ 2340")]
    public void TC021_SplitIntoColumns_SpreadsTheParagraphs(string text, int columns, string expected)
    {
        var session = Open($"{text}|B1\nA2|B2", 4680, 4680);
        Ok(session.SplitCell(Cells(session, text)[0], 1, columns));
        Assert.Equal(expected + " | B1 4680", Dump(session).Split('\n')[1]);
    }

    [Fact]
    public void TC022_SplitIntoRows_MergesTheCellsBeside()
    {
        var session = Open("A1|B1|C1\nA2|B2|C2\nA3|B3|C3");
        Ok(session.SplitCell(Cells(session, "B2")[0], 2, 2));
        AssertDump("""
            3120 1560 1560 3120
            A1 3120 | B1 3120*2 | C1 3120
            A2 3120^ | B2 1560 | _ 1560 | C2 3120^
            _ 3120v | _ 1560 | _ 1560 | _ 3120v
            A3 3120 | B3 3120*2 | C3 3120
            """, session);
    }

    [Fact]
    public void TC023_SplitIntoRows_BesideATallCell_LengthensIt_AndDividesARowHeight()
    {
        var session = Open("A1^|B1\nv|B2\nA3|B3", 4680, 4680);
        Ok(session.SetTableRowOptions(Cells(session, "B1")[0], new TableRowOptions { HeightTwips = 1200, HeightRule = TableRowHeightRule.AtLeast }));
        Ok(session.SplitCell(Cells(session, "B1")[0], 3, 1));
        AssertDump("""
            4680 4680
            A1 4680^ | B1 4680
            _ 4680v | _ 4680
            _ 4680v | _ 4680
            _ 4680v | B2 4680
            A3 4680 | B3 4680
            """, session);
        Assert.Equal(new[] { "400", "400", "400", null, null },
            Table(session).Elements(W + "tr").Select(row => Val(row.Element(W + "trPr"), "trHeight")));
    }

    [Theory]
    [InlineData(2, 1, "A 4680^ | B1 4680\n_ 4680v | B2 4680\n_ 4680^ | B3 4680\n_ 4680v | B4 4680")]
    [InlineData(4, 1, "A 4680 | B1 4680\n_ 4680 | B2 4680\n_ 4680 | B3 4680\n_ 4680 | B4 4680")]
    [InlineData(1, 2, "A 2340^ | _ 2340^ | B1 4680\n_ 2340v | _ 2340v | B2 4680\n_ 2340v | _ 2340v | B3 4680\n_ 2340v | _ 2340v | B4 4680")]
    [InlineData(2, 2, "A 2340^ | _ 2340^ | B1 4680\n_ 2340v | _ 2340v | B2 4680\n_ 2340^ | _ 2340^ | B3 4680\n_ 2340v | _ 2340v | B4 4680")]
    public void TC024_ACellMergedOverRows_SplitsAlongThoseRows(int rows, int columns, string expected)
    {
        var session = Open("A^|B1\nv|B2\nv|B3\nv|B4", 4680, 4680);
        Ok(session.SplitCell(Cells(session, "A")[0], rows, columns));
        AssertDump((columns == 1 ? "4680 4680\n" : "2340 2340 4680\n") + expected, session);
    }

    [Theory]
    [InlineData(3, 1)] // not a divisor of the four rows
    [InlineData(1, 1)]
    [InlineData(0, 2)]
    [InlineData(1, 500)]
    public void TC025_SplitsThatCannotBe_AreRefused(int rows, int columns)
    {
        var session = Open("A^|B1\nv|B2\nv|B3\nv|B4", 4680, 4680);
        long version = session.Version;
        var result = session.SplitCell(Cells(session, "A")[0], rows, columns);
        Assert.False(result.Success);
        Assert.Equal(EditErrorCode.InvalidTableMerge, result.Error!.Code);
        Assert.Equal(version, session.Version);
    }

    [Fact]
    public void TC026_MergeThenSplit_SharesTheWholeWidth()
    {
        var session = Open(Plain);
        Ok(session.MergeCells(Cells(session, "A2")[0], 2, 2));
        Ok(session.SplitCell(Cells(session, "A2/B2/A3/B3")[0], 1, 3));
        AssertDump("""
            2080 1040 1040 2080 3120
            A1 3120*2 | B1 3120*2 | C1 3120
            A2/B2 2080^ | A3 2080*2^ | B3 2080^ | C2 3120
            _ 2080v | _ 2080*2v | _ 2080v | C3 3120
            A4 3120*2 | B4 3120*2 | C4 3120
            """, session);
    }

    // ── Changes tracked, notes, bookmarks ──

    [Fact]
    public void TC030_WithChangesTracked_CellsAreNotMoved()
    {
        var session = OpenTracked(Plain);
        var cell = Cells(session, "B2");
        foreach (var result in new[]
                 {
                     session.InsertCells(cell, TableCellShift.Horizontal), session.DeleteCells(cell, TableCellShift.Vertical),
                     session.SplitCell(cell[0], 1, 2),
                 })
        {
            Assert.False(result.Success);
            Assert.Equal(EditErrorCode.TrackedOperationUnsupported, result.Error!.Code);
        }
    }

    [Fact]
    public void TC031_CellsOfTwoTables_AreRefused()
    {
        var session = new DocxSession(Build(TableXml("A1|B1", 3000, 3000) + "<w:p/>" + TableXml("X1|Y1", 3000, 3000)));
        var tables = session.Project().AnchorIndex.Values.Where(t => t.Anchor.Kind == "tbl").Select(t => t.Anchor.Id).ToList();
        var ids = tables.Select(t => session.GetTableMetadata(t).Metadata!.Rows[0].Cells[0].Anchor.Id).ToArray();
        var result = session.DeleteCells(ids, TableCellShift.Horizontal);
        Assert.False(result.Success);
        Assert.Equal(EditErrorCode.InvalidTableMerge, result.Error!.Code);
        Assert.Equal(EditErrorCode.AnchorNotFound, session.DeleteCells(Array.Empty<string>(), TableCellShift.Horizontal).Error!.Code);
    }

    // ── Borders of some cells ──

    /// <summary>Each cell's own borders, as T, L, B, R with - for a removed line.</summary>
    private static string Borders(DocxSession session) => string.Join("\n", Table(session).Elements(W + "tr").Select(row =>
        string.Join(" | ", row.Elements(W + "tc").Select(tc =>
        {
            var own = tc.Element(W + "tcPr")!.Element(W + "tcBorders");
            return own is null ? "." : string.Concat(own.Elements().Select(e =>
                e.Name.LocalName[..1].ToUpperInvariant() + ((string?)e.Attribute(W + "val") == "nil" ? "-" : "")));
        }))));

    [Theory]
    [InlineData(TableBorderScope.All, "none", ". | B- | B- | .\nR- | T-L-B-R- | T-L-B-R- | L-\nR- | T-L-B-R- | T-L-B-R- | L-\n. | T- | T- | .")]
    [InlineData(TableBorderScope.All, "single", ". | B | B | .\nR | TLBR | TLBR | L\nR | TLBR | TLBR | L\n. | T | T | .")]
    [InlineData(TableBorderScope.Outside, "single", ". | B | B | .\nR | TL | TR | L\nR | LB | BR | L\n. | T | T | .")]
    [InlineData(TableBorderScope.Inside, "single", ". | . | . | .\n. | BR | LB | .\n. | TR | TL | .\n. | . | . | .")]
    public void TC035_BordersOfSomeCells(TableBorderScope scope, string style, string expected)
    {
        var session = Open("A1|B1|C1|D1\nA2|B2|C2|D2\nA3|B3|C3|D3\nA4|B4|C4|D4", 2340, 2340, 2340, 2340);
        var cells = Cells(session, "B2", "C2", "B3", "C3");
        Ok(session.SetCellBorders(cells, new TableBorderSpec { Scope = scope, Style = style }));
        Assert.Equal(expected, Borders(session));
        PackageValidation.AssertValid(session.Save(), DocumentFormat.OpenXml.FileFormatVersions.Office2007);
        Ok(session.SetCellBorders(cells, new TableBorderSpec { Style = "inherit" }));
        Assert.Empty(Table(session).Descendants(W + "tcBorders"));
    }

    [Fact]
    public void TC036_BordersOfAMergedCell_AndTracked()
    {
        var session = Open("A1|B1^|C1\nA2|v|C2\nA3|B3|C3");
        Ok(session.SetCellBorders(Cells(session, "B1"), new TableBorderSpec { Style = "none" }));
        Assert.Equal("R- | T-L-B-R- | L-\nR- | L-B-R- | L-\n. | T- | .", Borders(session));

        session = OpenTracked("A1|B1");
        Ok(session.SetCellBorders(Cells(session, "A1"), new TableBorderSpec { Style = "double", Size = 12, Color = "FF0000" }));
        Assert.Equal(2, Table(session).Descendants(W + "tcPrChange").Count());
        var rejected = DocumentXml(RevisionProcessor.RejectRevisions(new WmlDocument("t.docx", session.Save())).DocumentByteArray);
        Assert.Empty(rejected.Descendants(W + "tcBorders"));
    }

    // ── Text direction ──

    [Fact]
    public void TC040_TurnedText_MakesTheRowHighEnough_AsWordDoes()
    {
        var session = Open("A1|B1^|C1\nA2|v|C2\nA3|B3|C3");
        Ok(session.SetTableRowOptions(Cells(session, "A3")[0], new TableRowOptions { HeightTwips = 600, HeightRule = TableRowHeightRule.Exact }));
        Ok(session.SetCellTextDirection(Cells(session, "B1", "A3"), TableTextDirection.Up));
        var rows = Table(session).Elements(W + "tr").ToList();
        string? Direction(int row, int cell) => Val(rows[row].Elements(W + "tc").ElementAt(cell).Element(W + "tcPr"), "textDirection");
        Assert.Equal("btLr", Direction(0, 1));
        Assert.Null(Direction(1, 1));                                  // the merge's other row
        Assert.Null(rows[0].Element(W + "trPr"));                       // a tall cell leaves its rows alone
        Assert.Equal("btLr", Direction(2, 0));
        Assert.Equal("1134", Val(rows[2].Element(W + "trPr"), "trHeight"));
        Assert.Equal("exact", Val(rows[2].Element(W + "trPr"), "trHeight", "hRule"));
        Assert.NotNull(rows[2].Element(W + "trPr")!.Element(W + "cantSplit"));
        var indents = Table(session).Descendants(W + "ind").ToList();
        Assert.Equal(2, indents.Count); // B1's and A3's paragraph
        Assert.All(indents, ind => Assert.Equal("113 113", (string?)ind.Attribute(W + "left") + " " + (string?)ind.Attribute(W + "right")));
        PackageValidation.AssertValid(session.Save(), DocumentFormat.OpenXml.FileFormatVersions.Office2007);

        Ok(session.SetCellTextDirection(Cells(session, "A3"), TableTextDirection.Down));
        Assert.Equal("tbRl", Table(session).Descendants(W + "textDirection").Last().Attribute(W + "val")!.Value);
        Ok(session.SetCellTextDirection(Cells(session, "A3", "B1"), TableTextDirection.Horizontal));
        Assert.Empty(Table(session).Descendants(W + "textDirection"));
        Assert.Empty(Table(session).Descendants(W + "ind"));
        Assert.Equal("1134", Val(Table(session).Elements(W + "tr").Last().Element(W + "trPr"), "trHeight"));
    }

    [Fact]
    public void TC041_TurnedText_Tracked_RejectsBack()
    {
        var session = OpenTracked("A1|B1");
        var before = Dump(session);
        Ok(session.SetCellTextDirection(Cells(session, "A1"), TableTextDirection.Down));
        var table = Table(session);
        Assert.Single(table.Descendants(W + "tcPrChange"));
        Assert.Single(table.Descendants(W + "trPrChange"));
        PackageValidation.AssertValid(session.Save(), DocumentFormat.OpenXml.FileFormatVersions.Office2007);
        var rejected = DocumentXml(RevisionProcessor.RejectRevisions(new WmlDocument("t.docx", session.Save())).DocumentByteArray);
        Assert.Empty(rejected.Descendants(W + "textDirection"));
        Assert.Empty(rejected.Descendants(W + "trHeight"));
        Assert.Empty(rejected.Descendants(W + "ind"));
        Assert.Equal(before, Dump(new DocxSession(RevisionProcessor.RejectRevisions(new WmlDocument("t.docx", session.Save())).DocumentByteArray)));
    }

    [Theory]
    [InlineData(TableTextDirection.Up, "up", "rotate(-90deg)")]
    [InlineData(TableTextDirection.Down, "down", "rotate(90deg)")]
    public void TC042_TurnedText_IsDrawnTurned(TableTextDirection direction, string name, string turn)
    {
        var session = Open("A1|B1");
        Ok(session.SetCellTextDirection(Cells(session, "A1"), direction));
        Ok(session.SetCellProperties(Cells(session, "A1")[0], new CellPropertiesOp { VerticalAlignment = "center" }));
        var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("t.docx", session.Save()), new WmlToHtmlConverterSettings { FabricateCssClasses = false });
        var box = html.Descendants().Single(e => (string?)e.Attribute("data-docx-cell-direction") == name);
        Assert.Equal("td", box.Parent!.Name.LocalName);
        Assert.Contains("position: relative", (string?)box.Parent.Attribute("style"));
        Assert.Contains(turn, (string?)box.Elements().Single().Attribute("style"));
        Assert.Contains("align-content: safe center", (string?)box.Elements().Single().Attribute("style"));
        Assert.Equal("A1", box.Value.Trim());
        Assert.Single(html.Descendants().Attributes("data-docx-cell-direction"));
    }

    // ── AutoFit ──

    [Fact]
    public void TC050_AutoFit_WritesWhatWordWrites()
    {
        var session = Open("A1|B1|C1\nA2|B2*2", 2400, 3600, 3600);
        var cell = Cells(session, "A1")[0];
        string Widths() => string.Join(" ", Table(session).Descendants(W + "tcW").Select(w => (string?)w.Attribute(W + "w") + w.Attribute(W + "type")!.Value));
        XElement TblPr() => Table(session).Element(W + "tblPr")!;

        Ok(session.AutoFitTable(cell, TableAutoFit.Contents, new[] { 510, 1889, 497 }));
        Assert.Equal("0auto 0auto 0auto 0auto 0auto", Widths());
        Assert.Equal("auto", Val(TblPr(), "tblW", "type"));
        Assert.Null(TblPr().Element(W + "tblLayout"));
        Assert.Equal(new[] { "510", "1889", "497" }, Table(session).Descendants(W + "gridCol").Select(c => (string?)c.Attribute(W + "w")));
        Assert.True(session.Undo());

        Ok(session.AutoFitTable(cell, TableAutoFit.Window));
        Assert.Equal("1250pct 1875pct 1875pct 1250pct 3750pct", Widths());
        Assert.Equal("5000", Val(TblPr(), "tblW", "w"));
        Assert.Equal("pct", Val(TblPr(), "tblW", "type"));
        Assert.Null(TblPr().Element(W + "tblLayout"));

        Ok(session.AutoFitTable(cell, TableAutoFit.Fixed, new[] { 2000, 3000, 3000 }));
        Assert.Equal("2000dxa 3000dxa 3000dxa 2000dxa 6000dxa", Widths());
        Assert.Equal("8000", Val(TblPr(), "tblW", "w"));
        Assert.Equal("fixed", Val(TblPr(), "tblLayout", "type"));
        PackageValidation.AssertValid(session.Save(), DocumentFormat.OpenXml.FileFormatVersions.Office2007);

        Assert.Equal(EditErrorCode.InvalidTableStyling, session.AutoFitTable(cell, TableAutoFit.Fixed, new[] { 1 }).Error!.Code);
    }

    [Fact]
    public void TC051_AutoFit_Tracked_RejectsBack()
    {
        var session = OpenTracked("A1|B1", 3000, 3000);
        var before = Dump(session);
        Ok(session.AutoFitTable(Cells(session, "A1")[0], TableAutoFit.Contents, new[] { 700, 700 }));
        Assert.Single(Table(session).Descendants(W + "tblPrChange"));
        Assert.Equal(before, Dump(new DocxSession(RevisionProcessor.RejectRevisions(new WmlDocument("t.docx", session.Save())).DocumentByteArray)));
    }
}
