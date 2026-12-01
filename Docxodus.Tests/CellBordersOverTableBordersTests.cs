using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Xunit;
using Wp = DocumentFormat.OpenXml.Wordprocessing;

namespace Docxodus.Tests;

/// <summary>
/// A cell's own w:tcBorders outrank the table's, as in Word, even the table's direct w:tblBorders.
/// A styled table whose tblPr set every border nil used to hide the borders a cell gave itself: the
/// table's borders, copied onto each cell, kept their direct-formatting mark and won the merge.
/// </summary>
public class CellBordersOverTableBordersTests
{
    private static byte[] Fixture(bool styled)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            T Blue<T>() where T : Wp.BorderType, new() => new T { Val = Wp.BorderValues.Single, Size = 4, Color = "0000FF" };
            T Red<T>() where T : Wp.BorderType, new() => new T { Val = Wp.BorderValues.Single, Size = 12, Color = "FF0000" };
            T Nil<T>() where T : Wp.BorderType, new() => new T { Val = Wp.BorderValues.Nil };
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Wp.Styles(new Wp.Style(
                new Wp.StyleName { Val = "Grid" },
                new Wp.StyleTableProperties(new Wp.TableBorders(Blue<Wp.TopBorder>(), Blue<Wp.LeftBorder>(), Blue<Wp.BottomBorder>(),
                    Blue<Wp.RightBorder>(), Blue<Wp.InsideHorizontalBorder>(), Blue<Wp.InsideVerticalBorder>())))
            { Type = Wp.StyleValues.Table, StyleId = "Grid" });
            Wp.TableCell Cell(string text, bool ownBorders)
            {
                var properties = new Wp.TableCellProperties(new Wp.TableCellWidth { Width = "2000", Type = Wp.TableWidthUnitValues.Dxa });
                if (ownBorders)
                    properties.Append(new Wp.TableCellBorders(Red<Wp.TopBorder>(), Red<Wp.LeftBorder>(), Red<Wp.BottomBorder>(), Red<Wp.RightBorder>()));
                return new Wp.TableCell(properties, new Wp.Paragraph(new Wp.Run(new Wp.Text(text))));
            }
            var tableProperties = new Wp.TableProperties();
            if (styled) tableProperties.Append(new Wp.TableStyle { Val = "Grid" });
            tableProperties.Append(new Wp.TableBorders(Nil<Wp.TopBorder>(), Nil<Wp.LeftBorder>(), Nil<Wp.BottomBorder>(),
                Nil<Wp.RightBorder>(), Nil<Wp.InsideHorizontalBorder>(), Nil<Wp.InsideVerticalBorder>()));
            var table = new Wp.Table(tableProperties,
                new Wp.TableGrid(new Wp.GridColumn { Width = "2000" }, new Wp.GridColumn { Width = "2000" }),
                new Wp.TableRow(Cell("OWN", true), Cell("NONE", false)));
            main.Document = new Wp.Document(new Wp.Body(table, new Wp.Paragraph()));
        }
        return stream.ToArray();
    }

    private static string CellStyle(XElement html, string text) =>
        (string?)html.Descendants().First(e => e.Name.LocalName == "td" && e.Value.Contains(text)).Attribute("style") ?? "";

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ACellsOwnBorders_ShowThroughNilTableBorders(bool styled)
    {
        var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("borders.docx", Fixture(styled)),
            new WmlToHtmlConverterSettings { FabricateCssClasses = false });
        var own = CellStyle(html, "OWN");
        foreach (var side in new[] { "top", "right", "bottom", "left" })
            Assert.Contains($"border-{side}: solid #FF0000 1.5pt", own);
        // The cell without borders of its own keeps the table's nil: no style border shows.
        Assert.DoesNotContain("#0000FF", CellStyle(html, "NONE"));
    }
}
