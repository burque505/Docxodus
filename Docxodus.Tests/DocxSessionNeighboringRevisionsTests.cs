// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Internal;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// (dAHKxodus fork) How many changes marks of several dates are (<see cref="DocxSessionSettings.NeighboringRevisionsAsOne"/>).
/// The numbers are Word 16's for the same documents (docs/ooxml_corner_cases.md, "Neighboring changes of different dates").
/// </summary>
public sealed class DocxSessionNeighboringRevisionsTests
{
    private const string Ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static int s_id = 100;

    private static string At(string minute, string author) => $"w:id=\"{++s_id}\" w:author=\"{author}\" w:date=\"2026-03-01T10:{minute}:00Z\"";
    private static string Run(string text, string look = "") => $"<w:r>{look}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";
    private static string Ins(string text, string minute, string author = "One", string look = "") => $"<w:ins {At(minute, author)}>{Run(text, look)}</w:ins>";
    private static string Del(string text, string minute, string author = "One") =>
        $"<w:del {At(minute, author)}><w:r><w:delText xml:space=\"preserve\">{text}</w:delText></w:r></w:del>";
    private static string Bold(string text, string minute) => Run(text, $"<w:rPr><w:b/><w:rPrChange {At(minute, "One")}><w:rPr/></w:rPrChange></w:rPr>");
    private static string Added(string minute) => $"<w:pPr><w:rPr><w:ins {At(minute, "One")}/></w:rPr></w:pPr>";
    private static string P(string content, string mark = "") => $"<w:p>{mark}{content}</w:p>";
    private static string Row(string a, string b, string mark = "") => "<w:tr>" + mark
        + string.Concat(new[] { a, b }.Select(cell => $"<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>{cell}</w:tc>")) + "</w:tr>";
    private static string RowMark(string kind, string minute) => $"<w:trPr><w:{kind} {At(minute, "One")}/></w:trPr>";
    private static string Table(params string[] rows) => "<w:tbl><w:tblPr><w:tblW w:w=\"6000\" w:type=\"dxa\"/></w:tblPr>"
        + "<w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>" + string.Concat(rows) + "</w:tbl>";

    private static string Content(string name)
    {
        string Words(string changes) => P(Run("Words ") + changes + Run(" end."));
        string plain = Row(P(Run("a")), P(Run("b")));
        return name switch
        {
            "two insertions" => Words(Ins("one", "10") + Ins("two", "11")),
            "two insertions, one of them bold" => Words(Ins("one", "10") + Ins("two", "11", look: "<w:rPr><w:b/></w:rPr>")),
            "two insertions of two people" => Words(Ins("one", "10") + Ins("two", "10", "Two")),
            "two insertions with text between" => Words(Ins("one", "10") + Run("x") + Ins("two", "11")),
            "a bookmark between two insertions" => Words(Ins("one", "10") + "<w:bookmarkStart w:id=\"1\" w:name=\"x\"/>" + Ins("two", "11") + "<w:bookmarkEnd w:id=\"1\"/>"),
            "two deletions" => Words(Del("one", "10") + Del("two", "11")),
            "a deletion, then an insertion" => Words(Del("one", "10") + Ins("two", "10")),
            "an insertion, a deletion and an insertion" => Words(Ins("one", "10") + Del("two", "10") + Ins("three", "10")),
            "typed over an Enter" => P(Run("Words ") + Ins("one", "10"), Added("11")) + P(Ins("two", "12") + Run("end.")),
            "three added paragraphs" => P(Run("Words")) + P(Ins("one", "10"), Added("11")) + P(Ins("two", "12"), Added("13")) + P(Ins("three", "14"), Added("15")) + P(Run("end.")),
            "two empty added paragraphs" => P(Run("Words")) + P("", Added("11")) + P("", Added("13")) + P(Run("end.")),
            "the end of a paragraph and the start of the next" => P(Run("Words ") + Ins("one", "10")) + P(Ins("two", "10") + Run("end.")),
            "an added row with text typed later" => Table(plain, Row(P(Ins("one", "11"), Added("10")), P(Ins("two", "12"), Added("10")), RowMark("ins", "10")), plain) + P(Run("end.")),
            "two added rows" => Table(plain, Row(P(""), P(""), RowMark("ins", "10")), Row(P(""), P(""), RowMark("ins", "11")), plain) + P(Run("end.")),
            "two deleted rows" => Table(plain, Row(P(Del("x", "10")), P(Del("y", "10")), RowMark("del", "10")), Row(P(Del("z", "11")), P(Del("w", "11")), RowMark("del", "11")), plain) + P(Run("end.")),
            "typed in two neighboring cells" => Table(Row(P(Run("a") + Ins("one", "10")), P(Ins("two", "10") + Run("b")))) + P(Run("end.")),
            "bold, twice" => Words(Bold("one", "10") + Bold("two", "11")),
            "in a content control and on both sides of it" => Words(Ins("one", "10") + "<w:sdt><w:sdtPr><w:id w:val=\"5\"/><w:text/></w:sdtPr><w:sdtContent>" + Ins("mid", "11") + "</w:sdtContent></w:sdt>" + Ins("two", "12")),
            "in a link and on both sides of it" => Words(Ins("one", "10") + "<w:hyperlink w:anchor=\"x\">" + Ins("mid", "11") + "</w:hyperlink>" + Ins("two", "12")),
            "twice in one link" => Words("<w:hyperlink w:anchor=\"x\">" + Ins("one", "10") + Run("x") + Ins("two", "11") + "</w:hyperlink>"),
            _ => throw new ArgumentException(name),
        };
    }

    private static DocxSession Open(string content, bool asOne = true)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            using var writer = new StreamWriter(doc.AddMainDocumentPart().GetStream(FileMode.Create));
            writer.Write($"<w:document xmlns:w=\"{Ns}\"><w:body>{content}<w:sectPr/></w:body></w:document>");
        }
        return new DocxSession(stream.ToArray(), new DocxSessionSettings { NeighboringRevisionsAsOne = asOne });
    }

    /// <summary><paramref name="asOne"/>: Word's number, and <paramref name="left"/> what it has left once the first is
    /// accepted; <paramref name="byDate"/>: the number without the setting.</summary>
    [Theory]
    [InlineData("two insertions", 1, 0, 2)]
    [InlineData("two insertions, one of them bold", 1, 0, 2)]
    [InlineData("two insertions of two people", 2, 1, 2)]
    [InlineData("two insertions with text between", 2, 1, 2)]
    [InlineData("a bookmark between two insertions", 1, 0, 2)]
    [InlineData("two deletions", 1, 0, 2)]
    [InlineData("a deletion, then an insertion", 2, 1, 2)]
    [InlineData("an insertion, a deletion and an insertion", 3, 2, 3)]
    [InlineData("typed over an Enter", 1, 0, 3)]
    [InlineData("three added paragraphs", 1, 0, 6)]
    [InlineData("two empty added paragraphs", 1, 0, 2)]
    [InlineData("the end of a paragraph and the start of the next", 2, 1, 2)]
    [InlineData("an added row with text typed later", 1, 0, 3)]
    [InlineData("two added rows", 1, 0, 2)]
    [InlineData("two deleted rows", 1, 0, 2)]
    [InlineData("typed in two neighboring cells", 2, 1, 2)]
    [InlineData("bold, twice", 1, 0, 2)]
    [InlineData("in a content control and on both sides of it", 3, 2, 3)]
    [InlineData("in a link and on both sides of it", 3, 2, 3)]
    [InlineData("twice in one link", 2, 1, 2)]
    public void Neighboring_marks_are_one_change_as_in_Word(string name, int asOne, int left, int byDate)
    {
        var content = Content(name);
        using (var dated = Open(content, asOne: false)) Assert.Equal(byDate, dated.ListRevisions().Count);
        foreach (var accept in new[] { true, false })
        {
            using var session = Open(content);
            var listed = session.ListRevisions();
            Assert.Equal(asOne, listed.Count);
            Assert.All(listed, entry => Assert.Equal(RevisionResolutionStatus.Supported, entry.ResolutionStatus));
            var first = listed[0].Id;
            Assert.True((accept ? session.AcceptRevision(first) : session.RejectRevision(first)).Success);
            Assert.Equal(left, session.ListRevisions().Count);
            PackageValidation.AssertValid(session.Save(), FileFormatVersions.Office2019);
            Assert.True(session.Undo());
            Assert.Equal(asOne, session.ListRevisions().Count);
        }
    }

    [Fact]
    public void All_of_them_go_together_and_the_setting_crosses_the_wire()
    {
        var settings = DocxSessionJson.ParseSettings("{\"neighboringRevisionsAsOne\":true}");
        Assert.True(settings.NeighboringRevisionsAsOne);
        Assert.False(DocxSessionJson.ParseSettings("{}").NeighboringRevisionsAsOne);
        using var session = Open(Content("three added paragraphs") + Content("two deletions"));
        Assert.Equal(new[] { "onetwothree", "onetwo" }, session.ListRevisions().Select(entry => entry.Text.Replace("\n", "").Replace("¶", "")));
        Assert.True(session.RejectAllRevisions().Success);
        Assert.Empty(session.ListRevisions());
    }
}
