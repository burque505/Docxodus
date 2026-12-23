#nullable enable

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Table of authorities: <see cref="DocxSession.MarkCitation"/>, <see cref="DocxSession.MarkAllCitations"/>,
/// <see cref="DocxSession.ListCitations"/>, and <see cref="DocxSession.UpdateFields"/> building a <c>TOA</c>
/// field's table as Word builds it. The expectations are Word's own, read off documents Word made (two are
/// fixtures here: updated with Word's pages, they do not change). Test IDs use the TA0xx range.
/// </summary>
public class DocxSessionTableOfAuthoritiesTests
{
    private static readonly XNamespace W = DocxSessionUpdateFieldsTests.W;

    /// <summary>A document of these paragraphs; a paragraph is its runs, each (text, italic).</summary>
    private static DocxSession Doc(params (string Text, bool Italic)[][] paragraphs) => new(Bytes(paragraphs));

    private static byte[] Bytes(params (string Text, bool Italic)[][] paragraphs)
    {
        var stream = new MemoryStream();
        stream.Write(DocxSessionTests.BuildDS001_SimpleTwoParagraphs());
        stream.Position = 0;
        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var part = document.MainDocumentPart!;
            var xml = part.GetXDocument();
            var body = xml.Root!.Element(W + "body")!;
            body.Elements(W + "p").Remove();
            var sectPr = body.Element(W + "sectPr");
            foreach (var runs in paragraphs)
            {
                var p = new XElement(W + "p", runs.Select(r => new XElement(W + "r",
                    r.Italic ? new XElement(W + "rPr", new XElement(W + "i")) : null,
                    new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), r.Text))));
                if (sectPr is null) body.Add(p); else sectPr.AddBeforeSelf(p);
            }
            part.PutXDocument();
        }
        return stream.ToArray();
    }

    private static (string, bool)[] P(string text) => new[] { (text, false) };

    private static string[] Paragraphs(DocxSession session) => DocxSessionUpdateFieldsTests.BodyParagraphs(session);

    private static DocumentRange Range(DocxSession session, string anchor, string text, string selected)
    {
        int start = text.IndexOf(selected, StringComparison.Ordinal);
        Assert.True(start >= 0, $"'{selected}' not in '{text}'");
        return new DocumentRange(anchor, start, anchor, start + selected.Length);
    }

    /// <summary>Every field instruction of the body, trimmed, in order.</summary>
    private static List<string> Instructions(XElement body)
    {
        var list = new List<string>();
        foreach (var p in body.DescendantsAndSelf(W + "p"))
        {
            var current = new System.Text.StringBuilder();
            bool open = false;
            foreach (var e in p.Descendants())
            {
                if (e.Name == W + "fldChar")
                {
                    var type = (string?)e.Attribute(W + "fldCharType");
                    if (type == "begin") { open = true; current.Clear(); }
                    else if (open && type is "separate" or "end") { list.Add(current.ToString().Trim()); open = false; }
                }
                else if (e.Name == W + "instrText" && open) current.Append(e.Value);
                else if (e.Name == W + "fldSimple") list.Add(((string?)e.Attribute(W + "instr") ?? "").Trim());
            }
        }
        return list;
    }

    private static string Style(XElement p) => (string?)p.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val") ?? "";

    /// <summary>The table's paragraphs: from the one its field begins in to the one before its end's
    /// (its end in a paragraph of its own), as (style, text) with italic runs in [brackets].</summary>
    private static List<(string Style, string Text)> Table(XElement body, string instructionStart)
    {
        var paragraphs = body.Elements(W + "p").ToList();
        int first = paragraphs.FindIndex(p => p.Descendants(W + "instrText").Any(t => t.Value.Trim().StartsWith(instructionStart, StringComparison.Ordinal)));
        Assert.True(first >= 0, "no field " + instructionStart);
        var rows = new List<(string, string)>();
        for (int i = first; i < paragraphs.Count; i++)
        {
            var p = paragraphs[i];
            var text = string.Concat(p.Descendants(W + "r").Where(r => r.Element(W + "instrText") is null && r.Element(W + "fldChar") is null)
                .Select(r => (r.Element(W + "rPr")?.Element(W + "i") is not null ? "[" : "")
                    + DocxSessionUpdateFieldsTests.Text(r)
                    + (r.Element(W + "rPr")?.Element(W + "i") is not null ? "]" : "")));
            bool ends = p.Descendants(W + "fldChar").Any(f => (string?)f.Attribute(W + "fldCharType") == "end");
            // (Word's chained tables: the paragraph a table ends in is the next one's heading)
            bool next = ends && i > first && p.Descendants(W + "fldChar").Any(f => (string?)f.Attribute(W + "fldCharType") == "begin");
            if (!next && (text.Length > 0 || !ends)) rows.Add((Style(p), text));
            if (ends && i > first) break;
            if (ends && i == first && !p.Descendants(W + "fldChar").Skip(1).Any(f => (string?)f.Attribute(W + "fldCharType") == "begin")) break;
        }
        return rows;
    }

    // ─── Marking ────────────────────────────────────────────────────────

    [Fact]
    public void TA001_MarkCitation_WritesWordsTaFieldRightAfterTheSelection_WithItsFormatting()
    {
        using var session = Doc(P("Brief."), new[] { ("Page 2. The court in ", false), ("Smith v. Jones", true), (", 123 F.3d 456 (1999) held so.", false) });
        var p = Paragraphs(session)[1];
        const string text = "Page 2. The court in Smith v. Jones, 123 F.3d 456 (1999) held so.";

        // (a double-clicked selection takes the space after it: the mark goes before that space, as Word's does)
        var result = session.MarkCitation(Range(session, p, text, "Smith v. Jones, 123 F.3d 456 (1999) "),
            new CitationOptions { ShortCitation = "Smith" });

        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal(1, session.UndoCount);
        var paragraph = DocxSessionUpdateFieldsTests.Body(session).Elements(W + "p").ElementAt(1);
        Assert.Equal("TA \\l \"Smith v. Jones, 123 F.3d 456 (1999)\" \\s \"Smith\" \\c 1", Assert.Single(Instructions(paragraph)));
        // No result: begin and end, nothing between but the code.
        Assert.Equal(new[] { "begin", "end" }, paragraph.Descendants(W + "fldChar").Select(f => (string?)f.Attribute(W + "fldCharType")));
        var runs = paragraph.Elements(W + "r").ToList();
        int begin = runs.FindIndex(r => r.Element(W + "fldChar") is not null);
        Assert.Equal("Page 2. The court in Smith v. Jones, 123 F.3d 456 (1999)",
            string.Concat(runs.Take(begin).Select(DocxSessionUpdateFieldsTests.Text)));
        // The case name is italic in the code, as Word keeps it for the table.
        var italic = runs.Where(r => r.Element(W + "instrText") is not null && r.Element(W + "rPr")?.Element(W + "i") is not null).ToList();
        Assert.Equal("Smith v. Jones", Assert.Single(italic).Element(W + "instrText")!.Value);

        var citation = Assert.Single(session.ListCitations());
        Assert.Equal(("Smith", "Smith v. Jones, 123 F.3d 456 (1999)", AuthorityCategory.Cases, 1, p),
            (citation.ShortCitation, citation.LongCitation, citation.Category, citation.Marks, citation.FirstAnchorId));
    }

    [Fact]
    public void TA002_AQuoteInACitation_IsWrittenAsWordWritesIt_AndReadBack()
    {
        using var session = Doc(P("Doe says so."));
        var p = Paragraphs(session)[0];

        Assert.True(session.MarkCitation(new DocumentRange(p, 12, p, 12), new CitationOptions
        {
            ShortCitation = "Doe",
            LongCitation = "Doe, \"Quoted Title,\" 1 L. Rev. 2 (2020)",
            Category = AuthorityCategory.OtherAuthorities,
        }).Success);

        Assert.Equal("TA \\l \"Doe, \\\"Quoted Title,\\\" 1 L. Rev. 2 (2020)\" \\s \"Doe\" \\c 3",
            Assert.Single(Instructions(DocxSessionUpdateFieldsTests.Body(session))));
        var citation = Assert.Single(session.ListCitations());
        Assert.Equal("Doe, \"Quoted Title,\" 1 L. Rev. 2 (2020)", citation.LongCitation);
        Assert.Equal(AuthorityCategory.OtherAuthorities, citation.Category);
    }

    [Fact]
    public void TA003_MarkAll_MarksEachLaterCitationOnce()
    {
        const string first = "In Smith v. Jones, 1 F. 2 (1999), the court ruled.";
        using var session = Doc(P(first), P("Smith again."), P("Smithson is someone else; Smith said."));
        var ps = Paragraphs(session);
        Assert.True(session.MarkCitation(Range(session, ps[0], first, "Smith v. Jones, 1 F. 2 (1999)"),
            new CitationOptions { ShortCitation = "Smith" }).Success);

        var result = session.MarkAllCitations(new CitationOptions { ShortCitation = "Smith" });

        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal(2, session.UndoCount);
        var body = DocxSessionUpdateFieldsTests.Body(session);
        // (not the short form inside its own long citation, not "Smithson")
        Assert.Equal(new[] { "TA \\l \"Smith v. Jones, 1 F. 2 (1999)\" \\s \"Smith\" \\c 1", "TA \\s \"Smith\"", "TA \\s \"Smith\"" }, Instructions(body));
        var third = body.Elements(W + "p").ElementAt(2).Elements(W + "r").ToList();
        Assert.Equal("Smithson is someone else; Smith",
            string.Concat(third.TakeWhile(r => r.Element(W + "fldChar") is null).Select(DocxSessionUpdateFieldsTests.Text)));
        Assert.Equal(3, Assert.Single(session.ListCitations()).Marks);

        // Again: nothing left to mark, no undo step.
        Assert.True(session.MarkAllCitations(new CitationOptions { ShortCitation = "Smith" }).Success);
        Assert.Equal(2, session.UndoCount);
    }

    [Fact]
    public void TA004_MarkAll_WithNothingMarkedYet_MarksTheFirstInFull()
    {
        using var session = Doc(P("See NMSA 1978, § 47-8-3."), P("Again NMSA 1978, § 47-8-3 applies."));

        Assert.True(session.MarkAllCitations(new CitationOptions
        {
            ShortCitation = "NMSA 1978, § 47-8-3",
            LongCitation = "NMSA 1978, § 47-8-3",
            Category = AuthorityCategory.Statutes,
        }).Success);

        Assert.Equal(new[] { "TA \\l \"NMSA 1978, § 47-8-3\" \\s \"NMSA 1978, § 47-8-3\" \\c 2", "TA \\s \"NMSA 1978, § 47-8-3\"" },
            Instructions(DocxSessionUpdateFieldsTests.Body(session)));
        // No long citation given or marked: nothing to mark with.
        Assert.False(session.MarkAllCitations(new CitationOptions { ShortCitation = "Brown" }).Success);
    }

    [Fact]
    public void TA005_BadCitations_AreRefused_WithoutAChange()
    {
        using var session = Doc(P("One."), P("Two."));
        var ps = Paragraphs(session);
        var version = session.Version;

        Assert.False(session.MarkCitation(new DocumentRange(ps[0], 0, ps[0], 3), new CitationOptions { ShortCitation = " " }).Success);
        Assert.False(session.MarkCitation(new DocumentRange(ps[0], 0, ps[1], 3), new CitationOptions { ShortCitation = "One" }).Success);
        Assert.False(session.MarkCitation(new DocumentRange(ps[0], 0, ps[0], 3),
            new CitationOptions { ShortCitation = "One", Category = AuthorityCategory.All }).Success);
        Assert.False(session.MarkCitation(new DocumentRange(ps[0], 2, ps[0], 2), new CitationOptions { ShortCitation = "One" }).Success);
        Assert.Equal(version, session.Version);
    }

    // ─── The table ──────────────────────────────────────────────────────

    /// <summary>Alpha cited on pages 2 and 7, Gamma on 2 to 6, with a table above them.</summary>
    private static (DocxSession Session, Dictionary<string, string> Pages) Brief(TableOfAuthoritiesOptions options)
    {
        var session = Doc(P("Table."),
            new[] { ("Alpha v. Beta", true), (", 1 F. 2 (2021) is cited.", false) },
            P("Gamma Co. v. Delta, 5 P.3d 6 (N.M. 2000) here."),
            P("Gamma Co. again."), P("Gamma Co. again."), P("Gamma Co. again."), P("Gamma Co. again."),
            P("Alpha again."));
        var ps = Paragraphs(session);
        Assert.True(session.MarkCitation(new DocumentRange(ps[1], 0, ps[1], "Alpha v. Beta, 1 F. 2 (2021)".Length),
            new CitationOptions { ShortCitation = "Alpha" }).Success);
        Assert.True(session.MarkCitation(new DocumentRange(ps[2], 0, ps[2], "Gamma Co. v. Delta, 5 P.3d 6 (N.M. 2000)".Length),
            new CitationOptions { ShortCitation = "Gamma Co." }).Success);
        Assert.True(session.MarkAllCitations(new CitationOptions { ShortCitation = "Gamma Co." }).Success);
        Assert.True(session.MarkAllCitations(new CitationOptions { ShortCitation = "Alpha" }).Success);
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After, options).Success);
        var pages = new Dictionary<string, string>
        {
            [ps[1]] = "2", [ps[2]] = "2", [ps[3]] = "3", [ps[4]] = "4", [ps[5]] = "5", [ps[6]] = "6", [ps[7]] = "7",
        };
        return (session, pages);
    }

    [Fact]
    public void TA006_UpdateFields_BuildsTheTableAsWordDoes()
    {
        var (session, pages) = Brief(new TableOfAuthoritiesOptions { Passim = true });
        using var _ = session;
        Assert.True(DocxSessionUpdateFieldsTests.AsksForUpdate(session));

        var result = session.UpdateFields(new UpdateFieldsOptions { Pages = pages });

        Assert.True(result.Success, result.Error?.Message);
        var body = DocxSessionUpdateFieldsTests.Body(session);
        Assert.Equal(new[]
        {
            ("TOAHeading", "Cases"),
            ("TableofAuthorities", "[Alpha v. Beta], 1 F. 2 (2021)\t2, 7"),
            ("TableofAuthorities", "Gamma Co. v. Delta, 5 P.3d 6 (N.M. 2000)\tpassim"),
        }, Table(body, "TOA"));
        Assert.Equal("TOA \\c \"1\" \\h \\p", Instructions(body).First(i => i.StartsWith("TOA", StringComparison.Ordinal)));
        Assert.False(DocxSessionUpdateFieldsTests.AsksForUpdate(session));
        // Word's own styles, as Word defines them.
        using (var stream = new MemoryStream(session.Save()))
        using (var doc = WordprocessingDocument.Open(stream, false))
        {
            var styles = doc.MainDocumentPart!.StyleDefinitionsPart!.GetXDocument().Root!;
            var entry = styles.Elements(W + "style").Single(s => (string?)s.Attribute(W + "styleId") == "TableofAuthorities");
            Assert.Equal("240", (string?)entry.Descendants(W + "ind").Single().Attribute(W + "hanging"));
            Assert.Equal("toa heading", (string?)styles.Elements(W + "style").Single(s => (string?)s.Attribute(W + "styleId") == "TOAHeading")
                .Element(W + "name")!.Attribute(W + "val"));
        }

        // Current: a second update changes nothing.
        var version = session.Version;
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);
        Assert.Equal(version, session.Version);
        // A page moves: the table follows, one undo step.
        pages[Paragraphs(session).First(a => pages.ContainsKey(a) && pages[a] == "7")] = "8";
        int undo = session.UndoCount;
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);
        Assert.Equal(undo + 1, session.UndoCount);
        Assert.Equal("[Alpha v. Beta], 1 F. 2 (2021)\t2, 8", Table(DocxSessionUpdateFieldsTests.Body(session), "TOA")[1].Text);
    }

    [Fact]
    public void TA007_Separators_NoPassim_AndPlainEntries()
    {
        var (session, pages) = Brief(new TableOfAuthoritiesOptions
        {
            CategoryHeading = false, KeepFormatting = false, EntryPageSeparator = ", ", PageNumberSeparator = "; ",
        });
        using var _ = session;

        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);

        var body = DocxSessionUpdateFieldsTests.Body(session);
        Assert.Equal("TOA \\c \"1\" \\f \\e \", \" \\l \"; \"", Instructions(body).First(i => i.StartsWith("TOA", StringComparison.Ordinal)));
        Assert.Equal(new[]
        {
            ("TableofAuthorities", "Alpha v. Beta, 1 F. 2 (2021), 2; 7"),
            ("TableofAuthorities", "Gamma Co. v. Delta, 5 P.3d 6 (N.M. 2000), 2; 3; 4; 5; 6"),
        }, Table(body, "TOA"));
    }

    [Fact]
    public void TA008_AllCategories_AreATableEach_InWordsOrder()
    {
        using var session = Doc(P("Table."), P("Smith v. Jones, 1 F. 2 here."), P("NMSA 1978, § 47-8-3 too."));
        var ps = Paragraphs(session);
        Assert.True(session.MarkCitation(new DocumentRange(ps[2], 0, ps[2], 19),
            new CitationOptions { ShortCitation = "NMSA", Category = AuthorityCategory.Statutes }).Success);
        Assert.True(session.MarkCitation(new DocumentRange(ps[1], 0, ps[1], 22),
            new CitationOptions { ShortCitation = "Smith" }).Success);

        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After,
            new TableOfAuthoritiesOptions { Category = AuthorityCategory.All, Passim = true }).Success);
        Assert.True(session.UpdateFields(new UpdateFieldsOptions
        {
            Pages = new Dictionary<string, string> { [ps[1]] = "3", [ps[2]] = "4" },
        }).Success);

        var body = DocxSessionUpdateFieldsTests.Body(session);
        Assert.Equal(new[] { "TOA \\c \"1\" \\h \\p", "TOA \\c \"2\" \\h \\p" }, Instructions(body).Where(i => i.StartsWith("TOA", StringComparison.Ordinal)));
        Assert.Equal(new[] { ("TOAHeading", "Cases"), ("TableofAuthorities", "Smith v. Jones, 1 F. 2\t3") }, Table(body, "TOA \\c \"1\""));
        Assert.Equal(new[] { ("TOAHeading", "Statutes"), ("TableofAuthorities", "NMSA 1978, § 47-8-3\t4") }, Table(body, "TOA \\c \"2\""));
    }

    [Fact]
    public void TA009_EachCitation_TakesItsOwnPage_WhenTheLayoutGivesIt()
    {
        // (a paragraph that runs on to the next page from "Gamma": its second citation is on that page; a mark
        // right where a page starts follows the text before it, on the page before)
        const string text = "Alpha v. Beta, 1 F. 2 starts here and Gamma v. Delta, 3 F. 4 ends there.";
        using var session = Doc(P("Table."), P(text));
        var ps = Paragraphs(session);
        Assert.True(session.MarkCitation(Range(session, ps[1], text, "Alpha v. Beta, 1 F. 2"), new CitationOptions { ShortCitation = "Alpha" }).Success);
        Assert.True(session.MarkCitation(Range(session, ps[1], text, "Gamma v. Delta, 3 F. 4"), new CitationOptions { ShortCitation = "Gamma" }).Success);
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After, new TableOfAuthoritiesOptions { CategoryHeading = false }).Success);

        Assert.True(session.UpdateFields(new UpdateFieldsOptions
        {
            Pages = new Dictionary<string, string> { [ps[1]] = "3", [ps[1] + "@" + text.IndexOf("Gamma", StringComparison.Ordinal)] = "4" },
        }).Success);

        Assert.Equal(new[] { ("TableofAuthorities", "Alpha v. Beta, 1 F. 2\t3"), ("TableofAuthorities", "Gamma v. Delta, 3 F. 4\t4") },
            Table(DocxSessionUpdateFieldsTests.Body(session), "TOA"));
    }

    [Fact]
    public void TA010_WithoutPages_TheTableIsBuilt_AndLeftForWordToNumber()
    {
        using var session = Doc(P("Table."), P("Alpha v. Beta, 1 F. 2 here."));
        var ps = Paragraphs(session);
        Assert.True(session.MarkCitation(new DocumentRange(ps[1], 0, ps[1], 21), new CitationOptions { ShortCitation = "Alpha" }).Success);
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After).Success);

        Assert.True(session.UpdateFields().Success);

        var body = DocxSessionUpdateFieldsTests.Body(session);
        Assert.Equal(new[] { ("TOAHeading", "Cases"), ("TableofAuthorities", "Alpha v. Beta, 1 F. 2") }, Table(body, "TOA"));
        var begin = body.Descendants(W + "instrText").First(t => t.Value.Contains("TOA")).Parent!.ElementsBeforeSelf().Last();
        Assert.Equal("true", (string?)begin.Element(W + "fldChar")!.Attribute(W + "dirty"));
        Assert.True(DocxSessionUpdateFieldsTests.AsksForUpdate(session));
    }

    [Fact]
    public void TA011_NoCitations_IsWordsMessage()
    {
        using var session = Doc(P("Table."), P("Nothing cited."));
        var ps = Paragraphs(session);
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After,
            new TableOfAuthoritiesOptions { Category = AuthorityCategory.Treatises }).Success);

        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = new Dictionary<string, string> { [ps[1]] = "1" } }).Success);

        var body = DocxSessionUpdateFieldsTests.Body(session);
        var message = body.Descendants(W + "t").Single(t => t.Value == "No table of authorities entries found.").Parent!;
        Assert.NotNull(message.Element(W + "rPr")!.Element(W + "b"));
        var version = session.Version;
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = new Dictionary<string, string> { [ps[1]] = "1" } }).Success);
        Assert.Equal(version, session.Version);
    }

    [Fact]
    public void TA012_AFootnotesCitation_CountsOnItsPage_AfterTheBody()
    {
        using var session = Doc(P("Table."), P("Smith v. Jones, 1 F. 2 here."), P("Later text."));
        var ps = Paragraphs(session);
        Assert.True(session.MarkCitation(new DocumentRange(ps[1], 0, ps[1], 22), new CitationOptions { ShortCitation = "Smith" }).Success);
        Assert.True(session.InsertFootnote(ps[2], 5, "See Smith.").Success);
        Assert.True(session.MarkAllCitations(new CitationOptions { ShortCitation = "Smith" }).Success);
        var note = session.Project().AnchorIndex.Values.Single(t => t.Anchor.Kind is "p" && t.Anchor.Scope == "fn" && t.TextPreview.Contains("Smith")).Anchor.Id;
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After, new TableOfAuthoritiesOptions { CategoryHeading = false }).Success);

        Assert.True(session.UpdateFields(new UpdateFieldsOptions
        {
            Pages = new Dictionary<string, string> { [ps[1]] = "2", [ps[2]] = "5", [note] = "5" },
        }).Success);

        Assert.Equal(new[] { ("TableofAuthorities", "Smith v. Jones, 1 F. 2\t2, 5") }, Table(DocxSessionUpdateFieldsTests.Body(session), "TOA"));
        Assert.Equal(2, Assert.Single(session.ListCitations()).Marks);
    }

    [Fact]
    public void TA019_AFootnotesCitation_TheLayoutGivesNoPage_IsOnItsReferencesPage()
    {
        using var session = Doc(P("Table."), P("Smith v. Jones, 1 F. 2 here."), P("Later text, run on."));
        var ps = Paragraphs(session);
        Assert.True(session.MarkCitation(new DocumentRange(ps[1], 0, ps[1], 22), new CitationOptions { ShortCitation = "Smith" }).Success);
        Assert.True(session.InsertFootnote(ps[2], 12, "See Smith.").Success);
        Assert.True(session.MarkAllCitations(new CitationOptions { ShortCitation = "Smith" }).Success);
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After, new TableOfAuthoritiesOptions { CategoryHeading = false }).Success);

        // (the paragraph runs on to page 6 from "run on.": the note's reference, after it, is there)
        Assert.True(session.UpdateFields(new UpdateFieldsOptions
        {
            Pages = new Dictionary<string, string> { [ps[1]] = "2", [ps[2]] = "5", [ps[2] + "@" + "Later text, ".Length] = "6" },
        }).Success);

        Assert.Equal(new[] { ("TableofAuthorities", "Smith v. Jones, 1 F. 2\t2, 6") }, Table(DocxSessionUpdateFieldsTests.Body(session), "TOA"));
    }

    [Fact]
    public void TA013_WhileTrackingChanges_AMarkIsATrackedInsertion()
    {
        using var session = new DocxSession(Bytes(P("Smith v. Jones, 1 F. 2 here.")),
            new DocxSessionSettings { TrackedChanges = TrackedChangeMode.RenderInline });
        var p = Paragraphs(session)[0];

        Assert.True(session.MarkCitation(new DocumentRange(p, 0, p, 22), new CitationOptions { ShortCitation = "Smith" }).Success);

        var ins = Assert.Single(DocxSessionUpdateFieldsTests.Body(session).Descendants(W + "ins"));
        Assert.Contains(ins.Descendants(W + "instrText"), t => t.Value.Contains("TA \\l"));
    }

    [Fact]
    public void TA014_TheInstruction_FollowsTheOptions()
    {
        using var session = Doc(P("Table."));
        var p = Paragraphs(session)[0];
        Assert.True(session.InsertTableOfAuthorities(p, Position.After, new TableOfAuthoritiesOptions
        {
            Category = (AuthorityCategory)9, Passim = true, KeepFormatting = false, EntryPageSeparator = ", ", PageNumberSeparator = "; ",
        }).Success);
        Assert.Equal("TOA \\c \"9\" \\h \\p \\f \\e \", \" \\l \"; \"", Instructions(DocxSessionUpdateFieldsTests.Body(session)).Single());
        Assert.True(session.Undo());
        // (Hyperlinks is the name \h first had: in a TOA field it is the category heading)
        Assert.True(session.InsertTableOfAuthorities(p, Position.After, new TableOfAuthoritiesOptions { Hyperlinks = false }).Success);
        Assert.Equal("TOA \\c \"1\"", Instructions(DocxSessionUpdateFieldsTests.Body(session)).Single());
        Assert.False(session.InsertTableOfAuthorities(p, Position.After, new TableOfAuthoritiesOptions { Category = (AuthorityCategory)17 }).Success);
    }

    [Fact]
    public void TA015_TheOrder_IsWords()
    {
        // (the order Word's own table of authorities gave these, 2026-12-22)
        var word = new[]
        {
            "\"Quoted\" Case, 23 F. 24", "§ 5 of the Act", "100 Main St. Corp. v. X, 5 P.2d 6", "28 U.S.C. § 1331", "42 U.S.C. § 1983",
            "alpha v. beta, 9 F. 10", "Älpha v. Gamma, 11 F. 12", "in re Adams, 3 B.R. 4", "In re Smith, 1 B.R. 2",
            "NMSA 1978, § 47-10-1", "NMSA 1978, § 47-8-3", "O'Brien v. X, 13 F. 14", "Obrien v. Z, 15 F. 16",
            "Smith v. Allen, 21 F. 22", "Smith v. Jones, 17 F. 18", "Smith v. Jones, 2 F. 3", "Smith, Inc. v. A, 19 F. 20", "Zeta v. Y, 7 F. 8",
        };
        var shuffled = word.Reverse().Concat(word.Where((_, i) => i % 2 == 0)).Distinct().ToList();

        Assert.Equal(word, shuffled.OrderBy(s => s, DocxSession.AuthorityOrder.Instance));
        Assert.Equal(64, DocxSession.AuthorityOrder.Latin1.Length);
        Assert.Equal(128, DocxSession.AuthorityOrder.ExtendedA.Length);
    }

    // ─── Taking marks out ───────────────────────────────────────────────

    /// <summary>Smith marked in full in the second paragraph (the case name italic), then Mark All: the third and
    /// fourth paragraphs' "Smith".</summary>
    private static (DocxSession Session, string[] Ps) ThreeSmiths()
    {
        var session = Doc(P("Table."), new[] { ("See ", false), ("Smith v. Jones", true), (", 1 F. 2 here.", false) },
            P("Smith again."), P("And Smith, the witness."));
        var ps = Paragraphs(session);
        Assert.True(session.MarkCitation(new DocumentRange(ps[1], 4, ps[1], 26), new CitationOptions { ShortCitation = "Smith" }).Success);
        Assert.True(session.MarkAllCitations(new CitationOptions { ShortCitation = "Smith" }).Success);
        return (session, ps);
    }

    [Fact]
    public void TA020_ListCitationMarks_SaysWhereEachMarkIs_AndWhatItNames()
    {
        var (session, ps) = ThreeSmiths();
        using var _ = session;

        var marks = session.ListCitationMarks();

        Assert.Equal(new[] { (ps[1], 26, true), (ps[2], 5, false), (ps[3], 9, false) },
            marks.Select(m => (m.AnchorId!, m.Offset, m.IsLong)));
        Assert.All(marks, m => Assert.Equal(("Smith", "Smith v. Jones, 1 F. 2", AuthorityCategory.Cases), (m.ShortCitation!, m.LongCitation!, m.Category)));
    }

    [Fact]
    public void TA021_RemoveCitationMarks_TakesOutTheMarkAfterTheSelectedText_OneUndoStep()
    {
        var (session, ps) = ThreeSmiths();
        using var _ = session;
        int undo = session.UndoCount;

        // (the witness: a wrong hit of Mark All, selected)
        var result = session.RemoveCitationMarks(new DocumentRange(ps[3], 4, ps[3], 9));

        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal(undo + 1, session.UndoCount);
        Assert.Equal(new[] { ps[1], ps[2] }, session.ListCitationMarks().Select(m => m.AnchorId));
        Assert.Equal("And Smith, the witness.", DocxSessionUpdateFieldsTests.Text(DocxSessionUpdateFieldsTests.Body(session).Elements(W + "p").ElementAt(3)));
        // A caret right after a mark takes it out too; a range with none changes nothing.
        Assert.True(session.RemoveCitationMarks(new DocumentRange(ps[2], 5, ps[2], 5)).Success);
        Assert.Single(session.ListCitationMarks());
        var version = session.Version;
        Assert.True(session.RemoveCitationMarks(new DocumentRange(ps[0], 0, ps[0], 6)).Success);
        Assert.Equal(version, session.Version);
        Assert.True(session.Undo());
        Assert.Equal(2, session.ListCitationMarks().Count);
    }

    [Fact]
    public void TA022_TheMarkThatGaveTheLongCitation_TakenOut_PassesItToTheNextMark()
    {
        var (session, ps) = ThreeSmiths();
        using var _ = session;

        Assert.True(session.RemoveCitationMarks(new DocumentRange(ps[1], 4, ps[1], 26)).Success);

        var marks = session.ListCitationMarks();
        Assert.Equal(new[] { (ps[2], true), (ps[3], false) }, marks.Select(m => (m.AnchorId!, m.IsLong)));
        var citation = Assert.Single(session.ListCitations());
        Assert.Equal(("Smith v. Jones, 1 F. 2", 2), (citation.LongCitation, citation.Marks));
        // (with its formatting: the case name still italic in the code)
        var paragraph = DocxSessionUpdateFieldsTests.Body(session).Elements(W + "p").ElementAt(2);
        Assert.Equal("TA \\l \"Smith v. Jones, 1 F. 2\" \\s \"Smith\" \\c 1", Assert.Single(Instructions(paragraph)));
        Assert.Contains(paragraph.Descendants(W + "instrText"), t => t.Value == "Smith v. Jones" && t.Parent!.Element(W + "rPr")?.Element(W + "i") is not null);
    }

    [Fact]
    public void TA023_RemoveCitation_TakesOutEveryMarkOfTheAuthority_AndTheTableSaysSo()
    {
        var (session, ps) = ThreeSmiths();
        using var _ = session;
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After, new TableOfAuthoritiesOptions { CategoryHeading = false }).Success);
        int undo = session.UndoCount;

        Assert.True(session.RemoveCitation("Smith").Success);

        Assert.Equal(undo + 1, session.UndoCount);
        Assert.Empty(session.ListCitationMarks());
        Assert.Empty(session.ListCitations());
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = new Dictionary<string, string> { [ps[1]] = "1", [ps[2]] = "1", [ps[3]] = "1" } }).Success);
        Assert.Contains(DocxSessionUpdateFieldsTests.Body(session).Descendants(W + "t"), t => t.Value == "No table of authorities entries found.");
    }

    [Fact]
    public void TA024_TakingMarksOut_IsRefused_WhileChangesAreTracked()
    {
        var (session, ps) = ThreeSmiths();
        using var _ = session;
        session.SetTrackedChanges(TrackedChangeMode.RenderInline);

        Assert.False(session.RemoveCitation("Smith").Success);
        Assert.False(session.RemoveCitationMarks(new DocumentRange(ps[3], 4, ps[3], 9)).Success);
        Assert.Equal(3, session.ListCitationMarks().Count);
    }

    // ─── A table of all categories follows the marks ────────────────────

    /// <summary>A brief: a case, a statute, a rule and another authority, one paragraph each, after the table's place;
    /// the case marked, and whatever else <paramref name="mark"/> names (Statutes, Rules, OtherAuthorities).</summary>
    private static (DocxSession Session, string[] Ps, Dictionary<string, string> Pages) Categories(params AuthorityCategory[] mark)
    {
        var session = Doc(P("Table."), P("Smith v. Jones, 1 F. 2 here."), P("NMSA 1978, § 47-8-3 too."),
            P("Rule 1-056 NMRA governs."), P("Prosser on Torts says so."));
        var ps = Paragraphs(session);
        Assert.True(session.MarkCitation(new DocumentRange(ps[1], 0, ps[1], 22), new CitationOptions { ShortCitation = "Smith" }).Success);
        foreach (var category in mark) Assert.True(Mark(session, ps, category));
        var pages = new Dictionary<string, string> { [ps[1]] = "2", [ps[2]] = "3", [ps[3]] = "4", [ps[4]] = "5" };
        return (session, ps, pages);
    }

    private static bool Mark(DocxSession session, string[] ps, AuthorityCategory category) => category switch
    {
        AuthorityCategory.Statutes => session.MarkCitation(new DocumentRange(ps[2], 0, ps[2], 19),
            new CitationOptions { ShortCitation = "NMSA", Category = category }).Success,
        AuthorityCategory.Rules => session.MarkCitation(new DocumentRange(ps[3], 0, ps[3], 15),
            new CitationOptions { ShortCitation = "Rule 1-056", Category = category }).Success,
        _ => session.MarkCitation(new DocumentRange(ps[4], 0, ps[4], 16),
            new CitationOptions { ShortCitation = "Prosser", Category = category }).Success,
    };

    private static List<string> Toas(DocxSession session) =>
        Instructions(DocxSessionUpdateFieldsTests.Body(session)).Where(i => i.StartsWith("TOA", StringComparison.Ordinal)).ToList();

    private const string NoEntries = "No table of authorities entries found.";

    private static bool ShowsNoEntries(DocxSession session) =>
        DocxSessionUpdateFieldsTests.Body(session).Descendants(W + "t").Any(t => t.Value == NoEntries);

    [Fact]
    public void TA025_ACategorysLastCitationTakenOut_ItsTableGoes_HeadingAndAll()
    {
        var (session, ps, pages) = Categories(AuthorityCategory.Statutes);
        using var _ = session;
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After, new TableOfAuthoritiesOptions { Category = AuthorityCategory.All }).Success);
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);
        Assert.Equal(new[] { "TOA \\c \"1\" \\h", "TOA \\c \"2\" \\h" }, Toas(session));

        Assert.True(session.RemoveCitation("NMSA").Success);
        int undo = session.UndoCount;
        var result = session.UpdateFields(new UpdateFieldsOptions { Pages = pages });

        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal(undo + 1, session.UndoCount);
        Assert.Equal(new[] { "TOA \\c \"1\" \\h" }, Toas(session));
        Assert.False(ShowsNoEntries(session));
        var body = DocxSessionUpdateFieldsTests.Body(session);
        Assert.Equal(new[] { ("TOAHeading", "Cases"), ("TableofAuthorities", "Smith v. Jones, 1 F. 2\t2") }, Table(body, "TOA \\c \"1\""));
        Assert.DoesNotContain(body.Descendants(W + "t"), t => t.Value == "Statutes");
        // Current: a second update changes nothing; undo brings the statutes' table back.
        var version = session.Version;
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);
        Assert.Equal(version, session.Version);
        Assert.True(session.Undo());
        Assert.Equal(new[] { "TOA \\c \"1\" \\h", "TOA \\c \"2\" \\h" }, Toas(session));
    }

    [Fact]
    public void TA026_ACategoryMarkedForTheFirstTime_GetsItsTable_InWordsOrder()
    {
        var (session, ps, pages) = Categories();
        using var _ = session;
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After, new TableOfAuthoritiesOptions { Category = AuthorityCategory.All, Passim = true }).Success);
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);
        Assert.Equal(new[] { "TOA \\c \"1\" \\h \\p" }, Toas(session));

        Assert.True(Mark(session, ps, AuthorityCategory.Rules));
        Assert.True(Mark(session, ps, AuthorityCategory.Statutes));
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);

        // (each a table as the one before it is: its switches, its tab stop)
        Assert.Equal(new[] { "TOA \\c \"1\" \\h \\p", "TOA \\c \"2\" \\h \\p", "TOA \\c \"4\" \\h \\p" }, Toas(session));
        var body = DocxSessionUpdateFieldsTests.Body(session);
        Assert.Equal(new[] { ("TOAHeading", "Statutes"), ("TableofAuthorities", "NMSA 1978, § 47-8-3\t3") }, Table(body, "TOA \\c \"2\""));
        Assert.Equal(new[] { ("TOAHeading", "Rules"), ("TableofAuthorities", "Rule 1-056 NMRA\t4") }, Table(body, "TOA \\c \"4\""));
        Assert.False(ShowsNoEntries(session));

        // One between them goes between them.
        Assert.True(Mark(session, ps, AuthorityCategory.OtherAuthorities));
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);
        Assert.Equal(new[] { "TOA \\c \"1\" \\h \\p", "TOA \\c \"2\" \\h \\p", "TOA \\c \"3\" \\h \\p", "TOA \\c \"4\" \\h \\p" }, Toas(session));
        Assert.Equal(new[] { ("TOAHeading", "Other Authorities"), ("TableofAuthorities", "Prosser on Torts\t5") },
            Table(DocxSessionUpdateFieldsTests.Body(session), "TOA \\c \"3\""));
        var version = session.Version;
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);
        Assert.Equal(version, session.Version);
    }

    [Fact]
    public void TA027_ATableInsertedBeforeAnythingWasMarked_ListsWhatIsMarkedLater()
    {
        var session = Doc(P("Table."), P("Smith v. Jones, 1 F. 2 here."), P("NMSA 1978, § 47-8-3 too."));
        using var _ = session;
        var ps = Paragraphs(session);
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After, new TableOfAuthoritiesOptions { Category = AuthorityCategory.All }).Success);
        var pages = new Dictionary<string, string> { [ps[1]] = "2", [ps[2]] = "3" };
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);
        Assert.True(ShowsNoEntries(session));

        Assert.True(session.MarkCitation(new DocumentRange(ps[2], 0, ps[2], 19),
            new CitationOptions { ShortCitation = "NMSA", Category = AuthorityCategory.Statutes }).Success);
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);

        // (the cases' table, with nothing in it, goes: the statutes' is the table)
        Assert.Equal(new[] { "TOA \\c \"2\" \\h" }, Toas(session));
        Assert.False(ShowsNoEntries(session));
        Assert.Equal(new[] { ("TOAHeading", "Statutes"), ("TableofAuthorities", "NMSA 1978, § 47-8-3\t3") },
            Table(DocxSessionUpdateFieldsTests.Body(session), "TOA \\c \"2\""));
    }

    [Fact]
    public void TA028_EveryCitationTakenOut_OneTableStays_WithWordsMessage()
    {
        var (session, ps, pages) = Categories(AuthorityCategory.Statutes);
        using var _ = session;
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After, new TableOfAuthoritiesOptions { Category = AuthorityCategory.All }).Success);
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);

        Assert.True(session.RemoveCitation("NMSA").Success);
        Assert.True(session.RemoveCitation("Smith").Success);
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);

        Assert.Equal(new[] { "TOA \\c \"1\" \\h" }, Toas(session));
        Assert.Single(DocxSessionUpdateFieldsTests.Body(session).Descendants(W + "t"), t => t.Value == NoEntries);
    }

    [Fact]
    public void TA029_TablesApart_AreEachTheirOwn_AsWordKeepsThem()
    {
        // A cases' table, text, a statutes' table: not one table of all categories.
        var (session, ps, pages) = Categories(AuthorityCategory.Statutes);
        using var _ = session;
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.Before, new TableOfAuthoritiesOptions { Category = AuthorityCategory.Cases }).Success);
        Assert.True(session.InsertTableOfAuthorities(ps[0], Position.After, new TableOfAuthoritiesOptions { Category = AuthorityCategory.Statutes }).Success);
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);

        Assert.True(session.RemoveCitation("NMSA").Success);
        Assert.True(Mark(session, ps, AuthorityCategory.Rules));
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);

        // (the statutes' table says it has none, as Word's would; no rules' table is added)
        Assert.Equal(new[] { "TOA \\c \"1\" \\h", "TOA \\c \"2\" \\h" }, Toas(session));
        Assert.True(ShowsNoEntries(session));
    }

    // ─── Word's own documents ───────────────────────────────────────────

    /// <summary>The fixture's pages as Word laid it out: a new page after each paragraph holding a page break (Word
    /// put each on its own), the body's paragraphs matched to their anchors in order.</summary>
    private static Dictionary<string, string> WordPages(DocxSession session)
    {
        var paragraphs = DocxSessionUpdateFieldsTests.Body(session).Elements(W + "p").ToList();
        var anchors = session.Project().AnchorIndex.Values
            .Where(t => t.Anchor.Kind is "p" or "h" or "li" && t.Anchor.Scope == "body").Select(t => t.Anchor.Id).ToList();
        Assert.Equal(paragraphs.Count, anchors.Count);
        var pages = new Dictionary<string, string>();
        int page = 1;
        for (int i = 0; i < paragraphs.Count; i++)
        {
            pages[anchors[i]] = page.ToString();
            if (paragraphs[i].Descendants(W + "br").Any(b => (string?)b.Attribute(W + "type") == "page")) page++;
        }
        return pages;
    }

    [Theory]
    [InlineData("TableOfAuthorities-Word.docx")]
    [InlineData("TableOfAuthorities-Word-Formats.docx")]
    public void TA016_WordsOwnTables_UpdatedWithWordsPages_DoNotChange(string file)
    {
        // Word built these: tables of every category chained, passim, \f, \e and \l, an italic case name kept, an
        // escaped quote, empty tables as Word's simple fields.
        using var session = new DocxSession(File.ReadAllBytes(Path.Combine("../../../../TestFiles", file)));
        var version = session.Version;

        var result = session.UpdateFields(new UpdateFieldsOptions { Pages = WordPages(session) });

        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal(version, session.Version);
        Assert.Equal(0, session.UndoCount);
    }

    [Fact]
    public void TA017_WordsChainedTables_KeepTheirShape_WhenAPageMoves()
    {
        using var session = new DocxSession(File.ReadAllBytes(Path.Combine("../../../../TestFiles", "TableOfAuthorities-Word.docx")));
        var pages = WordPages(session);
        foreach (var key in pages.Keys.ToList()) if (pages[key] == "9") pages[key] = "10";

        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);

        var body = DocxSessionUpdateFieldsTests.Body(session);
        Assert.Equal(new[] { ("TOAHeading", "Cases"),
            ("TableofAuthorities", "Brown v. Board of Education, 347 U.S. 483 (1954)\t2, 10"),
            ("TableofAuthorities", "Smith v. Jones, 123 F.3d 456 (10th Cir. 1999)\tpassim") }, Table(body, "TOA \\h \\c \"1\""));
        // Each table still begins in its heading, the one before ending there, as Word chains them.
        var instructions = body.Descendants(W + "instrText").Where(t => t.Value.Contains("TOA")).ToList();
        Assert.Equal(3, instructions.Count);
        Assert.All(instructions, t => Assert.Equal("TOAHeading", Style(t.Ancestors(W + "p").First())));
        Assert.Equal(new[] { ("TOAHeading", "Statutes"), ("TableofAuthorities", "NMSA 1978, § 47-8-3\tpassim") }, Table(body, "TOA \\h \\c \"2\""));
        // And the result, updated again, is current.
        var version = session.Version;
        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);
        Assert.Equal(version, session.Version);
    }

    [Fact]
    public void TA018_WordsEmptySimpleField_TakesEntries_WhenACitationIsMarked()
    {
        using var session = new DocxSession(File.ReadAllBytes(Path.Combine("../../../../TestFiles", "TableOfAuthorities-Word-Formats.docx")));
        var pages = WordPages(session);
        var last = session.Project().AnchorIndex.Values.Last(t => t.Anchor.Kind is "p" && t.Anchor.Scope == "body" && t.TextPreview.StartsWith("Page 7.", StringComparison.Ordinal));
        Assert.True(session.MarkCitation(new DocumentRange(last.Anchor.Id, 0, last.Anchor.Id, 0),
            new CitationOptions { ShortCitation = "Prosser", LongCitation = "Prosser on Torts (5th ed. 1984)", Category = AuthorityCategory.Treatises }).Success);

        Assert.True(session.UpdateFields(new UpdateFieldsOptions { Pages = pages }).Success);

        var body = DocxSessionUpdateFieldsTests.Body(session);
        Assert.Equal(new[] { ("TableofAuthorities", "Prosser on Torts (5th ed. 1984)\t7") }, Table(body, "TOA \\c \"5\""));
        Assert.Equal(new[] { ("TOAHeading", "Treatises"), ("TableofAuthorities", "Prosser on Torts (5th ed. 1984)\t7") }, Table(body, "TOA \\h \\c \"5\""));
        Assert.DoesNotContain(body.Descendants(W + "fldSimple"), f => ((string?)f.Attribute(W + "instr"))!.Contains("TOA"));
    }
}
