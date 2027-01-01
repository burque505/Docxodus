// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Docxodus;
using Docxodus.Internal;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Content controls in a session that maintains them (<see cref="DocxSessionSettings.MaintainContentControls"/>): what an
/// edit of the text in or around one does to the control, to the value it is bound to and to the other controls bound to
/// that value. The expected results are what Word 16 did with the same document and the same keys.
/// </summary>
public sealed class DocxSessionMaintainedControlTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
    private static readonly XNamespace W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
    private static readonly XNamespace Deal = "urn:test:deal";

    private const string Namespaces = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
        "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" " +
        "xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" " +
        "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14 w15\"";
    private const string StoreId = "{5D3C0A6E-0000-4000-8000-00000000000A}";
    private const string EmptyStore = "<deal xmlns=\"urn:test:deal\"><buyer/><day/><kind/><done/><note/><clause/></deal>";

    // ─── Documents ────────────────────────────────────────────────────────

    private static string Run(string text, string format = "") =>
        $"<w:r>{(format.Length == 0 ? "" : $"<w:rPr>{format}</w:rPr>")}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private static string P(string content) => $"<w:p>{content}</w:p>";

    /// <summary>A control that gives its text bold, as every one here does unless it says otherwise.</summary>
    /// <param name="flags">What stands between the id and the kind in its properties.</param>
    private static string Control(int id, string content, string kind = "<w:text/>", string flags = "", string format = "<w:b/>") =>
        $"<w:sdt><w:sdtPr>{(format.Length == 0 ? "" : $"<w:rPr>{format}</w:rPr>")}<w:id w:val=\"{id}\"/>{flags}{kind}</w:sdtPr>" +
        $"<w:sdtContent>{content}</w:sdtContent></w:sdt>";

    private static string Locked(string token) => $"<w:lock w:val=\"{token}\"/>";

    private const string Prompt = "Click here to enter the buyer.";
    private const string Names = "<w:placeholder><w:docPart w:val=\"BuyerPrompt\"/></w:placeholder>";
    private const string Shows = Names + "<w:showingPlcHdr/>";
    private static readonly string PromptRun = Run(Prompt, "<w:rStyle w:val=\"PlaceholderText\"/>");

    private static string Bind(string element, string? store = null, string name = "w:dataBinding") =>
        $"<{name} w:prefixMappings=\"xmlns:d='urn:test:deal'\" w:xpath=\"/d:deal[1]/d:{element}[1]\" w:storeItemID=\"{store ?? StoreId}\"/>";

    private const string DateKind = "<w:date><w:dateFormat w:val=\"MMMM d, yyyy\"/><w:lid w:val=\"en-US\"/>" +
        "<w:storeMappedDataAs w:val=\"dateTime\"/><w:calendar w:val=\"gregorian\"/></w:date>";
    private const string Items = "<w:listItem w:displayText=\"Loan\" w:value=\"L\"/><w:listItem w:displayText=\"Lease\" w:value=\"S\"/>";
    private const string BoxKind = "<w14:checkbox><w14:checked w14:val=\"0\"/><w14:checkedState w14:val=\"2612\" w14:font=\"MS Gothic\"/>" +
        "<w14:uncheckedState w14:val=\"2610\" w14:font=\"MS Gothic\"/></w14:checkbox>";

    private static byte[] Doc(string body, string? store = EmptyStore, string? header = null, string storeId = StoreId)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var section = "<w:sectPr/>";
            Write(main.AddNewPart<StyleDefinitionsPart>(), $"<w:styles {Namespaces}><w:style w:type=\"paragraph\" w:default=\"1\" " +
                "w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style></w:styles>");
            if (header is not null)
            {
                var part = main.AddNewPart<HeaderPart>("rIdHeader");
                Write(part, $"<w:hdr {Namespaces}>{header}</w:hdr>");
                section = "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rIdHeader\" " +
                    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"/></w:sectPr>";
            }
            Write(main, $"<w:document {Namespaces}><w:body>{body}{section}</w:body></w:document>");
            var glossary = main.AddNewPart<GlossaryDocumentPart>();
            Write(glossary, $"<w:glossaryDocument {Namespaces}><w:docParts><w:docPart><w:docPartPr><w:name w:val=\"BuyerPrompt\"/>" +
                "<w:category><w:name w:val=\"General\"/><w:gallery w:val=\"placeholder\"/></w:category><w:types><w:type w:val=\"bbPlcHdr\"/>" +
                $"</w:types><w:behaviors><w:behavior w:val=\"content\"/></w:behaviors></w:docPartPr><w:docPartBody>{P(PromptRun)}" +
                "</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>");
            Write(glossary.AddNewPart<StyleDefinitionsPart>(), $"<w:styles {Namespaces}><w:style w:type=\"character\" " +
                "w:styleId=\"PlaceholderText\"><w:name w:val=\"Placeholder Text\"/><w:rPr><w:color w:val=\"808080\"/></w:rPr></w:style></w:styles>");
            if (store is not null)
            {
                var custom = main.AddCustomXmlPart(CustomXmlPartType.CustomXml);
                Write(custom, store);
                Write(custom.AddNewPart<CustomXmlPropertiesPart>(), $"<ds:datastoreItem ds:itemID=\"{storeId}\" " +
                    "xmlns:ds=\"http://schemas.openxmlformats.org/officeDocument/2006/customXml\"/>");
            }
        }
        return stream.ToArray();

        static void Write(OpenXmlPart part, string xml) => part.PutXDocument(XDocument.Parse(xml, LoadOptions.PreserveWhitespace));
    }

    private static DocxSession Open(byte[] doc, bool tracked = false) => new(doc, new DocxSessionSettings
    {
        MaintainContentControls = true,
        TrackedChanges = tracked ? TrackedChangeMode.RenderInline : TrackedChangeMode.Accept,
        RevisionAuthor = "Tester",
        UndoDepth = 50,
    });

    // ─── What a document holds ────────────────────────────────────────────

    /// <summary>Markup in a short form: ‹…› is a control, ‹?…› one that shows its placeholder; {+…+} and {-…-} are tracked
    /// text, « and » the marks of a tracked deletion of the control between them; *…* is bold, _…_ italic, ~…~ in the
    /// placeholder style.</summary>
    private static string Show(XElement element)
    {
        string Children(XElement e) => string.Concat(e.Elements().Select(Show));
        if (element.Name == W + "sdt")
            return (element.Element(W + "sdtPr")!.Element(W + "showingPlcHdr") is null ? "‹" : "‹?")
                + Joined(Children(element.Element(W + "sdtContent")!)) + "›";
        if (element.Name == W + "ins") return "{+" + Joined(Children(element)) + "+}";
        if (element.Name == W + "del") return "{-" + Joined(Children(element)) + "-}";
        if (element.Name == W + "customXmlDelRangeStart") return "«";
        if (element.Name == W + "customXmlDelRangeEnd") return "»";
        if (element.Name == W + "p") return Joined(Children(element));
        if (element.Name != W + "r") return string.Empty;
        var text = string.Concat(element.Elements().Select(e => e.Name == W + "t" || e.Name == W + "delText" ? e.Value
            : e.Name == W + "tab" ? "\t" : e.Name == W + "br" ? "\n" : string.Empty));
        if (text.Length == 0) return string.Empty;
        var format = element.Element(W + "rPr");
        foreach (var (name, mark) in new[] { ("b", "*"), ("i", "_") })
            if (format?.Element(W + name) is not null) text = mark + text + mark;
        return (string?)format?.Element(W + "rStyle")?.Attribute(W + "val") == "PlaceholderText" ? "~" + text + "~" : text;

        static string Joined(string s) => s.Replace("**", "").Replace("__", "").Replace("~~", "");
    }

    private static string Id(DocxSession session, string contains) => session.Project().AnchorIndex.Values
        .Where(v => v.Anchor.Kind is "p" or "h" or "li").Select(v => v.Anchor.Id).Distinct()
        .First(id => session.Grep(System.Text.RegularExpressions.Regex.Escape(contains)).Any(m => m.EnclosingAnchor.Anchor.Id == id));

    private static string First(DocxSession session) => session.Project().AnchorIndex.Values.First(v => v.Anchor.Kind == "p").Anchor.Id;

    private static string ControlId(DocxSession session, int native) =>
        session.ListContentControls().Single(c => c.NativeId == native.ToString()).AnchorId;

    private static T Read<T>(byte[] saved, Func<WordprocessingDocument, T> read)
    {
        using var doc = WordprocessingDocument.Open(new MemoryStream(saved), false);
        return read(doc);
    }

    private static string[] Body(byte[] saved) => Read(saved, d => d.MainDocumentPart!.GetXDocument().Root!.Element(W + "body")!
        .Descendants(W + "p").Select(Show).ToArray());

    private static string Header(byte[] saved) => Read(saved, d => Show(d.MainDocumentPart!.HeaderParts.Single().GetXDocument().Root!.Element(W + "p")!));

    private static string Stored(byte[] saved, string element) => Read(saved, d => d.MainDocumentPart!.CustomXmlParts.Single()
        .GetXDocument().Root!.Element(Deal + element)!.Value);

    private static XElement Props(byte[] saved, int native) => Read(saved, d => d.MainDocumentPart!.GetXDocument().Descendants(W + "sdtPr")
        .Single(p => (string?)p.Element(W + "id")?.Attribute(W + "val") == native.ToString()));

    private static string? FullDate(byte[] saved, int native) => (string?)Props(saved, native).Element(W + "date")!.Attribute(W + "fullDate");

    private static void AssertValid(byte[] saved)
    {
        using var doc = WordprocessingDocument.Open(new MemoryStream(saved), false);
        PackageValidation.AssertValid(doc, FileFormatVersions.Office2013);
    }

    private static void Ok(EditResult result) => Assert.True(result.Success, result.Error?.Message);

    // ─── Where text goes at a control's edges ─────────────────────────────

    [Theory]
    // `in` names the control, `out` the paragraph, null neither.
    [InlineData(4, "in", "one ‹*X*_two_› three")]
    [InlineData(5, "in", "one ‹_tXwo_› three")]
    [InlineData(7, "in", "one ‹_twoX_› three")]
    [InlineData(4, "out", "one X‹_two_› three")]
    [InlineData(7, "out", "one ‹_two_›*X* three")]
    [InlineData(4, null, "one X‹_two_› three")]
    [InlineData(5, null, "one ‹_tXwo_› three")]
    [InlineData(7, null, "one ‹_twoX_› three")]
    // A control the offset does not reach is no place for the text.
    [InlineData(2, "in", "onXe ‹_two_› three")]
    [InlineData(9, "in", "one ‹_two_› tXhree")]
    public void MC001_TextGoesInOrBesideTheControl(int at, string? place, string expected)
    {
        using var session = Open(Doc(P(Run("one ") + Control(1, Run("two", "<w:i/>")) + Run(" three"))));
        var before = session.Save();
        Ok(session.ReplaceTextAtSpan(First(session), at, 0, "X", null, place switch { "in" => ControlId(session, 1), "out" => "", _ => null }));
        Assert.Equal(expected, Body(session.Save())[0]);
        AssertValid(session.Save());
        Assert.True(session.Undo());
        Assert.Equal(Body(before), Body(session.Save()));
    }

    [Theory]
    [InlineData(0, "in", "‹*X*_two_›")]
    [InlineData(0, "out", "*X*‹_two_›")]
    [InlineData(3, "in", "‹_twoX_›")]
    [InlineData(3, "out", "‹_two_›*X*")]
    public void MC002_AControlAloneInItsParagraphHasAPlaceOnEachSide(int at, string place, string expected)
    {
        using var session = Open(Doc(P(Control(1, Run("two", "<w:i/>")))));
        Ok(session.ReplaceTextAtSpan(First(session), at, 0, "X", null, place == "in" ? ControlId(session, 1) : ""));
        Assert.Equal(expected, Body(session.Save())[0]);
    }

    [Theory]
    [InlineData(1, "‹_aX_›‹_b_›")]
    [InlineData(2, "‹_a_›‹*X*_b_›")]
    [InlineData(0, "‹_a_›*X*‹_b_›")]
    public void MC003_BetweenTwoControlsTheControlSaysWhichGetsTheText(int control, string expected)
    {
        using var session = Open(Doc(P(Control(1, Run("a", "<w:i/>")) + Control(2, Run("b", "<w:i/>")))));
        Ok(session.ReplaceTextAtSpan(First(session), 1, 0, "X", null, control == 0 ? "" : ControlId(session, control)));
        Assert.Equal(expected, Body(session.Save())[0]);
    }

    [Theory]
    // Outer control: "ab" + inner "cd" + "ef".
    [InlineData(2, 2, "‹_ab_‹*X*_cd_›_ef_›")]
    [InlineData(2, 1, "‹_abX_‹_cd_›_ef_›")]
    [InlineData(4, 2, "‹_ab_‹_cdX_›_ef_›")]
    [InlineData(4, 1, "‹_ab_‹_cd_›*X*_ef_›")]
    [InlineData(6, 1, "‹_ab_‹_cd_›_efX_›")]
    [InlineData(6, 0, "‹_ab_‹_cd_›_ef_›*X*")]
    public void MC004_AControlInAControlHasItsOwnEdges(int at, int control, string expected)
    {
        using var session = Open(Doc(P(Control(1, Run("ab", "<w:i/>") + Control(2, Run("cd", "<w:i/>")) + Run("ef", "<w:i/>"), kind: ""))));
        Ok(session.ReplaceTextAtSpan(First(session), at, 0, "X", null, control == 0 ? "" : ControlId(session, control)));
        Assert.Equal(expected, Body(session.Save())[0]);
    }

    [Theory]
    // A selection and what is typed over it; no text deletes it.
    [InlineData(4, 3, "X", "one ‹_X_› three")]
    [InlineData(3, 4, "X", "oneX‹?~P~› three")]
    [InlineData(4, 4, "X", "one ‹_X_›three")]
    [InlineData(3, 5, "X", "oneXthree")]
    [InlineData(3, 2, "X", "oneX‹_wo_› three")]
    [InlineData(5, 3, "X", "one ‹_t_›*X*three")]
    [InlineData(4, 3, "", "one ‹?~P~› three")]
    [InlineData(3, 5, "", "onethree")]
    [InlineData(5, 3, "", "one ‹_t_›three")]
    [InlineData(0, 13, "X", "X")]
    public void MC005_ASelectionOverAControlEmptiesItOrTakesIt(int start, int length, string typed, string expected)
    {
        using var session = Open(Doc(P(Run("one ") + Control(1, Run("two", "<w:i/>"), flags: Names) + Run(" three"))));
        var before = session.Save();
        Ok(session.ReplaceTextAtSpan(First(session), start, length, typed));
        Assert.Equal(expected.Replace("~P~", $"~{Prompt}~"), Body(session.Save())[0]);
        AssertValid(session.Save());
        Assert.True(session.Undo());
        Assert.Equal(Body(before), Body(session.Save()));
        Assert.True(session.Redo());
        Assert.Equal(expected.Replace("~P~", $"~{Prompt}~"), Body(session.Save())[0]);
    }

    [Fact]
    public void MC006_DeletingAControlFromOutsideRemovesItWithItsPlaceholder()
    {
        using var session = Open(Doc(P(Run("one ") + Control(1, PromptRun, flags: Shows) + Run(" three"))));
        // Without saying where, a deletion of the whole placeholder leaves the control as it is.
        Ok(session.ReplaceTextAtSpan(First(session), 4, Prompt.Length, ""));
        Assert.Equal($"one ‹?~{Prompt}~› three", Body(session.Save())[0]);
        Ok(session.ReplaceTextAtSpan(First(session), 4, Prompt.Length, "", null, ""));
        Assert.Equal("one  three", Body(session.Save())[0]);
    }

    [Fact]
    public void MC007_ARemovedControlLeavesWhatIsNotTextWhereItWas()
    {
        using var session = Open(Doc(P(Run("one ") + Control(1, "<w:bookmarkStart w:id=\"5\" w:name=\"here\"/>" + Run("two")) +
            Run(" three") + "<w:bookmarkEnd w:id=\"5\"/>")));
        Ok(session.ReplaceTextAtSpan(First(session), 3, 5, ""));
        var saved = session.Save();
        Assert.Equal("onethree", Body(saved)[0]);
        Assert.Equal(1, Read(saved, d => d.MainDocumentPart!.GetXDocument().Descendants(W + "bookmarkStart").Count()));
    }

    [Theory]
    // Earlier edits leave runs with nothing in them at a control's edges.
    [InlineData(4, 0, "", "one X‹_two_› three")]
    [InlineData(7, 0, "", "one ‹_two_›*X*three")]
    [InlineData(6, 2, null, "one ‹_tw_›*X*three")]
    public void MC008_ARunWithNothingInItIsNoPartOfTheControlsEdge(int at, int length, string? place, string expected)
    {
        const string nothing = "<w:r><w:rPr><w:i/></w:rPr></w:r>";
        using var session = Open(Doc(P(Run("one ") + Control(1, nothing + Run("two", "<w:i/>") + nothing) + Run(" three"))));
        Ok(session.ReplaceTextAtSpan(First(session), at, length, "X", null, place));
        Assert.Equal(length == 0 && at == 7 ? expected.Replace("three", " three") : expected, Body(session.Save())[0]);
    }

    // ─── Placeholders ─────────────────────────────────────────────────────

    [Theory]
    [InlineData(0)]
    [InlineData(12)]
    [InlineData(30)]
    public void MC010_TextTypedInAPlaceholderReplacesAllOfIt(int at)
    {
        using var session = Open(Doc(P(Run("To ") + Control(1, PromptRun, flags: Shows) + Run("."))));
        Assert.Equal(30, Prompt.Length);
        Ok(session.ReplaceTextAtSpan(First(session), 3 + at, 0, "A", null, ControlId(session, 1)));
        Assert.Equal("To ‹*A*›.", Body(session.Save())[0]);
        Ok(session.ReplaceTextAtSpan(First(session), 4, 0, "da", null, ControlId(session, 1)));
        Assert.Equal("To ‹*Ada*›.", Body(session.Save())[0]);
    }

    [Fact]
    public void MC011_APlaceholderTypedOverOrPartlyDeletedIsReplaced()
    {
        using var session = Open(Doc(P(Run("To ") + Control(1, PromptRun, flags: Shows) + Run("."))));
        Ok(session.ReplaceTextAtSpan(First(session), 3, Prompt.Length, "Ada Lane"));
        Assert.Equal("To ‹*Ada Lane*›.", Body(session.Save())[0]);
        Assert.True(session.Undo());
        Assert.Equal($"To ‹?~{Prompt}~›.", Body(session.Save())[0]);
        Assert.NotNull(Props(session.Save(), 1).Element(W + "showingPlcHdr"));
    }

    [Fact]
    public void MC012_AnEmptiedControlShowsItsPlaceholder_InAStyleTheDocumentThenHas()
    {
        using var session = Open(Doc(P(Run("To ") + Control(1, Run("Ada", "<w:i/>"), flags: Names) + Run("."))));
        Ok(session.ReplaceTextAtSpan(First(session), 3, 3, ""));
        var saved = session.Save();
        Assert.Equal($"To ‹?~{Prompt}~›.", Body(saved)[0]);
        Assert.Equal("Placeholder Text", Read(saved, d => (string?)d.MainDocumentPart!.StyleDefinitionsPart!.GetXDocument().Root!
            .Elements(W + "style").Single(s => (string?)s.Attribute(W + "styleId") == "PlaceholderText").Element(W + "name")!.Attribute(W + "val")));
        AssertValid(saved);
        // Typing again gives the control's own formatting, not that of the text that was deleted.
        Ok(session.ReplaceTextAtSpan(First(session), 3, 0, "B", null, ControlId(session, 1)));
        Assert.Equal("To ‹*B*›.", Body(session.Save())[0]);
    }

    [Fact]
    public void MC013_AControlThatNamesNoPlaceholderShowsFiveSpaces()
    {
        using var session = Open(Doc(P(Run("To ") + Control(1, Run("Ada")) + Run("."))));
        Ok(session.ReplaceTextAtSpan(First(session), 3, 3, ""));
        Assert.Equal("To ‹?*     *›.", Body(session.Save())[0]);
    }

    [Fact]
    public void MC014_APlaceholderTheDocumentDoesNotDefineComesBackAsItWas()
    {
        var gone = "<w:placeholder><w:docPart w:val=\"Gone\"/></w:placeholder><w:showingPlcHdr/>";
        using var session = Open(Doc(P(Run("To ") + Control(1, Run("name here", "<w:i/>"), flags: gone) + Run("."))));
        Ok(session.ReplaceTextAtSpan(First(session), 3, 9, "Ada"));
        Assert.Equal("To ‹*Ada*›.", Body(session.Save())[0]);
        Ok(session.ReplaceTextAtSpan(First(session), 3, 3, ""));
        Assert.Equal("To ‹?_name here_›.", Body(session.Save())[0]);
    }

    [Fact]
    public void MC015_AControlAroundAParagraphWorksTheSame()
    {
        using var session = Open(Doc(P(Run("Lead")) + Control(1, P(PromptRun), flags: Shows) + P(Run("End"))));
        var id = Id(session, Prompt);
        Ok(session.ReplaceTextAtSpan(id, 0, 0, "Ada"));
        Assert.Equal(new[] { "Lead", "*Ada*", "End" }, Body(session.Save()));
        Ok(session.ReplaceTextAtSpan(id, 0, 3, ""));
        Assert.Equal(new[] { "Lead", $"~{Prompt}~", "End" }, Body(session.Save()));
        Assert.NotNull(Props(session.Save(), 1).Element(W + "showingPlcHdr"));
        AssertValid(session.Save());
        // Deleted with its only paragraph, and back with an undo.
        Ok(session.DeleteBlock(id));
        Assert.Equal(new[] { "Lead", "End" }, Body(session.Save()));
        Assert.True(session.Undo());
        Assert.Equal(new[] { "Lead", $"~{Prompt}~", "End" }, Body(session.Save()));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MC017_AnEmptiedControlAroundAParagraphIsRemovedAndLeavesTheParagraph(bool tracked)
    {
        using var session = Open(Doc(P(Run("Lead")) + Control(1, P(Control(2, PromptRun, flags: Shows)), "") + Control(3, P(PromptRun), flags: Shows)
            + Control(4, P(Run("one")) + P(Run("two")), "") + P(Run("End"))), tracked);
        // One in the paragraph goes first (the one around it is empty then, and names no placeholder), and one around
        // several paragraphs with none of them.
        Ok(session.ReplaceTextAtSpan(Id(session, Prompt), 0, Prompt.Length, "", null, ""));
        Ok(session.ReplaceTextAtSpan(Id(session, "one"), 0, 3, "", null, ""));
        Assert.Equal(new[] { "1", "3", "4" }, session.ListContentControls().Where(c => c.NativeId != "2").Select(c => c.NativeId));
        var before = Body(session.Save());
        Ok(session.ReplaceTextAtSpan(Id(session, Prompt), 0, Prompt.Length, "", null, ""));
        Assert.Equal(6, Body(session.Save()).Length);
        if (!tracked)
        {
            Assert.Equal(new[] { "Lead", "*     *", "", "", "two", "End" }, Body(session.Save()));
            Assert.Equal(new[] { "1", "4" }, session.ListContentControls().Select(c => c.NativeId));
        }
        AssertValid(session.Save());
        Assert.True(session.Undo());
        Assert.Equal(before, Body(session.Save()));
    }

    [Theory]
    [InlineData("cell", "", "p")]
    [InlineData("cell", "table", "tbl p")]
    [InlineData("cell", "paragraph", "p")]
    [InlineData("header", "", "p")]
    [InlineData("header", "table", "tbl")]
    public void MC018_WhatADeletedControlStoodInKeepsTheParagraphItNeeds(string place, string before, string left)
    {
        static string Table(string cell) => "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>" +
            $"<w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{cell}</w:tc></w:tr></w:tbl>";
        var content = (before == "table" ? Table(P(Run("inner"))) : before == "paragraph" ? P(Run("before")) : "") + Control(1, P(Run("Ada")));
        using var session = Open(place == "cell" ? Doc(P(Run("Lead")) + Table(content) + P(Run("End"))) : Doc(P(Run("Lead")), header: content));
        var original = Held(session.Save());
        Ok(session.DeleteBlock(session.Project().AnchorIndex.Values.Where(v => v.Anchor.Kind == "p").Select(v => v.Anchor.Id)
            .Single(id => session.GetAnchorInfo(id)!.TextPreview == "Ada")));
        var saved = session.Save();
        Assert.Equal(left, Held(saved));
        AssertValid(saved);
        Assert.True(session.Undo());
        Assert.Equal(original, Held(session.Save()));

        string Held(byte[] file) => Read(file, d => string.Join(' ', (place == "cell"
            ? d.MainDocumentPart!.GetXDocument().Descendants(W + "tc").First()
            : d.MainDocumentPart!.HeaderParts.Single().GetXDocument().Root!)
            .Elements().Select(e => e.Name.LocalName).Where(n => n != "tcPr")));
    }

    [Fact]
    public void MC016_ATemporaryControlIsGoneOnceItHoldsText()
    {
        using var session = Open(Doc(P(Run("To ") + Control(1, PromptRun, flags: Names + "<w:temporary/><w:showingPlcHdr/>") + Run("."))));
        Ok(session.ReplaceTextAtSpan(First(session), 3, Prompt.Length, "Ada"));
        Assert.Equal("To *Ada*.", Body(session.Save())[0]);
        Assert.True(session.Undo());
        Assert.Equal($"To ‹?~{Prompt}~›.", Body(session.Save())[0]);
    }

    // ─── Dates, lists, check boxes ────────────────────────────────────────

    [Theory]
    [InlineData("January 15, 2027", "2027-01-15T00:00:00Z", "2027-01-15T00:00:00")]
    [InlineData("1/15/2027", "2027-01-15T00:00:00Z", "2027-01-15T00:00:00")]
    [InlineData("next spring", null, "next spring")]
    public void MC020_ADateControlReadsItsDateFromWhatIsTyped(string typed, string? fullDate, string stored)
    {
        using var session = Open(Doc(P(Run("On ") + Control(1, PromptRun, DateKind, Shows + Bind("day")) + Run("."))));
        Ok(session.ReplaceTextAtSpan(First(session), 3, Prompt.Length, typed));
        var saved = session.Save();
        Assert.Equal($"On ‹*{typed}*›.", Body(saved)[0]);
        Assert.Equal(fullDate, FullDate(saved, 1));
        Assert.Equal(stored, Stored(saved, "day"));
        AssertValid(saved);
    }

    [Fact]
    public void MC023_ADateControlTellsItsDayAndHowItsOwnFormatWritesIt()
    {
        using var session = Open(Doc(P(Run("On ") + Control(1, PromptRun, DateKind, Shows + Bind("day")) + Run(", again ") +
            Control(2, PromptRun, DateKind, Shows + Bind("day")) + Run("."))));
        ContentControlInfo Info(int native) => session.ListContentControls().Single(c => c.NativeId == native.ToString());
        Assert.Equal((null, null), (Info(1).DateValue, Info(1).DateText));
        Ok(session.ReplaceTextAtSpan(First(session), 3, Prompt.Length, "1/15/2027"));
        // What is typed stays as it is while it is typed; the other control shows the day in its format.
        Assert.Equal("On ‹*1/15/2027*›, again ‹*January 15, 2027*›.", Body(session.Save())[0]);
        Assert.Equal(("2027-01-15", "January 15, 2027"), (Info(1).DateValue, Info(1).DateText));
        Ok(session.SetContentControlDate(Info(1).AnchorId, DateTimeOffset.Parse(Info(1).DateValue + "T00:00:00Z", System.Globalization.CultureInfo.InvariantCulture)));
        Assert.Equal("On ‹*January 15, 2027*›, again ‹*January 15, 2027*›.", Body(session.Save())[0]);
        Ok(session.ReplaceTextAtSpan(First(session), 3, "January 15, 2027".Length, "next spring"));
        Assert.Equal((null, null), (Info(1).DateValue, Info(1).DateText));
        Assert.Equal((null, null), (Info(2).DateValue, Info(2).DateText));
    }

    [Fact]
    public void MC021_ADropDownListTakesOnlyItsItems_AComboBoxAnyText()
    {
        using var session = Open(Doc(
            P(Run("A ") + Control(1, PromptRun, $"<w:dropDownList>{Items}</w:dropDownList>", Shows + Bind("kind")) + Run(".")) +
            P(Run("B ") + Control(2, PromptRun, $"<w:comboBox>{Items}</w:comboBox>", Shows + Bind("note")) + Run("."))));
        var (list, combo) = (Id(session, "A "), Id(session, "B "));
        int undo = session.UndoCount;
        var refused = session.ReplaceTextAtSpan(list, 2, Prompt.Length, "Rent");
        Assert.Equal(EditErrorCode.ContentControlWrongType, refused.Error!.Code);
        Assert.Equal(undo, session.UndoCount);
        Assert.Equal($"A ‹?~{Prompt}~›.", Body(session.Save())[0]);

        Ok(session.ReplaceTextAtSpan(list, 2, Prompt.Length, "Lease"));
        Ok(session.ReplaceTextAtSpan(combo, 2, Prompt.Length, "Rent"));
        var saved = session.Save();
        Assert.Equal(new[] { "A ‹*Lease*›.", "B ‹*Rent*›." }, Body(saved));
        Assert.Equal(("S", "Rent"), (Stored(saved, "kind"), Stored(saved, "note")));
        Assert.Equal("S", (string?)Props(saved, 1).Element(W + "dropDownList")!.Attribute(W + "lastValue"));

        Ok(session.SelectContentControlItem(ControlId(session, 1), "L"));
        Ok(session.SelectContentControlItem(ControlId(session, 2), "Loan"));
        saved = session.Save();
        Assert.Equal(new[] { "A ‹*Loan*›.", "B ‹*Loan*›." }, Body(saved));
        Assert.Equal(("L", "L"), (Stored(saved, "kind"), Stored(saved, "note")));
    }

    [Fact]
    public void MC022_ACheckBoxTakesNoText_AndStoresItsState()
    {
        using var session = Open(Doc(P(Run("Done ") + Control(1, Run("☐", "<w:i/>"), BoxKind, Bind("done")) + Run(" yes"))));
        var id = First(session);
        foreach (var (start, length, text) in new[] { (5, 0, "x"), (6, 0, "x"), (5, 1, "x"), (5, 1, "") })
            Assert.Equal(EditErrorCode.ContentControlWrongType,
                session.ReplaceTextAtSpan(id, start, length, text, null, ControlId(session, 1)).Error!.Code);
        Ok(session.SetContentControlChecked(ControlId(session, 1), true));
        Assert.Equal("Done ‹*☒*› yes", Body(session.Save())[0]);
        Assert.Equal("true", Stored(session.Save(), "done"));
        Ok(session.SetContentControlChecked(ControlId(session, 1), false));
        Assert.Equal("false", Stored(session.Save(), "done"));
        // Beside it text goes, and past both its ends a deletion takes it.
        Ok(session.ReplaceTextAtSpan(id, 6, 0, "x", null, ""));
        Assert.Equal("Done ‹*☐*›*x* yes", Body(session.Save())[0]);
        Ok(session.ReplaceTextAtSpan(id, 4, 3, ""));
        Assert.Equal("Done yes", Body(session.Save())[0]);
    }

    // ─── Locks ────────────────────────────────────────────────────────────

    [Theory]
    // Whether the text can be changed, and whether the control can be deleted.
    [InlineData("sdtLocked", true, false)]
    [InlineData("contentLocked", false, true)]
    [InlineData("sdtContentLocked", false, false)]
    public void MC030_ALockedControlRefusesWhatItsLockForbids(string token, bool changes, bool goes)
    {
        using var session = Open(Doc(P(Run("one ") + Control(1, Run("two"), flags: Locked(token)) + Run(" three")) + P(Run("End"))));
        var id = First(session);
        var before = session.Save();
        foreach (var (allowed, edit) in new (bool, Func<EditResult>)[]
        {
            (changes, () => session.ReplaceTextAtSpan(id, 5, 0, "X")),
            (changes, () => session.ReplaceTextAtSpan(id, 4, 3, "")),
            (changes, () => session.ReplaceTextAtSpan(id, 3, 3, "")),
            (goes, () => session.ReplaceTextAtSpan(id, 3, 5, "")),
            (goes, () => session.DeleteBlock(id)),
            (true, () => session.ReplaceTextAtSpan(id, 0, 3, "")),
            (true, () => session.ReplaceTextAtSpan(id, 7, 0, "X", null, "")),
        })
        {
            int undo = session.UndoCount;
            var result = edit();
            if (allowed)
            {
                Ok(result);
                Assert.True(session.Undo());
            }
            else
            {
                Assert.Equal(EditErrorCode.ContentControlLocked, result.Error!.Code);
                Assert.Equal(undo, session.UndoCount);
            }
            Assert.Equal(Body(before), Body(session.Save()));
        }
    }

    [Theory]
    [InlineData("contentLocked", "")]
    [InlineData("sdtContentLocked", "")]
    [InlineData("sdtContentLocked", "<w:group/>")]
    // A group needs no lock for that.
    [InlineData(null, "<w:group/>")]
    public void MC031_ALockedControlLeavesTheControlsInItOpen(string? token, string kind)
    {
        using var session = Open(Doc(Control(1, P(Run("fixed ") + Control(2, Run("open")) + Run(" fixed")), kind, token is null ? "" : Locked(token))));
        var id = First(session);
        Ok(session.ReplaceTextAtSpan(id, 6, 4, "changed"));
        Assert.Equal("fixed ‹changed› fixed", Body(session.Save())[0]);
        Assert.Equal(EditErrorCode.ContentControlLocked, session.ReplaceTextAtSpan(id, 0, 0, "X").Error!.Code);
        Assert.Equal(EditErrorCode.ContentControlLocked, session.ReplaceTextAtSpan(id, 6, 7, "", null, "").Error!.Code);
        Assert.Equal("fixed ‹changed› fixed", Body(session.Save())[0]);
    }

    [Theory]
    [InlineData(null, true)]
    [InlineData("contentLocked", true)]
    [InlineData("sdtLocked", false)]
    public void MC032_AGroupGoesWithAllItHoldsUnlessItIsLockedAgainstThat(string? token, bool goes)
    {
        using var session = Open(Doc(P(Run("one ") + Control(1, Run("fixed ") + Control(2, Run("open")), "<w:group/>", token is null ? "" : Locked(token))
            + Run(" two"))));
        var id = First(session);
        Assert.Equal(EditErrorCode.ContentControlLocked, session.ReplaceTextAtSpan(id, 4, 10, "").Error!.Code);
        var all = session.ReplaceTextAtSpan(id, 3, 12, "");
        Assert.Equal(goes, all.Success);
        Assert.Equal(goes ? "onetwo" : "one ‹fixed ‹open›› two", Body(session.Save())[0]);
    }

    // ─── Stored values ────────────────────────────────────────────────────

    private static string Copies() =>
        P(Run("Buyer: ") + Control(1, PromptRun, flags: Shows + Bind("buyer")) + Run(".")) +
        P(Run("Again ") + Control(2, PromptRun, flags: Shows + Bind("buyer"), format: "<w:i/>") + Run(" and ")
            + Control(3, PromptRun, kind: "", flags: Shows + Bind("buyer"), format: "") + Run("."));

    [Fact]
    public void MC040_TypingInABoundControlStoresIt_AndShowsItInEveryOther()
    {
        var header = P(Run("For ") + Control(9, PromptRun, flags: Shows + Bind("buyer")));
        using var session = Open(Doc(Copies(), header: header));
        var original = session.Save();
        var empty = new[] { $"Buyer: ‹?~{Prompt}~›.", $"Again ‹?~{Prompt}~› and ‹?~{Prompt}~›." };
        Assert.Equal(empty, Body(original));

        var typed = session.ExecuteMutation(null, s => s.ReplaceTextAtSpan(First(s), 7, Prompt.Length, "A"));
        Ok(typed);
        Assert.Equal(3, typed.SettledBlocks.Count);
        Ok(session.ReplaceTextAtSpan(First(session), 8, 0, "da", null, ControlId(session, 1)));
        var saved = session.Save();
        Assert.Equal(new[] { "Buyer: ‹*Ada*›.", "Again ‹_Ada_› and ‹Ada›." }, Body(saved));
        Assert.Equal("For ‹*Ada*›", Header(saved));
        Assert.Equal("Ada", Stored(saved, "buyer"));
        AssertValid(saved);

        // One undo takes back the text, the stored value and the other copies together.
        Assert.True(session.Undo());
        saved = session.Save();
        Assert.Equal(new[] { "Buyer: ‹*A*›.", "Again ‹_A_› and ‹A›." }, Body(saved));
        Assert.Equal(("A", "For ‹*A*›"), (Stored(saved, "buyer"), Header(saved)));
        Assert.True(session.Undo());
        saved = session.Save();
        Assert.Equal(empty, Body(saved));
        Assert.Equal(("", $"For ‹?~{Prompt}~›"), (Stored(saved, "buyer"), Header(saved)));
        Assert.True(session.Redo());
        Assert.True(session.Redo());
        saved = session.Save();
        Assert.Equal(("Ada", "For ‹*Ada*›"), (Stored(saved, "buyer"), Header(saved)));

        // Typed in another copy, and emptied there.
        Ok(session.ReplaceTextAtSpan(Id(session, "Again"), 6, 3, "Bo"));
        saved = session.Save();
        Assert.Equal(new[] { "Buyer: ‹*Bo*›.", "Again ‹_Bo_› and ‹Bo›." }, Body(saved));
        Ok(session.ReplaceTextAtSpan(Id(session, "Again"), 6, 2, ""));
        saved = session.Save();
        Assert.Equal(empty, Body(saved));
        Assert.Equal(("", $"For ‹?~{Prompt}~›"), (Stored(saved, "buyer"), Header(saved)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MC048_AnotherControlOfTheSameValueInFrontMovesTheTextOnly(bool tracked)
    {
        // The edit in the second control changes the first one too, and with it every offset after it.
        byte[] Twice() => Doc(P(Control(1, Run("Ann Lee"), flags: Bind("buyer"), format: "") + Run(", ") +
            Control(2, Run("Ann Lee"), flags: Bind("buyer"), format: "") + Run(" and more")), EmptyStore.Replace("<buyer/>", "<buyer>Ann Lee</buyer>"));

        using (var session = Open(Twice(), tracked))
        {
            Ok(session.ReplaceTextAtSpan(First(session), 12, 8, "X"));
            var saved = session.Save();
            Assert.Equal(tracked ? "‹{-Ann Lee-}{+Ann+}›, ‹Ann{- Lee-}›{- and-}{+X+} more" : "‹Ann›, ‹Ann›X more", Body(saved)[0]);
            Assert.Equal("Ann", Stored(saved, "buyer"));
            AssertValid(saved);
            Assert.True(session.Undo());
            Assert.Equal("‹Ann Lee›, ‹Ann Lee› and more", Body(session.Save())[0]);
        }
        using (var session = Open(Twice(), tracked))
        {
            Ok(session.ReplaceTextAtSpanWithFormat(First(session), 9, 0, "Mr. ", new FormatOp { Italic = true }, null, ControlId(session, 2)));
            var saved = session.Save();
            Assert.Equal(tracked ? "‹{-Ann Lee-}{+Mr. Ann Lee+}›, ‹{+_Mr. _+}Ann Lee› and more" : "‹Mr. Ann Lee›, ‹_Mr. _Ann Lee› and more",
                Body(saved)[0]);
            Assert.Equal("Mr. Ann Lee", Stored(saved, "buyer"));
        }
    }

    [Fact]
    public void MC041_AFailedEditAndARolledBackBatchLeaveTheStoredValue()
    {
        using var session = Open(Doc(Copies()));
        Ok(session.ReplaceTextAtSpan(First(session), 7, Prompt.Length, "Ada"));
        using (session.BeginTransaction())
        {
            Ok(session.ReplaceTextAtSpan(First(session), 7, 3, "Bo"));
            Assert.Equal("Bo", Stored(session.Save(), "buyer"));
        }
        var saved = session.Save();
        Assert.Equal("Ada", Stored(saved, "buyer"));
        Assert.Equal("Buyer: ‹*Ada*›.", Body(saved)[0]);
        Assert.True(session.Undo());
        Assert.Equal("", Stored(session.Save(), "buyer"));
        Assert.Equal($"Buyer: ‹?~{Prompt}~›.", Body(session.Save())[0]);
    }

    [Fact]
    public void MC042_EachKindShowsTheStoredValueItsOwnWay()
    {
        var body = P(Run("Text ") + Control(1, PromptRun, flags: Shows + Bind("day")) + Run(".")) +
            P(Run("Date ") + Control(2, PromptRun, DateKind, Shows + Bind("day")) + Run(".")) +
            P(Run("Kind ") + Control(3, PromptRun, flags: Shows + Bind("kind")) + Run(".")) +
            P(Run("List ") + Control(4, PromptRun, $"<w:dropDownList>{Items}</w:dropDownList>", Shows + Bind("kind")) + Run(".")) +
            P(Run("Done ") + Control(5, PromptRun, flags: Shows + Bind("done")) + Run(".")) +
            P(Run("Box ") + Control(6, Run("☐"), BoxKind, Bind("done")) + Run("."));
        using var session = Open(Doc(body));
        Ok(session.ReplaceTextAtSpan(Id(session, "Text"), 5, Prompt.Length, "2027-01-15"));
        Ok(session.ReplaceTextAtSpan(Id(session, "Kind"), 5, Prompt.Length, "S"));
        Ok(session.ReplaceTextAtSpan(Id(session, "Done "), 5, Prompt.Length, "true"));
        var saved = session.Save();
        Assert.Equal(new[] { "Text ‹*2027-01-15*›.", "Date ‹*January 15, 2027*›.", "Kind ‹*S*›.", "List ‹*Lease*›.", "Done ‹*true*›.", "Box ‹*☒*›." },
            Body(saved));
        Assert.Equal("2027-01-15T00:00:00Z", FullDate(saved, 2));
        Assert.Equal("1", (string?)Props(saved, 6).Element(W14 + "checkbox")!.Element(W14 + "checked")!.Attribute(W14 + "val"));

        Ok(session.SetContentControlDate(ControlId(session, 2), DateTimeOffset.Parse("2028-02-03T00:00:00Z"), "February 3, 2028"));
        Ok(session.SetContentControlChecked(ControlId(session, 6), false));
        saved = session.Save();
        Assert.Equal("Text ‹*2028-02-03T00:00:00*›.", Body(saved)[0]);
        Assert.Equal("Done ‹*false*›.", Body(saved)[4]);
        AssertValid(saved);
    }

    [Fact]
    public void MC043_LinesAndTabsAreStoredAndShown()
    {
        var body = P(Run("One ") + Control(1, PromptRun, "<w:text w:multiLine=\"1\"/>", Shows + Bind("note")) + Run(".")) +
            P(Run("Two ") + Control(2, PromptRun, flags: Shows + Bind("note")) + Run("."));
        using var session = Open(Doc(body));
        Ok(session.ReplaceTextAtSpan(First(session), 4, Prompt.Length, "a\nb\tc"));
        var saved = session.Save();
        Assert.Equal(new[] { "One ‹*a\nb\tc*›.", "Two ‹*ab\tc*›." }, Body(saved));
        Assert.Equal("a\nb\tc", Stored(saved, "note"));
        // Changed where the lines are run together, the value has one line.
        Ok(session.ReplaceTextAtSpan(Id(session, "Two"), 8, 0, "d", null, ControlId(session, 2)));
        saved = session.Save();
        Assert.Equal(new[] { "One ‹*ab\tcd*›.", "Two ‹*ab\tcd*›." }, Body(saved));
        Assert.Equal("ab\tcd", Stored(saved, "note"));
    }

    [Fact]
    public void MC044_ABindingIsFoundByItsStore_ElseInAnyStoreByItsPath()
    {
        const string other = "{5D3C0A6E-0000-4000-8000-0000000000FF}";
        using var session = Open(Doc(
            P(Run("One ") + Control(1, PromptRun, flags: Shows + Bind("buyer", other)) + Run(".")) +
            P(Run("Two ") + Control(2, PromptRun, flags: Shows + Bind("missing")) + Run(".")) +
            P(Run("Three ") + Control(3, PromptRun, flags: Shows + Bind("note").Replace("/d:deal[1]/d:note[1]", "count(//d:note)")) + Run("."))));
        foreach (var (lead, id) in new[] { ("One ", 1), ("Two ", 2), ("Three ", 3) })
            Ok(session.ReplaceTextAtSpan(Id(session, lead), lead.Length, Prompt.Length, lead.Trim()));
        var saved = session.Save();
        Assert.Equal("One", Stored(saved, "buyer"));
        Assert.Equal(new[] { "One ‹*One*›.", "Two ‹*Two*›.", "Three ‹*Three*›." }, Body(saved));
        // A binding to no value stays, one the session cannot follow goes, so the typed text is what the document says.
        Assert.NotNull(Props(saved, 2).Element(W + "dataBinding"));
        Assert.Null(Props(saved, 3).Element(W + "dataBinding"));
    }

    [Fact]
    public void MC045_ADocumentPropertyIsWritten_AndMadeWhenItWasNeverSet()
    {
        string Property(string xpath) => "<w:dataBinding w:prefixMappings=\"xmlns:c='http://schemas.openxmlformats.org/package/2006/metadata/core-properties' " +
            $"xmlns:e='http://purl.org/dc/elements/1.1/'\" w:xpath=\"{xpath}\" w:storeItemID=\"{{6C3C8BC8-F283-45AE-878A-BAB7291924A1}}\"/>";
        var doc = Doc(P(Run("Title ") + Control(1, PromptRun, flags: Shows + Property("/c:coreProperties[1]/e:title[1]")) + Run(".")) +
            P(Run("Same ") + Control(2, PromptRun, flags: Shows + Property("/c:coreProperties[1]/e:title[1]")) + Run(".")));
        using var stream = new MemoryStream();
        stream.Write(doc);
        using (var package = WordprocessingDocument.Open(stream, true)) package.PackageProperties.Subject = "loans";
        using var session = Open(stream.ToArray());
        Ok(session.ReplaceTextAtSpan(First(session), 6, Prompt.Length, "Deed"));
        var saved = session.Save();
        Assert.Equal(new[] { "Title ‹*Deed*›.", "Same ‹*Deed*›." }, Body(saved));
        Assert.Equal(("Deed", "loans"), Read(saved, d => (d.PackageProperties.Title, d.PackageProperties.Subject)));
        Assert.True(session.Undo());
        Assert.True(string.IsNullOrEmpty(Read(session.Save(), d => d.PackageProperties.Title)));
    }

    [Fact]
    public void MC046_AFormattedValueIsStoredWithItsFormatting()
    {
        var rich = "<w15:dataBinding w:prefixMappings=\"xmlns:d='urn:test:deal'\" w:xpath=\"/d:deal[1]/d:clause[1]\" " + $"w:storeItemID=\"{StoreId}\"/>";
        using var session = Open(Doc(
            P(Run("One ") + Control(1, Run("plain ") + Run("slanted", "<w:i/>"), "", rich) + Run(".")) +
            P(Run("Two ") + Control(2, PromptRun, "", Shows + rich) + Run("."))));
        Ok(session.ReplaceTextAtSpan(First(session), 4, 5, "Plain"));
        var saved = session.Save();
        Assert.Equal(new[] { "One ‹Plain _slanted_›.", "Two ‹Plain _slanted_›." }, Body(saved));
        var stored = XDocument.Parse(Stored(saved, "clause"));
        Assert.Equal("Plain _slanted_", Show(stored.Descendants(W + "body").Single().Element(W + "p")!));
        // A change of the formatting alone is stored too.
        Ok(session.ApplyFormat(First(session), new CharSpan(4, 5), new FormatOp { Bold = true }));
        saved = session.Save();
        Assert.Equal(new[] { "One ‹*Plain* _slanted_›.", "Two ‹*Plain* _slanted_›." }, Body(saved));
        AssertValid(saved);
    }

    [Fact]
    public void MC047_ControlOperationsWorkOnBoundControls()
    {
        using var session = Open(Doc(Copies()));
        var control = session.ListContentControls()[0];
        Assert.True(control.CanMutate, control.UnsupportedReason);
        Assert.True(control.IsBound);
        Ok(session.FillContentControlText(control.AnchorId, "Ada Lane"));
        Assert.Equal("Ada Lane", Stored(session.Save(), "buyer"));
        Assert.Equal("Again ‹_Ada Lane_› and ‹Ada Lane›.", Body(session.Save())[1]);
    }

    // ─── Tracked changes ──────────────────────────────────────────────────

    [Fact]
    public void MC050_TrackedTextInAPlaceholderIsAnInsertionOnly()
    {
        using var session = Open(Doc(Copies()), tracked: true);
        Ok(session.ReplaceTextAtSpan(First(session), 7, Prompt.Length, "Ada"));
        var saved = session.Save();
        Assert.Equal(new[] { "Buyer: ‹{+*Ada*+}›.", "Again ‹{+_Ada_+}› and ‹{+Ada+}›." }, Body(saved));
        Assert.Equal("Ada", Stored(saved, "buyer"));
        AssertValid(saved);
        Ok(session.RejectAllRevisions());
        saved = session.Save();
        Assert.Equal(new[] { $"Buyer: ‹?~{Prompt}~›.", $"Again ‹?~{Prompt}~› and ‹?~{Prompt}~›." }, Body(saved));
        Assert.Equal("", Stored(saved, "buyer"));
    }

    [Fact]
    public void MC051_TrackedDeletionOfAllLeavesItStruck_WithNoPlaceholder()
    {
        var body = P(Run("One ") + Control(1, Run("Ada"), flags: Names + Bind("buyer")) + Run(".")) +
            P(Run("Two ") + Control(2, Run("Ada"), flags: Names + Bind("buyer")) + Run("."));
        using var session = Open(Doc(body, EmptyStore.Replace("<buyer/>", "<buyer>Ada</buyer>")), tracked: true);
        Ok(session.ReplaceTextAtSpan(First(session), 4, 3, ""));
        var saved = session.Save();
        Assert.Equal(new[] { "One ‹{-Ada-}›.", "Two ‹{-Ada-}›." }, Body(saved));
        Assert.Equal("", Stored(saved, "buyer"));
        Ok(session.ReplaceTextAtSpan(First(session), 4, 0, "Bo", null, ControlId(session, 1)));
        saved = session.Save();
        Assert.Equal("Bo", Stored(saved, "buyer"));
        Assert.Equal("Two ‹{-Ada-}{+*Bo*+}›.", Body(saved)[1]);
        AssertValid(saved);
        Ok(session.AcceptAllRevisions());
        saved = session.Save();
        Assert.Equal(new[] { "One ‹*Bo*›.", "Two ‹*Bo*›." }, Body(saved));
    }

    [Theory]
    // The struck text stays, and what is typed goes where the selection ends.
    [InlineData(4, 3, "one ‹{-_two_-}{+_X_+}› three")]
    [InlineData(5, 3, "one ‹_t_{-_wo_-}›{- -}{+X+}three")]
    [InlineData(4, 4, "one ‹{-_two_-}›{- -}{+X+}three")]
    [InlineData(3, 2, "one{- -}‹{-_t_-}{+_X_+}_wo_› three")]
    [InlineData(3, 4, "one{- -}‹{-_two_-}{+_X_+}› three")]
    [InlineData(3, 5, "one{- -}«‹»{-_two_-}«›»{- -}{+X+}three")]
    public void MC053_TrackedTextOverASelectionGoesWhereItEnds(int start, int length, string expected)
    {
        using var session = Open(Doc(P(Run("one ") + Control(1, Run("two", "<w:i/>"), flags: Names) + Run(" three"))), tracked: true);
        var before = session.Save();
        Ok(session.ReplaceTextAtSpan(First(session), start, length, "X"));
        Assert.Equal(expected, Body(session.Save())[0]);
        AssertValid(session.Save());
        Assert.True(session.Undo());
        Assert.Equal(Body(before), Body(session.Save()));
    }

    [Theory]
    // Struck text on both sides of the control's end: the place and the side together name one of the three places there.
    [InlineData("in", DeletedTextSide.Before, "one ‹_t_{+_X_+}{-_wo_-}›{- -}three")]
    [InlineData("in", DeletedTextSide.After, "one ‹_t_{-_wo_-}{+_X_+}›{- -}three")]
    [InlineData("out", DeletedTextSide.Before, "one ‹_t_{-_wo_-}›{+*X*+}{- -}three")]
    [InlineData("out", DeletedTextSide.After, "one ‹_t_{-_wo_-}›{- -}{+X+}three")]
    public void MC056_TextGoesOnASideOfTheStruckTextWhereItIsPut(string place, DeletedTextSide side, string expected)
    {
        using var session = Open(Doc(P(Run("one ") + Control(1, Run("two", "<w:i/>"), flags: Names) + Run(" three"))), tracked: true);
        Ok(session.ReplaceTextAtSpan(First(session), 5, 3, ""));
        Assert.Equal("one ‹_t_{-_wo_-}›{- -}three", Body(session.Save())[0]);
        Ok(session.ReplaceTextAtSpan(First(session), 5, 0, "X", side, place == "in" ? ControlId(session, 1) : ""));
        Assert.Equal(expected, Body(session.Save())[0]);
        AssertValid(session.Save());
    }

    // A control deleted with its text takes no room, as struck text does: text goes on a side of all that is struck there.
    [Theory]
    [InlineData(DeletedTextSide.Before, true)]
    [InlineData(DeletedTextSide.After, false)]
    public void MC058_TextGoesOnASideOfAControlStruckWithTheTextAroundIt(DeletedTextSide side, bool before)
    {
        using var session = Open(Doc(P(Run("one ") + Control(1, Run("two", "<w:i/>"), flags: Names) + Run(" three"))), tracked: true);
        Ok(session.ReplaceTextAtSpan(First(session), 3, 5, ""));
        var struck = Body(session.Save())[0];
        Ok(session.ReplaceTextAtSpan(First(session), 3, 0, "X", side, ""));
        var body = Body(session.Save())[0].Replace("*", "");
        Assert.Equal(struck.Replace("*", ""), body.Replace("{+X+}", ""));
        Assert.StartsWith(before ? "one{+X+}{-" : "one{- -}", body);
        Assert.EndsWith(before ? "-}three" : "{+X+}three", body);
        AssertValid(session.Save());
        Ok(session.AcceptAllRevisions());
        Assert.Equal("oneXthree", Body(session.Save())[0].Replace("*", ""));
    }

    // Text typed in a control that is marked deleted, then beside it: the marks of its deletion are no part of its text.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void MC059_TextBesideAControlMarkedDeletedStaysOutOfIt(bool behind)
    {
        using var session = Open(Doc(P(Run("one ") + Control(1, Run("two"), flags: Names) + Run(" three"))), tracked: true);
        Ok(session.ReplaceTextAtSpan(First(session), 3, 5, ""));
        Ok(session.ReplaceTextAtSpan(First(session), 3, 0, "AB", null, ControlId(session, 1)));
        Ok(session.ReplaceTextAtSpan(First(session), behind ? 5 : 3, 0, "C", null, ""));
        var body = Body(session.Save())[0].Replace("*", "");
        Assert.True(behind ? body.IndexOf('C') > body.IndexOf('\u203a') : body.IndexOf('C') < body.IndexOf('\u2039'), body);
        AssertValid(session.Save());
        Ok(session.AcceptAllRevisions());
        Assert.Equal(behind ? "oneABCthree" : "oneCABthree", Body(session.Save())[0].Replace("*", "").Replace("\u2039", "").Replace("\u203a", ""));
    }

    // A control all of whose text is struck holds none: before it, in it, after it and beside the struck text next to it are
    // one offset. Its id with "after" or "before" says which.
    [Theory]
    [InlineData("before 1", null, "Sold {+X+}‹{-Ada-}›{- and -}‹{-Bob-}›two")]
    [InlineData("after 1", DeletedTextSide.Before, "Sold ‹{-Ada-}›{+X+}{- and -}‹{-Bob-}›two")]
    [InlineData("after 1", DeletedTextSide.After, "Sold ‹{-Ada-}›{- and -}{+X+}‹{-Bob-}›two")]
    [InlineData("before 2", DeletedTextSide.Before, "Sold ‹{-Ada-}›{+X+}{- and -}‹{-Bob-}›two")]
    [InlineData("before 2", DeletedTextSide.After, "Sold ‹{-Ada-}›{- and -}{+X+}‹{-Bob-}›two")]
    [InlineData("before 2", null, "Sold ‹{-Ada-}›{- and -}{+X+}‹{-Bob-}›two")]
    [InlineData("after 2", null, "Sold ‹{-Ada-}›{- and -}‹{-Bob-}›{+X+}two")]
    [InlineData("after 2", DeletedTextSide.After, "Sold ‹{-Ada-}›{- and -}‹{-Bob-}›{+X+}two")]
    public void MC060_TextBesideAControlWhoseTextIsStruckGoesOnTheSideNamed(string place, DeletedTextSide? side, string expected)
    {
        // struck piece by piece, and all at once, which marks the controls as deleted too; and with no live text before it
        foreach (var (atOnce, lead) in new[] { (false, "Sold "), (true, "Sold "), (false, ""), (true, "") })
        {
            using var session = Open(Doc(P((lead.Length > 0 ? Run(lead) : "") + Control(1, Run("Ada"), flags: Names) + Run(" and ") +
                Control(2, Run("Bob"), flags: Names) + Run("two"))), tracked: true);
            int at = lead.Length;
            if (atOnce) Ok(session.ReplaceTextAtSpan(First(session), at, 11, "", null, ""));
            else foreach (var length in new[] { 3, 5, 3 }) Ok(session.ReplaceTextAtSpan(First(session), at, length, ""));
            var (word, id) = (place.Split(' ')[0], ControlId(session, place[^1] - '0'));
            if (atOnce) id = id[(id.LastIndexOf(':') + 1)..];    // (the editor names a control without the kind and the part)
            Ok(session.ReplaceTextAtSpan(First(session), at, 0, "X", side, $"{word} {id}"));
            var body = Body(session.Save())[0].Replace("*", "");
            Assert.Equal(expected.Replace("Sold ", lead), body.Replace("«", "").Replace("»", ""));
            Assert.DoesNotMatch("«[^»]*X", body);    // (outside the marks of a control's own deletion)
            AssertValid(session.Save());
            // what is typed next goes on with it
            Ok(session.ReplaceTextAtSpan(First(session), at + 1, 0, "Y", null, word == "after" ? "" : $"{word} {id}"));
            Assert.Contains("XY", Body(session.Save())[0].Replace("*", "").Replace("+}{+", ""));
            Ok(session.AcceptAllRevisions());
            Assert.Equal($"{lead}XYtwo", Body(session.Save())[0].Replace("*", "").Replace("‹", "").Replace("›", "")
                .Replace($"?~{Prompt}~", ""));
        }
    }

    // One struck in another control: the text beside it stays in the outer one.
    [Theory]
    [InlineData("before", "one ‹{+X+}‹{-two-}› three›")]
    [InlineData("after", "one ‹‹{-two-}›{+X+} three›")]
    public void MC061_TextBesideAStruckControlInAnotherStaysInThatOne(string word, string expected)
    {
        using var session = Open(Doc(P(Run("one ") + Control(1, Control(2, Run("two"), flags: Names) + Run(" three"), kind: "", flags: Names))), tracked: true);
        Ok(session.ReplaceTextAtSpan(First(session), 4, 3, ""));
        Ok(session.ReplaceTextAtSpan(First(session), 4, 0, "X", null, $"{word} {ControlId(session, 2)}"));
        Assert.Equal(expected, Body(session.Save())[0].Replace("*", ""));
        AssertValid(session.Save());
        // (one that is not at the offset, or not there: directly in the paragraph)
        Ok(session.ReplaceTextAtSpan(First(session), 0, 0, "Z", null, $"{word} {ControlId(session, 2)}"));
        Ok(session.ReplaceTextAtSpan(First(session), 0, 0, "V", null, $"{word} sdt:body:none"));
        Assert.StartsWith("{+VZ+}one ", Body(session.Save())[0].Replace("*", "").Replace("+}{+", ""));
    }

    [Fact]
    public void MC054_TrackedTextOverTheAuthorsOwnInsertionsLeavesNoTraceOfThem()
    {
        using var session = Open(Doc(P(Run("one ") + Control(1, Run("two", "<w:i/>"), flags: Names) + Run(" three"))), tracked: true);
        Ok(session.ReplaceTextAtSpan(First(session), 7, 0, "AB", null, ControlId(session, 1)));
        Ok(session.ReplaceTextAtSpan(First(session), 9, 0, "CD", null, ""));
        Assert.Equal("one ‹_two_{+_AB_+}›{+*CD*+} three", Body(session.Save())[0]);
        Ok(session.ReplaceTextAtSpan(First(session), 6, 4, "X"));
        Assert.Equal("one ‹_tw_{-_o_-}›{+*XD*+} three", Body(session.Save())[0]);
        AssertValid(session.Save());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MC055_ATrackedDeletionOfTheParagraphLeavesTheStoredValue(bool range)
    {
        using var session = Open(Doc(P(Run("zero")) + P(Run("one ") + Control(1, Run("two", "<w:i/>"), flags: Names + Bind("buyer")) + Run(" three")) +
            P(Run("four")), EmptyStore.Replace("<buyer/>", "<buyer>two</buyer>")), tracked: true);
        var id = Id(session, "three");
        Ok(range ? session.DeleteRange(id, Id(session, "four")) : session.DeleteBlock(id));
        var saved = session.Save();
        // (Word reads a deletion around the control as its own form, the range marks: checked in Word 16.0.20625)
        Assert.Equal("{-one -}{-‹_two_›-}{- three-}", Body(saved)[1]);
        Assert.Equal("two", Stored(saved, "buyer"));
        AssertValid(saved);
    }

    [Theory]
    // `in` names the control, `out` the paragraph, null neither.
    [InlineData("", "", "in")]
    [InlineData("", "", "out")]
    [InlineData("", "", null)]
    [InlineData("Buyer: ", "", "in")]
    [InlineData("Buyer: ", "", null)]
    [InlineData("", " buys.", "in")]
    [InlineData("", " buys.", null)]
    [InlineData("Buyer: ", ".", "out")]
    public void MC057_TextTypedInAStruckParagraphStaysOutOfAControlStruckWithIt(string before, string after, string? place)
    {
        foreach (var side in new[] { DeletedTextSide.Before, DeletedTextSide.After })
            foreach (var control in new[] { Control(1, Run("Ada")), Control(1, PromptRun, "<w:text/>", Shows) })
            {
                using var session = Open(Doc(P((before.Length > 0 ? Run(before) : "") + control + (after.Length > 0 ? Run(after) : "")) + P(Run("End"))), tracked: true);
                var id = First(session);
                Ok(session.DeleteBlock(id));
                var struck = Body(session.Save())[0];
                Ok(session.ReplaceTextAtSpan(id, 0, 0, "X", side, place switch { "in" => ControlId(session, 1), "out" => "", _ => null }));
                Assert.Equal(side == DeletedTextSide.Before ? "{+X+}" + struck : struck + "{+X+}", Body(session.Save())[0]);
                AssertValid(session.Save());
                Ok(session.AcceptAllRevisions());
                Assert.Equal("XEnd", string.Concat(Body(session.Save())).Replace("*", ""));
            }
    }

    [Fact]
    public void MC052_TrackedDeletionPastBothEndsMarksTheControlDeleted()
    {
        var body = P(Run("one ") + Control(1, Run("two"), flags: Names + Bind("buyer")) + Run(" three")) +
            P(Run("Two ") + Control(2, Run("two"), flags: Names + Bind("buyer")) + Run("."));
        using var session = Open(Doc(body, EmptyStore.Replace("<buyer/>", "<buyer>two</buyer>")), tracked: true);
        Ok(session.ReplaceTextAtSpan(First(session), 3, 5, ""));
        var saved = session.Save();
        Assert.Equal(new[] { "one{- -}«‹»{-two-}«›»{- -}three", "Two ‹two›." }, Body(saved));
        Assert.Equal("two", Stored(saved, "buyer"));
        AssertValid(saved);
        Ok(session.RejectAllRevisions());
        Assert.Equal("one ‹two› three", Body(session.Save())[0]);
        Assert.True(session.Undo());
        Ok(session.AcceptAllRevisions());
        saved = session.Save();
        Assert.Equal(new[] { "onethree", "Two ‹two›." }, Body(saved));
        Assert.Equal("two", Stored(saved, "buyer"));
    }

    // ─── Around the session ───────────────────────────────────────────────

    [Fact]
    public void MC060_WithoutTheSettingNothingIsMaintained()
    {
        using var session = new DocxSession(Doc(Copies()));
        Ok(session.ReplaceTextAtSpan(First(session), 7, Prompt.Length, "Ada"));
        var saved = session.Save();
        Assert.Equal(new[] { "Buyer: ‹?~Ada~›.", $"Again ‹?~{Prompt}~› and ‹?~{Prompt}~›." }, Body(saved));
        Assert.Equal("", Stored(saved, "buyer"));
    }

    [Fact]
    public void MC061_TheResultNamesTheParagraphsToDrawAgain()
    {
        var handle = DocxSessionOps.OpenSession(Doc(Copies()), DocxSessionJson.ParseSettings("{\"maintainContentControls\":true}"));
        try
        {
            using var projected = JsonDocument.Parse(DocxSessionOps.Project(handle));
            var ids = projected.RootElement.GetProperty("anchorIndex").EnumerateObject().Select(p => p.Name).Where(n => n.StartsWith("p:", StringComparison.Ordinal)).ToArray();
            using var typed = JsonDocument.Parse(DocxSessionOps.ReplaceTextAtSpan(handle, ids[0], 7, Prompt.Length, "Ada"));
            Assert.True(typed.RootElement.GetProperty("success").GetBoolean(), typed.RootElement.ToString());
            Assert.Equal(ids.OrderBy(i => i, StringComparer.Ordinal), typed.RootElement.GetProperty("settledBlocks").EnumerateArray()
                .Select(a => a.GetProperty("id").GetString()!).OrderBy(i => i, StringComparer.Ordinal));
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    [Fact]
    public void MC062_SplittingJoiningAndMovingKeepControlsAsTheyAre()
    {
        using var session = Open(Doc(Copies() + P(Run("End"))));
        var before = Body(session.Save());
        var split = session.SplitParagraph(First(session), 5);
        Ok(split);
        Assert.Equal(new[] { "Buyer", $": ‹?~{Prompt}~›." }, Body(session.Save()).Take(2));
        Assert.True(session.Undo());
        Assert.Equal(before, Body(session.Save()));
        Ok(session.MergeParagraphs(First(session), Id(session, "Again")));
        Assert.Equal($"Buyer: ‹?~{Prompt}~›. Again ‹?~{Prompt}~› and ‹?~{Prompt}~›.", Body(session.Save())[0]);
        // The joined paragraph's controls are still the ones that were there: typing in one fills the others.
        Ok(session.ReplaceTextAtSpan(First(session), 7, Prompt.Length, "Ada"));
        Assert.Equal("Buyer: ‹*Ada*›. Again ‹_Ada_› and ‹Ada›.", Body(session.Save())[0]);
    }

    [Fact]
    public void MC063_ARunCutInTwoGivesItsSecondPartAnIdOfItsOwn()
    {
        // "L" joins the run that held "End" when the document was opened, and "x" cuts it off again.
        using var session = new DocxSession(Doc(P(Run("End"))));
        var id = First(session);
        Ok(session.ReplaceTextAtSpan(id, 0, 0, "L"));
        Ok(session.ReplaceTextAtSpan(id, 1, 0, "x"));
        Assert.Equal("LxEnd", Body(session.Save())[0]);
        Ok(session.ReplaceTextAtSpan(id, 0, 1, ""));
        Assert.Equal("xEnd", Body(session.Save())[0]);
        Ok(session.ReplaceTextAtSpan(id, 0, 1, "y"));
        Assert.Equal("yEnd", Body(session.Save())[0]);
    }

    [Theory]
    [InlineData("joined")]
    [InlineData("joined, tracked, accepted")]
    [InlineData("joined, tracked, all accepted")]
    public void MC064_TheTextOfTwoParagraphsJoinedKeepsIdsOfItsOwn(string how)
    {
        // The split moves "one" on with the id it got at its place, and the same text put at that place again gets it too.
        using var session = new DocxSession(Doc(P(Run("ab") + Run("one")) + P(Run("End"))));
        var id = First(session);
        var split = session.SplitParagraph(id, 2);
        Ok(split);
        var second = split.Created.Single().Id;
        Ok(session.ReplaceText(id, "one"));
        if (how != "joined") session.SetTrackedChanges(TrackedChangeMode.RenderInline);
        Ok(session.MergeParagraphs(id, second));
        session.SetTrackedChanges(TrackedChangeMode.Accept);
        if (how.EndsWith("all accepted")) Ok(session.AcceptAllRevisions());
        else if (how != "joined") while (session.ListRevisions().FirstOrDefault() is { } revision) Ok(session.AcceptRevision(revision.Id));
        Assert.Equal(new[] { "one one", "End" }, Body(session.Save()));
        Ok(session.ReplaceTextAtSpan(First(session), 0, 3, "two"));
        Assert.Equal("two one", Body(session.Save())[0]);
        Assert.Equal(new[] { "two one", "End" }, Body(session.Save()));
    }

    // ─── Drawing ──────────────────────────────────────────────────────────

    /// <summary>The text of a drawn block with the kinds of the controls it is in: <c>[rich text.hint:Click]</c>.</summary>
    private static string Marked(string html)
    {
        var text = new StringBuilder();
        var parts = new List<(string Kind, string Ids, string Text)>();
        foreach (var node in XElement.Parse(html.Replace("&#xa0;", " ").Replace("&nbsp;", " ")).DescendantNodes().OfType<XText>())
        {
            var span = node.Ancestors().FirstOrDefault(a => a.Attribute("data-sdt") is not null);
            var (kind, ids) = ((string?)span?.Attribute("data-sdt-kind") ?? "", (string?)span?.Attribute("data-sdt") ?? "");
            if (parts.Count > 0 && parts[^1].Ids == ids) parts[^1] = (kind, ids, parts[^1].Text + node.Value);
            else parts.Add((kind, ids, node.Value));
        }
        foreach (var (kind, ids, part) in parts)
        {
            Assert.Equal(ids.Split(' ').Length, kind.Split(' ').Length);
            text.Append(kind.Length == 0 ? part : $"[{kind}:{part}]");
        }
        return text.ToString();
    }

    [Fact]
    public void MC081_TextTypedBesideAStruckPlaceholderIsNoPlaceholder()
    {
        var handle = DocxSessionOps.OpenSession(Doc(Control(1, P(PromptRun), flags: Shows + Bind("buyer")) + P(Run("End"))),
            new DocxSessionSettings { MaintainContentControls = true, TrackedChanges = TrackedChangeMode.RenderInline, RevisionAuthor = "Me" });
        try
        {
            var session = SessionRegistry.Get(handle);
            var id = First(session);
            string Drawn() => Marked(DocxSessionOps.RenderEditorBlockHtml(handle, id, "{\"contentControls\":true,\"renderTrackedChanges\":true}")).TrimEnd();
            Ok(session.ReplaceTextAtSpan(id, 0, Prompt.Length, "", null, ""));
            Assert.Equal($"[text.hint.block:{Prompt}]", Drawn());
            Ok(session.ReplaceTextAtSpan(id, 0, 0, "Ada", DeletedTextSide.After));
            Assert.Equal($"[text.block:{Prompt}Ada]", Drawn());
            Ok(session.ReplaceTextAtSpan(id, 3, 0, " Bell"));
            Assert.Equal($"[text.block:{Prompt}Ada Bell]", Drawn());
            // Rejected, the placeholder is one again, and no value; accepted, the text stays without the control.
            Ok(session.RejectAllRevisions());
            Assert.Equal($"[text.hint.block:{Prompt}]", Drawn());
            Assert.Equal("", Stored(session.Save(), "buyer"));
            Assert.True(session.Undo());
            Ok(session.AcceptAllRevisions());
            Assert.Equal("Ada Bell", Drawn());
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    [Fact]
    public void MC080_DrawnTextSaysWhichControlsItIsIn()
    {
        var bytes = Doc(
            P(Run("a ") + Control(1, Run("in ") + Control(2, PromptRun, "<w:text w:multiLine=\"1\"/>", Shows) + Run(" out"), "", Locked("contentLocked")) + Run(" b")) +
            Control(3, P(Run("c ") + Control(4, Run("Loan"), $"<w:dropDownList>{Items}</w:dropDownList>", Locked("sdtLocked")) + Run(" d")), "") +
            P(Run("x") + Control(5, Run("y"), DateKind, format: "") + Control(6, Run("z"), $"<w:comboBox>{Items}</w:comboBox>", format: "") + Run("w")) +
            P(Control(7, Run("☐"), BoxKind)) +
            P(Run("page ") + Control(8, Run("1"), "<w:docPartObj><w:docPartGallery w:val=\"Page Numbers (Top of Page)\"/></w:docPartObj>")) +
            P(Control(9, Run("g ") + Control(10, Run("h"), flags: Shows), "<w:group/>")) + Control(11, P(PromptRun), flags: Shows));
        var expected = new[]
        {
            $"a [rich.locked:in ][rich.locked text.hint.multi:{Prompt}][rich.locked: out] b",
            "[rich.block:c ][rich.block list.kept:Loan][rich.block: d]", "x[date:y][combo:z]w", "[check:☐]", "page 1",
            "[group.locked:g ][group.locked text.hint:h]", $"[text.hint.block:{Prompt}]",
        };
        var handle = DocxSessionOps.OpenSession(bytes, new DocxSessionSettings { MaintainContentControls = true });
        try
        {
            var session = SessionRegistry.Get(handle);
            var ids = session.Project().AnchorIndex.Values.Where(v => v.Anchor.Kind == "p").Select(v => v.Anchor.Id).Distinct().ToArray();
            Assert.Equal(expected.Length, ids.Length);
            for (int i = 0; i < ids.Length; i++)
                Assert.Equal(expected[i], Marked(DocxSessionOps.RenderEditorBlockHtml(handle, ids[i], "{\"contentControls\":true}")));
            // The whole page says the same, and without the option nothing is marked.
            var page = DocxSessionOps.RenderEditorHtml(handle, "{\"contentControls\":true,\"stampAnchors\":true}");
            var controls = session.ListContentControls().ToDictionary(c => c.NativeId!, c => c.AnchorId.Split(':')[^1]);
            Assert.Contains($"data-sdt=\"{controls["1"]} {controls["2"]}\"", page, StringComparison.Ordinal);
            Assert.Contains($"data-sdt=\"{controls["3"]} {controls["4"]}\"", page, StringComparison.Ordinal);
            Assert.DoesNotContain("data-sdt", DocxSessionOps.RenderEditorHtml(handle, "{\"stampAnchors\":true}"), StringComparison.Ordinal);
            Assert.DoesNotContain("data-sdt", DocxSessionOps.RenderEditorBlockHtml(handle, ids[0], "{}"), StringComparison.Ordinal);
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    // ─── Random edits ─────────────────────────────────────────────────────

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MC070_RandomEditsKeepEveryControlInOrder(bool tracked)
    {
        for (int seed = 0; seed < 8; seed++) RandomEdits(seed, tracked);
    }

    private static void RandomEdits(int seed, bool tracked)
    {
        var random = new Random(seed);
        var kinds = new[] { ("<w:text/>", "buyer"), ("", "buyer"), ("<w:text w:multiLine=\"1\"/>", "note"), (DateKind, "day"), ("<w:text/>", "note"),
            ($"<w:comboBox>{Items}</w:comboBox>", "kind"), ("<w:text/>", "kind"), ("<w:text/>", ""), ("", ""),
            ($"<w:dropDownList>{Items}</w:dropDownList>", "kind") };
        int id = 0;
        string Some()
        {
            var (kind, element) = kinds[random.Next(kinds.Length)];
            var flags = random.Next(7) switch { 0 => Locked("sdtLocked"), 1 => Locked("contentLocked"), 2 => Locked("sdtContentLocked"), _ => "" };
            if (kind.Length == 0 && element.Length == 0 && random.Next(2) == 0) return Control(++id, Run("in ") + Some() + Run(" out"), "", flags);
            var shows = random.Next(8) == 0 ? Shows.Replace("<w:showingPlcHdr/>", "<w:temporary/><w:showingPlcHdr/>") : Shows;
            return Control(++id, PromptRun, kind, flags + shows + (element.Length == 0 ? "" : Bind(element)));
        }
        string Line() => P(string.Concat(Enumerable.Range(0, random.Next(1, 4)).Select(_ =>
            (random.Next(4) == 0 ? "" : Run(" ab")) + Some())) + (random.Next(3) == 0 ? "" : Run("cd ")));
        using var session = Open(Doc(Line() + Line() + Control(90, Line() + Line(), "") + Line() + P(Run("End"))), tracked);
        var log = new List<string>();
        // What the document held after each step still in the history, and which of them it holds now.
        var states = new List<string> { Everything(session.Save()) };
        int now = 0, done = 0;
        for (int step = 0; step < 25; step++)
        {
            var ids = session.Project().AnchorIndex.Values.Where(v => v.Anchor.Kind == "p").Select(v => v.Anchor.Id).Distinct().ToArray();
            if (ids.Length == 0) break;
            var at = ids[random.Next(ids.Length)];
            int length = session.Grep("(?s).+").Where(m => m.EnclosingAnchor.Anchor.Id == at).Sum(m => m.Text.Length);
            var here = session.ListInlineSpans(at).SelectMany(s => s.ContentControlAnchorIds).Distinct().ToArray();
            int start = random.Next(length + 1), count = random.Next(3) == 0 ? 0 : random.Next(length - start + 1);
            var text = random.Next(3) == 0 && count > 0 ? "" : new[] { "x", "yz", "1/2/2027", "L" }[random.Next(4)];
            var place = random.Next(3) switch { 0 => null, 1 => "", _ => here.Length == 0 ? null : here[random.Next(here.Length)] };
            var (what, edit) = random.Next(12) switch
            {
                0 => ("undo", () => new EditResult { Success = session.Undo() }),
                1 => ("redo", () => new EditResult { Success = session.Redo() }),
                2 => ($"split {at} {start}", () => session.SplitParagraph(at, start)),
                3 => ($"join {at}", () => session.MergeParagraphs(at, ids[(Array.IndexOf(ids, at) + 1) % ids.Length])),
                4 => ($"delete {at}", () => session.DeleteBlock(at)),
                _ => ((string, Func<EditResult>))($"replace {at} {start}+{count} '{text}' {place ?? "null"}",
                    () => session.ReplaceTextAtSpan(at, start, count, text, null, place)),
            };
            log.Add(what);
            EditResult result;
            var context = $"seed {seed}: {string.Join("; ", log)}";
            try { result = edit(); }
            catch (Exception ex) { throw new InvalidOperationException(context, ex); }
            Assert.True(result.Success || result.Error is null || result.Error.Code != EditErrorCode.InternalError, context + ": " + result.Error?.Message);
            var saved = session.Save();
            var twice = Read(session.Save(persistAnchorIds: true), d => d.MainDocumentPart!.GetXDocument().Descendants()
                .Where(e => e.Name == W + "r" || e.Name == W + "p" || e.Name == W + "sdt")
                .Select(e => (e, id: (string?)e.Attribute(PtOpenXml.Unid))).Where(e => e.id is not null).GroupBy(e => e.id).Where(g => g.Count() > 1)
                .Select(g => g.Key + ": " + string.Join(" | ", g.Select(e => e.e.Name.LocalName + " '" + e.e.Value + "'"))).ToList());
            Assert.True(twice.Count == 0, $"{context}\ntwice: {string.Join("; ", twice)}\n{Everything(saved)}");
            if (!result.Success) log[^1] += " (refused)";
            else if (what == "undo") now--;
            else if (what == "redo") now++;
            else
            {
                done++;
                states.RemoveRange(now + 1, states.Count - now - 1);
                states.Add(Everything(saved));
                now++;
            }
            Assert.True(states[now] == Everything(saved), $"{context}{(result.Success ? "" : " (refused)")}\nexpected:\n{states[now]}\nis:\n{Everything(saved)}");
            Check(saved, tracked, context);
        }
        Assert.True(done > 3, $"seed {seed}: only {done} edits were made");
        while (session.Redo()) now++;
        AssertValid(session.Save());
        while (session.Undo()) Assert.Equal(states[--now], Everything(session.Save()));
        Assert.Equal(0, now);
    }

    private static string Everything(byte[] saved) => string.Join("\n", Body(saved)) + "\n" + Read(saved, d =>
        d.MainDocumentPart!.CustomXmlParts.Single().GetXDocument().Root!.ToString() + string.Concat(d.MainDocumentPart.GetXDocument().Descendants(W + "sdtPr")));

    private static void Check(byte[] saved, bool tracked, string context) => Read(saved, d =>
    {
        var store = d.MainDocumentPart!.CustomXmlParts.Single().GetXDocument().Root!;
        foreach (var control in d.MainDocumentPart.GetXDocument().Descendants(W + "sdt"))
        {
            var props = control.Element(W + "sdtPr")!;
            var content = control.Element(W + "sdtContent")!;
            var where = $"{context}\ncontrol {(string?)props.Element(W + "id")?.Attribute(W + "val")}: {Show(control)}";
            if (content.Elements(W + "p").Any() || content.Descendants(W + "sdt").Any()) continue;
            bool shows = props.Element(W + "showingPlcHdr") is not null;
            var text = string.Concat(content.Descendants().Where(e => !e.Ancestors(W + "del").Any()).Select(e => e.Name == W + "t" ? e.Value
                : e.Name == W + "br" ? "\n" : ""));
            bool struck = control.ElementsBeforeSelf().LastOrDefault()?.Name == W + "customXmlDelRangeStart" || control.Ancestors(W + "del").Any();
            if (struck) continue;
            Assert.True(shows ? text == Prompt : text.Length > 0 || content.Descendants(W + "del").Any(), where);
            Assert.False(shows && content.Descendants().Any(e => e.Name == W + "ins" || e.Name == W + "del"), where);
            if (!tracked) Assert.False(content.Descendants(W + "del").Any(), where);
            var path = (string?)props.Element(W + "dataBinding")?.Attribute(W + "xpath");
            if (path is null) continue;
            var value = store.Element(Deal + path.Split("d:")[^1].Replace("[1]", ""))!.Value;
            var shown = shows ? "" : text;
            if (props.Element(W + "date") is { } date)
                Assert.True(shown == value || (string?)date.Attribute(W + "fullDate") == value + "Z", $"{where}, stored {value}");
            else if ((props.Element(W + "comboBox") ?? props.Element(W + "dropDownList")) is { } list)
                Assert.True(shown == value || list.Elements(W + "listItem").Any(i => (string?)i.Attribute(W + "value") == value
                    && (string?)i.Attribute(W + "displayText") == shown), $"{where}, stored {value}");
            else Assert.True(shown == value.Replace("\n", ""), $"{where}, stored {value}");
        }
        return 0;
    });

    // ─── Picking an item, a day or a check, with changes tracked and without ──────────────

    private const string Choices = Items + "<w:listItem w:value=\"Choose an item.\"/><w:listItem w:displayText=\"None\" w:value=\"\"/>";
    private const string ListKind = "<w:dropDownList>" + Choices + "</w:dropDownList>";

    private static string Mark(string mark) => Run(mark, "<w:rFonts w:ascii=\"MS Gothic\" w:eastAsia=\"MS Gothic\" w:hAnsi=\"MS Gothic\"/>");

    private static string? State(byte[] saved, int native) =>
        (string?)Props(saved, native).Element(W14 + "checkbox")!.Element(W14 + "checked")!.Attribute(W14 + "val");

    [Fact]
    public void MC090_AListTellsWhatItsItemsShowAndWhichEmptyIt()
    {
        using var session = Open(Doc(P(Control(1, Run("Loan"), ListKind))));
        var info = session.ListContentControls().Single();
        Assert.Equal(new ContentControlListItem[] { new("Loan", "L", false), new("Lease", "S", false),
            new("Choose an item.", "Choose an item.", true), new("None", "", true) }, info.Items);
        Assert.Equal(new[] { "L", "S", "Choose an item.", "" }, info.ItemValues);
        using var json = JsonDocument.Parse(DocxSessionJson.SerializeContentControls(session.ListContentControls()));
        Assert.Equal("Loan", json.RootElement[0].GetProperty("items")[0].GetProperty("text").GetString());
        Assert.True(json.RootElement[0].GetProperty("items")[3].GetProperty("clears").GetBoolean());
    }

    [Theory]
    [InlineData("S", "‹*Lease*›", "S")]
    [InlineData("Choose an item.", "‹?~P~›", "")]
    [InlineData("", "‹?~P~›", "")]
    public void MC091_AnItemWithoutTextOrValueBringsThePlaceholderBack(string value, string shown, string stored)
    {
        using var session = Open(Doc(P(Control(1, Run("Loan", "<w:b/>"), ListKind, Names + Bind("kind")))
            + P(Control(2, Run("Loan", "<w:b/>"), ListKind, Names + Bind("kind")))));
        Ok(session.SelectContentControlItem(ControlId(session, 1), value));
        var saved = session.Save();
        shown = shown.Replace("~P~", "~" + Prompt + "~");
        Assert.Equal(new[] { shown, shown }, Body(saved));
        Assert.Equal(stored, Stored(saved, "kind"));
        AssertValid(saved);
        Assert.True(session.Undo());
        Assert.Equal(new[] { "‹*Loan*›", "‹*Loan*›" }, Body(session.Save()));
    }

    [Theory]
    [InlineData("Choose an item.")]
    [InlineData("")]
    public void MC092_SuchAnItemLeavesAShownPlaceholder(string value)
    {
        foreach (bool tracked in new[] { false, true })
        {
            using var session = Open(Doc(P(Control(1, PromptRun, ListKind, Shows))), tracked);
            Ok(session.SelectContentControlItem(ControlId(session, 1), value));
            Assert.Equal("‹?~" + Prompt + "~›", Body(session.Save())[0]);
        }
    }

    [Fact]
    public void MC093_AValueNamesAnItemBeforeTheWordsOfAnotherDo()
    {
        const string kind = "<w:dropDownList><w:listItem w:displayText=\"B\" w:value=\"A\"/><w:listItem w:displayText=\"C\" w:value=\"B\"/></w:dropDownList>";
        using var session = Open(Doc(P(Control(1, Run("B", "<w:b/>"), kind))));
        Ok(session.SelectContentControlItem(ControlId(session, 1), "B"));
        Assert.Equal("‹*C*›", Body(session.Save())[0]);
    }

    [Fact]
    public void MC094_ATrackedPickStrikesTheOldTextAndASecondReplacesTheFirst()
    {
        using var session = Open(Doc(P(Run("a ") + Control(1, Run("Loan", "<w:b/>"), ListKind, Names + Bind("kind")) + Run(" b"))
            + P(Control(2, Run("Loan", "<w:b/>"), ListKind, Names + Bind("kind"))), EmptyStore.Replace("<kind/>", "<kind>L</kind>")), tracked: true);
        var before = Body(session.Save());
        Ok(session.SelectContentControlItem(ControlId(session, 1), "S"));
        var saved = session.Save();
        Assert.Equal(new[] { "a ‹{-*Loan*-}{+*Lease*+}› b", "‹{-*Loan*-}{+*Lease*+}›" }, Body(saved));
        Assert.Equal("S", Stored(saved, "kind"));
        AssertValid(saved);
        Ok(session.SelectContentControlItem(ControlId(session, 1), "L"));
        Assert.Equal("a ‹{-*Loan*-}{+*Loan*+}› b", Body(session.Save())[0]);
        Assert.Equal("L", Stored(session.Save(), "kind"));
        Assert.True(session.Undo());
        Ok(session.RejectAllRevisions());
        saved = session.Save();
        Assert.Equal(before, Body(saved));
        Assert.Equal("L", Stored(saved, "kind"));
        Assert.Equal("L", (string?)Props(saved, 1).Element(W + "dropDownList")!.Attribute(W + "lastValue"));
    }

    [Fact]
    public void MC095_ATrackedPickOverAPlaceholderIsOnlyAnInsertion()
    {
        using var session = Open(Doc(P(Control(1, PromptRun, ListKind, Shows)) + P(Control(2, PromptRun, DateKind, Shows))), tracked: true);
        Ok(session.SelectContentControlItem(ControlId(session, 1), "S"));
        Ok(session.SetContentControlDate(ControlId(session, 2), DateTimeOffset.Parse("2027-01-02T00:00:00Z")));
        var saved = session.Save();
        Assert.Equal(new[] { "‹{+*Lease*+}›", "‹{+*January 2, 2027*+}›" }, Body(saved));
        AssertValid(saved);
        Ok(session.RejectAllRevisions());
        Assert.Equal(new[] { "‹?~" + Prompt + "~›", "‹?~" + Prompt + "~›" }, Body(session.Save()));
    }

    [Fact]
    public void MC096_AnItemThatEmptiesAListStrikesItsTextAndThePlaceholderComesOnceThatIsAccepted()
    {
        using var session = Open(Doc(P(Control(1, Run("Loan", "<w:b/>"), ListKind, Names + Bind("kind"))),
            EmptyStore.Replace("<kind/>", "<kind>L</kind>")), tracked: true);
        Ok(session.SelectContentControlItem(ControlId(session, 1), ""));
        Assert.Equal("‹{-*Loan*-}›", Body(session.Save())[0]);
        Ok(session.SelectContentControlItem(ControlId(session, 1), "S"));
        Assert.Equal("‹{-*Loan*-}{+*Lease*+}›", Body(session.Save())[0]);
        Assert.True(session.Undo());
        Ok(session.AcceptAllRevisions());
        var saved = session.Save();
        Assert.Equal("‹?~" + Prompt + "~›", Body(saved)[0]);
        Assert.Equal("", Stored(saved, "kind"));
        AssertValid(saved);
    }

    [Fact]
    public void MC097_ATrackedDayIsStoredAndComesBackWhenRejected()
    {
        var day = DateKind.Replace("<w:date>", "<w:date w:fullDate=\"2026-12-30T00:00:00Z\">");
        using var session = Open(Doc(P(Control(1, Run("December 30, 2026", "<w:b/>"), day, Names + Bind("day")))
            + P(Control(2, Run("December 30, 2026", "<w:b/>"), day, Names + Bind("day"))),
            EmptyStore.Replace("<day/>", "<day>2026-12-30</day>")), tracked: true);
        Ok(session.SetContentControlDate(ControlId(session, 1), DateTimeOffset.Parse("2026-12-31T00:00:00Z")));
        var saved = session.Save();
        Assert.Equal(new[] { "‹{-*December 30, 2026*-}{+*December 31, 2026*+}›", "‹{-*December 30, 2026*-}{+*December 31, 2026*+}›" }, Body(saved));
        Assert.Equal("2026-12-31T00:00:00", Stored(saved, "day"));
        Assert.Equal("2026-12-31T00:00:00Z", FullDate(saved, 1));
        AssertValid(saved);
        Ok(session.RejectAllRevisions());
        saved = session.Save();
        Assert.Equal(new[] { "‹*December 30, 2026*›", "‹*December 30, 2026*›" }, Body(saved));
        Assert.Equal("2026-12-30T00:00:00", Stored(saved, "day"));
        Assert.Equal("2026-12-30T00:00:00Z", FullDate(saved, 1));
        Assert.Equal("2026-12-30T00:00:00Z", FullDate(saved, 2));
    }

    [Fact]
    public void MC098_ATrackedCheckShowsItsNewMarkFirstAndTurnedBackLeavesNoChange()
    {
        using var session = Open(Doc(P(Control(1, Mark("☐"), BoxKind, Bind("done"), format: "")) + P(Control(2, Mark("☐"), BoxKind, Bind("done"), format: "")),
            EmptyStore.Replace("<done/>", "<done>false</done>")), tracked: true);
        Ok(session.SetContentControlChecked(ControlId(session, 1), true));
        var saved = session.Save();
        Assert.Equal(new[] { "‹{+☒+}{-☐-}›", "‹{+☒+}{-☐-}›" }, Body(saved));
        Assert.Equal(("true", "1", "1"), (Stored(saved, "done"), State(saved, 1), State(saved, 2)));
        AssertValid(saved);
        Ok(session.SetContentControlChecked(ControlId(session, 1), false));
        saved = session.Save();
        Assert.Equal(new[] { "‹☐›", "‹☐›" }, Body(saved));
        Assert.Equal(("false", "0", "0"), (Stored(saved, "done"), State(saved, 1), State(saved, 2)));
        Assert.Empty(session.ListRevisions());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void MC099_TheStateOfATrackedCheckFollowsItsMark(bool accept)
    {
        using var session = Open(Doc(P(Control(1, Mark("☐"), BoxKind, Bind("done"), format: "")),
            EmptyStore.Replace("<done/>", "<done>false</done>")), tracked: true);
        Ok(session.SetContentControlChecked(ControlId(session, 1), true));
        Ok(accept ? session.AcceptAllRevisions() : session.RejectAllRevisions());
        var saved = session.Save();
        Assert.Equal(accept ? "‹☒›" : "‹☐›", Body(saved)[0]);
        Assert.Equal((accept ? "true" : "false", accept ? "1" : "0"), (Stored(saved, "done"), State(saved, 1)));
        AssertValid(saved);
    }

    [Fact]
    public void MC100_ALockedControlTakesNoPick()
    {
        foreach (bool tracked in new[] { false, true })
        {
            using var session = Open(Doc(P(Control(1, Run("Loan"), ListKind, Locked("contentLocked"))) + P(Control(2, Mark("☐"), BoxKind, Locked("sdtContentLocked")))
                + P(Control(3, Run("Loan"), ListKind, Locked("sdtLocked")))), tracked);
            Assert.Equal(EditErrorCode.ContentControlLocked, session.SelectContentControlItem(ControlId(session, 1), "S").Error!.Code);
            Assert.Equal(EditErrorCode.ContentControlLocked, session.SetContentControlChecked(ControlId(session, 2), true).Error!.Code);
            Ok(session.SelectContentControlItem(ControlId(session, 3), "S"));
        }
    }

    [Fact]
    public void MC101_ATypedDeletionOfAllTextShowsThePlaceholderOnceItIsAccepted()
    {
        using var session = Open(Doc(P(Control(1, Run("Ada", "<w:b/>"), flags: Names + Bind("buyer"))), EmptyStore.Replace("<buyer/>", "<buyer>Ada</buyer>")), tracked: true);
        Ok(session.ReplaceTextAtSpan(First(session), 0, 3, "", null, ControlId(session, 1)));
        Assert.Equal("‹{-*Ada*-}›", Body(session.Save())[0]);
        Ok(session.AcceptAllRevisions());
        Assert.Equal("‹?~" + Prompt + "~›", Body(session.Save())[0]);
    }

    [Fact]
    public void MC102_APickKeepsTheParagraphAndReachesAControlAroundACell()
    {
        string Cell(string content) => $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc>";
        foreach (bool tracked in new[] { false, true })
        {
            using var session = Open(Doc(Control(1, P(Run("Loan")), ListKind) + "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr>"
                + Control(2, Cell(P(Run("Loan"))), ListKind) + Cell(P(Run("end"))) + "</w:tr></w:tbl>" + P(Run("after"))), tracked);
            var ids = session.Project().AnchorIndex.Values.Where(v => v.Anchor.Kind == "p").Select(v => v.Anchor.Id).Distinct().Order().ToArray();
            Assert.All(session.ListContentControls(), c => Assert.True(c.CanMutate, c.UnsupportedReason));
            Ok(session.SelectContentControlItem(ControlId(session, 1), "S"));
            Ok(session.SelectContentControlItem(ControlId(session, 2), "S"));
            var shown = tracked ? "{-Loan-}{+*Lease*+}" : "*Lease*";
            Assert.Equal(new[] { shown, shown, "end", "after" }, Body(session.Save()));
            Assert.Equal(ids, session.Project().AnchorIndex.Values.Where(v => v.Anchor.Kind == "p").Select(v => v.Anchor.Id).Distinct().Order().ToArray());
            AssertValid(session.Save());
        }
    }

    [Fact]
    public void MC103_ACheckBoxTellsItsState()
    {
        using var session = Open(Doc(P(Control(1, Mark("☐"), BoxKind, format: "")) + P(Control(2, Run("a")))));
        Assert.Equal(new bool?[] { false, null }, session.ListContentControls().Select(c => c.IsChecked));
        Ok(session.SetContentControlChecked(ControlId(session, 1), true));
        Assert.Equal(new bool?[] { true, null }, session.ListContentControls().Select(c => c.IsChecked));
        Assert.Contains("\"checked\":true", DocxSessionJson.SerializeContentControls(session.ListContentControls()));
    }

    [Fact]
    public void MC104_APickSentByThePageNamesTheOtherParagraphsThatShowIt()
    {
        var body = P(Control(1, PromptRun, ListKind, Shows + Bind("buyer"))) + P(Control(2, PromptRun, ListKind, Shows + Bind("buyer")));
        int handle = DocxSessionOps.OpenSession(Doc(body, header: P(Control(9, PromptRun, ListKind, Shows + Bind("buyer")))), new DocxSessionSettings { MaintainContentControls = true });
        try
        {
            var session = SessionRegistry.Get(handle);
            var json = DocxSessionOps.SelectContentControlItem(handle, ControlId(session, 1), "S", "{}");
            using var result = System.Text.Json.JsonDocument.Parse(json);
            Assert.True(result.RootElement.GetProperty("success").GetBoolean(), json);
            var named = result.RootElement.GetProperty("settledBlocks").EnumerateArray().Select(b => b.GetProperty("scope").GetString()).Order().ToArray();
            Assert.Contains("hdr1", named);
            Assert.True(named.Count(scope => scope == "body") >= 1, json);
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }
}
