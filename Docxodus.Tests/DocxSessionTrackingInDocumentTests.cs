// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Internal;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// (dAHKxodus fork) The document says whether its changes are tracked (<see cref="DocxSessionSettings.TrackingInDocument"/>),
/// as Word 16 keeps it: ticking writes the setting at once, unticking takes it out, undo leaves it
/// (docs/ooxml_corner_cases.md, "Track Changes belongs to the document").
/// </summary>
public sealed class DocxSessionTrackingInDocumentTests
{
    private const string Ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string On = "<w:trackRevisions/>";

    /// <param name="settings">What w:settings holds; null for a document without that part.</param>
    private static byte[] Document(string? settings)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            using (var writer = new StreamWriter(main.GetStream(FileMode.Create)))
                writer.Write($"<w:document xmlns:w=\"{Ns}\"><w:body><w:p><w:r><w:t>Made-up words.</w:t></w:r></w:p><w:sectPr/></w:body></w:document>");
            if (settings is not null)
                using (var writer = new StreamWriter(main.AddNewPart<DocumentSettingsPart>().GetStream(FileMode.Create)))
                    writer.Write($"<w:settings xmlns:w=\"{Ns}\">{settings}</w:settings>");
        }
        return stream.ToArray();
    }

    private static DocxSession Open(string? settings, bool inDocument = true, TrackedChangeMode mode = TrackedChangeMode.Accept) =>
        new(Document(settings), new DocxSessionSettings { TrackingInDocument = inDocument, TrackedChanges = mode });

    private static XElement? Stated(DocxSession session)
    {
        using var stream = new MemoryStream(session.Save());
        using var doc = WordprocessingDocument.Open(stream, false);
        return doc.MainDocumentPart!.DocumentSettingsPart?.GetXDocument().Root!.Elements(W.trackRevisions).SingleOrDefault();
    }

    private static void Type(DocxSession session, string text)
    {
        var anchor = session.Project().AnchorIndex.Values.First(a => a.Anchor.Kind == "p").Anchor.Id;
        Assert.True(session.ReplaceText(anchor, text).Success);
    }

    [Theory]
    [InlineData(On, true)]
    [InlineData("<w:trackRevisions w:val=\"1\"/>", true)]
    [InlineData("<w:trackRevisions w:val=\"true\"/>", true)]
    [InlineData("<w:trackRevisions w:val=\"0\"/>", false)]
    [InlineData("<w:trackRevisions w:val=\"false\"/>", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void TID001_ADocumentOpensAsItSays(string? settings, bool tracked)
    {
        using var session = Open(settings);
        Assert.Equal(tracked ? TrackedChangeMode.RenderInline : TrackedChangeMode.Accept, session.TrackedChanges);
        Type(session, "Other words.");
        Assert.Equal(tracked, session.ListRevisions().Count > 0);
    }

    [Theory]
    [InlineData("")]
    [InlineData(null)]
    public void TID002_TickingSaysSoAtOnceAndUntickingTakesItOut(string? settings)
    {
        using var session = Open(settings);
        session.SetTrackedChanges(TrackedChangeMode.RenderInline);
        Assert.NotNull(Stated(session));
        Type(session, "Other words.");
        Assert.NotNull(Stated(session));
        session.SetTrackedChanges(TrackedChangeMode.Accept);
        Assert.Null(Stated(session));
        Assert.NotEmpty(session.ListRevisions());    // (the change is still there, as in Word)
    }

    [Fact]
    public void TID003_ASettingThatIsOffIsTurnedOnAndOnlyItChanges()
    {
        using var session = Open("<w:zoom w:percent=\"100\"/><w:trackRevisions w:val=\"0\"/><w:defaultTabStop w:val=\"720\"/>");
        session.SetTrackedChanges(TrackedChangeMode.RenderInline);
        Assert.Null(Stated(session)!.Attribute(W.val));
        session.SetTrackedChanges(TrackedChangeMode.Accept);
        using var stream = new MemoryStream(session.Save());
        using var doc = WordprocessingDocument.Open(stream, false);
        Assert.Equal(new[] { "zoom", "defaultTabStop" }, doc.MainDocumentPart!.DocumentSettingsPart!.GetXDocument().Root!.Elements().Select(e => e.Name.LocalName));
    }

    [Theory]
    [InlineData("")]
    [InlineData(null)]
    public void TID004_UndoAndRedoLeaveIt(string? settings)
    {
        using var session = Open(settings);
        Type(session, "Before tracking.");
        session.SetTrackedChanges(TrackedChangeMode.RenderInline);
        Type(session, "While tracking.");
        Assert.True(session.Undo());
        Assert.True(session.Undo());
        Assert.NotNull(Stated(session));    // (still ticked, though what is undone was made before)
        Assert.True(session.Redo());
        Assert.True(session.Redo());
        session.SetTrackedChanges(TrackedChangeMode.Accept);
        Assert.True(session.Undo());
        Assert.Null(Stated(session));
        Assert.True(session.Redo());        // (the tracked change is back, the tick is not)
        Assert.NotEmpty(session.ListRevisions());
        Assert.Null(Stated(session));
        Assert.Equal(TrackedChangeMode.Accept, session.TrackedChanges);
    }

    [Fact]
    public void TID005_ASwitchIsNoStepOfUndoAndNoVersion()
    {
        using var session = Open("");
        var version = session.Version;
        session.SetTrackedChanges(TrackedChangeMode.RenderInline);
        session.SetTrackedChanges(TrackedChangeMode.Accept);
        Assert.Equal(version, session.Version);
        Assert.Equal(0, session.UndoCount);
    }

    [Fact]
    public void TID006_ABatchThatFailsLeavesItAsItWas()
    {
        using var session = Open(On);
        using (session.BeginTransaction())
        {
            session.SetTrackedChanges(TrackedChangeMode.Accept);
            Type(session, "Other words.");
        }
        Assert.Equal(TrackedChangeMode.RenderInline, session.TrackedChanges);
        Assert.NotNull(Stated(session));
    }

    [Fact]
    public void TID007_WithoutTheOptionNothingIsReadAndTheFirstTrackedChangeStaysStated()
    {
        using (var session = Open(On, inDocument: false)) Assert.Equal(TrackedChangeMode.Accept, session.TrackedChanges);
        using var tracked = Open("", inDocument: false, TrackedChangeMode.RenderInline);
        Assert.Null(Stated(tracked));
        Type(tracked, "Other words.");
        tracked.SetTrackedChanges(TrackedChangeMode.Accept);
        Assert.NotNull(Stated(tracked));
    }

    [Fact]
    public void TID008_TheOptionComesFromJson()
    {
        Assert.True(DocxSessionJson.ParseSettings("{\"trackingInDocument\":true}").TrackingInDocument);
        Assert.False(DocxSessionJson.ParseSettings("{}").TrackingInDocument);
    }
}
