#nullable enable

using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Docxodus;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Structural deletes must not orphan footnote/endnote definitions (issue #591). Deleting the
/// body content that carried a note's LAST reference removes the definition from the notes
/// part via the same Word-faithful pruner revision resolution has used since issue #516 —
/// scoped strictly to ids the op itself unreferenced, so a pre-existing dangling note is
/// untouched and the part (with its Word-reserved separator notes) always survives.
/// Test IDs use the DS64x range; DS650 re-proves the same property on the real form
/// document the defect was originally found on.
/// </summary>
public class DocxSessionNotePruneTests
{
    private static readonly XNamespace W =
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private static XElement PartXml(byte[] docxBytes, System.Func<MainDocumentPart, OpenXmlPart?> pick)
    {
        using var ms = new MemoryStream(docxBytes);
        using var doc = WordprocessingDocument.Open(ms, false);
        var part = pick(doc.MainDocumentPart!);
        Assert.NotNull(part);
        return part!.GetXDocument().Root!;
    }

    private static int[] UserNoteIds(XElement notesRoot, XName noteName) =>
        notesRoot.Elements(noteName)
            .Where(n => n.Attribute(W + "type") is null)
            .Select(n => (int)n.Attribute(W + "id")!)
            .OrderBy(id => id).ToArray();

    private static string AnchorByPreview(DocxSession session, string contains) =>
        session.Project().AnchorIndex.Values
            .First(t => t.Anchor.Scope == "body" && t.Anchor.Kind is "p" or "h"
                && t.TextPreview.Contains(contains)).Anchor.Id;

    private static IReadOnlyList<PackageValidationError> SchemaFindings(byte[] bytes) =>
        PackageValidation.Errors(bytes, DocumentFormat.OpenXml.FileFormatVersions.Office2007);

    private static void AssertSchemaValid(byte[] bytes) =>
        PackageValidation.AssertValid(bytes, DocumentFormat.OpenXml.FileFormatVersions.Office2007);

    /// <summary>
    /// Five paragraphs: one cites footnote 2 alone, two share footnote 1, one cites endnote 1,
    /// one is plain. Footnote 7 exists but is referenced by nothing (a pre-existing dangler).
    /// </summary>
    private static byte[] BuildMultiNoteDoc()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new DocumentFormat.OpenXml.Wordprocessing.Document(
                new DocumentFormat.OpenXml.Wordprocessing.Body(
                    new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                        new DocumentFormat.OpenXml.Wordprocessing.Run(
                            new DocumentFormat.OpenXml.Wordprocessing.Text("Solo cite."),
                            new DocumentFormat.OpenXml.Wordprocessing.FootnoteReference { Id = 2 })),
                    new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                        new DocumentFormat.OpenXml.Wordprocessing.Run(
                            new DocumentFormat.OpenXml.Wordprocessing.Text("Shared cite one."),
                            new DocumentFormat.OpenXml.Wordprocessing.FootnoteReference { Id = 1 })),
                    new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                        new DocumentFormat.OpenXml.Wordprocessing.Run(
                            new DocumentFormat.OpenXml.Wordprocessing.Text("Shared cite two."),
                            new DocumentFormat.OpenXml.Wordprocessing.FootnoteReference { Id = 1 })),
                    new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                        new DocumentFormat.OpenXml.Wordprocessing.Run(
                            new DocumentFormat.OpenXml.Wordprocessing.Text("Endnote cite."),
                            new DocumentFormat.OpenXml.Wordprocessing.EndnoteReference { Id = 1 })),
                    new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                        new DocumentFormat.OpenXml.Wordprocessing.Run(
                            new DocumentFormat.OpenXml.Wordprocessing.Text("Plain paragraph.")))));

            var fnPart = main.AddNewPart<FootnotesPart>();
            var fnXml = """
                <w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
                  <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
                  <w:footnote w:id="1"><w:p><w:r><w:t>Shared note.</w:t></w:r></w:p></w:footnote>
                  <w:footnote w:id="2"><w:p><w:r><w:t>Solo note.</w:t></w:r></w:p></w:footnote>
                  <w:footnote w:id="7"><w:p><w:r><w:t>Dangling note.</w:t></w:r></w:p></w:footnote>
                </w:footnotes>
                """;
            using (var s = fnPart.GetStream(FileMode.Create))
            using (var w = new StreamWriter(s)) w.Write(fnXml);

            var enPart = main.AddNewPart<EndnotesPart>();
            var enXml = """
                <w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>
                  <w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>
                  <w:endnote w:id="1"><w:p><w:r><w:t>The endnote.</w:t></w:r></w:p></w:endnote>
                </w:endnotes>
                """;
            using (var s = enPart.GetStream(FileMode.Create))
            using (var w = new StreamWriter(s)) w.Write(enXml);
        }
        return ms.ToArray();
    }

    /// <summary>A 2×2 table whose first cell cites footnote 2, plus an intro paragraph.</summary>
    private static byte[] BuildTableNoteDoc()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new DocumentFormat.OpenXml.Wordprocessing.Document(
                new DocumentFormat.OpenXml.Wordprocessing.Body(
                    new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                        new DocumentFormat.OpenXml.Wordprocessing.Run(
                            new DocumentFormat.OpenXml.Wordprocessing.Text("Intro paragraph."))),
                    new DocumentFormat.OpenXml.Wordprocessing.Table(
                        new DocumentFormat.OpenXml.Wordprocessing.TableProperties(
                            new DocumentFormat.OpenXml.Wordprocessing.TableWidth { Type = DocumentFormat.OpenXml.Wordprocessing.TableWidthUnitValues.Auto, Width = "0" }),
                        new DocumentFormat.OpenXml.Wordprocessing.TableGrid(
                            new DocumentFormat.OpenXml.Wordprocessing.GridColumn { Width = "2400" },
                            new DocumentFormat.OpenXml.Wordprocessing.GridColumn { Width = "2400" }),
                        new DocumentFormat.OpenXml.Wordprocessing.TableRow(
                            new DocumentFormat.OpenXml.Wordprocessing.TableCell(
                                new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                                    new DocumentFormat.OpenXml.Wordprocessing.Run(
                                        new DocumentFormat.OpenXml.Wordprocessing.Text("Cell with note."),
                                        new DocumentFormat.OpenXml.Wordprocessing.FootnoteReference { Id = 2 }))),
                            new DocumentFormat.OpenXml.Wordprocessing.TableCell(
                                new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                                    new DocumentFormat.OpenXml.Wordprocessing.Run(
                                        new DocumentFormat.OpenXml.Wordprocessing.Text("Plain cell."))))),
                        new DocumentFormat.OpenXml.Wordprocessing.TableRow(
                            new DocumentFormat.OpenXml.Wordprocessing.TableCell(
                                new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                                    new DocumentFormat.OpenXml.Wordprocessing.Run(
                                        new DocumentFormat.OpenXml.Wordprocessing.Text("Second row a.")))),
                            new DocumentFormat.OpenXml.Wordprocessing.TableCell(
                                new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                                    new DocumentFormat.OpenXml.Wordprocessing.Run(
                                        new DocumentFormat.OpenXml.Wordprocessing.Text("Second row b."))))))));

            var fnPart = main.AddNewPart<FootnotesPart>();
            var fnXml = """
                <w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
                  <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
                  <w:footnote w:id="2"><w:p><w:r><w:t>Table note.</w:t></w:r></w:p></w:footnote>
                </w:footnotes>
                """;
            using (var s = fnPart.GetStream(FileMode.Create))
            using (var w = new StreamWriter(s)) w.Write(fnXml);
        }
        return ms.ToArray();
    }

    [Fact]
    public void DS640_DeleteBlock_PrunesTheOrphanedFootnoteDefinition()
    {
        using var session = new DocxSession(BuildMultiNoteDoc());
        var result = session.DeleteBlock(AnchorByPreview(session, "Solo cite."));
        Assert.True(result.Success, result.Error?.Message);

        var saved = session.Save();
        var footnotes = PartXml(saved, m => m.FootnotesPart);
        // Footnote 2 lost its only reference and is pruned; the shared note and the
        // pre-existing dangler survive, as do the two Word-reserved separator notes.
        Assert.Equal(new[] { 1, 7 }, UserNoteIds(footnotes, W + "footnote"));
        Assert.Contains(footnotes.Elements(W + "footnote"),
            n => (string?)n.Attribute(W + "type") == "separator");
        Assert.Contains(footnotes.Elements(W + "footnote"),
            n => (string?)n.Attribute(W + "type") == "continuationSeparator");

        // The pruned definition is reported as removed alongside the paragraph.
        Assert.Contains(result.Removed, a => a.Kind == "fn");
        AssertSchemaValid(saved);
    }

    [Fact]
    public void DS641_DeleteBlock_KeepsADefinitionStillReferencedElsewhere()
    {
        using var session = new DocxSession(BuildMultiNoteDoc());
        var result = session.DeleteBlock(AnchorByPreview(session, "Shared cite one."));
        Assert.True(result.Success, result.Error?.Message);

        var footnotes = PartXml(session.Save(), m => m.FootnotesPart);
        Assert.Equal(new[] { 1, 2, 7 }, UserNoteIds(footnotes, W + "footnote"));
    }

    [Fact]
    public void DS642_DeleteBlock_PrunesWhenTheLastSharedReferenceGoes()
    {
        using var session = new DocxSession(BuildMultiNoteDoc());
        Assert.True(session.DeleteBlock(AnchorByPreview(session, "Shared cite one.")).Success);
        var second = session.DeleteBlock(AnchorByPreview(session, "Shared cite two."));
        Assert.True(second.Success, second.Error?.Message);

        var footnotes = PartXml(session.Save(), m => m.FootnotesPart);
        Assert.Equal(new[] { 2, 7 }, UserNoteIds(footnotes, W + "footnote"));
    }

    [Fact]
    public void DS643_DeleteBlock_LeavesAPreexistingDanglingNoteAlone()
    {
        using var session = new DocxSession(BuildMultiNoteDoc());
        var result = session.DeleteBlock(AnchorByPreview(session, "Plain paragraph."));
        Assert.True(result.Success, result.Error?.Message);

        var footnotes = PartXml(session.Save(), m => m.FootnotesPart);
        Assert.Equal(new[] { 1, 2, 7 }, UserNoteIds(footnotes, W + "footnote"));
    }

    [Fact]
    public void DS644_DeleteBlock_PrunesTheOrphanedEndnoteDefinition()
    {
        using var session = new DocxSession(BuildMultiNoteDoc());
        var result = session.DeleteBlock(AnchorByPreview(session, "Endnote cite."));
        Assert.True(result.Success, result.Error?.Message);

        var endnotes = PartXml(session.Save(), m => m.EndnotesPart);
        Assert.Empty(UserNoteIds(endnotes, W + "endnote"));
        Assert.Contains(result.Removed, a => a.Kind == "en");
    }

    [Fact]
    public void DS645_TrackedDelete_KeepsTheDefinitionUntilTheRevisionIsAccepted()
    {
        using var session = new DocxSession(BuildMultiNoteDoc());
        session.SetTrackedChanges(TrackedChangeMode.RenderInline);
        var tracked = session.DeleteBlock(AnchorByPreview(session, "Solo cite."));
        Assert.True(tracked.Success, tracked.Error?.Message);

        // The reference is only marked deleted, so the definition must survive.
        var footnotes = PartXml(session.Save(), m => m.FootnotesPart);
        Assert.Equal(new[] { 1, 2, 7 }, UserNoteIds(footnotes, W + "footnote"));

        var accept = session.AcceptAllRevisions();
        Assert.True(accept.Success, accept.Error?.Message);
        footnotes = PartXml(session.Save(), m => m.FootnotesPart);
        Assert.Equal(new[] { 1, 7 }, UserNoteIds(footnotes, W + "footnote"));
    }

    // ─── A note deleted by its own anchor, under recording (the editor's Backspace on its number) ───

    private static string NoteAnchor(DocxSession session, string kind, string contains) =>
        session.Project().AnchorIndex.Values
            .Single(t => t.Anchor.Kind == kind && t.TextPreview.Contains(contains)).Anchor.Id;

    private static XElement Body(byte[] bytes) => PartXml(bytes, m => m);

    /// <summary>What the body reads as, a note reference as <c>[id]</c> and a deleted one as <c>[-id-]</c>.</summary>
    private static string Shown(byte[] bytes) => string.Join("|", Body(bytes).Descendants(W + "p").Select(p =>
        string.Concat(p.Descendants().Select(e =>
            e.Name == W + "t" || e.Name == W + "delText" ? (string)e
            : e.Name != W + "footnoteReference" && e.Name != W + "endnoteReference" ? ""
            : e.Ancestors(W + "del").Any() ? $"[-{(string?)e.Attribute(W + "id")}-]" : $"[{(string?)e.Attribute(W + "id")}]"))));

    [Theory]
    [InlineData("fn", "Solo note.", "Solo cite.[-2-]|Shared cite one.[1]|Shared cite two.[1]|Endnote cite.[1]|Plain paragraph.")]
    [InlineData("fn", "Shared note.", "Solo cite.[2]|Shared cite one.[-1-]|Shared cite two.[-1-]|Endnote cite.[1]|Plain paragraph.")]
    [InlineData("en", "The endnote.", "Solo cite.[2]|Shared cite one.[1]|Shared cite two.[1]|Endnote cite.[-1-]|Plain paragraph.")]
    public void DS651_TrackedDeleteOfANote_MarksItsReferences_AndResolvesBothWays(string kind, string note, string shown)
    {
        using var session = new DocxSession(BuildMultiNoteDoc());
        var before = Shown(session.Save());
        session.SetTrackedChanges(TrackedChangeMode.RenderInline);
        var result = session.DeleteBlock(NoteAnchor(session, kind, note));
        Assert.True(result.Success, result.Error?.Message);
        Assert.Empty(result.Removed);
        Assert.Equal(shown.Split("[-").Length - 1, result.Modified.Count);
        Assert.All(result.Modified, a => Assert.Equal("body", a.Scope));

        // Only the references are deleted: their text stays live, and the note stays in its part.
        var tracked = session.Save(persistAnchorIds: false);
        AssertSchemaValid(tracked);
        Assert.Equal(shown, Shown(tracked));
        Assert.Empty(Body(tracked).Descendants(W + "delText"));
        Assert.All(session.ListRevisions(), r => Assert.Equal("delete", r.Type));
        var part = kind == "fn" ? (System.Func<MainDocumentPart, OpenXmlPart?>)(m => m.FootnotesPart) : m => m.EndnotesPart;
        var name = W + (kind == "fn" ? "footnote" : "endnote");
        var ids = UserNoteIds(PartXml(tracked, part), name);
        Assert.Equal(kind == "fn" ? new[] { 1, 2, 7 } : new[] { 1 }, ids);

        using (var rejecting = new DocxSession(tracked))
        {
            Assert.True(rejecting.RejectAllRevisions().Success);
            var rejected = rejecting.Save();
            Assert.Equal(before, Shown(rejected));
            Assert.Equal(ids, UserNoteIds(PartXml(rejected, part), name));
        }
        using (var accepting = new DocxSession(tracked))
        {
            Assert.True(accepting.AcceptAllRevisions().Success);
            var accepted = accepting.Save();
            Assert.DoesNotContain("[-", Shown(accepted));
            var deleted = int.Parse(shown.Split("[-")[1].Split("-]")[0]);
            Assert.Equal(ids.Where(id => id != deleted), UserNoteIds(PartXml(accepted, part), name));
        }

        // One undo step gives the reference back.
        Assert.True(session.Undo());
        Assert.Equal(before, Shown(session.Save()));
        Assert.Empty(session.ListRevisions());
    }

    [Fact]
    public void DS652_TrackedDeleteOfANoteAlreadyDeleted_ChangesNothing()
    {
        using var session = new DocxSession(BuildMultiNoteDoc());
        session.SetTrackedChanges(TrackedChangeMode.RenderInline);
        var note = NoteAnchor(session, "fn", "Solo note.");
        Assert.True(session.DeleteBlock(note).Success);
        var once = Body(session.Save(persistAnchorIds: false)).ToString();

        var again = session.DeleteBlock(note);
        Assert.True(again.Success, again.Error?.Message);
        Assert.Equal(once, Body(session.Save(persistAnchorIds: false)).ToString());

        // It is no undo step either: one Undo gives the reference back.
        Assert.True(session.Undo());
        Assert.StartsWith("Solo cite.[2]|", Shown(session.Save()));
    }

    /// <summary>A note the author added while recording is a draft: Word takes it back whole.</summary>
    [Fact]
    public void DS653_TrackedDeleteOfOwnPendingNote_TakesItBack()
    {
        using var session = new DocxSession(BuildMultiNoteDoc());
        var before = Shown(session.Save());
        session.SetTrackedChanges(TrackedChangeMode.RenderInline);
        session.SetRevisionAuthor("Author");
        var added = session.InsertFootnote(AnchorByPreview(session, "Plain paragraph."), 5, "A draft note.");
        Assert.True(added.Success, added.Error?.Message);
        Assert.NotEqual(before, Shown(session.Save()));

        var result = session.DeleteBlock(added.Created.First(a => a.Kind == "fn").Id);
        Assert.True(result.Success, result.Error?.Message);
        Assert.Contains(result.Removed, a => a.Kind == "fn");
        Assert.Empty(session.ListRevisions());
        var saved = session.Save();
        Assert.Equal(before, Shown(saved));
        Assert.DoesNotContain("A draft note.", PartXml(saved, m => m.FootnotesPart).Value);

        // Another author's pending note is not a draft of this one: its deletion is recorded in the insertion.
        Assert.True(session.Undo());
        session.SetRevisionAuthor("Reviewer");
        Assert.True(session.DeleteBlock(NoteAnchor(session, "fn", "A draft note.")).Success);
        var reference = Assert.Single(Body(session.Save()).Descendants(W + "del").Descendants(W + "footnoteReference"));
        Assert.Contains(reference.Ancestors(W + "ins"), ins => (string?)ins.Attribute(W + "author") == "Author");
    }

    [Fact]
    public void DS654_TrackedDeleteOfANoteCitedNowhere_RemovesIt()
    {
        using var session = new DocxSession(BuildMultiNoteDoc());
        session.SetTrackedChanges(TrackedChangeMode.RenderInline);
        var result = session.DeleteBlock(NoteAnchor(session, "fn", "Dangling note."));
        Assert.True(result.Success, result.Error?.Message);
        Assert.Equal(new[] { 1, 2 }, UserNoteIds(PartXml(session.Save(), m => m.FootnotesPart), W + "footnote"));
        Assert.Empty(session.ListRevisions());
    }

    [Fact]
    public void DS646_DeleteRange_PrunesEveryNoteTheRangeUnreferenced()
    {
        using var session = new DocxSession(BuildMultiNoteDoc());
        var result = session.DeleteRange(
            AnchorByPreview(session, "Solo cite."),
            AnchorByPreview(session, "Endnote cite."));
        Assert.True(result.Success, result.Error?.Message);

        var saved = session.Save();
        var footnotes = PartXml(saved, m => m.FootnotesPart);
        Assert.Equal(new[] { 7 }, UserNoteIds(footnotes, W + "footnote"));
        // The endnote's citing paragraph was the exclusive end — untouched.
        var endnotes = PartXml(saved, m => m.EndnotesPart);
        Assert.Equal(new[] { 1 }, UserNoteIds(endnotes, W + "endnote"));
    }

    [Fact]
    public void DS647_DeleteTableRow_PrunesTheCellsOrphanedNote()
    {
        using var session = new DocxSession(BuildTableNoteDoc());
        var cellAnchor = AnchorByPreview(session, "Cell with note.");
        var result = session.DeleteTableRow(cellAnchor);
        Assert.True(result.Success, result.Error?.Message);

        var footnotes = PartXml(session.Save(), m => m.FootnotesPart);
        Assert.Empty(UserNoteIds(footnotes, W + "footnote"));
    }

    [Fact]
    public void DS648_DeleteTableColumn_PrunesTheCellsOrphanedNote()
    {
        using var session = new DocxSession(BuildTableNoteDoc());
        var cellAnchor = AnchorByPreview(session, "Cell with note.");
        var result = session.DeleteTableColumn(cellAnchor);
        Assert.True(result.Success, result.Error?.Message);

        var footnotes = PartXml(session.Save(), m => m.FootnotesPart);
        Assert.Empty(UserNoteIds(footnotes, W + "footnote"));
    }

    [Fact]
    public void DS649_Undo_RestoresAPrunedDefinition()
    {
        using var session = new DocxSession(BuildMultiNoteDoc());
        Assert.True(session.DeleteBlock(AnchorByPreview(session, "Solo cite.")).Success);
        Assert.True(session.Undo());

        var footnotes = PartXml(session.Save(), m => m.FootnotesPart);
        Assert.Equal(new[] { 1, 2, 7 }, UserNoteIds(footnotes, W + "footnote"));
        Assert.Contains("Solo note.",
            footnotes.Descendants(W + "t").Select(t => (string)t));
    }

    /// <summary>
    /// The defect this suite closes was found by the complex-form-doc benchmark on a real
    /// charter, not on a built fixture: 94 footnotes, every one cited exactly once, and a
    /// deleted paragraph left its commentary sitting in the package. The programmatic
    /// fixtures above pin the pruner's edge cases; this one pins the case that was actually
    /// reported, so `benchmarks/complex-form-doc/FINDINGS.md` can cite coverage on the same
    /// document it observed the defect on.
    /// </summary>
    [Fact]
    public void DS650_DeleteBlock_PrunesTheOrphanedFootnoteOnTheRealCharter()
    {
        var bytes = File.ReadAllBytes(
            Path.Combine("../../../../TestFiles/", "NVCA-Model-COI.docx"));
        var before = UserNoteIds(PartXml(bytes, m => m.FootnotesPart), W + "footnote");
        Assert.Equal(94, before.Length);

        using var session = new DocxSession(bytes);
        // An optional-provision paragraph that cites one note, carries no bookmark endpoint,
        // and is the only place in the charter this wording appears. Its note holds drafting
        // commentary a delete must not leave behind — the confidentiality-adjacent leak the
        // benchmark called out.
        var anchor = AnchorByPreview(
            session, "Notwithstanding anything in Section 2.3.1 to the contrary");
        var result = session.DeleteBlock(anchor);
        Assert.True(result.Success, result.Error?.Message);

        var saved = session.Save();
        var after = UserNoteIds(PartXml(saved, m => m.FootnotesPart), W + "footnote");
        var pruned = before.Except(after).ToArray();
        Assert.Single(pruned);
        Assert.Equal(93, after.Length);

        // The pruned definition is reported alongside the block it belonged to.
        Assert.Contains(result.Removed, a => a.Kind == "fn");

        // A real charter carries validator findings of its own — Word writes attributes the
        // published schema never declared. The contract is that the delete adds none, not
        // that the document was ever clean. Counted rather than matched, because every
        // finding is reported at an XPath a removed paragraph renumbers.
        var baseline = SchemaFindings(bytes).Count;
        var findings = SchemaFindings(saved);
        Assert.True(
            findings.Count <= baseline,
            $"delete added OOXML findings ({baseline} -> {findings.Count}):\n"
            + PackageValidation.Describe(findings));
    }
}
