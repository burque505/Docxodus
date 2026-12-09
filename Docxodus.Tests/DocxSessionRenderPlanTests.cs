#nullable enable

using System.Linq;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// <see cref="DocxSession.ListBlocks"/> (the incremental renderer's ordered
/// top-level unit plan) and <see cref="DocxSession.ListNotes"/> (citation-ordered
/// note ids for client-side chrome renumbering).
/// </summary>
public class DocxSessionRenderPlanTests
{
    [Fact]
    public void DS310_ListBlocks_BodyOrderAndTableUnit()
    {
        using var session = new DocxSession(DocxSession.CreateBlankDocxBytes());
        var p0 = session.ListBlocks().Body.Single();
        Assert.Equal("p", p0.Kind);

        session.InsertParagraph(p0.Id, Position.After, "Second paragraph.");
        var afterPara = session.ListBlocks();
        Assert.Equal(2, afterPara.Body.Count);

        session.InsertTable(afterPara.Body[0].Id, Position.After, 2, 2);
        var plan = session.ListBlocks();
        // p, tbl, p — the table is ONE unit; its cell paragraphs are not body units.
        Assert.Equal(new[] { "p", "tbl", "p" }, plan.Body.Select(u => u.Kind).ToArray());
        Assert.StartsWith("tbl:body:", plan.Body[1].Id);
        Assert.Empty(plan.Footnotes);
        Assert.Empty(plan.Endnotes);
    }

    [Fact]
    public void DS311_ListBlocks_NotesInOrder()
    {
        using var session = new DocxSession(DocxSession.CreateBlankDocxBytes());
        var p0 = session.ListBlocks().Body[0];
        session.ReplaceText(p0.Id, "Cite one here and two there.");
        var anchor = session.ListBlocks().Body[0].Id;
        session.InsertFootnote(anchor, 8, "First note.");
        anchor = session.ListBlocks().Body[0].Id;
        session.InsertFootnote(anchor, 20, "Second note.");

        var plan = session.ListBlocks();
        Assert.Equal(2, plan.Footnotes.Count);
        Assert.All(plan.Footnotes, u => Assert.Equal("fn", u.Kind));
        // Reserved separator/continuation notes are excluded.
        Assert.All(plan.Footnotes, u => Assert.StartsWith("fn:fn:", u.Id));
        // Plan order = CITATION order (matches the rendered notes section), proven by
        // the citation-ordered ListNotes pointing at the same definitions.
        var notes = session.ListNotes();
        Assert.Equal(notes.Select(n => n.DefAnchorId).ToList(),
            plan.Footnotes.Select(u => u.Id).ToList());
    }

    [Fact]
    public void DS312_ListNotes_CitationOrderAndIds()
    {
        using var session = new DocxSession(DocxSession.CreateBlankDocxBytes());
        var p0 = session.ListBlocks().Body[0].Id;
        session.ReplaceText(p0, "Alpha beta gamma delta.");
        var anchor = session.ListBlocks().Body[0].Id;
        session.InsertFootnote(anchor, 22, "Late note.");   // cited at the end
        anchor = session.ListBlocks().Body[0].Id;
        session.InsertFootnote(anchor, 5, "Early note.");   // cited FIRST — ids shift

        var notes = session.ListNotes();
        Assert.Equal(2, notes.Count);
        Assert.Equal(1, notes[0].Ordinal);
        Assert.Equal(2, notes[1].Ordinal);
        // Reference-order law: ids ascend in citation order.
        Assert.True(int.Parse(notes[0].Id) < int.Parse(notes[1].Id));
        Assert.StartsWith("fn:fn:", notes[0].DefAnchorId);
        Assert.NotEqual(notes[0].DefAnchorId, notes[1].DefAnchorId);

        Assert.Empty(session.ListNotes(endnotes: true));
    }

    // EVERY unit carries a content signature: in-session an element keeps its unid
    // across edits (ops rebuild children, not the block element), so unid alone
    // cannot tell a diffing renderer that content changed — an undone text edit or a
    // row insert would silently keep a stale node.
    [Fact]
    public void DS313_Units_CarryContentSignature_ThatTracksInnerChanges()
    {
        using var session = new DocxSession(DocxSession.CreateBlankDocxBytes());
        var p0 = session.ListBlocks().Body[0].Id;
        session.InsertTable(p0, Position.After, 2, 2);

        var before = session.ListBlocks();
        var tblBefore = before.Body.Single(u => u.Kind == "tbl");
        Assert.NotNull(tblBefore.Sig);

        // A leaf paragraph's sig moves on a text edit even though its unid may not.
        var pBefore = before.Body.First(u => u.Kind == "p");
        Assert.NotNull(pBefore.Sig);
        Assert.True(session.ReplaceText(pBefore.Id, "Edited paragraph text.").Success);
        var pAfter = session.ListBlocks().Body.First(u => u.Kind == "p");
        Assert.NotEqual(pBefore.Sig, pAfter.Sig);

        // A row insert keeps the table's unid but MUST change its signature.
        var res = session.InsertTableRow(FirstCellParagraphAnchor(session), Position.After);
        Assert.True(res.Success, res.Error?.Message);

        var after = session.ListBlocks();
        var tblAfter = after.Body.Single(u => u.Kind == "tbl");
        Assert.Equal(tblBefore.Id, tblAfter.Id);       // unid stable
        Assert.NotEqual(tblBefore.Sig, tblAfter.Sig);  // content signature moved

        // Same for a footnote: text edit inside the note keeps the fn unid, changes sig.
        var bodyAnchor = after.Body.First(u => u.Kind is "p" or "h" or "li").Id;
        session.ReplaceText(bodyAnchor, "Body text.");
        bodyAnchor = session.ListBlocks().Body.First(u => u.Kind is "p" or "h" or "li").Id;
        var fnRes = session.InsertFootnote(bodyAnchor, 0, "Original note.");
        Assert.True(fnRes.Success, fnRes.Error?.Message);
        var fnBefore = session.ListBlocks().Footnotes.Single();
        var notePara = fnRes.Created.First(a => a.Kind == "p" && a.Scope == "fn");
        Assert.True(session.ReplaceText(notePara.Id, "Edited note text.").Success);
        var fnAfter = session.ListBlocks().Footnotes.Single();
        Assert.Equal(fnBefore.Id, fnAfter.Id);
        Assert.NotEqual(fnBefore.Sig, fnAfter.Sig);
    }

    // A footnote insert shifts every LATER citation's w:id (reference-order law), but
    // those blocks' rendered content is unchanged — marker chrome is renumbered
    // positionally by the client. Their plan signatures must therefore NOT move, or one
    // note insert reads as a change to half the document.
    [Fact]
    public void DS314_NoteIdShift_DoesNotChurnCitingBlockSignatures()
    {
        using var session = new DocxSession(DocxSession.CreateBlankDocxBytes());
        var p0 = session.ListBlocks().Body[0].Id;
        session.ReplaceText(p0, "First paragraph cites second.");
        var anchor = session.ListBlocks().Body[0].Id;
        session.InsertParagraph(anchor, Position.After, "Second paragraph cites first.");

        // Cite from the SECOND paragraph first; its note takes the lowest id.
        var second = session.ListBlocks().Body[1].Id;
        Assert.True(session.InsertFootnote(second, 5, "Later-cited note.").Success);
        var mid = session.ListBlocks();
        var para1SigBefore = mid.Body[0].Sig;
        var para2SigBefore = mid.Body[1].Sig;

        // Now cite from the FIRST paragraph — earlier in document order, so the
        // engine SHIFTS the second paragraph's citation id up to keep reference order.
        Assert.True(session.InsertFootnote(mid.Body[0].Id, 5, "Earlier-cited note.").Success);

        var notes = session.ListNotes();
        Assert.Equal(2, notes.Count);
        Assert.True(int.Parse(notes[0].Id) < int.Parse(notes[1].Id));

        var plan = session.ListBlocks();
        // The newly cited paragraph changed (it gained a reference run)…
        Assert.NotEqual(para1SigBefore, plan.Body[0].Sig);
        // …but the OTHER citing paragraph — whose only XML delta is the shifted
        // reference id — keeps its signature, so a diff won't re-render it.
        Assert.Equal(para2SigBefore, plan.Body[1].Sig);
        // Same for the shifted note DEFINITION: its id moved, its content didn't.
        var origNoteUnit = mid.Footnotes.Single();
        var shiftedNoteUnit = plan.Footnotes.Single(u => u.Id == origNoteUnit.Id);
        Assert.Equal(origNoteUnit.Sig, shiftedNoteUnit.Sig);
    }

    // The plan remembers each block's content hash and note references (BlockFacts): on the block's
    // frozen copy in the undo snapshots, or on the live block until it changes, and reads them again
    // only for blocks changed since. Undo and Redo make the body a new tree copied from frozen
    // blocks, so the plan after them takes nearly every fact from memory. Its answers must be the
    // ones read afresh: a stale signature would leave a changed paragraph on screen as it was, a
    // stale reference list misnumber notes.
    [Fact]
    public void DS315_RememberedBlockFacts_MatchFreshOnes_AcrossEditsUndoRedo()
    {
        using var session = new DocxSession(DocxSession.CreateBlankDocxBytes());
        session.ReplaceText(session.ListBlocks().Body[0].Id, "Paragraph 1.");
        for (int i = 2; i <= 6; i++)
            session.InsertParagraph(session.ListBlocks().Body[^1].Id, Position.After, $"Paragraph {i}.");
        AssertPlanFresh(session);

        var sigBefore = session.ListBlocks().Body[2].Sig;
        Assert.True(session.ReplaceText(session.ListBlocks().Body[2].Id, "Paragraph 3, edited.").Success);
        AssertPlanFresh(session);
        var sigEdited = session.ListBlocks().Body[2].Sig;
        Assert.NotEqual(sigBefore, sigEdited);

        // A note cited from paragraph 5, then one from paragraph 2 (first in citation order).
        Assert.True(session.InsertFootnote(session.ListBlocks().Body[4].Id, 3, "Later note.").Success);
        AssertPlanFresh(session);
        Assert.True(session.InsertFootnote(session.ListBlocks().Body[1].Id, 3, "Earlier note.").Success);
        AssertPlanFresh(session);
        var both = session.ListNotes();
        Assert.Equal(2, both.Count);
        Assert.Equal(new[] { 1, 2 }, both.Select(n => n.Ordinal));

        Assert.True(session.Undo());   // the earlier note goes
        AssertPlanFresh(session);
        var one = Assert.Single(session.ListNotes());
        Assert.Equal(both[1].DefAnchorId, one.DefAnchorId);
        Assert.Equal(1, one.Ordinal);

        Assert.True(session.Redo());   // and comes back, first again
        AssertPlanFresh(session);
        Assert.Equal(both.Select(n => n.DefAnchorId), session.ListNotes().Select(n => n.DefAnchorId));

        Assert.True(session.Undo());
        Assert.True(session.Undo());
        Assert.True(session.Undo());   // back before the edit
        AssertPlanFresh(session);
        Assert.Equal(sigBefore, session.ListBlocks().Body[2].Sig);
        Assert.Empty(session.ListNotes());

        Assert.True(session.Redo());   // the edit again
        AssertPlanFresh(session);
        Assert.Equal(sigEdited, session.ListBlocks().Body[2].Sig);
    }

    // What the first plan read is not read again after the first Undo: the snapshot the edit takes
    // hands each frozen copy the facts its live block remembers, and the blocks the Undo copies back
    // out find them there. Before, the first Undo of a session hashed every paragraph again (on a
    // 3,800-paragraph novel, most of the plan's time on a slow PC).
    [Fact]
    public void DS316_FirstUndoAfterOpening_ReadsNothingTheFirstPlanRead()
    {
        byte[] bytes;
        using (var build = new DocxSession(DocxSession.CreateBlankDocxBytes()))
        {
            build.ReplaceText(build.ListBlocks().Body[0].Id, "Paragraph 1.");
            for (int i = 2; i <= 30; i++)
                build.InsertParagraph(build.ListBlocks().Body[^1].Id, Position.After, $"Paragraph {i}.");
            Assert.True(build.InsertFootnote(build.ListBlocks().Body[2].Id, 3, "A note.").Success);
            bytes = build.Save(persistAnchorIds: false);
        }

        // A session with no undo snapshot yet, as after opening a file.
        using var session = new DocxSession(bytes);
        var first = session.ListBlocks();   // the editor's first render
        Assert.Equal(30, first.Body.Count);
        Assert.Single(first.Footnotes);
        Assert.True(session.ReplaceText(first.Body[7].Id, "Paragraph 8, edited.").Success);
        Assert.True(session.Undo());

        Docxodus.Internal.BlockFacts.ReadsForTests = 0;
        var afterUndo = session.ListBlocks();
        Assert.Equal(0, Docxodus.Internal.BlockFacts.ReadsForTests);
        Assert.Equal(first.Body.Select(u => u.Sig), afterUndo.Body.Select(u => u.Sig));
        Assert.Equal(first.Footnotes.Select(u => u.Sig), afterUndo.Footnotes.Select(u => u.Sig));
        AssertPlanFresh(session);

        // An edit after that is read again, and only it: its hash, and its note references.
        Assert.True(session.ReplaceText(afterUndo.Body[3].Id, "Paragraph 4, edited.").Success);
        Docxodus.Internal.BlockFacts.ReadsForTests = 0;
        var afterEdit = session.ListBlocks();
        Assert.Equal(2, Docxodus.Internal.BlockFacts.ReadsForTests);
        Assert.NotEqual(afterUndo.Body[3].Sig, afterEdit.Body[3].Sig);
        AssertPlanFresh(session);
    }

    /// <summary>Every unit's signature in both plans is the content hash of its element now.</summary>
    private static void AssertPlanFresh(DocxSession session)
    {
        foreach (var renderTrackedChanges in new[] { true, false })
        {
            var plan = session.ListBlocks(renderTrackedChanges);
            var main = session.LiveDocument.MainDocumentPart!;
            static string UnidOf(string id) => id[(id.LastIndexOf(':') + 1)..];
            var blocks = main.GetXDocument().Root!.Descendants()
                .Where(e => e.Name == W.p || e.Name == W.tbl)
                .Where(e => e.Attribute(PtOpenXml.Unid) is not null)
                .GroupBy(e => (string)e.Attribute(PtOpenXml.Unid)!)
                .ToDictionary(g => g.Key, g => g.First());
            foreach (var unit in plan.Body)
                Assert.Equal(UnidHelper.ContentHash(blocks[UnidOf(unit.Id)]), unit.Sig);
            var notes = main.FootnotesPart?.GetXDocument().Root;
            foreach (var unit in plan.Footnotes)
                Assert.Equal(UnidHelper.ContentHash(notes!.Elements(W.footnote)
                    .Single(e => (string?)e.Attribute(PtOpenXml.Unid) == UnidOf(unit.Id))), unit.Sig);
        }
    }

    private static string FirstCellParagraphAnchor(DocxSession session)
    {
        // A cell paragraph is a p:body anchor whose element sits inside w:tc — find one
        // via the raw XML escape hatch: take the table anchor's first cell paragraph unid.
        var tbl = session.ListBlocks().Body.Single(u => u.Kind == "tbl");
        var xml = session.Raw.GetXml(tbl.Id);
        var el = System.Xml.Linq.XElement.Parse(xml);
        System.Xml.Linq.XNamespace pt = "http://powertools.codeplex.com/2011";
        var unid = el.Descendants()
            .Where(d => d.Name.LocalName == "p")
            .Select(d => (string?)d.Attribute(pt + "Unid"))
            .First(u => u is not null);
        return $"p:body:{unid}";
    }
}
