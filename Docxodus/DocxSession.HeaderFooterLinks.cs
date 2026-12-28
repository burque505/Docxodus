// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using Docxodus.Internal;
using DocumentFormat.OpenXml.Packaging;

namespace Docxodus;

public sealed partial class DocxSession
{
    private static readonly XNamespace W14Ns = "http://schemas.microsoft.com/office/word/2010/wordml";

    /// <summary>
    /// Word's "Link to Previous" for one running story: the header (<paramref name="isHeader"/>) or footer of
    /// <paramref name="kind"/> of the section that owns <paramref name="anchorId"/> (any body block in it).
    /// Not linked: the section gets a part of its own holding a copy of the story it showed, so an edit of
    /// one section's story no longer changes the other's; the sections after it that are linked follow it.
    /// Linked: the section's own story is taken out and it shows the previous section's again. One undo step.
    /// </summary>
    /// <remarks>
    /// Read the state from <see cref="HeaderFooterRef.SameAsPrevious"/>. A section whose reference names the
    /// same part as the previous section's (as <see cref="InsertSectionBreak"/> leaves it) counts as linked.
    /// Asking for the state it is in succeeds and records no undo step. The first section has no previous one:
    /// linking it is refused with <see cref="EditErrorCode.InvalidPageSetup"/>. With nothing to copy (no
    /// earlier section has a story of this kind) the section gets an empty story. The copy has no bookmarks: their
    /// names are unique in a document. Under <see cref="TrackedChangeMode.RenderInline"/> it is refused with
    /// <see cref="EditErrorCode.TrackedOperationUnsupported"/>, as a section's references have no revision form.
    /// </remarks>
    public EditResult SetHeaderFooterLinked(string anchorId, bool isHeader, HeaderFooterKind kind, bool linked)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        var target = FindAnchor(anchorId);
        if (target is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, $"anchor not found: {anchorId}", anchorId);
        if (target.Anchor.Scope != "body")
            return EditResult.Fail(EditErrorCode.AnchorWrongKind,
                "SetHeaderFooterLinked requires a body block anchor (the section the header/footer belongs to)", anchorId);
        var element = target.Resolve(_doc!);
        var body = element?.AncestorsAndSelf(W.body).FirstOrDefault();
        var main = _doc!.MainDocumentPart;
        if (element is null || body is null || main is null)
            return EditResult.Fail(EditErrorCode.InternalError, "element resolved null", anchorId);

        var story = isHeader ? "header" : "footer";
        var done = new EditResult { Success = true, Modified = new[] { target.Anchor } };
        var sectPr = BlockMetadataOps.FindGoverningSectPr(element);
        var breaks = BlockMetadataOps.SectionBreaks(body).ToList();
        var index = sectPr is null ? 0 : breaks.FindIndex(b => ReferenceEquals(b, sectPr));
        if (sectPr is null || index <= 0)
            return linked
                ? EditResult.Fail(EditErrorCode.InvalidPageSetup,
                    $"the first section has no previous section to take its {story} from", anchorId)
                : done;

        var refName = isHeader ? W.headerReference : W.footerReference;
        var type = HeaderFooterTypeValue(kind);
        List<XElement> OwnReferences(XElement section) => section.Elements(refName)
            .Where(r => ((string?)r.Attribute(W.type) ?? "default") == type).ToList();
        OpenXmlPart? PartOf(XElement? reference)
        {
            var id = (string?)reference?.Attribute(R.id);
            var part = id is null ? null : main.Parts.FirstOrDefault(p => p.RelationshipId == id).OpenXmlPart;
            return isHeader ? part as HeaderPart : part as FooterPart;
        }

        var own = OwnReferences(sectPr);
        var ownPart = PartOf(own.FirstOrDefault());
        var previousPart = Enumerable.Range(1, index).Select(back => PartOf(OwnReferences(breaks[index - back]).FirstOrDefault()))
            .FirstOrDefault(part => part is not null);
        if ((ownPart is null || ReferenceEquals(ownPart, previousPart)) == linked) return done;
        if (_trackedChanges == TrackedChangeMode.RenderInline)
            return EditResult.Fail(EditErrorCode.TrackedOperationUnsupported,
                $"whether a section's {story} is the previous section's cannot be recorded as a tracked change; no changes were made.", anchorId);
        if (!linked && previousPart is null) return SetHeaderFooterText(isHeader, anchorId, kind, "");

        // The section's own part goes with its last reference (a pending section change may still name it).
        bool Named(OpenXmlPart part) => main.GetIdOfPart(part) is var id && main.GetXDocument().Descendants(refName)
            .Any(r => (string?)r.Attribute(R.id) == id && !own.Contains(r));
        var leaving = linked && !Named(ownPart!) ? ownPart : null;
        if (leaving?.GetXDocument().Root is { } leavingRoot && ValidateBookmarkRemoval(new[] { leavingRoot }, anchorId) is { } bookmarkError)
            return bookmarkError;

        // (an undo snapshot keeps a story's text, links and pictures; whatever else hangs on it needs the whole package)
        var touched = linked ? ownPart! : previousPart!;
        _history.RecordPreOp(touched.Parts.Any(p => p.OpenXmlPart is not ImagePart) || touched.ExternalRelationships.Any()
            ? TakePackageSnapshot() : TakeSnapshot());
        try
        {
            var removed = leaving is null ? new List<Anchor>()
                : AnchorIndex().Values.Where(t => t.PartUri == leaving.Uri.ToString()).Select(t => t.Anchor).ToList();
            own.ForEach(r => r.Remove());
            if (leaving is not null) main.DeletePart(leaving);
            XElement? copy = null;
            if (!linked)
            {
                var part = isHeader ? (OpenXmlPart)main.AddNewPart<HeaderPart>() : main.AddNewPart<FooterPart>();
                copy = CopyRunningStory(previousPart!, part);
                sectPr.AddFirst(new XElement(refName, new XAttribute(W.type, type), new XAttribute(R.id, main.GetIdOfPart(part))));
                sectPr.Element(refName)!.SetAttributeValue(PtOpenXml.Unid, UnidHelper.GenerateUnid());
            }
            InvalidateProjectionCache();
            var created = copy is null ? new List<Anchor>()
                : copy.Descendants(W.p).Select(p => AnchorForUnid((string?)p.Attribute(PtOpenXml.Unid), PartUriOf(p)))
                    .OfType<Anchor>().ToList();
            return new EditResult { Success = true, Modified = new[] { target.Anchor }, Created = created, Removed = removed };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, anchorId);
        }
    }

    /// <summary>Fill <paramref name="to"/> with a copy of the story in <paramref name="from"/>: its pictures shared, its
    /// links its own, and every id that must be unique in the package made anew.</summary>
    private XElement CopyRunningStory(OpenXmlPart from, OpenXmlPart to)
    {
        foreach (var child in from.Parts.ToList()) to.AddPart(child.OpenXmlPart, child.RelationshipId);
        foreach (var link in from.HyperlinkRelationships.ToList()) to.AddHyperlinkRelationship(link.Uri, link.IsExternal, link.Id);
        foreach (var other in from.ExternalRelationships.ToList())
            to.AddExternalRelationship(other.RelationshipType, other.Uri, other.Id);

        var root = new XElement(from.GetXDocument().Root!);
        root.Descendants().Where(e => e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd).Remove();
        root.Descendants(W.sdtPr).Elements(W.id).Remove();
        root.DescendantsAndSelf().Attributes()
            .Where(a => a.Name == PtOpenXml.Unid || a.Name == W14Ns + "paraId" || a.Name == W14Ns + "textId").Remove();
        RevisionOps.RenumberCopiedRevisions(root, NextRevisionId);
        var highest = OwnedPartRelationships.StoryParts(_doc!).SelectMany(o => o.Part.GetXDocument().Descendants(WP.docPr))
            .Select(d => uint.TryParse((string?)d.Attribute(NoNamespace.id), out var id) ? id : 0u).DefaultIfEmpty(0u).Max();
        foreach (var drawing in root.Descendants(WP.docPr)) drawing.SetAttributeValue(NoNamespace.id, ++highest);
        UnidHelper.AssignToSelfAndDescendants(root);
        to.PutXDocument(new XDocument(root));
        return to.GetXDocument().Root!;
    }
}
