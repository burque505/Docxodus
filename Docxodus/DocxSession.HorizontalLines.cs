#nullable enable

using System;
using System.Linq;
using System.Xml.Linq;

namespace Docxodus;

public partial class DocxSession
{
    /// <summary>
    /// Delete one of a paragraph's Word horizontal lines (a VML rectangle marked <c>o:hr</c>, as Insert >
    /// Horizontal Line and a pasted HTML <c>&lt;hr&gt;</c> leave it), which text editing cannot reach: it has no text.
    /// <paramref name="index"/> counts the paragraph's lines in document order, from 0, leaving out lines already
    /// deleted (tracked) or moved away, as the editor shows them. Tracked under render_inline (a deletion, unless
    /// the line is the session author's own pending insertion), as removing a picture is; one undo step.
    /// </summary>
    public EditResult RemoveHorizontalLine(string anchorId, int index)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        var target = FindAnchor(anchorId);
        if (target is null) return EditResult.Fail(EditErrorCode.AnchorNotFound, $"anchor not found: {anchorId}", anchorId);
        var paragraph = target.Resolve(_doc!);
        if (paragraph is null) return EditResult.Fail(EditErrorCode.AnchorNotFound, "element resolved null", anchorId);
        if (paragraph.Name != W.p)
            return EditResult.Fail(EditErrorCode.AnchorWrongKind, "RemoveHorizontalLine requires a paragraph anchor", anchorId);
        var lines = HorizontalLinesOf(paragraph);
        if (index < 0 || index >= lines.Length)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, $"the paragraph has no horizontal line {index}", anchorId);
        var pict = lines[index];
        _history.RecordPreOp(TakeSnapshot());
        try
        {
            if (_trackedChanges == TrackedChangeMode.RenderInline
                && OwnPendingInsertion(pict, _revisionAuthor ?? "docxodus") is null)
            {
                var run = IsolateImageRun(pict);
                var deleted = CreateRevisionEnvelope(W.del, NewRevisionStamp());
                run.ReplaceWith(deleted);
                deleted.Add(run);
            }
            else RemoveImageElement(pict);
            InvalidateProjectionCache();
            return new EditResult { Success = true, Modified = AnchorForElement(paragraph) is { } host ? new[] { host } : Array.Empty<Anchor>() };
        }
        catch (Exception ex)
        {
            return FailInternal(ex);
        }
    }

    // The paragraph's horizontal lines as the editor draws them: w:pict holding one o:hr rectangle, in document order,
    // not inside a deletion or a move's source (which show apart, as tracked changes).
    private static XElement[] HorizontalLinesOf(XElement paragraph)
    {
        XNamespace o = "urn:schemas-microsoft-com:office:office";
        return paragraph.Descendants(W.pict)
            .Where(pict => pict.Ancestors().TakeWhile(a => a != paragraph).All(a => a.Name != W.del && a.Name != W.moveFrom
                && a.Name != W.pict && a.Name != W.txbxContent))
            .Where(pict => pict.Elements().Count(e => e.Name.LocalName == "rect") == 1
                && pict.Elements().First(e => e.Name.LocalName == "rect").Attribute(o + "hr") is { } hr
                && ((string)hr).ToLowerInvariant() is "t" or "true" or "1" or "on")
            .ToArray();
    }
}
