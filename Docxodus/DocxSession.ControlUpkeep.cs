// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Internal;

namespace Docxodus;

/// <summary>What <see cref="DocxSession.InvalidateProjectionCache"/> does about content controls in a session that
/// maintains them (<see cref="DocxSessionSettings.MaintainContentControls"/>).</summary>
internal enum ControlUpkeep
{
    /// <summary>Bring every control the edit touched in order, and refuse an edit a control does not allow.</summary>
    Settle,

    /// <summary>Bring them in order, but refuse nothing: the change is no edit of the text, as when a field is
    /// updated.</summary>
    SettleOnly,

    /// <summary>Leave the controls as the edit wrote them, as a raw XML edit does.</summary>
    Leave,
}

// Keeping content controls right after an edit, as the desktop word processor does: see
// docs/architecture/native_content_controls.md, "Maintained controls". The rules were measured in Word 16; none of them
// is written down in the standard.
public sealed partial class DocxSession
{
    /// <summary>An edit a content control does not allow. Thrown while the edit is brought in order, so the operation
    /// rolls back and reports <see cref="Code"/> (<see cref="RecordFailedOp"/>).</summary>
    private sealed class ContentControlRefusalException(EditErrorCode code, string message) : InvalidOperationException(message)
    {
        internal EditErrorCode Code { get; } = code;
    }

    /// <summary>What a control held when the session last looked at it: enough to tell which controls an edit touched,
    /// and what it did to them.</summary>
    private sealed record ControlFacts
    {
        internal string? NativeId { get; init; }

        /// <summary>The text it shows with every tracked change accepted; paragraphs and breaks are line ends.</summary>
        internal string Text { get; init; } = string.Empty;

        internal bool ShowsPlaceholder { get; init; }

        internal string? Lock { get; init; }

        /// <summary>Its content's markup, for a control where a change that leaves the text alone counts too: one whose
        /// content is locked (what it holds outside the controls in it), or one that stores its formatted content.</summary>
        internal string? Markup { get; init; }

        /// <summary>The date, list item and check its properties name. An operation that sets one has set the text to
        /// match.</summary>
        internal string State { get; init; } = string.Empty;

        /// <summary>How the runs of a shown placeholder are formatted, one format a line.</summary>
        internal string? PromptFormats { get; init; }

        /// <summary>The control itself is deleted by a tracked change, not only what it holds.</summary>
        internal bool Struck { get; init; }

        /// <summary>Struck text is in it. Once that deletion is accepted the control can be empty, though the text it shows
        /// was none before too.</summary>
        internal bool HoldsStruck { get; init; }
    }

    /// <summary>The facts of every control of one live part tree. Changes to the tree since are in its
    /// <see cref="PartChangeTracker.ForControls"/> channel.</summary>
    private sealed class ControlWatch(XDocument document)
    {
        internal XDocument Document { get; } = document;

        internal Dictionary<XElement, ControlFacts> Facts { get; } = new(ReferenceEqualityComparer.Instance);
    }

    private readonly Dictionary<string, ControlWatch> _controlWatches = new(StringComparer.Ordinal);

    private bool _keepingControls;

    /// <summary>The control whose date, list item or check the running operation sets itself, with the text to show for
    /// it: that text is not read back for a date.</summary>
    private XElement? _controlBeingSet;

    /// <summary>The paragraphs upkeep changed since the running operation began, each with its part's URI; null when
    /// nobody asks (<see cref="ExecuteMutation"/>).</summary>
    private List<(XElement Paragraph, string PartUri)>? _settledParagraphs;

    /// <summary>The placeholder each control showed when an edit replaced it, by native id: shown again when the control
    /// is emptied and the document does not say what its placeholder is.</summary>
    private readonly Dictionary<string, List<XElement>> _replacedPlaceholders = new(StringComparer.Ordinal);

    /// <summary>A character of a paragraph's text to find again once the controls are kept right after an edit, which can
    /// change the text before it.</summary>
    private sealed class FollowedCharacter(AnchorTarget paragraph, int offset)
    {
        private XElement? _run;
        private int _inRun;

        internal int Offset { get; set; } = offset;

        internal void Before(WordprocessingDocument document)
        {
            // (a segment is a value: none found is one without a run)
            var segment = SegmentsOf(document).FirstOrDefault(s => s.StartOffsetInBlock <= Offset && Offset < s.EndOffsetInBlock);
            (_run, _inRun) = (segment.Run, Offset - segment.StartOffsetInBlock);
        }

        internal void After(WordprocessingDocument document)
        {
            if (_run is null) return;
            var segment = SegmentsOf(document).FirstOrDefault(s => ReferenceEquals(s.Run, _run));
            if (segment.Run is not null) Offset = segment.StartOffsetInBlock + _inRun;
        }

        private IReadOnlyList<RunTextMap.RunSegment> SegmentsOf(WordprocessingDocument document) =>
            paragraph.Resolve(document) is { } element ? RunTextMap.Build(element).Segments : [];
    }

    private FollowedCharacter? _followed;

    /// <summary>Note what every control holds, before an operation changes anything. A tree already noted is not read
    /// again: what changed in it since is still to be settled.</summary>
    private void WatchControls()
    {
        foreach (var owner in OwnedPartRelationships.StoryParts(_doc!))
        {
            var document = owner.Part.GetXDocument();
            if (!_controlWatches.TryGetValue(owner.PartUri, out var watch) || !ReferenceEquals(watch.Document, document))
                _controlWatches[owner.PartUri] = WatchOf(document);
        }
    }

    private static ControlWatch WatchOf(XDocument document)
    {
        var watch = new ControlWatch(document);
        PartChangeTracker.For(document).ForControls.Activate();
        foreach (var control in document.Descendants(W.sdt)) watch.Facts[control] = ReadControl(control);
        return watch;
    }

    private static string? LockOf(XElement? props) =>
        (string?)props?.Element(ContentControlW + "lock")?.Attribute(W.val);

    private static bool IsChecked(XElement? props) =>
        props?.Element(ContentControlW14 + "checkbox")?.Element(ContentControlW14 + "checked") is { } check
        && ((string?)check.Attribute(ContentControlW14 + "val") ?? "1") is "1" or "true" or "on";

    private static bool IsSet(XElement? toggle) =>
        toggle is not null && ((string?)toggle.Attribute(W.val) is not { } value || WordprocessingMLUtil.OnOffValue(value) != false);

    private static ControlFacts ReadControl(XElement control)
    {
        var props = control.Element(W.sdtPr);
        var content = control.Element(W.sdtContent);
        bool placeholder = ContentControlMarks.ShowsPlaceholder(props);
        var token = LockOf(props);
        // (a group's own text cannot be changed, with a lock or without one; that lets the group itself go)
        if (props?.Element(W.group) is not null) token = token is "sdtLocked" or "sdtContentLocked" ? "sdtContentLocked" : "contentLocked";
        bool locked = token is "contentLocked" or "sdtContentLocked", struck = IsStruck(control);
        return new ControlFacts
        {
            NativeId = (string?)props?.Element(W.id)?.Attribute(W.val),
            // (a placeholder struck with its control is the text a rejected deletion brings back)
            Text = content is null ? string.Empty
                : struck && placeholder ? string.Concat(content.Descendants(W.delText).Select(t => t.Value)) : AcceptedText(content),
            ShowsPlaceholder = placeholder,
            Lock = token,
            Markup = content is null ? null
                : locked ? MarkupOf(content, ownOnly: true)
                : props?.Element(ContentControlW15 + "dataBinding") is not null ? MarkupOf(content, ownOnly: false) : null,
            State = string.Join('|',
                (string?)props?.Element(W.date)?.Attribute(W.fullDate),
                (string?)ListOf(props)?.Attribute(W.lastValue),
                (string?)props?.Element(ContentControlW14 + "checkbox")?.Element(ContentControlW14 + "checked")
                    ?.Attribute(ContentControlW14 + "val")),
            PromptFormats = placeholder && content is not null
                ? string.Join('\n', OwnRuns(content).Select(FormatOf).Distinct()) : null,
            Struck = struck,
            HoldsStruck = content is not null && content.Descendants(W.delText).Any(),
        };
    }

    private static bool IsStruck(XElement control) => control.Ancestors().Any(IsRemovedText)
        || (control.Element(W.sdtContent) is { } content && StructuredRevisionOps.TrackedWrapperIsDeleted(content) == true);

    private static XElement? ListOf(XElement? props) => props?.Element(W.dropDownList) ?? props?.Element(W.comboBox);

    /// <summary>A control's text with every tracked change accepted. Text boxes in it are stories of their own.</summary>
    private static string AcceptedText(XElement content)
    {
        var text = new StringBuilder();
        bool paragraph = false;
        foreach (var e in content.DescendantsTrimmed(e => e.Name == W.txbxContent || IsRemovedText(e)))
        {
            if (e.Name == W.p)
            {
                if (paragraph) text.Append('\n');
                paragraph = true;
            }
            else text.Append(TextOf(e));
        }
        return text.ToString();
    }

    /// <summary>The markup of <paramref name="element"/> without the session's own ids. With <paramref name="ownOnly"/>
    /// a control in it is only named: its content is not the outer control's own.</summary>
    private static string MarkupOf(XElement element, bool ownOnly)
    {
        return Copy(element).ToXmlString(SaveOptions.DisableFormatting);

        XElement Copy(XElement e) => new(e.Name,
            e.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.Namespace != PtOpenXml.Unid.Namespace),
            ownOnly && e.Name == W.sdt && !ReferenceEquals(e, element)
                ? new object?[] { (string?)e.Element(W.sdtPr)?.Element(W.id)?.Attribute(W.val) }
                : e.Nodes().Select(n => n is XElement child ? Copy(child) : n is XText t ? (object)t.Value : null).ToArray());
    }

    /// <summary>The runs of a control's content that are not in a control or text box in it.</summary>
    private static IEnumerable<XElement> OwnRuns(XElement content) =>
        content.DescendantsTrimmed(e => e.Name == W.sdt || e.Name == W.txbxContent).Where(e => e.Name == W.r);

    private static string FormatOf(XElement run) =>
        run.Element(W.rPr) is { HasElements: true } rPr ? MarkupOf(rPr, ownOnly: false) : string.Empty;

    /// <summary>The formatting a control gives text that is not typed into text already there (<c>w:sdtPr/w:rPr</c>), as
    /// a new element; null when it sets none, which is plain text.</summary>
    private static XElement? OwnFormat(XElement? props)
    {
        if (props?.Element(W.rPr) is not { HasElements: true } own) return null;
        var copy = new XElement(own);
        foreach (var e in copy.DescendantsAndSelf()) e.Attribute(PtOpenXml.Unid)?.Remove();
        return copy;
    }

    /// <summary>
    /// Bring the controls the running operation touched in order (<see cref="ControlUpkeep"/>): called with every change
    /// it made in place and its cached projection still to be dropped, inside its undo step. An edit that a control does
    /// not allow throws <see cref="ContentControlRefusalException"/>, and the operation rolls back.
    /// </summary>
    private void KeepControls(ControlUpkeep upkeep)
    {
        if (_doc is null || _keepingControls || _controlWatches.Count == 0) return;
        var owners = OwnedPartRelationships.StoryParts(_doc);
        _keepingControls = true;
        try
        {
            if (upkeep != ControlUpkeep.Leave)
            {
                var touched = new List<(XElement Control, ControlFacts Before)>();
                foreach (var owner in owners) FindTouchedControls(owner, upkeep == ControlUpkeep.Settle, touched);
                if (touched.Count > 0)
                {
                    _followed?.Before(_doc);
                    var keeper = new ControlKeeper(this, refuses: upkeep == ControlUpkeep.Settle);
                    // The controls in a control first: what it holds includes what they hold.
                    foreach (var (control, before) in touched.OrderByDescending(t => t.Control.Ancestors(W.sdt).Count()))
                        keeper.Settle(control, before);
                    _followed?.After(_doc);
                }
            }
            foreach (var owner in owners) NoteControls(owner);
        }
        finally
        {
            _keepingControls = false;
        }
    }

    /// <summary>Add the controls of one part that hold something else than before the operation, each with what it held.
    /// A control the operation brought in is not among them: it is as its author made it.</summary>
    private void FindTouchedControls(OwnedPartRelationships.Owner owner, bool refuses, List<(XElement, ControlFacts)> touched)
    {
        if (!_controlWatches.TryGetValue(owner.PartUri, out var watch)) return;
        var document = owner.Part.GetXDocument();
        bool replaced = !ReferenceEquals(watch.Document, document);
        var changes = PartChangeTracker.For(document).ForControls;
        if (!replaced && !changes.Any) return;

        // A control whose element is no longer in the tree went with the edit, unless the edit rebuilt the paragraph or
        // the part around it: then a control with its native id is there, and is the same control.
        var gone = watch.Facts.Where(f => !ReferenceEquals(f.Key.Document, document)).Select(f => f.Value).ToList();
        var byId = gone.Where(f => f.NativeId is not null).GroupBy(f => f.NativeId!, StringComparer.Ordinal)
            .Where(g => g.Count() == 1).ToDictionary(g => g.Key, g => g.Single(), StringComparer.Ordinal);
        foreach (var control in ControlsIn(document, changes, replaced))
        {
            if (!watch.Facts.TryGetValue(control, out var before))
            {
                if ((string?)control.Element(W.sdtPr)?.Element(W.id)?.Attribute(W.val) is not { } id || !byId.Remove(id, out before))
                    continue;
                gone.Remove(before);
            }
            var now = ReadControl(control);
            if (now == before) continue;
            if (refuses && now.Struck && !before.Struck) RefuseDeletingLocked(before);
            if (refuses && before.Lock is "contentLocked" or "sdtContentLocked" && now.Markup != before.Markup)
                throw new ContentControlRefusalException(EditErrorCode.ContentControlLocked,
                    "the content of this content control is locked");
            touched.Add((control, before));
        }
        if (refuses) gone.ForEach(RefuseDeletingLocked);
    }

    private static void RefuseDeletingLocked(ControlFacts control)
    {
        if (control.Lock is "sdtLocked" or "sdtContentLocked")
            throw new ContentControlRefusalException(EditErrorCode.ContentControlLocked,
                "this content control is locked against being deleted");
    }

    private static IEnumerable<XElement> ControlsIn(XDocument document, PartChangeTracker.Channel changes, bool all) =>
        all || changes.ShellChanged
            ? document.Descendants(W.sdt)
            : changes.Blocks.OfType<XElement>().Where(b => ReferenceEquals(b.Document, document))
                .SelectMany(b => b.DescendantsAndSelf(W.sdt)).ToList();

    /// <summary>Take what one part's changed blocks hold now as the state the next operation starts from.</summary>
    private void NoteControls(OwnedPartRelationships.Owner owner)
    {
        var document = owner.Part.GetXDocument();
        var changes = PartChangeTracker.For(document).ForControls;
        if (!_controlWatches.TryGetValue(owner.PartUri, out var watch) || !ReferenceEquals(watch.Document, document) || changes.ShellChanged)
        {
            _controlWatches[owner.PartUri] = WatchOf(document);
            return;
        }
        if (!changes.Any) return;
        foreach (var control in watch.Facts.Keys.Where(c => !ReferenceEquals(c.Document, document)).ToList())
            watch.Facts.Remove(control);
        foreach (var control in ControlsIn(document, changes, all: false)) watch.Facts[control] = ReadControl(control);
        changes.Clear();
    }

    /// <summary>Run <paramref name="mutation"/> and name the paragraphs upkeep changed in its result
    /// (<see cref="EditResult.SettledBlocks"/>).</summary>
    private EditResult WithSettledBlocks(Func<DocxSession, EditResult> mutation)
    {
        var outer = _settledParagraphs;
        var settled = _settledParagraphs = new();
        try
        {
            var result = mutation(this);
            if (!result.Success || settled.Count == 0) return result;
            outer?.AddRange(settled);
            var blocks = settled.Where(s => s.Paragraph.Document is not null).Distinct()
                .Select(s => AnchorForUnid((string?)s.Paragraph.Attribute(PtOpenXml.Unid), s.PartUri))
                .OfType<Anchor>().ToList();
            return blocks.Count == 0 ? result : result.WithSettledBlocks(blocks);
        }
        finally
        {
            _settledParagraphs = outer;
        }
    }

    // ─── Text at a control's edges ────────────────────────────────────────

    /// <summary>Where text goes among the content controls of a paragraph, when its offset does not decide: directly in the
    /// paragraph, or in one control, counted among all in the paragraph, so that it is the same one in each copy of a text
    /// box's paragraph. With <paramref name="After"/> it goes beside that control, after it or before it: one that holds no
    /// text, as when all of it is struck, has both its sides at one offset.</summary>
    private readonly record struct ControlPlace(int Index, bool? After = null)
    {
        internal static readonly ControlPlace Directly = new(-1);
    }

    private ControlPlace? ControlPlaceOf(AnchorTarget target, string? contentControlId)
    {
        if (contentControlId is null) return null;
        if (contentControlId.Length == 0) return ControlPlace.Directly;
        bool? after = contentControlId.StartsWith("after ", StringComparison.Ordinal) ? true
            : contentControlId.StartsWith("before ", StringComparison.Ordinal) ? false : null;
        var unid = contentControlId[(contentControlId.LastIndexOfAny(new[] { ':', ' ' }) + 1)..];
        int index = target.Resolve(_doc!)?.Descendants(W.sdt).ToList()
            .FindIndex(c => (string?)c.Attribute(PtOpenXml.Unid) == unid) ?? -1;
        return index >= 0 ? new ControlPlace(index, after) : after is null ? null : ControlPlace.Directly;
    }

    /// <summary>The part of a paragraph's text an inline control in it holds; both ends the same, at its place in the
    /// text, when it holds none.</summary>
    private static (int Start, int End) TextRangeOf(RunTextMap.Map map, XElement control)
    {
        int start = -1, end = 0, before = 0;
        foreach (var segment in map.Segments)
        {
            if (segment.Run.Ancestors().Any(a => ReferenceEquals(a, control)))
            {
                if (start < 0) start = segment.StartOffsetInBlock;
                end = segment.EndOffsetInBlock;
            }
            else if (start < 0 && segment.Run.IsBefore(control)) before = segment.EndOffsetInBlock;
        }
        return start < 0 ? (before, before) : (start, end);
    }

    /// <summary>The inline controls of a paragraph with the text each holds, the outer ones first. Those in a text box
    /// anchored in it belong to other paragraphs, and one in a tracked deletion is gone: text put in it would go with it.</summary>
    private static List<(XElement Control, int Start, int End)> InlineControlsOf(XElement paragraph, RunTextMap.Map map) =>
        paragraph.DescendantsTrimmed(e => e.Name == W.txbxContent || IsRemovedText(e)).Where(e => e.Name == W.sdt)
            .Select(c => (Control: c, Range: TextRangeOf(map, c))).Select(c => (c.Control, c.Range.Start, c.Range.End)).ToList();

    private static bool StartsInControlAndLeaves(XElement paragraph, CharSpan span) =>
        span.Length > 0 && InlineControlsOf(paragraph, RunTextMap.Build(paragraph))
            .Any(c => c.Start < span.Start && span.Start < c.End && c.End < span.Start + span.Length);

    /// <summary>A shown placeholder is one thing: an edit that reaches into it takes all of it, and text put in it replaces
    /// it. One around the paragraph is the paragraph's whole text.</summary>
    private static (IReadOnlyList<CharSpan>, ControlPlace?) OverWholePlaceholders(XElement paragraph, IReadOnlyList<CharSpan> spans,
        string replace, ControlPlace? place)
    {
        static bool Prompts(XElement control) => ContentControlMarks.ShowsPlaceholder(control.Element(W.sdtPr));
        var map = RunTextMap.Build(paragraph);
        var prompts = InlineControlsOf(paragraph, map).Where(c => c.Start < c.End && Prompts(c.Control)).ToList();
        if (map.FlatText.Length > 0 && paragraph.Ancestors(W.sdt).Any(Prompts)) prompts = new() { (paragraph, 0, map.FlatText.Length) };
        // (a span out of range is refused as it is)
        if (prompts.Count == 0 || spans.Any(s => s.Start < 0 || s.Length < 0 || s.Length > map.FlatText.Length - s.Start)) return (spans, place);

        var all = paragraph.Descendants(W.sdt).ToList();
        var widened = new List<CharSpan>();
        foreach (var span in spans.OrderBy(s => s.Start))
        {
            int start = span.Start, end = span.Start + span.Length;
            foreach (var (control, from, to) in prompts)
            {
                bool reaches = span.Length > 0 ? start < to && from < end
                    : replace.Length > 0 && from <= start && start <= to && (ReferenceEquals(control, paragraph) || (from < start && start < to)
                        || (place is { Index: >= 0, After: null } named && ReferenceEquals(all.ElementAtOrDefault(named.Index), control)));
                if (reaches) (start, end) = (Math.Min(start, from), Math.Max(end, to));
            }
            if (span.Length == 0 && end > start) place = null;
            if (widened.Count > 0 && widened[^1] is var last && start < last.Start + last.Length)
                widened[^1] = new CharSpan(last.Start, Math.Max(end, last.Start + last.Length) - last.Start);
            else widened.Add(new CharSpan(start, end - start));
        }
        return (widened, place);
    }

    /// <summary>The zero-length form of a span replacement: into the control <paramref name="place"/> names, or beside it, or
    /// without one into the innermost control the offset is strictly inside of, else directly in the paragraph. A caller that
    /// names no place in a session that does not maintain controls gets what it always did.</summary>
    private EditResult InsertTextAtPlace(AnchorTarget target, XElement paragraph, RunTextMap.Map map, int offset, string replace,
        DeletedTextSide? side, ControlPlace? place)
    {
        if (place is null && !_settings.MaintainContentControls)
            return InsertTextAtBoundary(target, paragraph, map, offset, replace, side);
        var controls = InlineControlsOf(paragraph, map);
        if (place is { After: { } past } beside)
        {
            var (next, from, to) = controls.FirstOrDefault(c => offset == (past ? c.End : c.Start)
                && ReferenceEquals(c.Control, paragraph.Descendants(W.sdt).ElementAtOrDefault(beside.Index)));
            if (next is not null)
            {
                var holder = next.Ancestors().First(a => a.Name == W.sdtContent || ReferenceEquals(a, paragraph));
                bool inControl = !ReferenceEquals(holder, paragraph);
                return InsertTextAtBoundary(target, holder, inControl ? RunTextMap.Build(holder) : map,
                    offset - (inControl ? controls.First(c => ReferenceEquals(c.Control, holder.Parent)).Start : 0), replace, side,
                    directly: true, beside: (next, past));
            }
            place = ControlPlace.Directly;
        }
        var (control, start, _) = place is { Index: >= 0 } named
            ? controls.FirstOrDefault(c => c.Start <= offset && offset <= c.End
                && ReferenceEquals(c.Control, paragraph.Descendants(W.sdt).ElementAtOrDefault(named.Index)))
            : controls.LastOrDefault(c => c.Start < offset && offset < c.End);
        return control?.Element(W.sdtContent) is { } content
            ? InsertTextAtBoundary(target, content, RunTextMap.Build(content), offset - start, replace, side, directly: place is not null)
            : InsertTextAtBoundary(target, paragraph, map, offset, replace, side, directly: place == ControlPlace.Directly);
    }

    /// <summary>The controls a deletion takes with their text, the inner ones first: those it reaches past at both ends, and
    /// with <paramref name="takesExact"/> those it covers, or where it covers none the one around nothing but this paragraph.
    /// One it only empties stays. None in a session that does not maintain controls.</summary>
    private List<XElement> CoveredControls(XElement paragraph, RunTextMap.Map map, IReadOnlyList<CharSpan> spans, bool takesExact)
    {
        if (!_settings.MaintainContentControls) return new();
        var covered = InlineControlsOf(paragraph, map)
            .Where(c => spans.Any(s => (s.Start < c.Start && c.End < s.Start + s.Length)
                || (takesExact && c.Start < c.End && s.Start <= c.Start && c.End <= s.Start + s.Length)))
            .Select(c => c.Control).Reverse().ToList();
        if (takesExact && covered.Count == 0 && spans.Any(s => s.Start == 0 && s.Length == map.FlatText.Length)
            && paragraph.Parent is { } content && content.Name == W.sdtContent
            && content.Elements().All(e => ReferenceEquals(e, paragraph) || IsInlineMarker(e) || IsRevisionRangeMarker(e)))
            covered.Add(content.Parent!);
        return covered;
    }

    /// <summary>Remove a control whose text an edit has just deleted. What else it holds, such as a picture or a bookmark's
    /// end, stays in its place. With tracking on the control is marked as deleted around its struck text.</summary>
    private void RemoveEmptiedControl(XElement control, RevisionStamp? tracked)
    {
        if (control.Element(W.sdtContent) is not { } content || IsStruck(control)) return;
        if (tracked is { } stamp && content.Elements().Any(e => !IsContentless(e)))
        {
            var (before, after) = StructuredRevisionOps.AddCrossBoundaryMarkers(content, W.customXmlDelRangeStart,
                W.customXmlDelRangeEnd, name => CreateRevisionEnvelope(name, stamp));
            control.AddBeforeSelf(before);
            control.AddAfterSelf(after);
            return;
        }
        foreach (var kept in content.Elements().Where(e => IsInlineMarker(e) || !IsContentless(e)).ToList())
        {
            kept.Remove();
            control.AddBeforeSelf(kept);
        }
        control.Remove();
    }

    /// <summary>Replace what <paramref name="control"/> shows by <paramref name="text"/>, as one run in the formatting the
    /// control gives its text, in <paramref name="font"/> where one is named; no text leaves it empty. With
    /// <paramref name="tracked"/> the old text is struck and the new one inserted, but for a placeholder, which is no text of
    /// the document and goes without a mark.</summary>
    private void ReplaceShownText(XElement control, string text, string? font, RevisionStamp? tracked)
    {
        var props = control.Element(W.sdtPr)!;
        var host = ControlKeeper.HostOf(control.Element(W.sdtContent)!);
        var old = ControlKeeper.Replaceable(host);
        bool prompt = IsSet(props.Element(W.showingPlcHdr));
        var payload = new List<XElement>();
        if (text.Length > 0)
        {
            var format = OwnFormat(props);
            if (font is not null)
            {
                var fonts = (format ??= new XElement(W.rPr)).Element(W.rFonts);
                if (fonts is null) WordprocessingMLUtil.InsertRPrChildInOrder(format, fonts = new XElement(W.rFonts));
                foreach (var name in new[] { W.ascii, W.hAnsi, W.eastAsia, W.cs }) fonts.SetAttributeValue(name, font);
            }
            payload.Add(new XElement(W.r, format, TextContent(text, W.t)));
        }
        props.Elements(W.showingPlcHdr).Remove();
        if (tracked is not { } stamp)
        {
            ReplaceInlineNodes(host, old, payload, tracked: false, default);
            return;
        }
        if (prompt)
        {
            if (payload.Count > 0) payload = new() { CreateRevisionEnvelope(W.ins, stamp, payload.ToArray<object>()) };
            ReplaceInlineNodes(host, old, payload, tracked: false, stamp);
            return;
        }
        bool check = props.Element(ContentControlW14 + "checkbox") is not null;
        if (check && TurnedBack(old, text)) return;
        ReplaceInlineNodes(host, old, payload, tracked: true, stamp);
        // (a check box shows its new mark before the struck one)
        if (check && host.Elements(W.del).FirstOrDefault() is { } struck && host.Elements(W.ins).LastOrDefault() is { } added
            && struck.IsBefore(added))
        {
            added.Remove();
            struck.AddBeforeSelf(added);
        }
    }

    /// <summary>A check box turned back to what it was before the same author turned it, with changes tracked: the mark put in
    /// then goes, the one struck then stands again, and no change is left.</summary>
    private bool TurnedBack(List<XElement> shown, string text)
    {
        bool Own(XElement e, XName name) =>
            e.Name == name && IsOwnRevisionAuthor((string?)e.Attribute(W.author), _revisionAuthor ?? "docxodus");
        if (shown.Count != 2 || shown.FirstOrDefault(e => Own(e, W.ins)) is not { } added
            || shown.FirstOrDefault(e => Own(e, W.del)) is not { } struck
            || string.Concat(struck.Descendants(W.delText).Select(t => t.Value)) != text) return false;
        added.Remove();
        foreach (var deleted in struck.Descendants(W.delText).ToList()) deleted.Name = W.t;
        struck.ReplaceWith(struck.Nodes());
        return true;
    }

    // ─── Stored values ────────────────────────────────────────────────────

    private const string CorePropertiesStore = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}";
    private const string ExtendedPropertiesStore = "{6668398D-A668-4E3E-A5EB-62B293D839F1}";

    /// <summary>How each part that stores bound values was before upkeep first wrote it, by URI. An undo step from
    /// before that write does not hold the part (<see cref="DocumentSnapshot.Stores"/>); this is what it had then.</summary>
    private readonly Dictionary<string, PartSnapshot> _storesBeforeWrite = new(StringComparer.Ordinal);

    private readonly Dictionary<(string? Path, string? Prefixes), StoredValuePath?> _storedValuePaths = new();

    /// <summary>The parts a binding can name, each with its store id: the custom XML parts and the two parts of document
    /// properties.</summary>
    private IEnumerable<(OpenXmlPart Part, string? Id)> StoreParts()
    {
        var main = _doc?.MainDocumentPart;
        if (main is null) yield break;
        foreach (var part in main.CustomXmlParts)
            yield return (part, part.CustomXmlPropertiesPart?.GetXDocument().Root?.Attributes()
                .FirstOrDefault(a => a.Name.LocalName == "itemID")?.Value);
        if (_doc!.CoreFilePropertiesPart is { } core) yield return (core, CorePropertiesStore);
        if (_doc.ExtendedFilePropertiesPart is { } extended) yield return (extended, ExtendedPropertiesStore);
    }

    /// <summary>The written stores as they are now, for a snapshot; null while none is written.</summary>
    private IReadOnlyDictionary<string, PartSnapshot>? CaptureStores() => _storesBeforeWrite.Count == 0 ? null
        : StoreParts().Where(s => _storesBeforeWrite.ContainsKey(s.Part.Uri.ToString()))
            .ToDictionary(s => s.Part.Uri.ToString(), s => PartSnapshotCache.Take(s.Part), StringComparer.Ordinal);

    /// <summary>Give each written store what it held when <paramref name="snapshot"/> was taken.</summary>
    private void RestoreStores(DocumentSnapshot snapshot)
    {
        if (_storesBeforeWrite.Count == 0) return;
        foreach (var (part, _) in StoreParts().ToList())
        {
            var uri = part.Uri.ToString();
            if (!_storesBeforeWrite.TryGetValue(uri, out var held)) continue;
            if (snapshot.Stores is { } stores && stores.TryGetValue(uri, out var then)) held = then;
            // (no operation writes these parts' streams on saving, as it does the document's: the stream is the part)
            if (!ReferenceEquals(PartSnapshotCache.Take(part), held)) held.MaterializeInto(part, flushToStream: true);
        }
    }

    /// <summary>One operation's upkeep: it settles each touched control once, and writes each stored value once.</summary>
    private sealed class ControlKeeper
    {
        private readonly DocxSession _session;
        private readonly bool _refuses;
        private readonly bool _tracked;
        private readonly HashSet<XObject> _written = new(ReferenceEqualityComparer.Instance);
        private readonly HashSet<XElement> _shown = new(ReferenceEqualityComparer.Instance);
        private List<(OpenXmlPart Part, string? Id)>? _stores;
        private RevisionStamp? _stamp;

        internal ControlKeeper(DocxSession session, bool refuses)
        {
            _session = session;
            _refuses = refuses;
            _tracked = session._trackedChanges == TrackedChangeMode.RenderInline;
        }

        private RevisionStamp Stamp => _stamp ??= _session.NewRevisionStamp();

        internal void Settle(XElement control, ControlFacts before)
        {
            // (one unwrapped with a control around it is no control any more, one that already shows what another touched
            // control stored is in order, and one deleted with tracking on keeps its stored value until the deletion is
            // accepted)
            if (control.Document is null || control.Element(W.sdtPr) is not { } props || control.Element(W.sdtContent) is not { } content
                || _shown.Contains(control) || IsStruck(control)) return;
            var type = ClassifyContentControl(props);
            if (type is not (ContentControlType.PlainText or ContentControlType.RichText or ContentControlType.Date
                or ContentControlType.DropDownList or ContentControlType.ComboBox or ContentControlType.Checkbox)) return;

            // A control around paragraphs that lost them all is deleted with them.
            if (!IsInlineControl(control) && !content.Elements().Any(e => !IsRevisionRangeMarker(e) && !IsInlineMarker(e)))
            {
                if (_refuses) RefuseDeletingLocked(before);
                var parent = control.Parent!;
                control.Remove();
                // (a cell ends with a paragraph, and a story of its own holds one: without it the file does not open)
                var last = parent.Elements().LastOrDefault(e => e.Name == W.p || e.Name == W.tbl || e.Name == W.sdt)?.Name;
                if ((last is null && StoriesOfBlocks.Contains(parent.Name)) || (last == W.tbl && parent.Name == W.tc))
                    parent.Add(new XElement(W.p));
                return;
            }

            var now = ReadControl(control);
            bool stateSet = now.State != before.State || ReferenceEquals(control, _session._controlBeingSet);
            if (type == ContentControlType.Checkbox)
            {
                if (now.Text != before.Text && !stateSet)
                {
                    // (the other mark came back, as when a tracked turn of the box is rejected: the state follows it)
                    if (CheckShown(props, now.Text) is { } on)
                    {
                        TextFor(props, type, on ? "true" : "false");
                        stateSet = true;
                    }
                    else if (_refuses)
                        throw new ContentControlRefusalException(EditErrorCode.ContentControlWrongType,
                            "a check box takes no text; set it checked or unchecked");
                }
            }
            else if (before.ShowsPlaceholder && (now.Text != before.Text || !now.ShowsPlaceholder)) ReplacePlaceholder(control, props, content, before);
            else if (!before.ShowsPlaceholder && (now.Text != before.Text || before.HoldsStruck) && IsEmptied(content))
                ShowPlaceholder(control, props, content);

            bool shows = IsSet(props.Element(W.showingPlcHdr));
            var text = shows ? string.Empty : AcceptedText(content);
            bool retyped = text != (before.ShowsPlaceholder ? string.Empty : before.Text);
            if (retyped && text.Length > 0 && !stateSet)
            {
                if (type == ContentControlType.Date) SetDateOfText(props.Element(W.date)!, text);
                if (type == ContentControlType.DropDownList && _refuses && ItemShown(props, text) is null)
                    throw new ContentControlRefusalException(EditErrorCode.ContentControlWrongType,
                        "a drop-down list takes only one of its items");
            }

            if (retyped && text.Length > 0 && IsSet(props.Element(ContentControlW + "temporary")))
            {
                // This control was there only until it held something.
                Changed(control);
                control.ReplaceWith(content.Nodes());
                return;
            }
            if (retyped || stateSet || now.Markup != before.Markup) Store(control, props, content, type, text);
        }

        private static readonly HashSet<XName> StoriesOfBlocks = new()
        {
            W.tc, W.hdr, W.ftr, W.txbxContent, W.footnote, W.endnote, W.comment,
        };

        // ─── Placeholders ─────────────────────────────────────────────────

        /// <summary>An edit reached the shown placeholder. What it put there replaces the placeholder, all of it, and
        /// takes the formatting the control gives its text; an edit that put nothing there leaves the placeholder.</summary>
        private void ReplacePlaceholder(XElement control, XElement props, XElement content, ControlFacts before)
        {
            // A placeholder is no text of the document: its removal is never a tracked change.
            foreach (var removed in content.DescendantsTrimmed(e => e.Name == W.txbxContent || IsRemovedText(e)).Where(IsRemovedText).ToList())
                removed.Remove();
            if (IsEmptied(content))
            {
                ShowPlaceholder(control, props, content);
                return;
            }

            // Text put into the middle of it left it standing around the text.
            if (HostOf(content) is { } host && (ReferenceEquals(host, content) || content.Descendants(W.p).Take(2).Count() == 1))
            {
                var text = RunTextMap.Build(host).FlatText;
                int head = 0, tail = 0, prompt = before.Text.Length;
                while (head < prompt && head < text.Length && text[head] == before.Text[head]) head++;
                while (tail < prompt - head && tail < text.Length - head && text[^(tail + 1)] == before.Text[^(tail + 1)]) tail++;
                if (prompt > 0 && head + tail == prompt && text.Length > prompt)
                {
                    Cut(host, text.Length - tail, tail);
                    Cut(host, 0, head);
                }
            }
            if (before.NativeId is { } id) _session._replacedPlaceholders[id] = PromptOf(before);
            props.Element(W.showingPlcHdr)?.Remove();
            var formats = (before.PromptFormats ?? string.Empty).Split('\n');
            foreach (var run in OwnRuns(content).ToList())
            {
                if (IsContentless(run) && OwnRuns(content).Skip(1).Any()) { run.Remove(); continue; }
                if (!formats.Contains(FormatOf(run)) && !WearsPlaceholderStyle(run)) continue;
                run.Element(W.rPr)?.Remove();
                if (OwnFormat(props) is { } own) run.AddFirst(own);
            }
            Changed(control);
        }

        private static bool WearsPlaceholderStyle(XElement run) =>
            (string?)run.Element(W.rPr)?.Element(W.rStyle)?.Attribute(W.val) == "PlaceholderText";

        /// <summary>The placeholder <paramref name="before"/> describes, as one run formatted as its first was.</summary>
        private static List<XElement> PromptOf(ControlFacts before)
        {
            var first = (before.PromptFormats ?? string.Empty).Split('\n')[0];
            return new() { new XElement(W.r, first.Length == 0 ? null : XElement.Parse(first), TextContent(before.Text, W.t)) };
        }

        private static XElement Clean(XElement element)
        {
            var copy = new XElement(element);
            foreach (var e in copy.DescendantsAndSelf()) e.Attribute(PtOpenXml.Unid)?.Remove();
            return copy;
        }

        /// <summary>Remove <paramref name="length"/> characters of <paramref name="host"/>'s text at
        /// <paramref name="start"/>.</summary>
        private static void Cut(XElement host, int start, int length)
        {
            foreach (var (segment, offset, count) in Enumerable.Reverse(RunTextMap.ResolveRange(RunTextMap.Build(host), start, length)))
                ReplaceRunTextRange(segment.Run, offset, count, string.Empty);
        }

        /// <summary>Whether nothing is left in a control: no text, struck or not, and nothing else that shows, in one
        /// paragraph at most.</summary>
        private static bool IsEmptied(XElement content)
        {
            int paragraphs = 0;
            foreach (var e in content.DescendantsTrimmed(e => e.Name == W.rPr || e.Name == W.pPr || e.Name == W.tcPr || e.Name == W.trPr))
            {
                if (e.Name == W.p) { if (++paragraphs > 1) return false; }
                else if (e.Name == W.t || e.Name == W.delText) { if (e.Value.Length > 0) return false; }
                else if (!(e.Name == W.r || e.Name == W.rPr || e.Name == W.pPr || e.Name == W.tcPr || e.Name == W.trPr
                    || e.Name == W.tc || e.Name == W.tr || e.Name == W.hyperlink || e.Name == W.ins || e.Name == W.del
                    || e.Name == W.lastRenderedPageBreak || IsInlineMarker(e))) return false;
            }
            return true;
        }

        /// <summary>The element a control's runs are in: its content in a line of text, else its first paragraph, made when
        /// it has none.</summary>
        internal static XElement HostOf(XElement content)
        {
            if (IsInlineControl(content.Parent!)) return content;
            var paragraph = content.DescendantsTrimmed(e => e.Name == W.sdt || e.Name == W.txbxContent).FirstOrDefault(e => e.Name == W.p);
            if (paragraph is null) content.Add(paragraph = new XElement(W.p));
            return paragraph;
        }

        internal static List<XElement> Replaceable(XElement host) =>
            host.Elements().Where(e => e.Name != W.pPr && !IsInlineMarker(e) && !IsRevisionRangeMarker(e)).ToList();

        private void ShowPlaceholder(XElement control, XElement props, XElement content)
        {
            var host = HostOf(content);
            var old = Replaceable(host);
            var runs = PlaceholderRuns(props);
            foreach (var run in runs) UnidHelper.AssignToSelfAndDescendants(run);
            if (old.Count > 0) old[0].AddBeforeSelf(runs);
            else host.Add(runs);
            foreach (var node in old) node.Remove();

            props.Elements(W.showingPlcHdr).Remove();
            var flag = new XElement(W.showingPlcHdr);
            if (props.Elements().LastOrDefault(e => BeforeShowingPlaceholder.Contains(e.Name)) is { } last) last.AddAfterSelf(flag);
            else props.AddFirst(flag);
            Changed(control);
        }

        private static readonly HashSet<XName> BeforeShowingPlaceholder = new()
        {
            W.rPr, W.alias, W.tag, W.id, ContentControlW + "lock", ContentControlW + "placeholder", ContentControlW + "temporary",
        };

        /// <summary>The runs a control shows while it is empty: the first paragraph of the building block it names in the
        /// document's glossary, else the placeholder it showed earlier in the session, else five spaces in the control's own
        /// formatting, which is what the desktop word processor shows for a control that names none.</summary>
        private List<XElement> PlaceholderRuns(XElement props)
        {
            var glossary = _session._doc!.MainDocumentPart?.GlossaryDocumentPart;
            if ((string?)props.Element(ContentControlW + "placeholder")?.Element(W.docPart)?.Attribute(W.val) is { } name
                && glossary?.GetXDocument().Root?.Element(W.docParts)?.Elements(W.docPart).FirstOrDefault(p =>
                    (string?)p.Element(W.docPartPr)?.Element(W.name)?.Attribute(W.val) == name)
                    ?.Element(W.docPartBody)?.Descendants(W.p).FirstOrDefault() is { } paragraph)
            {
                var runs = OwnRuns(paragraph).Where(r => RunText(r).Length > 0).Select(Clean).ToList();
                if (runs.Count > 0)
                {
                    BringStyles(runs, glossary);
                    return runs;
                }
            }
            if ((string?)props.Element(W.id)?.Attribute(W.val) is { } id && _session._replacedPlaceholders.TryGetValue(id, out var earlier))
                return earlier.Select(Clean).ToList();
            return new() { new XElement(W.r, OwnFormat(props), TextContent("     ", W.t)) };
        }

        /// <summary>Give the document the character styles <paramref name="runs"/> name that only its glossary has.</summary>
        private void BringStyles(List<XElement> runs, GlossaryDocumentPart glossary)
        {
            var main = _session._doc!.MainDocumentPart!;
            foreach (var id in runs.Select(r => (string?)r.Element(W.rPr)?.Element(W.rStyle)?.Attribute(W.val)).OfType<string>().Distinct())
            {
                bool Defines(XElement s) => (string?)s.Attribute(W.styleId) == id;
                if (main.StyleDefinitionsPart?.GetXDocument().Root?.Elements(W.style).Any(Defines) == true
                    || glossary.StyleDefinitionsPart?.GetXDocument().Root?.Elements(W.style).FirstOrDefault(Defines) is not { } style)
                    continue;
                var styles = StyleFactory.EnsureStylesPart(main);
                styles.GetXDocument().Root!.Add(new XElement(style));
                styles.PutXDocument();
            }
        }

        // ─── Dates, lists and check boxes ─────────────────────────────────

        private static void SetDateOfText(XElement date, string text) =>
            date.SetAttributeValue(W.fullDate, ContentControlDateText.Read(text, date) is { } day ? FullDate(day) : null);

        private static string FullDate(DateTime day) => day.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + "T00:00:00Z";

        private static string? TextOfItem(XElement item) =>
            (string?)item.Attribute(W.displayText) ?? (string?)item.Attribute(ContentControlW + "value");

        private static XElement? ItemShown(XElement props, string text) =>
            ListOf(props)?.Elements(W.listItem).FirstOrDefault(item => TextOfItem(item) == text);

        // ─── Stored values ────────────────────────────────────────────────

        /// <summary>Write what a bound control holds to the value it is bound to, and show it in every other control bound
        /// to that value. Of several the edit touched the first decides.</summary>
        private void Store(XElement control, XElement props, XElement content, ContentControlType type, string text)
        {
            if (FindDataBinding(props) is not { } binding) return;
            bool formatted = binding.Name == ContentControlW15 + "dataBinding";
            var value = ValueOf(props, content, type, text, formatted);
            if (value is null || PathOf(binding) is null)
            {
                // A value this session cannot write would win over the text when the document is next opened. Without the
                // binding the text stays.
                FindDataBindings(props).ToList().ForEach(b => b.Remove());
                return;
            }
            // A binding that names no value is no binding for the desktop word processor either.
            if (Bound(binding, create: value.Length > 0) is not { } bound || !_written.Add(bound.Node)) return;
            if (ListOf(props) is { } list) list.SetAttributeValue(W.lastValue, value);
            Write(bound.Part, bound.Node, value);
            foreach (var owner in OwnedPartRelationships.StoryParts(_session._doc!))
                foreach (var other in owner.Part.GetXDocument().Descendants(W.sdt).ToList())
                    if (!ReferenceEquals(other, control) && other.Document is not null
                        && FindDataBinding(other.Element(W.sdtPr)) is { } its && (its.Name == binding.Name)
                        && Bound(its, create: false) is { } same && ReferenceEquals(same.Node, bound.Node))
                        Show(other, value, formatted ? content : null);
        }

        private StoredValuePath? PathOf(XElement binding)
        {
            var key = ((string?)binding.Attribute(W.xpath), (string?)binding.Attribute(W.prefixMappings));
            if (!_session._storedValuePaths.TryGetValue(key, out var path))
                _session._storedValuePaths[key] = path = StoredValuePath.Read(key.Item1, key.Item2);
            return path;
        }

        /// <summary>The value <paramref name="binding"/> names. The store it names decides; one it names that the document
        /// does not have is looked for in every custom XML part. An element that holds others is no value. With
        /// <paramref name="create"/> a document property that was never set gets its element.</summary>
        private (OpenXmlPart Part, XObject Node)? Bound(XElement binding, bool create)
        {
            if (PathOf(binding) is not { } path) return null;
            _stores ??= _session.StoreParts().ToList();
            var id = (string?)binding.Attribute(W.storeItemID);
            var named = _stores.Where(s => s.Id is not null && string.Equals(s.Id, id, StringComparison.OrdinalIgnoreCase)).ToList();
            foreach (var (part, partId) in named.Count > 0 ? named : _stores)
            {
                var document = part.GetXDocument();
                if (path.Find(document) is { } node) return node is XElement { HasElements: true } ? null : (part, node);
                if (create && partId is CorePropertiesStore or ExtendedPropertiesStore && named.Count > 0
                    && path.Missing(document) is { } missing)
                {
                    Remember(part);
                    var added = new XElement(missing.Name);
                    missing.Parent.Add(added);
                    return (part, added);
                }
            }
            return null;
        }

        private void Remember(OpenXmlPart part) =>
            _session._storesBeforeWrite.TryAdd(part.Uri.ToString(), PartSnapshotCache.Take(part));

        private static readonly XName XsiNil = XName.Get("nil", "http://www.w3.org/2001/XMLSchema-instance");

        private void Write(OpenXmlPart part, XObject node, string value)
        {
            if (node switch { XAttribute a => a.Value, XElement e => e.Value, XText t => t.Value, _ => null } == value) return;
            Remember(part);
            switch (node)
            {
                case XAttribute attribute:
                    attribute.Value = value;
                    break;
                case XElement element:
                    element.Attribute(XsiNil)?.Remove();
                    element.Value = value;
                    break;
                case XText text:
                    text.Value = value;
                    break;
            }
            // (saving does not write this part: only the document's own parts)
            part.PutXDocument();
        }

        /// <summary>What a control holds, as its store keeps it; null when it cannot be stored.</summary>
        private static string? ValueOf(XElement props, XElement content, ContentControlType type, string text, bool formatted)
        {
            if (formatted) return type != ContentControlType.RichText ? null : text.Length == 0 ? string.Empty : StoredContent(content);
            switch (type)
            {
                case ContentControlType.Checkbox:
                    return IsChecked(props)
                        ? "true" : "false";
                case ContentControlType.Date when text.Length > 0:
                    var date = props.Element(W.date)!;
                    var kept = (string?)date.Element(W.storeMappedDataAs)?.Attribute(W.val);
                    return kept == "text" || ContentControlDateText.DayOf((string?)date.Attribute(W.fullDate)) is not { } day ? text
                        : day.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + (kept == "date" ? string.Empty : "T00:00:00");
                case ContentControlType.DropDownList or ContentControlType.ComboBox:
                    return (string?)ItemShown(props, text)?.Attribute(ContentControlW + "value") ?? text;
                default:
                    return text;
            }
        }

        /// <summary>Show <paramref name="value"/>, newly stored by another control, in <paramref name="control"/>: as one
        /// run in the control's own formatting, or its placeholder for an empty value.</summary>
        /// <param name="source">The content that was stored, for controls that store it formatted.</param>
        private void Show(XElement control, string value, XElement? source)
        {
            if (control.Element(W.sdtPr) is not { } props || control.Element(W.sdtContent) is not { } content || IsStruck(control)) return;
            var type = ClassifyContentControl(props);
            if (type is ContentControlType.Picture or ContentControlType.RepeatingSection or ContentControlType.RepeatingSectionItem
                or ContentControlType.Unsupported) return;
            _shown.Add(control);
            bool shows = IsSet(props.Element(W.showingPlcHdr));
            var (text, font) = TextFor(props, type, value);
            // (one whose whole text is struck shows nothing, and no placeholder)
            if (source is not null && value.Length > 0 ? !shows && MarkupOf(content, ownOnly: false) == MarkupOf(source, ownOnly: false)
                : (shows ? string.Empty : AcceptedText(content)) == text && (shows || text.Length > 0 || !IsEmptied(content))) return;

            List<XElement> payload = new();
            if (source is not null)
            {
                // (a control in a line cannot hold paragraphs, nor one around paragraphs only runs)
                if (IsInlineControl(control) != IsInlineControl(source.Parent!)) return;
                if (value.Length > 0 && !IsInlineControl(control))
                {
                    content.ReplaceNodes(source.Elements().Where(e => !IsInlineMarker(e) && !IsRevisionRangeMarker(e)).Select(Clean));
                    props.Elements(W.showingPlcHdr).Remove();
                    Finish();
                    return;
                }
                if (value.Length > 0) payload = Replaceable(source).Select(Clean).ToList();
            }
            if (source is null) _session.ReplaceShownText(control, text, font, _tracked ? Stamp : null);
            else
            {
                var host = HostOf(content);
                _session.ReplaceInlineNodes(host, Replaceable(host), payload, tracked: false, Stamp);
                props.Elements(W.showingPlcHdr).Remove();
            }
            if (IsEmptied(content)) ShowPlaceholder(control, props, content);
            Finish();

            void Finish()
            {
                UnidHelper.AssignToSelfAndDescendants(content);
                Changed(control);
            }
        }

        /// <summary>The state of a check box whose mark <paramref name="text"/> is; null for text that is neither.</summary>
        private static bool? CheckShown(XElement props, string text)
        {
            var box = props.Element(ContentControlW14 + "checkbox")!;
            string Mark(string state, int otherwise) => char.ConvertFromUtf32(TryParseHexScalar(
                (string?)box.Element(ContentControlW14 + state)?.Attribute(ContentControlW14 + "val"), out int scalar) ? scalar : otherwise);
            return text == Mark("checkedState", 0x2612) ? true : text == Mark("uncheckedState", 0x2610) ? false : null;
        }

        /// <summary>What a control of <paramref name="type"/> shows for a stored value, with the date, item or check it
        /// stands for set in its properties; a font when the control names one for it.</summary>
        private static (string Text, string? Font) TextFor(XElement props, ContentControlType type, string value)
        {
            switch (type)
            {
                case ContentControlType.Checkbox:
                    var box = props.Element(ContentControlW14 + "checkbox")!;
                    bool on = value is "true" or "1";
                    var state = box.Element(ContentControlW14 + "checked");
                    if (state is null) box.AddFirst(state = new XElement(ContentControlW14 + "checked"));
                    state.SetAttributeValue(ContentControlW14 + "val", on ? "1" : "0");
                    var look = box.Element(ContentControlW14 + (on ? "checkedState" : "uncheckedState"));
                    return (char.ConvertFromUtf32(TryParseHexScalar((string?)look?.Attribute(ContentControlW14 + "val"), out int scalar)
                        ? scalar : on ? 0x2612 : 0x2610), (string?)look?.Attribute(ContentControlW14 + "font") ?? "MS Gothic");
                case ContentControlType.Date when value.Length > 0:
                    var date = props.Element(W.date)!;
                    var day = ContentControlDateText.DayOf(value) ?? ContentControlDateText.Read(value, date);
                    date.SetAttributeValue(W.fullDate, day is { } d ? FullDate(d) : null);
                    return (day is { } shown ? ContentControlDateText.Format(shown, date) : value, null);
                case ContentControlType.DropDownList or ContentControlType.ComboBox:
                    ListOf(props)!.SetAttributeValue(W.lastValue, value);
                    // (no value is the placeholder's, whatever item has none)
                    return value.Length == 0 ? (value, null) : (ListOf(props)!.Elements(W.listItem).FirstOrDefault(i => (string?)i.Attribute(ContentControlW + "value") == value) is { } item
                        ? TextOfItem(item)! : value, null);
                case ContentControlType.PlainText when !IsOn(props.Element(W.text)!.Attribute(W.multiLine)):
                    // A control of one line shows stored lines run together.
                    return (value.Replace("\r", string.Empty).Replace("\n", string.Empty), null);
                default:
                    return (value.Replace("\r", string.Empty), null);
            }
        }

        private static bool IsOn(XAttribute? toggle) => toggle is not null && WordprocessingMLUtil.OnOffValue(toggle.Value) == true;

        /// <summary>The formatted content of a control as its store keeps it: a package written as one XML text, with the
        /// content as the document in it. Null for content that needs other parts of this document, as a picture or a link
        /// does.</summary>
        private static string? StoredContent(XElement content)
        {
            XNamespace pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
            XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
            const string office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            if (content.Descendants().Attributes().Any(a => a.Name.NamespaceName == office)) return null;
            var blocks = IsInlineControl(content.Parent!)
                ? new[] { new XElement(W.p, content.Elements().Where(e => !IsInlineMarker(e)).Select(Clean)) }
                : content.Elements().Where(e => !IsInlineMarker(e)).Select(Clean).ToArray();
            var package = new XElement(pkg + "package", new XAttribute(XNamespace.Xmlns + "pkg", pkg.NamespaceName),
                new XElement(pkg + "part", new XAttribute(pkg + "name", "/_rels/.rels"),
                    new XAttribute(pkg + "contentType", "application/vnd.openxmlformats-package.relationships+xml"),
                    new XElement(pkg + "xmlData", new XElement(rel + "Relationships",
                        new XElement(rel + "Relationship", new XAttribute("Id", "rId1"),
                            new XAttribute("Type", office + "/officeDocument"), new XAttribute("Target", "word/document.xml"))))),
                new XElement(pkg + "part", new XAttribute(pkg + "name", "/word/document.xml"),
                    new XAttribute(pkg + "contentType",
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"),
                    new XElement(pkg + "xmlData", new XElement(W.document,
                        new XAttribute(XNamespace.Xmlns + "w", ContentControlW.NamespaceName), new XElement(W.body, blocks)))));
            return "<?xml version=\"1.0\" standalone=\"yes\"?><?mso-application progid=\"Word.Document\"?>"
                + package.ToXmlString(SaveOptions.DisableFormatting);
        }

        /// <summary>Name the paragraphs <paramref name="control"/> is in, or that are in it, as changed by upkeep.</summary>
        private void Changed(XElement control)
        {
            if (_session._settledParagraphs is not { } settled || control.Document is null) return;
            var owner = OwnedPartRelationships.FindOwner(_session._doc!, control);
            if (owner is not { } story) return;
            foreach (var paragraph in IsInlineControl(control)
                ? control.Ancestors(W.p).Take(1) : control.Descendants(W.p))
                settled.Add((paragraph, story.PartUri));
        }
    }
}
