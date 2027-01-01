// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Docxodus.Internal;

namespace Docxodus;

public sealed partial class DocxSession
{
    // ─── Table of authorities: TA marks and the TOA table ─────────────────────
    //
    // Word's References > Mark Citation writes a TA field right after the cited text: the first citation of an
    // authority TA \l "long" \s "short" \c n, a later one TA \s "short". The field has no result. A TOA field
    // lists one category's authorities: an entry per long citation, sorted, with the pages of every TA that
    // names it (its own \l, or its \s), "passim" from five pages with \p. Word's own output is the model here,
    // read off documents Word built (2026-12-22): a "toa heading" paragraph that holds the field's begin and
    // the category's name (\h), then one "table of authorities" paragraph per entry (the long citation in the
    // formatting its TA code has, unless \f; a tab, or \e; the pages joined by ", ", or \l), the field's end
    // in a paragraph of its own; no entries: "No table of authorities entries found." in bold. "All" is a
    // field per category, each beginning where the one before ends.

    private const string NoToaEntries = "No table of authorities entries found.";

    /// <summary>
    /// Mark a <b>citation</b> as Word's Mark Citation does: a <c>TA</c> field (<c>TA \l "long" \s "short" \c n</c>)
    /// right after the text <paramref name="range"/> selects, for a table of authorities to list. The long citation
    /// is <see cref="CitationOptions.LongCitation"/>, or the marked text itself with its bold, italic, underline and
    /// small capitals, which the table keeps (Word's Keep original formatting). One undo step.
    /// </summary>
    /// <remarks>The range lies in one paragraph; a collapsed one marks at the caret and needs a long citation.
    /// Trailing spaces of the selection are left before the mark (a double-clicked word takes its space).</remarks>
    public EditResult MarkCitation(DocumentRange range, CitationOptions options)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        if (CheckCitationOptions(options, range.StartAnchorId, requireLong: false) is { } invalid) return invalid;
        if (range.StartAnchorId != range.EndAnchorId)
            return EditResult.Fail(EditErrorCode.AnchorWrongKind, "a citation is marked in one paragraph", range.StartAnchorId);
        var target = FindAnchor(range.StartAnchorId);
        if (target is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, $"anchor not found: {range.StartAnchorId}", range.StartAnchorId);
        if (target.Anchor.Kind is not ("p" or "h" or "li") || target.Resolve(_doc!) is not { } paragraph)
            return EditResult.Fail(EditErrorCode.AnchorWrongKind,
                $"MarkCitation requires a paragraph/heading/list-item anchor; got kind={target.Anchor.Kind}", range.StartAnchorId);
        var text = ParagraphText(paragraph);
        if (range.StartOffset < 0 || range.EndOffset < range.StartOffset || range.EndOffset > text.Length)
            return EditResult.Fail(EditErrorCode.OffsetOutOfRange,
                $"range [{range.StartOffset}, {range.EndOffset}) out of [0, {text.Length}]", range.StartAnchorId);

        var selected = text[range.StartOffset..range.EndOffset];
        int at = range.StartOffset + selected.TrimEnd().Length;
        var pieces = LongCitationPieces(options, paragraph, range.StartOffset, range.EndOffset);
        if (pieces.Count == 0)
            return EditResult.Fail(EditErrorCode.InvalidReferenceField, "the long citation is empty: select the citation or give it", range.StartAnchorId);
        if (HasUnsupportedInlineInsertionBoundary(paragraph, at))
            return EditResult.Fail(EditErrorCode.UnsupportedInlineBoundary,
                "the citation ends inside a revision or unsupported inline container", range.StartAnchorId);

        _history.RecordPreOp(TakeSnapshot());
        try
        {
            InsertCitationMark(paragraph, at, CitationFieldRuns(pieces, Clean(options.ShortCitation), (int)options.Category));
            InvalidateProjectionCache();
            return new EditResult { Success = true, Modified = new[] { target.Anchor }, Patch = PatchFor(target) };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, range.StartAnchorId);
        }
    }

    /// <summary>
    /// Word's Mark All: every citation of the authority not yet marked, in the body and the notes, is marked: each
    /// place its long or its short citation stands (whole words, as written), outside generated tables and field
    /// results. A later one is <c>TA \s "short"</c>; the first is marked in full when the document has no
    /// <c>TA \l</c> for the authority yet. The long citation is <see cref="CitationOptions.LongCitation"/> (or
    /// <see cref="CitationOptions.LongCitationRuns"/>), else the one already marked for the short citation, whose
    /// category also stands. One undo step; none when nothing was left to mark.
    /// </summary>
    /// <remarks>Unlike Word's, a short citation inside its own long citation is not marked a second time.</remarks>
    public EditResult MarkAllCitations(CitationOptions options)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        if (CheckCitationOptions(options, "", requireLong: false) is { } invalid) return invalid;
        var shortCitation = Clean(options.ShortCitation);
        var marks = CollectCitationMarks();
        var known = marks.FirstOrDefault(m => m.Long is not null && m.Short == shortCitation);
        IReadOnlyList<(string Text, XElement? Format)>? pieces = options.LongCitationRuns is { Count: > 0 } || options.LongCitation is not null
            ? LongCitationPieces(options, null, 0, 0) : known?.LongPieces;
        if (pieces is not { Count: > 0 })
            return EditResult.Fail(EditErrorCode.InvalidReferenceField,
                $"no long citation is marked for \"{shortCitation}\": give one");
        var longCitation = string.Concat(pieces.Select(p => p.Text));
        int category = known?.Category ?? (int)options.Category;
        bool needsLong = known is null;

        // The places, in document order (the body, then the notes): the long citation's first, then the short
        // citation's outside them.
        var places = new List<(XElement Paragraph, int End, bool IsLong, int Start)>();
        var generated = GeneratedTableParagraphs();
        foreach (var paragraph in CitationStories().SelectMany(StoryParagraphs).Where(p => !generated.Contains(p)))
        {
            var text = ParagraphText(paragraph);
            var taken = new List<(int Start, int End)>();
            var found = new List<(int Start, int End, bool IsLong)>();
            foreach (var (needle, isLong) in new[] { (longCitation, true), (shortCitation, false) })
                foreach (var start in WholeWordMatches(text, needle))
                {
                    int end = start + needle.Length;
                    if (taken.Any(t => start < t.End && end > t.Start)) continue;
                    taken.Add((start, end));
                    found.Add((start, end, isLong));
                }
            if (found.Count == 0) continue;
            var marked = CitationOffsets(paragraph);
            var results = FieldResultSpans(paragraph);
            foreach (var (start, end, isLong) in found.OrderBy(f => f.Start))
            {
                if (marked.Contains(end) || results.Any(r => start >= r.Start && start < r.End)
                    || HasUnsupportedInlineInsertionBoundary(paragraph, end)) continue;
                places.Add((paragraph, end, isLong, start));
            }
        }
        if (places.Count == 0) return new EditResult { Success = true };

        _history.RecordPreOp(TakeSnapshot());
        try
        {
            var modified = new List<XElement>();
            // (from the end of each paragraph back, so the earlier places keep their offsets)
            foreach (var place in places.Select((p, i) => (Place: p, Index: i))
                         .GroupBy(p => p.Place.Paragraph).SelectMany(g => g.OrderByDescending(p => p.Place.End)))
            {
                var (paragraph, end, isLong, start) = place.Place;
                bool full = needsLong && place.Index == 0;
                var runs = full
                    ? CitationFieldRuns(options.LongCitationRuns is { Count: > 0 } || options.LongCitation is not null || !isLong
                        ? pieces : SelectionPieces(paragraph, start, end), shortCitation, category)
                    : CitationFieldRuns(null, shortCitation, category);
                InsertCitationMark(paragraph, end, runs);
                if (!modified.Contains(paragraph)) modified.Add(paragraph);
            }
            InvalidateProjectionCache();
            var anchors = modified.Select(p => AnchorForElement(p)).OfType<Anchor>().ToArray();
            return new EditResult
            {
                Success = true,
                Modified = anchors,
                Patch = anchors.Select(a => FindAnchor(a.Id)).FirstOrDefault(t => t is not null) is { } touched ? PatchFor(touched) : null,
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex);
        }
    }

    /// <summary>The authorities the document has marked (body and notes), by short citation: the long citation the
    /// table lists (null for a short citation no <c>TA \l</c> names, which Word leaves out of the table), its
    /// category, how many <c>TA</c> fields mark it, and the paragraph of the first. Sorted as a table sorts.</summary>
    public IReadOnlyList<CitationInfo> ListCitations()
    {
        var marks = CollectCitationMarks();
        var owners = OwnersByShort(marks);
        var infos = new List<CitationInfo>();
        foreach (var group in marks.GroupBy(m => m.Short ?? m.Long ?? ""))
        {
            var owner = owners.GetValueOrDefault(group.Key) ?? group.FirstOrDefault(m => m.Long is not null);
            infos.Add(new CitationInfo(group.Key, owner?.Long, (AuthorityCategory)(owner?.Category ?? 1), group.Count(),
                AnchorForElement(group.First().Field.Paragraph)?.Id));
        }
        return infos.OrderBy(i => i.ShortCitation, AuthorityOrder.Instance).ToList();
    }

    /// <summary>Every citation mark (<c>TA</c> field) of the body and the notes, in the order their pages run (a
    /// footnote's where its reference is, the endnotes' last): where it is, what it names, and its authority's long
    /// citation and category.</summary>
    public IReadOnlyList<CitationMarkInfo> ListCitationMarks()
    {
        var marks = CollectCitationMarks();
        var owners = OwnersByShort(marks);
        return marks.Select(m =>
        {
            var owner = m.Long is not null ? m : m.Short is { } s ? owners.GetValueOrDefault(s) : null;
            return new CitationMarkInfo(AnchorForElement(m.Field.Paragraph)?.Id, m.Offset, m.Short ?? m.Long,
                owner?.Long, (AuthorityCategory)(owner?.Category ?? m.Category), m.Long is not null);
        }).ToList();
    }

    /// <summary>
    /// Take out the citation marks in <paramref name="range"/>: each <c>TA</c> field after its text (a mark right at
    /// the range's end is in it, one at its start only when the range is a caret). A mark that gave its authority's
    /// long citation passes it to the authority's next mark, so the table keeps the authority while a mark names it.
    /// One undo step; none when the range has no mark. Refused while changes are tracked.
    /// </summary>
    public EditResult RemoveCitationMarks(DocumentRange range)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        if (_trackedChanges == TrackedChangeMode.RenderInline) return TrackedStructureUnsupported("RemoveCitationMarks", range.StartAnchorId);
        var start = FindAnchor(range.StartAnchorId)?.Resolve(_doc!);
        var end = FindAnchor(range.EndAnchorId)?.Resolve(_doc!);
        if (start is null || end is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, "range endpoint not found", start is null ? range.StartAnchorId : range.EndAnchorId);
        var first = start.Name == W.p ? start : start.Descendants(W.p).FirstOrDefault();
        var last = end.Name == W.p ? end : end.Descendants(W.p).LastOrDefault();
        if (first is null || last is null || first.Document != last.Document)
            return EditResult.Fail(EditErrorCode.AnchorWrongKind, "the range is not in one story", range.StartAnchorId);
        bool caret = ReferenceEquals(first, last) && range.StartOffset == range.EndOffset;
        bool Inside(CitationMark m)
        {
            var p = m.Field.Paragraph;
            if (p.Document != first.Document) return false;
            bool afterStart = ReferenceEquals(p, first) ? (caret ? m.Offset >= range.StartOffset : m.Offset > range.StartOffset)
                : XNode.DocumentOrderComparer.Compare(p, first) > 0;
            bool beforeEnd = ReferenceEquals(p, last) ? m.Offset <= range.EndOffset : XNode.DocumentOrderComparer.Compare(p, last) < 0;
            return afterStart && beforeEnd;
        }
        return RemoveMarks(Inside, range.StartAnchorId);
    }

    /// <summary>Take out every mark of the authority <paramref name="shortCitation"/> names: its table entry goes.
    /// One undo step; none when nothing names it. Refused while changes are tracked.</summary>
    public EditResult RemoveCitation(string shortCitation)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        if (_trackedChanges == TrackedChangeMode.RenderInline) return TrackedStructureUnsupported("RemoveCitation", "");
        var name = Clean(shortCitation);
        if (name.Length == 0) return EditResult.Fail(EditErrorCode.InvalidReferenceField, "a short citation is needed");
        return RemoveMarks(m => (m.Short ?? m.Long) == name, "");
    }

    private EditResult RemoveMarks(Func<CitationMark, bool> which, string anchorId)
    {
        var marks = CollectCitationMarks();
        var going = marks.Where(which).ToList();
        if (going.Count == 0) return new EditResult { Success = true };
        _history.RecordPreOp(TakeSnapshot());
        try
        {
            var modified = new List<XElement>();
            foreach (var mark in going)
            {
                var paragraph = mark.Field.Paragraph;
                var container = mark.Field.Begin.Parent;
                if (!mark.Field.Complex) mark.Field.Begin.Remove();
                else RemoveFieldMarkers(mark.Field);
                // (an insertion the mark was all of goes with it)
                if (container is not null && container.Name == W.ins && !container.HasElements) container.Remove();
                if (!modified.Contains(paragraph)) modified.Add(paragraph);
            }
            // An authority whose long citation went with a mark, still named by others: the next of them gives it.
            foreach (var gone in going.Where(m => m.Long is not null && m.Short is not null).GroupBy(m => m.Short!).Select(g => g.First()))
            {
                var left = CollectCitationMarks().Where(m => m.Short == gone.Short).ToList();
                if (left.Count == 0 || left.Any(m => m.Long is not null)) continue;
                var heir = left[0].Field;
                var heirParagraph = heir.Paragraph;
                var runs = CitationFieldRuns(gone.LongPieces ?? new[] { (gone.Long!, (XElement?)null) }, gone.Short!, gone.Category);
                foreach (var run in runs) UnidHelper.AssignToSelfAndDescendants(run);
                heir.Begin.AddBeforeSelf(runs);
                if (!heir.Complex) heir.Begin.Remove();
                else RemoveFieldMarkers(heir);
                if (!modified.Contains(heirParagraph)) modified.Add(heirParagraph);
            }
            InvalidateProjectionCache();
            var anchors = modified.Select(p => AnchorForElement(p)).OfType<Anchor>().ToArray();
            return new EditResult
            {
                Success = true,
                Modified = anchors,
                Patch = anchors.Select(a => FindAnchor(a.Id)).FirstOrDefault(t => t is not null) is { } touched ? PatchFor(touched) : null,
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, anchorId);
        }
    }

    // ─── Marks as found ─────────────────────────────────────────────────────

    /// <summary>A <c>TA</c> field: its long citation (in pieces with the formatting its code gives them), short
    /// citation and category (<c>\c</c>, else 1); <see cref="Order"/> places it among all marks as the pages run
    /// (a note's by its reference); <see cref="Offset"/> is its paragraph's text before it; <see cref="Reference"/>, a
    /// footnote's mark's, the note's reference (the page the note is on).</summary>
    private sealed record CitationMark(FoundField Field, string? Long, IReadOnlyList<(string Text, XElement? Format)>? LongPieces,
        string? Short, int Category, int Order, int Offset, XElement? Reference);

    /// <summary>The stories citations are marked in: the body, then the footnotes and endnotes.</summary>
    private IEnumerable<XElement> CitationStories()
    {
        var main = _doc!.MainDocumentPart!;
        if (main.GetXDocument().Root?.Element(W.body) is { } body) yield return body;
        foreach (var notes in new[] { main.FootnotesPart?.GetXDocument().Root, main.EndnotesPart?.GetXDocument().Root })
            if (notes is not null)
                foreach (var note in notes.Elements().Where(n => (string?)n.Attribute(W.type) is null or "normal"))
                    yield return note;
    }

    /// <summary>Every <c>TA</c> field of the body and the notes, in the order their pages run: the body's in order,
    /// a footnote's where its reference is, the endnotes' after all of them. Marks inside a generated table are
    /// left out (an update takes them away).</summary>
    private List<CitationMark> CollectCitationMarks()
    {
        var main = _doc!.MainDocumentPart!;
        var body = main.GetXDocument().Root?.Element(W.body);
        var marks = new List<CitationMark>();
        if (body is null) return marks;
        var generated = GeneratedTableParagraphs();

        List<FoundField> MarksIn(XElement root) =>
            ScanFields(root).Where(f => f.Kind == "TA" && !generated.Contains(f.Paragraph)).ToList();
        var notes = new Dictionary<(XName, string), List<FoundField>>();
        foreach (var (part, reference) in new[] { (main.FootnotesPart?.GetXDocument().Root, W.footnoteReference),
                     (main.EndnotesPart?.GetXDocument().Root, W.endnoteReference) })
            if (part is not null)
                foreach (var note in part.Elements().Where(n => (string?)n.Attribute(W.type) is null or "normal"))
                    if ((string?)note.Attribute(W.id) is { } id) notes[(reference, id)] = MarksIn(note);

        var ordered = new List<FoundField>();
        var endnotes = new List<FoundField>();
        var references = new Dictionary<FoundField, XElement>();
        var bodyMarks = MarksIn(body).ToDictionary(f => f.Begin);
        foreach (var e in body.Descendants())
        {
            if (bodyMarks.TryGetValue(e, out var mark)) ordered.Add(mark);
            else if ((e.Name == W.footnoteReference || e.Name == W.endnoteReference) && (string?)e.Attribute(W.id) is { } id
                     && !e.Ancestors().Any(a => a.Name == W.del || a.Name == W.moveFrom)
                     && notes.Remove((e.Name, id), out var inNote))
            {
                if (e.Name == W.endnoteReference) { endnotes.AddRange(inNote); continue; }
                ordered.AddRange(inNote);
                foreach (var noted in inNote) references[noted] = e;
            }
        }
        ordered.AddRange(endnotes);

        foreach (var field in ordered)
        {
            var words = FieldWords(field.Instr);
            string? longCitation = null, shortCitation = null;
            int category = 1;
            IReadOnlyList<(string, XElement?)>? pieces = null;
            for (int i = 1; i < words.Count; i++)
            {
                if (!words[i].IsSwitch) continue;
                var argument = i + 1 < words.Count && !words[i + 1].IsSwitch ? words[i + 1] : null;
                switch (words[i].Text.ToLowerInvariant())
                {
                    case "\\l" when argument is not null:
                        longCitation = Clean(argument.Text);
                        pieces = CodePieces(field, argument);
                        break;
                    case "\\s" when argument is not null: shortCitation = Clean(argument.Text); break;
                    case "\\c" when argument is not null && int.TryParse(argument.Text, NumberStyles.None, CultureInfo.InvariantCulture, out var c)
                                    && c is >= 1 and <= ReferenceFieldOps.MaxAuthorityCategory:
                        category = c;
                        break;
                }
                if (argument is not null) i++;
            }
            if (longCitation is { Length: 0 }) longCitation = null;
            if (shortCitation is { Length: 0 }) shortCitation = null;
            if (longCitation is null && shortCitation is null) continue;
            marks.Add(new CitationMark(field, longCitation, pieces, shortCitation, category, marks.Count,
                TextOffsetOf(field.Paragraph, field.Begin), references.GetValueOrDefault(field)));
        }
        return marks;
    }

    /// <summary>For each short citation, the first mark that names its long citation: a later <c>TA \s</c> belongs
    /// to that authority (and its category).</summary>
    private static Dictionary<string, CitationMark> OwnersByShort(List<CitationMark> marks)
    {
        var owners = new Dictionary<string, CitationMark>(StringComparer.Ordinal);
        foreach (var mark in marks)
            if (mark is { Long: not null, Short: { } shortCitation }) owners.TryAdd(shortCitation, mark);
        return owners;
    }

    /// <summary>The paragraphs of the generated tables (contents, figures, authorities): no citation is marked or
    /// found there.</summary>
    private HashSet<XElement> GeneratedTableParagraphs()
    {
        var paragraphs = new HashSet<XElement>();
        if (_doc!.MainDocumentPart!.GetXDocument().Root?.Element(W.body) is not { } body) return paragraphs;
        foreach (var field in ScanFields(body).Where(f => f.Kind is "TOC" or "TOA"))
            foreach (var p in field.Complex ? field.Paragraphs() : new[] { field.Paragraph }) paragraphs.Add(p);
        return paragraphs;
    }

    /// <summary>The long citation's pieces with the formatting its code's runs give them (a quote written <c>\"</c>
    /// is one character, in the quote's run); plain when the code is not plain runs side by side.</summary>
    private static IReadOnlyList<(string Text, XElement? Format)> CodePieces(FoundField field, FieldWord argument)
    {
        var plain = new List<(string, XElement?)> { (Clean(argument.Text), null) };
        if (!field.Complex) return plain;
        var runs = new List<XElement>();
        foreach (var sibling in field.Begin.ElementsAfterSelf())
        {
            if (ReferenceEquals(sibling, field.Separate) || ReferenceEquals(sibling, field.End)) break;
            if (sibling.Name != W.r || sibling.Element(W.fldChar) is not null) return plain;
            runs.Add(sibling);
        }
        var owner = new List<XElement>();
        var code = new StringBuilder();
        foreach (var run in runs)
            foreach (var instr in run.Elements(W.instrText))
            {
                code.Append(instr.Value);
                owner.AddRange(Enumerable.Repeat(run, instr.Value.Length));
            }
        if (code.ToString() != field.Instr) return plain;

        var pieces = new List<(string Text, XElement? Format)>();
        for (int i = 0; i < argument.Text.Length; i++)
        {
            var format = ToggleFormat(owner[argument.Source[i]].Element(W.rPr));
            var c = argument.Text[i] is '\t' or '\n' or '\r' ? ' ' : argument.Text[i];
            if (pieces.Count > 0 && SameFormat(pieces[^1].Format, format)) pieces[^1] = (pieces[^1].Text + c, pieces[^1].Format);
            else pieces.Add((c.ToString(), format));
        }
        return TrimPieces(pieces);
    }

    // ─── Field words ─────────────────────────────────────────────────────────

    /// <summary>A word of a field instruction: a switch, or an argument (quotes taken off, <c>\"</c> read as a quote).
    /// <see cref="Source"/> gives each character's index in the instruction.</summary>
    private sealed record FieldWord(string Text, bool Quoted, int[] Source)
    {
        public bool IsSwitch => !Quoted && Text.Length > 1 && Text[0] == '\\';
    }

    private static List<FieldWord> FieldWords(string instr)
    {
        var words = new List<FieldWord>();
        int i = 0;
        while (i < instr.Length)
        {
            if (char.IsWhiteSpace(instr[i])) { i++; continue; }
            var text = new StringBuilder();
            var source = new List<int>();
            bool quoted = instr[i] == '"';
            if (quoted)
            {
                for (i++; i < instr.Length && instr[i] != '"'; i++)
                {
                    if (instr[i] == '\\' && i + 1 < instr.Length && instr[i + 1] == '"') i++;
                    text.Append(instr[i]);
                    source.Add(i);
                }
                i++;
            }
            else
                for (; i < instr.Length && !char.IsWhiteSpace(instr[i]); i++)
                {
                    text.Append(instr[i]);
                    source.Add(i);
                }
            words.Add(new FieldWord(text.ToString(), quoted, source.ToArray()));
        }
        return words;
    }

    // ─── Writing marks ──────────────────────────────────────────────────────

    private EditResult? CheckCitationOptions(CitationOptions options, string anchorId, bool requireLong)
    {
        if (options is null || Clean(options.ShortCitation).Length == 0)
            return EditResult.Fail(EditErrorCode.InvalidReferenceField, "a citation needs its short citation", anchorId);
        if ((int)options.Category is < 1 or > ReferenceFieldOps.MaxAuthorityCategory)
            return EditResult.Fail(EditErrorCode.InvalidReferenceField, $"a citation's category is 1 to 16; got {(int)options.Category}", anchorId);
        if (requireLong && options.LongCitation is null && options.LongCitationRuns is not { Count: > 0 })
            return EditResult.Fail(EditErrorCode.InvalidReferenceField, "a long citation is needed", anchorId);
        foreach (var text in new[] { options.ShortCitation, options.LongCitation ?? "" }
                     .Concat(options.LongCitationRuns?.Select(r => r?.Text ?? "") ?? Enumerable.Empty<string>()))
            if (XmlText.ValidatePayload(text, anchorId) is { } error) return EditResult.Fail(error);
        return null;
    }

    /// <summary>The long citation to write: the caller's pieces, the caller's text (with the marked text's formatting
    /// when it is that text), else the marked text with its formatting.</summary>
    private List<(string Text, XElement? Format)> LongCitationPieces(CitationOptions options, XElement? paragraph, int start, int end)
    {
        if (options.LongCitationRuns is { Count: > 0 } runs)
            return TrimPieces(runs.Where(r => r is not null && r.Text.Length > 0)
                .Select(r => (Clean(r.Text, trim: false), RunFormat(r))).ToList());
        var selection = paragraph is null || end <= start ? new List<(string Text, XElement? Format)>() : SelectionPieces(paragraph, start, end);
        if (options.LongCitation is { } given)
        {
            var text = Clean(given);
            return text.Length == 0 ? new List<(string, XElement?)>()
                : text == string.Concat(selection.Select(p => p.Text)) ? selection : new List<(string, XElement?)> { (text, null) };
        }
        return selection;
    }

    /// <summary>The marked text, in pieces with the bold, italic, underline and capitals it shows (its styles'
    /// included), spaces at its ends left out.</summary>
    private List<(string Text, XElement? Format)> SelectionPieces(XElement paragraph, int start, int end)
    {
        var pieces = new List<(string Text, XElement? Format)>();
        int consumed = 0;
        foreach (var run in InlineRuns(paragraph))
        {
            var text = RunText(run);
            int from = Math.Max(start, consumed), to = Math.Min(end, consumed + text.Length);
            if (from < to)
            {
                var format = ToggleFormat(FormattingAssembler.ResolveEffectiveRunProperties(_doc!, run));
                var slice = Regex.Replace(text[(from - consumed)..(to - consumed)], @"[\t\n\r]", " ");
                if (pieces.Count > 0 && SameFormat(pieces[^1].Format, format)) pieces[^1] = (pieces[^1].Text + slice, pieces[^1].Format);
                else pieces.Add((slice, format));
            }
            consumed += text.Length;
            if (consumed >= end) break;
        }
        return TrimPieces(pieces);
    }

    private static List<(string Text, XElement? Format)> TrimPieces(List<(string Text, XElement? Format)> pieces)
    {
        while (pieces.Count > 0 && pieces[0].Text.TrimStart().Length == 0) pieces.RemoveAt(0);
        while (pieces.Count > 0 && pieces[^1].Text.TrimEnd().Length == 0) pieces.RemoveAt(pieces.Count - 1);
        if (pieces.Count == 0) return pieces;
        pieces[0] = (pieces[0].Text.TrimStart(), pieces[0].Format);
        pieces[^1] = (pieces[^1].Text.TrimEnd(), pieces[^1].Format);
        return pieces;
    }

    /// <summary>The <c>TA</c> field's runs: begin, its code (the long citation's pieces in their formatting, the rest
    /// plain), end. A <c>TA</c> field has no result. Null <paramref name="longPieces"/>: <c>TA \s "short"</c>.</summary>
    private static List<XElement> CitationFieldRuns(IReadOnlyList<(string Text, XElement? Format)>? longPieces, string shortCitation, int category)
    {
        static XElement Code(string text, XElement? format) => new(W.r, format is null ? null : new XElement(format),
            new XElement(W.instrText, new XAttribute(XNamespace.Xml + "space", "preserve"), text));
        var runs = new List<XElement> { new(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, "begin"))) };
        if (longPieces is null)
            runs.Add(Code(" " + ReferenceFieldOps.TaInstruction(null, shortCitation, category) + " ", null));
        else
        {
            runs.Add(Code(" TA \\l \"", null));
            foreach (var (text, format) in longPieces)
                runs.Add(Code(text.Replace("\"", "\\\"", StringComparison.Ordinal), format));
            runs.Add(Code("\" \\s " + ReferenceFieldOps.QuoteArgument(shortCitation) + " \\c "
                + category.ToString(CultureInfo.InvariantCulture) + " ", null));
        }
        runs.Add(new XElement(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, "end"))));
        return runs;
    }

    /// <summary>Put a mark's runs at <paramref name="offset"/> of the paragraph (a tracked insertion while changes
    /// are tracked), after any field whose result ends there.</summary>
    private void InsertCitationMark(XElement paragraph, int offset, List<XElement> runs)
    {
        SplitRunsAtOffset(paragraph, offset, NextRevisionId);
        SplitInlineContainersAtOffset(paragraph, offset, NextRevisionId);
        var insertion = new List<XElement>();
        if (_trackedChanges == TrackedChangeMode.RenderInline)
            insertion.Add(CreateRevisionEnvelope(W.ins, NewDistinctRevisionStamp(), runs.ToArray()));
        else insertion.AddRange(runs);
        foreach (var node in insertion) UnidHelper.AssignToSelfAndDescendants(node);
        InsertInlineAtOffset(paragraph, offset, insertion[0]);
        for (int i = 1; i < insertion.Count; i++) insertion[i - 1].AddAfterSelf(insertion[i]);
        CloseFieldsEndingHere(paragraph, insertion[0], insertion[^1]);
    }

    /// <summary>The offsets of the paragraph's text right before a <c>TA</c> field: a citation that ends at one is
    /// marked.</summary>
    private static HashSet<int> CitationOffsets(XElement paragraph)
    {
        var offsets = new HashSet<int>();
        foreach (var field in ScanFields(paragraph).Where(f => f.Kind == "TA"))
            offsets.Add(TextOffsetOf(paragraph, field.Begin));
        return offsets;
    }

    /// <summary>The spans of the paragraph's text that are a field's result (a hyperlink's aside): a citation there
    /// would go when the field is updated.</summary>
    private static List<(int Start, int End)> FieldResultSpans(XElement paragraph)
    {
        var spans = new List<(int, int)>();
        foreach (var field in ScanFields(paragraph).Where(f => f.Kind != "HYPERLINK"))
        {
            if (!field.Complex) { int at = TextOffsetOf(paragraph, field.Begin); spans.Add((at, at + VisibleText(field.Begin).Length)); }
            else if (field.Separate is not null && field.End is not null && field.End.Ancestors(W.p).FirstOrDefault() == paragraph)
                spans.Add((TextOffsetOf(paragraph, field.Separate), TextOffsetOf(paragraph, field.End)));
        }
        return spans;
    }

    /// <summary>The paragraph text before <paramref name="element"/> (a run, or a container of runs).</summary>
    private static int TextOffsetOf(XElement paragraph, XElement element)
    {
        int consumed = 0;
        var firstRun = element.Name == W.r ? element : element.Descendants(W.r).FirstOrDefault();
        foreach (var run in InlineRuns(paragraph))
        {
            if (ReferenceEquals(run, firstRun) || run.IsAfter(element)) break;
            consumed += RunText(run).Length;
        }
        return consumed;
    }

    /// <summary>Where <paramref name="needle"/> stands in <paramref name="text"/> as whole words (no letter or digit
    /// joined to either end), as written.</summary>
    private static IEnumerable<int> WholeWordMatches(string text, string needle)
    {
        if (needle.Length == 0) yield break;
        for (int at = text.IndexOf(needle, StringComparison.Ordinal); at >= 0;
             at = text.IndexOf(needle, at + 1, StringComparison.Ordinal))
        {
            bool joinedBefore = at > 0 && char.IsLetterOrDigit(text[at - 1]) && char.IsLetterOrDigit(needle[0]);
            int end = at + needle.Length;
            bool joinedAfter = end < text.Length && char.IsLetterOrDigit(text[end]) && char.IsLetterOrDigit(needle[^1]);
            if (!joinedBefore && !joinedAfter) yield return at;
        }
    }

    // ─── Formatting a citation keeps ───────────────────────────────────────

    private static readonly XName[] CitationToggles = { W.b, W.i, W.u, W.smallCaps, W.caps, W.strike };

    /// <summary>The bold, italic, underline, capitals and strikethrough a run's properties turn on, as run properties
    /// of their own; null for none.</summary>
    private static XElement? ToggleFormat(XElement? rPr)
    {
        if (rPr is null) return null;
        var on = new XElement(W.rPr);
        foreach (var name in CitationToggles)
        {
            if (rPr.Element(name) is not { } toggle) continue;
            var value = (string?)toggle.Attribute(W.val);
            if (name == W.u) { if (value != "none") on.Add(new XElement(W.u, new XAttribute(W.val, value ?? "single"))); }
            else if (WordprocessingMLUtil.OnOffValue(value) != false) on.Add(new XElement(name));
        }
        return on.HasElements ? on : null;
    }

    private static XElement? RunFormat(CitationRun run)
    {
        var on = new XElement(W.rPr,
            run.Bold ? new XElement(W.b) : null,
            run.Italic ? new XElement(W.i) : null,
            run.Underline ? new XElement(W.u, new XAttribute(W.val, "single")) : null,
            run.SmallCaps ? new XElement(W.smallCaps) : null);
        return on.HasElements ? on : null;
    }

    private static string FormatKey(XElement? format) =>
        format is null ? "" : string.Join(",", format.Elements().Select(e => e.Name.LocalName + (string?)e.Attribute(W.val)));

    private static bool SameFormat(XElement? a, XElement? b) => FormatKey(a) == FormatKey(b);

    /// <summary>A citation's text as a table shows it: each space, tab or line break run one space, none at the ends
    /// (<paramref name="trim"/>).</summary>
    private static string Clean(string? text, bool trim = true)
    {
        var cleaned = Regex.Replace(text ?? "", @"\s+", " ");
        return trim ? cleaned.Trim() : cleaned;
    }

    // ─── The table: UpdateFields ───────────────────────────────────────────

    /// <summary>What a <c>TOA</c> instruction asks for; null for a switch that selects other entries or lays them out
    /// otherwise (<c>\b</c> a bookmark's, <c>\s</c> and <c>\d</c> sequence numbers).</summary>
    private sealed record ToaSwitches(int Category, bool Heading, bool Passim, bool KeepFormatting, string EntrySeparator, string PageSeparator)
    {
        public static ToaSwitches? Parse(string instr)
        {
            var result = new ToaSwitches(0, false, false, true, "\t", ", ");
            var words = FieldWords(instr);
            for (int i = 1; i < words.Count; i++)
            {
                if (!words[i].IsSwitch) return null;
                var argument = i + 1 < words.Count && !words[i + 1].IsSwitch ? words[i + 1] : null;
                switch (words[i].Text.ToLowerInvariant())
                {
                    case "\\c" when argument is not null && int.TryParse(argument.Text, NumberStyles.None, CultureInfo.InvariantCulture, out var c)
                                    && c is >= 1 and <= ReferenceFieldOps.MaxAuthorityCategory:
                        result = result with { Category = c }; break;
                    case "\\h" when argument is null: result = result with { Heading = true }; break;
                    case "\\p" when argument is null: result = result with { Passim = true }; break;
                    case "\\f" when argument is null: result = result with { KeepFormatting = false }; break;
                    case "\\e" when argument is not null: result = result with { EntrySeparator = argument.Text }; break;
                    case "\\l" when argument is not null: result = result with { PageSeparator = argument.Text }; break;
                    case "\\g" when argument is not null: break; // (a page range's separator: no mark here makes a range)
                    case "\\*" when argument is not null && IsKeepFormat(argument.Text): break;
                    default: return null;
                }
                if (argument is not null) i++;
            }
            return result.Category == 0 ? null : result;
        }
    }

    /// <summary>One entry of a table: the authority's long citation (pieces as its first <c>TA \l</c> code gives
    /// them) and the pages of every mark that names it, in page order; null for a mark the layout gave no page.</summary>
    private sealed record ToaEntry(string Text, IReadOnlyList<(string Text, XElement? Format)> Pieces, List<string?> Pages);

    private void RebuildTablesOfAuthorities(XElement body, HashSet<XElement>? inRange, FieldUpdate update)
    {
        if (!ScanFields(body).Any(f => f.Kind == "TOA" && f.StartsIn(inRange))) return;
        var marks = CollectCitationMarks();
        var owners = OwnersByShort(marks);
        // (the anchors as the caller knows them: a category's table added below is new to it, so not "removed" when built)
        var anchors = BodyAnchors();
        var added = ArrangeAuthorityTables(body, inRange, marks, update, anchors);
        var tables = ScanFields(body).Where(f => f.Kind == "TOA" && (f.StartsIn(inRange) || added.Contains(f.Paragraph))).ToList();
        foreach (var toa in tables) RebuildTableOfAuthorities(body, toa, marks, owners, update, anchors);
    }

    /// <summary>
    /// A table of authorities of all categories (<see cref="AuthorityCategory.All"/>: a <c>TOA</c> field for each
    /// category marked, one after another) keeps a table for each category the document marks, as it would be
    /// inserted now: a category whose last citation was taken out loses its table (heading and all, rather than Word's
    /// "No table of authorities entries found." under the others), and a category marked for the first time gets one,
    /// in Word's order. Word's own update leaves the fields as they are; Word reads what this leaves as it reads
    /// what <see cref="InsertTableOfAuthorities"/> writes.
    /// <para>Only tables whose fields are whole paragraphs of their own, as this engine writes them (Word's dialog
    /// chains its tables, each ending in the next one's heading: those are left to update as Word updates them). A
    /// group of two or more such fields, their categories in Word's order, is a table of all categories; so is a document's only <c>TOA</c> field (an
    /// "All" table inserted before anything of a second category was marked). A category marked with no table
    /// anywhere goes into the first such table. One table always stays: with nothing marked, it shows Word's
    /// message.</para>
    /// Returns the paragraphs of the tables added (each a field still to build).
    /// </summary>
    private HashSet<XElement> ArrangeAuthorityTables(XElement body, HashSet<XElement>? inRange, List<CitationMark> marks,
        FieldUpdate update, Dictionary<string, Anchor> anchors)
    {
        var added = new HashSet<XElement>();
        var fields = ScanFields(body).Where(f => f.Kind == "TOA").ToList();
        if (fields.Count == 0) return added;
        var marked = marks.Where(m => m.Long is not null).Select(m => m.Category).ToHashSet();

        // The groups: fields that are whole paragraphs, unlocked and read, each beginning in the paragraph right after
        // the one before it ends in; a group's categories each one later than the one before, as an "All" table's are
        // (not, say, the same category's table twice, in two formats).
        var groups = new List<List<(FoundField Field, int Category, List<XElement> Paragraphs)>>();
        List<(FoundField Field, int Category, List<XElement> Paragraphs)>? group = null;
        foreach (var field in fields)
        {
            if (field.Locked || ToaSwitches.Parse(field.Instr) is not { } switches || WholeParagraphs(field) is not { } paragraphs)
            {
                group = null;
                continue;
            }
            if (group is null || !ReferenceEquals(group[^1].Paragraphs[^1].ElementsAfterSelf().FirstOrDefault(), paragraphs[0]))
                groups.Add(group = new List<(FoundField Field, int Category, List<XElement> Paragraphs)>());
            group.Add((field, switches.Category, paragraphs));
        }
        groups.RemoveAll(g => g.Zip(g.Skip(1)).Any(pair => pair.First.Category >= pair.Second.Category));
        bool InRange(List<(FoundField Field, int Category, List<XElement> Paragraphs)> g) => g.Any(t => t.Field.StartsIn(inRange));

        // A category marked that no table lists: into the first table of all categories.
        var receiving = groups.FirstOrDefault(g => g.Count >= 2) ?? (fields.Count == 1 ? groups.FirstOrDefault() : null);
        if (receiving is not null && InRange(receiving))
        {
            var listed = fields.Select(f => ToaSwitches.Parse(f.Instr)?.Category ?? 0).ToHashSet();
            foreach (var category in marked.Where(c => !listed.Contains(c)).OrderBy(c => c))
            {
                // (in Word's order: before the first table of a later category, else after the last; its switches
                // are its neighbour's)
                int at = receiving.FindIndex(t => t.Category > category);
                var neighbour = receiving[at >= 0 ? at : receiving.Count - 1];
                var paragraph = AuthorityFieldParagraph(neighbour.Paragraphs[0], WithCategory(neighbour.Field.Instr, category));
                update.Changing();
                if (at >= 0) neighbour.Paragraphs[0].AddBeforeSelf(paragraph);
                else neighbour.Paragraphs[^1].AddAfterSelf(paragraph);
                UnidHelper.AssignToSelfAndDescendants(paragraph);
                added.Add(paragraph);
                var field = ScanFields(paragraph).Single();
                receiving.Insert(at >= 0 ? at : receiving.Count, (field, category, new List<XElement> { paragraph }));
            }
        }

        // A category with nothing marked left: its table goes, unless it is the last one.
        foreach (var g in groups.Where(g => g.Count >= 2 && InRange(g)))
        {
            var empty = g.Where(t => !marked.Contains(t.Category)).ToList();
            if (empty.Count == g.Count) empty.RemoveAt(0);
            foreach (var (_, _, paragraphs) in empty)
            {
                update.Changing();
                foreach (var p in paragraphs)
                {
                    if (!added.Remove(p) && AnchorIn(anchors, p) is { } anchor) update.Removed.Add(anchor);
                    p.Remove();
                }
            }
        }
        if (update.Changed) InvalidateProjectionCache(controls: ControlUpkeep.SettleOnly);
        return added;
    }

    /// <summary>The paragraphs a <c>TOA</c> field fills, when it is written as this engine writes one (field characters,
    /// not Word's simple field for an empty table) and they hold nothing else: nothing before its begin, nothing after
    /// its end, no section's end in them. Null for any other (Word's chained tables share a paragraph).</summary>
    private static List<XElement>? WholeParagraphs(FoundField field)
    {
        if (RegionOf(field) is not { } region || region.Before.Count > 0 || region.After.Count > 0 || region.HoldsNoEntry
            || region.Last.Element(W.pPr)?.Element(W.sectPr) is not null) return null;
        return region.Paragraphs;
    }

    /// <summary>A <c>TOA</c> field's instruction for another category: its <c>\c</c> argument replaced.</summary>
    private static string WithCategory(string instr, int category) =>
        new Regex(@"\\[cC]\s+(""[^""]*""|\S+)").Replace(instr.Trim(),
            "\\c \"" + category.ToString(CultureInfo.InvariantCulture) + "\"", 1);

    /// <summary>A new table's paragraph, as <see cref="InsertTableOfAuthorities"/> writes one: the field, still to
    /// build (dirty), in a paragraph with <paramref name="like"/>'s style and tab stops.</summary>
    private static XElement AuthorityFieldParagraph(XElement like, string instruction)
    {
        var pPr = like.Element(W.pPr) is { } source
            ? new XElement(W.pPr, source.Elements().Where(e => e.Name != W.sectPr && e.Name != W.rPr && e.Name != W.pPrChange).Select(e => new XElement(e)),
                new XElement(W.rPr, new XElement(W.noProof)))
            : new XElement(W.pPr, new XElement(W.rPr, new XElement(W.noProof)));
        return new XElement(W.p, pPr,
            new XElement(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, "begin"), new XAttribute(W.dirty, "true"))),
            new XElement(W.r, new XElement(W.instrText, new XAttribute(XNamespace.Xml + "space", "preserve"), " " + instruction + " ")),
            new XElement(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, "separate"))),
            new XElement(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, "end"))));
    }

    private void RebuildTableOfAuthorities(XElement body, FoundField toa, List<CitationMark> marks,
        Dictionary<string, CitationMark> owners, FieldUpdate update, Dictionary<string, Anchor> anchors)
    {
        if (toa.Locked || ToaSwitches.Parse(toa.Instr) is not { } switches) return;

        // The entries: each long citation of the category, with the pages of the marks that name it.
        var entries = new Dictionary<string, ToaEntry>(StringComparer.Ordinal);
        foreach (var mark in marks)
        {
            var owner = mark.Long is not null ? mark : mark.Short is { } s ? owners.GetValueOrDefault(s) : null;
            if (owner?.Long is not { } longCitation || owner.Category != switches.Category) continue;
            if (!entries.TryGetValue(longCitation, out var entry))
                entries[longCitation] = entry = new ToaEntry(longCitation, owner.LongPieces ?? new[] { (longCitation, (XElement?)null) }, new List<string?>());
            entry.Pages.Add(PageOfMark(mark, update));
        }
        var sorted = entries.Values.OrderBy(e => e.Text, AuthorityOrder.Instance).ToList();
        bool pagesUnknown = sorted.Any(e => e.Pages.Any(p => p is null));

        var entryStyle = FindParagraphStyleByName("table of authorities") ?? ReferenceFieldOps.ToaEntryStyleId;
        var headingStyle = FindParagraphStyleByName("toa heading") ?? ReferenceFieldOps.ToaHeadingStyleId;
        var region = toa.Complex ? RegionOf(toa) : null;
        var tab = region?.First.Element(W.pPr)?.Element(W.tabs)?.Elements(W.tab).LastOrDefault(t => (string?)t.Attribute(W.val) is "right" or "end")
            ?? (StyleHasRightTab(entryStyle) ? null : PageNumberTab(toa.Paragraph));
        var built = BuildAuthorityTable(sorted, switches, entryStyle, headingStyle, tab);

        // A table that already shows this keeps its paragraphs.
        var shown = !toa.Complex ? new List<string> { "|" + Signature(toa.Begin.Elements(W.r)) }
            : region is null ? null
            : region.Paragraphs.Where(p => !region.HoldsNoEntry || !ReferenceEquals(p, region.Last))
                .Select(p => ParagraphSignature(p, region)).ToList();
        if (shown is null) return;
        var wanted = built.Select(p => ParagraphSignature(p, null)).ToList();
        if (shown.SequenceEqual(wanted))
        {
            if (pagesUnknown) return;
            if ((toa.Complex ? toa.Begin.Element(W.fldChar) : toa.Begin)?.Attribute(W.dirty) is { } dirty)
            {
                update.Changing();
                dirty.Remove();
            }
            update.MarkCurrent(toa.Begin);
            return;
        }

        if (!toa.Complex && (toa.Begin.Elements().Any(e => e.Name != W.r) || toa.Begin.Parent?.Name != W.p)) return;
        update.Changing();
        if (!toa.Complex)
        {
            // (Word writes an empty table as a simple field: as complex field characters it can hold paragraphs)
            var simple = toa.Begin;
            var paragraph = toa.Paragraph;
            var dirty = simple.Attribute(W.dirty);
            simple.ReplaceWith(
                new XElement(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, "begin"), dirty is null ? null : new XAttribute(W.dirty, dirty.Value))),
                new XElement(W.r, new XElement(W.instrText, new XAttribute(XNamespace.Xml + "space", "preserve"), toa.Instr)),
                new XElement(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, "separate"))),
                simple.Elements(W.r),
                new XElement(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, "end"))));
            if (ScanFields(body).FirstOrDefault(f => f.Kind == "TOA" && f.Instr == toa.Instr && f.Complex
                    && ReferenceEquals(f.Paragraph, paragraph)) is not { } complex || RegionOf(complex) is not { } converted) return;
            toa = complex;
            region = converted;
        }
        if (region is null) return;
        if (sorted.Count > 0)
        {
            if (entryStyle == ReferenceFieldOps.ToaEntryStyleId)
                StyleFactory.EnsureReferenceFieldStyles(_doc!, entryStyle, "table of authorities", withHeading: false);
            if (switches.Heading && headingStyle == ReferenceFieldOps.ToaHeadingStyleId) StyleFactory.EnsureToaHeadingStyle(_doc!);
        }
        var begin = ReplaceTable(region, toa, built, update, anchors);
        // (a mark the layout gave no page: the table stays dirty, and Word fills its pages in)
        if (pagesUnknown) begin.Element(W.fldChar)!.SetAttributeValue(W.dirty, "true");
        else update.MarkCurrent(begin);
    }

    /// <summary>The page a mark is on: its paragraph's part's, else for a footnote's mark its reference's (Word puts a
    /// footnote on its reference's page).</summary>
    private static string? PageOfMark(CitationMark mark, FieldUpdate update) =>
        update.PageAtOffset(mark.Field.Paragraph, mark.Offset)
        ?? (mark.Reference is { } reference && reference.Ancestors(W.p).FirstOrDefault() is { } paragraph
            && reference.Ancestors(W.r).FirstOrDefault() is { } run
            ? update.PageAtOffset(paragraph, TextOffsetOf(paragraph, run) + 1) : null);

    /// <summary>The table's paragraphs as Word builds them (see the notes at the top of this file).</summary>
    private static List<XElement> BuildAuthorityTable(List<ToaEntry> entries, ToaSwitches switches, string entryStyle, string headingStyle, XElement? tab)
    {
        static XElement NoProof(params object?[] content) => new(W.rPr, content, new XElement(W.noProof));
        XElement ParagraphProperties(string style) => new(W.pPr, new XElement(W.pStyle, new XAttribute(W.val, style)),
            tab is null ? null : new XElement(W.tabs, new XElement(tab)), NoProof());
        var built = new List<XElement>();
        if (entries.Count == 0)
        {
            built.Add(new XElement(W.p, new XElement(W.r, NoProof(new XElement(W.b), new XElement(W.bCs)), TextContent(NoToaEntries, W.t))));
            return built;
        }
        if (switches.Heading)
            built.Add(new XElement(W.p, ParagraphProperties(headingStyle),
                new XElement(W.r, NoProof(), TextContent(ReferenceFieldOps.AuthorityCategoryName(switches.Category), W.t))));
        foreach (var entry in entries)
        {
            var known = entry.Pages.OfType<string>().Distinct(StringComparer.Ordinal).ToList();
            var pages = switches.Passim && known.Count >= 5 ? "passim" : string.Join(switches.PageSeparator, known);
            var runs = entry.Pieces.Select(piece => new XElement(W.r,
                NoProof(switches.KeepFormatting ? piece.Format?.Elements().Select(e => new XElement(e)) : null),
                TextContent(piece.Text, W.t))).ToList();
            if (pages.Length > 0) runs.Add(new XElement(W.r, NoProof(), TextContent(switches.EntrySeparator + pages, W.t)));
            built.Add(new XElement(W.p, ParagraphProperties(entryStyle), runs));
        }
        return built;
    }

    /// <summary>What a table paragraph shows: its style, and each run's text with the bold, italic, underline and
    /// capitals it turns on; the field's own characters and code, and what <paramref name="region"/> keeps around
    /// the table, left out.</summary>
    private static string ParagraphSignature(XElement paragraph, TableRegion? region) =>
        (string?)paragraph.Element(W.pPr)?.Element(W.pStyle)?.Attribute(W.val) + "|"
        + Signature(paragraph.Elements().Where(e => e.Name != W.pPr && (region is null || (!region.Before.Contains(e) && !region.After.Contains(e))))
            .SelectMany(e => e.DescendantsAndSelf(W.r)));

    /// <summary>The runs' text with the formatting it shows; runs side by side in the same formatting read as one
    /// (Word writes an entry's tail and its pages in one run when <c>\e</c> is not a tab).</summary>
    private static string Signature(IEnumerable<XElement> runs)
    {
        var signature = new StringBuilder();
        string? last = null;
        foreach (var run in runs.Where(r => r.Element(W.fldChar) is null && r.Element(W.instrText) is null && RunText(r).Length > 0))
        {
            var key = FormatKey(ToggleFormat(run.Element(W.rPr)));
            if (key != last) signature.Append('[').Append(key).Append(']');
            last = key;
            signature.Append(RunText(run));
        }
        return signature.ToString();
    }

    private string? FindParagraphStyleByName(string name) => (string?)ParagraphStyles().FirstOrDefault(s =>
        string.Equals((string?)s.Element(W.name)?.Attribute(W.val), name, StringComparison.OrdinalIgnoreCase))?.Attribute(W.styleId);

    /// <summary>
    /// The order Word sorts a table of authorities in, read off Word's own tables: letters without regard to case or
    /// accents, character by character, a space before punctuation and symbols, those before digits, digits before
    /// letters (so <c>§ 5</c> before <c>100 Main St.</c>, <c>47-10-1</c> before <c>47-8-3</c>, <c>Smith v. Allen</c>
    /// before <c>Smith, Inc.</c>). Culture-free: the WASM engine runs without culture data.
    /// </summary>
    internal sealed class AuthorityOrder : IComparer<string>
    {
        public static readonly AuthorityOrder Instance = new();

        public int Compare(string? x, string? y)
        {
            x ??= ""; y ??= "";
            for (int i = 0; i < Math.Min(x.Length, y.Length); i++)
            {
                char a = Fold(x[i]), b = Fold(y[i]);
                int byRank = Rank(a).CompareTo(Rank(b));
                if (byRank != 0) return byRank;
                if (a != b) return a.CompareTo(b);
            }
            int byLength = x.Length.CompareTo(y.Length);
            return byLength != 0 ? byLength : string.CompareOrdinal(x, y);
        }

        private static int Rank(char c) => char.IsWhiteSpace(c) ? 0 : char.IsDigit(c) ? 2 : char.IsLetter(c) ? 3 : 1;

        // (Latin-1 Supplement U+00C0-U+00FF and Latin Extended-A U+0100-U+017F letters to their base letter, upper case)
        internal static readonly string Latin1 = "AAAAAAACEEEEIIIIDNOOOOO\u00d7OUUUUYTS" + "AAAAAAACEEEEIIIIDNOOOOO\u00f7OUUUUYTY";
        internal static readonly string ExtendedA = string.Concat(
            new string('A', 6), new string('C', 8), new string('D', 4), new string('E', 10), new string('G', 8),
            new string('H', 4), new string('I', 10), "II" /* IJ */, "JJ", "KKK", new string('L', 10), new string('N', 9),
            new string('O', 6), "OO" /* OE */, new string('R', 6), new string('S', 8), new string('T', 6), new string('U', 12),
            "WW", "YYY", new string('Z', 6), "S" /* long s */);

        private static char Fold(char c) => c switch
        {
            >= '\u00c0' and <= '\u00ff' => Latin1[c - '\u00c0'],
            >= '\u0100' and <= '\u017f' => ExtendedA[c - '\u0100'],
            _ => char.ToUpperInvariant(c),
        };
    }
}
