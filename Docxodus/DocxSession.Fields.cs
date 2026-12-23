// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Docxodus.Internal;

namespace Docxodus;

public sealed partial class DocxSession
{
    private const int MaxFieldNesting = 8;

    /// <summary>
    /// Insert a <b>field</b> from its code, written as Word shows it with field codes on (Alt+F9):
    /// <c>MERGEFIELD Name \* Upper</c>, <c>IF { MERGEFIELD Paid } = True "Yes" "No"</c>,
    /// <c>= { MERGEFIELD Rate } * 100 \# "0.00%"</c>. Each <c>{ … }</c> pair becomes a field nested
    /// in the instruction, as Word writes one. One undo step.
    /// </summary>
    /// <remarks>
    /// <para>The fields are written as complex fields (<c>w:fldChar</c> runs), which can nest. A
    /// <c>MERGEFIELD</c> caches <c>«Name»</c>, as Word shows one before a merge; any other field
    /// caches <paramref name="cachedResult"/>, else a short <c>«…»</c> summary of its code (the
    /// field's own word and arguments, nested fields by their names, switches left out). Nothing
    /// is evaluated: a merge or Word's field update computes the result.</para>
    /// <para>Braces are always field delimiters, also inside quoted text, as in Word's field-code
    /// view. Unbalanced braces, an empty field or a nesting deeper than eight fail with
    /// <see cref="EditErrorCode.InvalidFieldCode"/>.</para>
    /// </remarks>
    public EditResult InsertField(string anchorId, int characterOffset, string code, string? cachedResult = null)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        if (ParseFieldCode(code, out var error) is not { } root)
            return EditResult.Fail(EditErrorCode.InvalidFieldCode, error!, anchorId);
        if (XmlText.ValidatePayload(code, anchorId) is { } codeError) return EditResult.Fail(codeError);
        if (cachedResult is not null && XmlText.ValidatePayload(cachedResult, anchorId) is { } resultError)
            return EditResult.Fail(resultError);

        var target = FindAnchor(anchorId);
        if (target is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, $"anchor not found: {anchorId}", anchorId);
        if (target.Anchor.Kind is not ("p" or "h" or "li"))
            return EditResult.Fail(EditErrorCode.AnchorWrongKind,
                $"InsertField requires a paragraph/heading/list-item anchor; got kind={target.Anchor.Kind}", anchorId);
        var element = target.Resolve(_doc!);
        if (element is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, "element resolved null", anchorId);
        var totalText = ParagraphText(element);
        if (characterOffset < 0 || characterOffset > totalText.Length)
            return EditResult.Fail(EditErrorCode.OffsetOutOfRange,
                $"offset {characterOffset} out of [0, {totalText.Length}]", anchorId);
        if (HasUnsupportedInlineInsertionBoundary(element, characterOffset))
            return EditResult.Fail(EditErrorCode.UnsupportedInlineBoundary,
                "InsertField offset falls inside a revision or unsupported inline container; " +
                "choose a boundary before or after that container", anchorId);

        _history.RecordPreOp(TakeSnapshot());
        try
        {
            SplitRunsAtOffset(element, characterOffset, NextRevisionId);
            SplitInlineContainersAtOffset(element, characterOffset, NextRevisionId);
            var runs = FieldRuns(root, cachedResult);
            var insertion = new List<XElement>();
            if (_trackedChanges == TrackedChangeMode.RenderInline)
                insertion.Add(CreateRevisionEnvelope(W.ins, NewDistinctRevisionStamp(), runs.ToArray()));
            else insertion.AddRange(runs);
            foreach (var node in insertion) UnidHelper.AssignToSelfAndDescendants(node);
            InsertInlineAtOffset(element, characterOffset, insertion[0]);
            for (int i = 1; i < insertion.Count; i++) insertion[i - 1].AddAfterSelf(insertion[i]);
            CloseFieldsEndingHere(element, insertion[0], insertion[^1]);
            TakeFormattingAtInsertion(element, runs);
            InvalidateProjectionCache();
            return new EditResult
            {
                Success = true,
                Modified = new[] { target.Anchor },
                Patch = PatchFor(target),
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, anchorId);
        }
    }

    /// <summary>
    /// Word's Edit Field for a field's code: the field that starts at <paramref name="characterOffset"/> in the
    /// paragraph (the outermost one there that shows something, else the first) takes <paramref name="code"/>
    /// (as <see cref="InsertField"/> takes it, <c>{ }</c> around nested fields). Its result is kept, and so are
    /// the bookmarks around it: a cross-reference to it still points to it. Nothing is evaluated; an update of
    /// the fields shows the new result. One undo step, or none when the field has this code already. Refused
    /// while changes are tracked, and for a field whose code holds revisions or runs over paragraphs.
    /// </summary>
    public EditResult SetFieldCode(string anchorId, int characterOffset, string code)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        if (ParseFieldCode(code, out var error) is not { } root)
            return EditResult.Fail(EditErrorCode.InvalidFieldCode, error!, anchorId);
        if (XmlText.ValidatePayload(code, anchorId) is { } codeError) return EditResult.Fail(codeError);
        if (_trackedChanges == TrackedChangeMode.RenderInline)
            return TrackedStructureUnsupported("SetFieldCode", anchorId);
        var target = FindAnchor(anchorId);
        if (target is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, $"anchor not found: {anchorId}", anchorId);
        if (target.Anchor.Kind is not ("p" or "h" or "li"))
            return EditResult.Fail(EditErrorCode.AnchorWrongKind,
                $"SetFieldCode requires a paragraph/heading/list-item anchor; got kind={target.Anchor.Kind}", anchorId);
        var paragraph = target.Resolve(_doc!);
        if (paragraph is null)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, "element resolved null", anchorId);

        var map = RunTextMap.Build(paragraph);
        var here = ScanFields(paragraph)
            .Where(f => ReferenceEquals(f.Paragraph, paragraph) && TextOffsetBefore(map, f.Begin) == characterOffset).ToList();
        var field = here.FirstOrDefault(f => f.ResultText().Length > 0) ?? here.FirstOrDefault();
        if (field is null)
            return EditResult.Fail(EditErrorCode.OffsetOutOfRange, $"no field starts at offset {characterOffset}", anchorId);
        var stop = field.Separate ?? field.End;
        if (field.Complex && (stop is null || !ReferenceEquals(stop.Parent, field.Begin.Parent)))
            return EditResult.Fail(EditErrorCode.UnsupportedInlineBoundary,
                "the field's code runs over paragraphs or containers", anchorId);
        var between = field.Complex ? field.Begin.NodesAfterSelf().TakeWhile(n => !ReferenceEquals(n, stop)).OfType<XElement>().ToList()
            : new List<XElement>();
        if (between.Any(e => e.DescendantsAndSelf().Any(d => d.Name == W.ins || d.Name == W.del
                || d.Name == W.moveFrom || d.Name == W.moveTo)))
            return EditResult.Fail(EditErrorCode.UnsupportedInlineBoundary, "the field's code holds revisions", anchorId);
        bool flat = root.Parts.All(p => p is string);
        if (!field.Complex && !flat)
            return EditResult.Fail(EditErrorCode.InvalidFieldCode, "a simple field's code cannot hold nested fields", anchorId);

        static string Spaced(string s) => Regex.Replace(s, @"\s+", " ").Trim();
        bool nestedNow = between.Any(e => e.Descendants(W.fldChar).Any());
        if (flat && !nestedNow && Spaced(field.Instr) == Spaced(root.Flat))
            return new EditResult { Success = true };

        _history.RecordPreOp(TakeSnapshot());
        try
        {
            if (!field.Complex)
                field.Begin.SetAttributeValue(W.instr, " " + root.Flat.Trim() + " ");
            else
            {
                // The code's runs, from the begin character to the separator: text and nested fields (a
                // bookmark or comment marker among them stays, before the new code).
                field.Begin.Elements(W.instrText).Remove();
                stop!.Elements(W.instrText).Where(e => e.ElementsAfterSelf(W.fldChar).Any()).Remove();
                foreach (var run in between.Where(e => e.Name == W.r || e.Name == W.proofErr)) run.Remove();
                var all = FieldRuns(root, null, nested: true);
                var runs = all.Skip(1).Take(all.Count - 2).ToList();
                if (field.Begin.Element(W.rPr) is { } source)
                {
                    var copy = new XElement(source);
                    copy.Elements().Where(e => Internal.RevisionOps.RevWrapperNames.Contains(e.Name) || e.Name == W.rPrChange).Remove();
                    if (copy.HasElements)
                        foreach (var run in runs.Where(r => r.Element(W.rPr) is null)) run.AddFirst(new XElement(copy));
                }
                foreach (var run in runs) UnidHelper.AssignToSelfAndDescendants(run);
                field.Begin.AddAfterSelf(runs);
            }
            InvalidateProjectionCache();
            return new EditResult
            {
                Success = true,
                Modified = new[] { target.Anchor },
                Patch = PatchFor(target),
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, anchorId);
        }
    }

    /// <summary>
    /// An offset at the end of a field's result is also just after the field: a new field put there (after the
    /// result's last run) would be inside the field, part of its result, and go with it when the field is updated
    /// or merged ("«Next Record»«Name»" made Name part of NEXT). The field ends that follow it at once, with no
    /// text between, are moved in front of it, so the fields it was inside end first.
    /// </summary>
    private static void CloseFieldsEndingHere(XElement paragraph, XElement first, XElement last)
    {
        for (var guard = 0; guard < 100; guard++)
        {
            if (last.ElementsAfterSelf().FirstOrDefault() is not { } next || next.Name != W.r) return;
            var content = next.Elements().Where(e => e.Name != W.rPr).ToList();
            if (content.Count != 1 || content[0].Name != W.fldChar || (string?)content[0].Attribute(W.fldCharType) != "end") return;
            // (only when the new field is inside an open field: the fields begun before it, less those ended)
            var depth = 0;
            foreach (var node in paragraph.Descendants())
            {
                if (node == first) break;
                if (node.Name != W.fldChar) continue;
                var type = (string?)node.Attribute(W.fldCharType);
                if (type == "begin") depth++;
                else if (type == "end") depth--;
            }
            if (depth <= 0) return;
            next.Remove();
            first.AddBeforeSelf(next);
        }
    }

    /// <summary>
    /// The new field's runs take the run properties of the text where it was put, as Word's do:
    /// the run just before it in the paragraph, else the run just after it (minus revision
    /// markers). A field put into 8 pt text is 8 pt, not the style's size.
    /// </summary>
    private static void TakeFormattingAtInsertion(XElement paragraph, List<XElement> fieldRuns)
    {
        var mine = new HashSet<XElement>(fieldRuns);
        var all = InlineRuns(paragraph).ToList();
        var first = all.IndexOf(fieldRuns[0]);
        var last = all.IndexOf(fieldRuns[^1]);
        if (first < 0 || last < 0) return;
        var neighbor = all.Take(first).LastOrDefault(r => !mine.Contains(r))
            ?? all.Skip(last + 1).FirstOrDefault(r => !mine.Contains(r));
        if (neighbor?.Element(W.rPr) is not { } source) return;
        foreach (var run in fieldRuns)
        {
            if (run.Element(W.rPr) is not null) continue;
            var copy = new XElement(source);
            copy.Elements().Where(e => Internal.RevisionOps.RevWrapperNames.Contains(e.Name) || e.Name == W.rPrChange).Remove();
            if (copy.HasElements) run.AddFirst(copy);
        }
    }

    /// <summary>A field's code: text pieces and nested fields, in order.</summary>
    private sealed class FieldCodeNode
    {
        public List<object> Parts { get; } = new();   // string | FieldCodeNode

        public string Flat => string.Concat(Parts.Select(p => p as string ?? " "));
        public string Word => FieldWordOf(Flat);
    }

    private static string FieldWordOf(string flat)
    {
        var t = flat.TrimStart();
        if (t.StartsWith('=')) return "=";
        var m = Regex.Match(t, @"^[A-Za-z]+");
        return m.Success ? m.Value.ToUpperInvariant() : "";
    }

    /// <summary>Parse <paramref name="code"/> (the outer braces optional) into a field tree, or
    /// null with <paramref name="error"/>.</summary>
    private static FieldCodeNode? ParseFieldCode(string? code, out string? error)
    {
        error = null;
        var text = (code ?? "").Trim();
        if (text.Length == 0) { error = "field code is empty"; return null; }
        // "{ X }" around the whole code is the field itself, not a nested one.
        if (text[0] == '{' && MatchingBrace(text, 0) == text.Length - 1) text = text[1..^1];
        var stack = new Stack<FieldCodeNode>();
        var root = new FieldCodeNode();
        var current = root;
        var piece = new StringBuilder();
        void Flush() { if (piece.Length > 0) { current.Parts.Add(piece.ToString()); piece.Clear(); } }
        foreach (var c in text)
        {
            if (c == '{')
            {
                Flush();
                if (stack.Count + 1 >= MaxFieldNesting) { error = "fields nest too deep"; return null; }
                var child = new FieldCodeNode();
                current.Parts.Add(child);
                stack.Push(current);
                current = child;
            }
            else if (c == '}')
            {
                if (stack.Count == 0) { error = "unbalanced '}' in field code"; return null; }
                Flush();
                if (current.Flat.Trim().Length == 0) { error = "empty nested field"; return null; }
                current = stack.Pop();
            }
            else piece.Append(c);
        }
        if (stack.Count > 0) { error = "unbalanced '{' in field code"; return null; }
        Flush();
        if (root.Flat.Trim().Length == 0) { error = "field code is empty"; return null; }
        if (root.Word.Length == 0) { error = "field code must start with a field name or '='"; return null; }
        return root;
    }

    private static int MatchingBrace(string text, int open)
    {
        int depth = 0;
        for (int i = open; i < text.Length; i++)
        {
            if (text[i] == '{') depth++;
            else if (text[i] == '}' && --depth == 0) return i;
        }
        return -1;
    }

    /// <summary>The text a field shows before a merge or an update.</summary>
    private static string FieldDisplay(FieldCodeNode node)
    {
        var flat = Summary(node);
        if (node.Word == "MERGEFIELD")
        {
            var name = Regex.Match(flat, @"^\s*MERGEFIELD\s+(""[^""]*""|\S+)", RegexOptions.IgnoreCase);
            if (name.Success) return "«" + name.Groups[1].Value.Trim('"') + "»";
        }
        // (Word's names for the record fields)
        switch (node.Word)
        {
            case "NEXT": return "«Next Record»";
            case "NEXTIF": return "«Next Record If…»";
            case "SKIPIF": return "«Skip Record If…»";
            case "MERGEREC": return "«Merge Record #»";
            case "MERGESEQ": return "«Merge Sequence #»";
        }
        // drop switches (and what follows them), collapse spaces
        var cut = Regex.Replace(flat, @"\s\\[*#@!a-zA-Z].*$", "", RegexOptions.Singleline);
        cut = Regex.Replace(cut, @"\s+", " ").Trim();
        if (cut.Length > 40) cut = cut[..39] + "…";
        return "«" + cut + "»";
    }

    /// <summary>The code with nested fields replaced by what they show (a merge field by its name).</summary>
    private static string Summary(FieldCodeNode node) => string.Concat(node.Parts.Select(p => p switch
    {
        string s => s,
        FieldCodeNode n => FieldDisplay(n).Trim('«', '»'),
        _ => "",
    }));

    private static List<XElement> FieldRuns(FieldCodeNode node, string? cachedResult, bool nested = false)
    {
        static XElement FldChar(string type) => new(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, type)));
        var runs = new List<XElement> { FldChar("begin") };
        foreach (var part in node.Parts)
        {
            if (part is string s)
                runs.Add(new XElement(W.r, new XElement(W.instrText, new XAttribute(XNamespace.Xml + "space", "preserve"), s)));
            else if (part is FieldCodeNode child)
                runs.AddRange(FieldRuns(child, null, nested: true));
        }
        // A nested field has no cached result: its text would count in the paragraph (and show)
        // beside the outer field's; Word computes it when the outer field is updated or merged.
        if (!nested)
        {
            runs.Add(FldChar("separate"));
            runs.Add(new XElement(W.r, TextContent(cachedResult ?? FieldDisplay(node), W.t)));
        }
        runs.Add(FldChar("end"));
        return runs;
    }
}
