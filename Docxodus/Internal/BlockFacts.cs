// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Xml.Linq;

namespace Docxodus.Internal;

/// <summary>
/// Facts about a part's top-level block that depend on nothing but the block's own XML (its content
/// hash, the note references in it, whether every element has its Unid, the field and comment range
/// markers a block render replays, whether it sets automatic spacing), or that carry what else
/// they depend on (the block's anchor index entries, <see cref="IncrementalAnchorIndex.BlockAnchors"/>),
/// remembered so a render plan or an anchor index reads them again only for blocks that changed. On a
/// 3,800-paragraph novel the plan hashed every paragraph and walked the whole body twice for note
/// references on every call, and the index walked every element twice after each Undo, most of their
/// time: an Undo makes the part a new tree, so both did so even when one paragraph had changed.
/// </summary>
/// <remarks>
/// <para>One <see cref="Facts"/> record describes one piece of XML, and is shared by what is known to
/// hold that XML:</para>
/// <list type="bullet">
/// <item>the frozen copy an undo snapshot made of a block (<see cref="FrozenBlock"/>, issue #1022),
/// which never changes;</item>
/// <item>the live block the copy was made from, or a block an Undo or Redo copied back out of it,
/// while the part's snapshot cache maps the block to the copy and the tree's change tracker has
/// recorded no change to the block, nor to the shell, since
/// (<see cref="PartSnapshotCache.State.FrozenByLive"/>, <see cref="PartChangeTracker.ForSnapshot"/>,
/// whose changed blocks the next snapshot copies again);</item>
/// <item>a live block with no such copy (the part has had no snapshot yet, or the block changed
/// since the last one), which keeps a record of its own until the tracker reports it changed
/// (<see cref="PartChangeTracker.ForFacts"/>). The snapshot cache hands that record to the copy it
/// next makes of the block, so what the first render plan read is not read again after the first
/// Undo.</item>
/// </list>
/// <para>A missing fact is worked out from the block being asked about, which holds the same XML as
/// everything sharing its record. Every other block, a block nested inside another (a paragraph in
/// a content control) included, reads its facts from its own XML each time, as before.</para>
/// </remarks>
internal static class BlockFacts
{
    /// <summary>A note reference: which kind, the note id it cites, and whether a custom mark
    /// follows it (<see cref="WmlToHtmlConverter.HasCustomNoteMark"/>).</summary>
    internal readonly record struct NoteRef(bool Endnote, string? Id, bool CustomMark);

    /// <summary>What a complex field or comment range marker is (<see cref="MarkerOf"/>).</summary>
    internal enum MarkerKind : byte { FieldBegin, FieldSeparate, FieldEnd, FieldCode, RangeStart, RangeEnd }

    /// <summary>A complex field's <c>w:fldChar</c> or <c>w:instrText</c> (its code is the value), or a
    /// <c>w:commentRangeStart</c> or <c>w:commentRangeEnd</c> (its comment id is the value).</summary>
    internal readonly record struct Marker(MarkerKind Kind, string Value);

    /// <summary>What is known so far about one piece of XML; each fact is filled in when first
    /// asked for.</summary>
    internal sealed class Facts
    {
        internal string? ContentHash;
        internal NoteRef[]? NoteRefs;

        /// <summary>The field and comment range markers among the elements (the block included), in
        /// document order.</summary>
        internal Marker[]? Markers;

        /// <summary>A <c>w:spacing</c> among the elements sets an automatic space before or after.</summary>
        internal bool? AutomaticSpacing;

        /// <summary>Every element (the block included) carries a <c>pt:Unid</c>.</summary>
        internal bool? UnidsComplete;

        /// <summary>A <c>w:sdt</c> is among the elements (the block included).</summary>
        internal bool? HasContentControl;

        /// <summary>What the session's anchor index holds for the block, under the context it was
        /// read in (<see cref="IncrementalAnchorIndex"/>).</summary>
        internal IncrementalAnchorIndex.BlockAnchors? Anchors;
    }

    /// <summary>What one live part tree remembers, as an annotation on the tree: the records of its
    /// blocks that have no frozen twin, and what finding a block's record needs, looked up once
    /// rather than for every block of every plan.</summary>
    private sealed class LiveFacts
    {
        internal LiveFacts(XDocument document, PartChangeTracker tracker)
        {
            Tracker = tracker;
            Container = PartChangeTracker.ContainerOf(document);
        }

        internal PartChangeTracker Tracker { get; }

        /// <summary>The tree's block container. Only a shell change can make it another element, and
        /// a shell change is folded in before it is next read.</summary>
        internal XElement? Container { get; set; }

        /// <summary>The tree's snapshot cache, once it has one; it keeps the same one from then on.</summary>
        internal PartSnapshotCache.State? Snapshots { get; set; }

        internal Dictionary<XNode, Facts> ByBlock { get; } = new(ReferenceEqualityComparer.Instance);
    }

    /// <summary>Test seam: how many content hashes, note-reference lists and Unid checks have been
    /// worked out from XML on this thread, rather than remembered.</summary>
    [ThreadStatic]
    internal static int ReadsForTests;

    /// <summary><see cref="UnidHelper.ContentHash"/> of <paramref name="block"/>.</summary>
    internal static string ContentHash(XElement block)
    {
        if (FactsOf(block) is not { } facts) return Hash(block);
        return facts.ContentHash ??= Hash(block);
    }

    /// <summary>The footnote and endnote references in <paramref name="block"/> (itself included),
    /// in document order.</summary>
    internal static NoteRef[] NoteRefs(XElement block)
    {
        if (FactsOf(block) is not { } facts) return ReadNoteRefs(block);
        return facts.NoteRefs ??= ReadNoteRefs(block);
    }

    /// <summary>The field and comment range markers in <paramref name="block"/> (itself included), in
    /// document order.</summary>
    internal static Marker[] Markers(XElement block)
    {
        if (FactsOf(block) is not { } facts) return ReadMarkers(block);
        return facts.Markers ??= ReadMarkers(block);
    }

    /// <summary>The marker <paramref name="element"/> is, or null: a <c>w:fldChar</c> of another type,
    /// and a comment range marker without an id, are none.</summary>
    internal static Marker? MarkerOf(XElement element)
    {
        var name = element.Name;
        if (name == W.fldChar)
        {
            return (string?)element.Attribute(W.fldCharType) switch
            {
                "begin" => new Marker(MarkerKind.FieldBegin, ""),
                "separate" => new Marker(MarkerKind.FieldSeparate, ""),
                "end" => new Marker(MarkerKind.FieldEnd, ""),
                _ => null,
            };
        }
        if (name == W.instrText) return new Marker(MarkerKind.FieldCode, element.Value);
        if (name == W.commentRangeStart)
            return (string?)element.Attribute(W.id) is { } start ? new Marker(MarkerKind.RangeStart, start) : null;
        if (name == W.commentRangeEnd)
            return (string?)element.Attribute(W.id) is { } end ? new Marker(MarkerKind.RangeEnd, end) : null;
        return null;
    }

    /// <summary>Whether a <c>w:spacing</c> in <paramref name="block"/> (itself included) sets
    /// <c>w:beforeAutospacing</c> or <c>w:afterAutospacing</c>.</summary>
    internal static bool HasAutomaticSpacing(XElement block)
    {
        if (FactsOf(block) is not { } facts) return ReadAutomaticSpacing(block);
        return facts.AutomaticSpacing ??= ReadAutomaticSpacing(block);
    }

    /// <summary>Whether a <c>w:spacing</c> among <paramref name="element"/> and its descendants sets an
    /// automatic space before or after.</summary>
    internal static bool ReadAutomaticSpacing(XElement element)
    {
        foreach (var spacing in element.DescendantsAndSelf(W.spacing))
        {
            if (spacing.Attribute(W.beforeAutospacing).ToBoolean() == true
                || spacing.Attribute(W.afterAutospacing).ToBoolean() == true) return true;
        }
        return false;
    }

    /// <summary>The record of live top-level block <paramref name="block"/>, for a caller to read and
    /// fill in its own facts: they must depend on nothing but the block's XML, or carry what else they
    /// depend on with them. Null when <paramref name="block"/> is not a top-level block of a part tree.</summary>
    internal static Facts? Of(XElement block) => FactsOf(block);

    /// <summary>Whether every element of <paramref name="block"/> (itself included) carries a Unid and
    /// none is a content control: then <see cref="UnidHelper.AssignToAllElementsDeterministic"/> has
    /// nothing to change in it.</summary>
    internal static bool IdentityComplete(XElement block)
    {
        // A tree that has no record yet and no undo snapshot (a document just opened) is only read,
        // stopping at the first element that fails: the assignment that then follows would change
        // nearly every block, and a tracker attached now would be told of every Unid it adds.
        var document = block.Document;
        var facts = document is not null
            && (document.Annotation<LiveFacts>() is not null || document.Annotation<PartSnapshotCache.State>() is not null)
            ? FactsOf(block)
            : null;
        if (facts?.UnidsComplete is { } known && facts.HasContentControl is { } knownControl)
            return known && !knownControl;
        ReadsForTests++;
        bool complete = true, control = false;
        foreach (var e in block.DescendantsAndSelf())
        {
            if (e.Attribute(PtOpenXml.Unid) is null) complete = false;
            if (e.Name == W.sdt) control = true;
            if (facts is null && (!complete || control)) return false;
        }
        if (facts is not null)
        {
            facts.UnidsComplete = complete;
            facts.HasContentControl = control;
        }
        return complete && !control;
    }

    /// <summary>The records <paramref name="document"/>'s blocks keep of their own, current as of now,
    /// for the snapshot cache to hand each frozen copy it makes the record of the block it copies;
    /// null when the tree remembers nothing.</summary>
    internal static IReadOnlyDictionary<XNode, Facts>? Remembered(XDocument document) =>
        document.Annotation<LiveFacts>() is null ? null : Current(document).ByBlock;

    private static string Hash(XElement block)
    {
        ReadsForTests++;
        return UnidHelper.ContentHash(block);
    }

    private static Marker[] ReadMarkers(XElement block)
    {
        List<Marker>? markers = null;
        foreach (var e in block.DescendantsAndSelf())
            if (MarkerOf(e) is { } marker) (markers ??= new List<Marker>()).Add(marker);
        return markers?.ToArray() ?? Array.Empty<Marker>();
    }

    private static NoteRef[] ReadNoteRefs(XElement block)
    {
        ReadsForTests++;
        List<NoteRef>? refs = null;
        foreach (var e in block.DescendantsAndSelf())
        {
            bool endnote = e.Name == W.endnoteReference;
            if (!endnote && e.Name != W.footnoteReference) continue;
            (refs ??= new List<NoteRef>()).Add(
                new NoteRef(endnote, (string?)e.Attribute(W.id), WmlToHtmlConverter.HasCustomNoteMark(e)));
        }
        return refs?.ToArray() ?? Array.Empty<NoteRef>();
    }

    /// <summary>The record for live top-level block <paramref name="block"/>: its frozen twin's, its
    /// own, or a new one (see the remarks). Null when <paramref name="block"/> is not a top-level block
    /// of a part tree.</summary>
    private static Facts? FactsOf(XElement block)
    {
        var document = block.Document;
        if (document is null) return null;
        var live = Current(document);
        if (live.Container is null || !ReferenceEquals(block.Parent, live.Container)) return null;
        // The twin first: after an Undo it holds the record of every block but the few changed
        // since, and an entry per block of each new tree would cost more than it saves. The twin is
        // not copied again until the block changes, when the record of the old XML is of no use to
        // the new copy anyway.
        var state = live.Snapshots ??= document.Annotation<PartSnapshotCache.State>();
        if (state is not null)
        {
            var sinceSnapshot = live.Tracker.ForSnapshot;
            if (sinceSnapshot.Active && !sinceSnapshot.ShellChanged && !sinceSnapshot.Blocks.Contains(block)
                && state.FrozenByLive.TryGetValue(block, out var twin))
                return twin.Facts ??= new Facts();
        }
        if (!live.ByBlock.TryGetValue(block, out var facts))
        {
            facts = new Facts();
            live.ByBlock[block] = facts;
        }
        return facts;
    }

    /// <summary><paramref name="document"/>'s live records, with every block the tracker reported
    /// changed since the last call dropped.</summary>
    private static LiveFacts Current(XDocument document)
    {
        var live = document.Annotation<LiveFacts>();
        if (live is null)
        {
            // Nothing remembered yet, so the tracker need only report what changes from now on.
            var tracker = PartChangeTracker.For(document);
            live = new LiveFacts(document, tracker);
            document.AddAnnotation(live);
            tracker.ForFacts.Activate();
            return live;
        }
        var changes = live.Tracker.ForFacts;
        if (!changes.Active)
        {
            live.ByBlock.Clear();
            live.Container = PartChangeTracker.ContainerOf(document);
            changes.Activate();
        }
        else if (changes.Any)
        {
            if (changes.ShellChanged)
            {
                // The container itself may be another element now, so a reported change may have
                // been charged to the wrong block: trust nothing remembered.
                live.ByBlock.Clear();
                live.Container = PartChangeTracker.ContainerOf(document);
            }
            else
            {
                foreach (var changed in changes.Blocks) live.ByBlock.Remove(changed);
            }
            changes.Clear();
        }
        return live;
    }
}
