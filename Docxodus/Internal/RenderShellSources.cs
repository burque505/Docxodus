// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace Docxodus.Internal;

/// <summary>
/// The session parts the block-render shell copies (<see cref="DocxSession.RenderShellDoc"/>: the
/// formatting parts and the comments family), as the shell read them: each part's tree, and the
/// undo snapshot that held exactly that tree's XML when one did. The shell is current while each
/// part is still that tree with no change since, or a tree an Undo or Redo copied out of that same
/// snapshot. Snapshots share a part that did not change, so typing and its Undo keep the shell,
/// where every Undo used to rebuild it (about a third of the first block render after an Undo on a
/// long document). A change anywhere in those parts rebuilds it, a style modified in place
/// included, which the style and numbering counts it was keyed on before could not see.
/// </summary>
internal sealed class RenderShellSources
{
    /// <summary>The parts the shell copies, in the order <c>HtmlConversionOps</c> copies them.</summary>
    internal static readonly Func<MainDocumentPart, OpenXmlPart?>[] Parts =
    {
        p => p.StyleDefinitionsPart,
        p => p.StylesWithEffectsPart,
        p => p.NumberingDefinitionsPart,
        p => p.ThemePart,
        p => p.FontTablePart,
        p => p.DocumentSettingsPart,
        p => p.WordprocessingCommentsPart,
        p => p.WordprocessingCommentsExPart,
        p => p.WordprocessingCommentsIdsPart,
        p => p.WordCommentsExtensiblePart,
        p => p.WordprocessingPeoplePart,
    };

    private readonly XDocument?[] _trees = new XDocument?[Parts.Length];
    private readonly PartSnapshot?[] _snapshots = new PartSnapshot?[Parts.Length];

    /// <summary>Whether a paragraph spacing in the styles or the numbering sets an automatic space,
    /// once a block render has read them; the answer holds for as long as these sources are current.</summary>
    internal bool? FormattingSetsAutomaticSpacing;

    private RenderShellSources()
    {
    }

    /// <summary>Record the parts as they are now, and watch them for changes from here on. Call
    /// just before copying them.</summary>
    internal static RenderShellSources Read(MainDocumentPart main)
    {
        var sources = new RenderShellSources();
        for (int i = 0; i < Parts.Length; i++)
            sources.Adopt(i, Parts[i](main)?.GetXDocument());
        return sources;
    }

    /// <summary>Whether the shell still holds what <paramref name="main"/>'s parts hold (see the
    /// class remarks). A tree that replaced a part but holds the same XML is adopted, so the next
    /// check finds it unchanged.</summary>
    internal bool Current(MainDocumentPart main)
    {
        List<(int Slot, XDocument Tree)>? replaced = null;
        for (int i = 0; i < Parts.Length; i++)
        {
            var tree = Parts[i](main)?.GetXDocument();
            if (ReferenceEquals(tree, _trees[i]))
            {
                if (tree is null) continue;
                if (PartChangeTracker.Existing(tree)?.ForShell is not { Active: true, Any: false }) return false;
                // Unchanged since the copy, so a snapshot taken of it since holds the copy's XML too
                // (a shell built before the first edit then survives the first Undo).
                if (SnapshotOf(tree) is { } since) _snapshots[i] = since;
                continue;
            }
            if (tree is null || _snapshots[i] is not { } read || !ReferenceEquals(SnapshotOf(tree), read)) return false;
            (replaced ??= new()).Add((i, tree));
        }
        if (replaced is not null)
            foreach (var (slot, tree) in replaced) Adopt(slot, tree);
        return true;
    }

    /// <summary>Stop watching the parts: the shell is being discarded.</summary>
    internal void Release()
    {
        foreach (var tree in _trees)
            if (tree is not null) PartChangeTracker.Existing(tree)?.ForShell.Deactivate();
    }

    private void Adopt(int slot, XDocument? tree)
    {
        _trees[slot] = tree;
        _snapshots[slot] = tree is null ? null : SnapshotOf(tree);
        if (tree is not null) PartChangeTracker.For(tree).ForShell.Activate();
    }

    /// <summary>The undo snapshot that holds exactly <paramref name="tree"/>'s XML: the last one
    /// taken of it (or copied into it) when nothing has changed in it since. Null otherwise.</summary>
    private static PartSnapshot? SnapshotOf(XDocument tree) =>
        tree.Annotation<PartSnapshotCache.State>()?.Last is { } last
        && PartChangeTracker.Existing(tree)?.ForSnapshot is { Active: true, Any: false }
        && PartSnapshotCache.SameDeclaration(last.Shell.Declaration, tree.Declaration)
            ? last
            : null;
}
