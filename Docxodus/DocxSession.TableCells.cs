// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;
using Docxodus.Internal;
using GridCell = Docxodus.Internal.TableGridCell;

namespace Docxodus;

/// <summary>Where the neighbors of an inserted or deleted cell go: along the row (right for an
/// insertion, left for a deletion) or along the column (down, up).</summary>
public enum TableCellShift { Horizontal, Vertical }

/// <summary>The direction of a cell's text (<c>w:textDirection</c>): left to right, turned to read
/// downward (<c>tbRl</c>), or turned to read upward (<c>btLr</c>).</summary>
public enum TableTextDirection { Horizontal, Down, Up }

/// <summary>Word's three AutoFit choices, for <see cref="DocxSession.AutoFitTable"/>.</summary>
public enum TableAutoFit { Contents, Window, Fixed }

public sealed partial class DocxSession
{
    // ─── Single cells: insert, delete, split; text direction; AutoFit ─────────────────────
    //
    // Measured on Word 2024 (2026-12-28). A row may end up longer or shorter than the others, as
    // in Word: w:tblGrid is then worked out again from every cell's edges, and each row states the
    // columns it leaves out. A vertical merge whose parts no longer line up is broken up, not
    // refused.

    /// <summary>The most columns a Word table can have.</summary>
    private const int MaxTableColumns = 63;

    /// <summary>Cell edges closer than this are one grid line.</summary>
    private const int EdgeToleranceTwips = 15;

    /// <summary>The least row height Word gives a row when it turns the text of one of its cells.</summary>
    private const int TurnedTextRowHeightTwips = 1134;

    /// <summary>The left and right indent Word gives a turned cell's paragraphs, which would touch the
    /// cell's edges without it, and takes away when the text is turned back.</summary>
    private const string TurnedTextIndentTwips = "113";

    /// <summary>A row while its cells are being changed: where it starts and how wide each cell is, in
    /// twips. <c>Was</c> is the cell's width before, 0 for a new cell.</summary>
    private sealed class EdgeRow
    {
        public required XElement Row { get; init; }
        public int Left { get; init; }
        public List<(XElement Tc, int Was, int Width)> Cells { get; } = new();
    }

    /// <summary>
    /// Insert as many cells as there are in <paramref name="cellAnchorIds"/> (Word's *Insert
    /// Cells*). Horizontally, each row's new cells go before the first named cell, which moves right
    /// with the rest of its row; the row gets longer. Vertically, the named cells and those under them
    /// move down by as many rows as are named, and rows are added at the table's end when the last
    /// cells there are not empty. New cells are formatted like the ones they stand before. All cells
    /// must be in one table. Not available with changes tracked.
    /// </summary>
    public EditResult InsertCells(IReadOnlyList<string> cellAnchorIds, TableCellShift shift) =>
        ChangeCells(cellAnchorIds, "InsertCells", shift == TableCellShift.Horizontal ? InsertCellsRight : InsertCellsDown);

    /// <summary>
    /// Delete the cells <paramref name="cellAnchorIds"/> with their text (Word's *Delete Cells*).
    /// Horizontally, the rest of each row moves left, the row gets shorter, and a row left without a
    /// cell goes; vertically, the cells underneath move up and leave empty cells at the table's end.
    /// All cells must be in one table. Not available with changes tracked.
    /// </summary>
    public EditResult DeleteCells(IReadOnlyList<string> cellAnchorIds, TableCellShift shift) =>
        ChangeCells(cellAnchorIds, "DeleteCells", shift == TableCellShift.Horizontal ? DeleteCellsLeft : DeleteCellsUp);

    /// <summary>
    /// Split the cell <paramref name="cellAnchorId"/> into <paramref name="rows"/> ×
    /// <paramref name="columns"/> cells (Word's *Split Cells*). Columns share the cell's width, and
    /// its paragraphs are spread over them from the left; cells above and below then span the new
    /// columns. Rows are added under the cell's row, which the other cells of that row run over as
    /// vertical merges, and an explicit row height is divided. A cell merged over several rows is
    /// split along those rows, so <paramref name="rows"/> must divide their number. Not available with
    /// changes tracked.
    /// </summary>
    public EditResult SplitCell(string cellAnchorId, int rows, int columns)
    {
        if (rows < 1 || columns < 1 || (long)rows * columns < 2)
            return MergeFail($"a split must give at least two cells; got {rows}×{columns}", cellAnchorId);
        return ChangeCells(new[] { cellAnchorId }, "SplitCell", (change, cells) => SplitCellInto(change, cells, rows, columns));
    }

    /// <summary>One change of single cells: the table, and what the change reports.</summary>
    private sealed class CellChange
    {
        public required XElement Table { get; init; }
        public required string AnchorId { get; init; }
        public required List<XElement> Rows { get; init; }
        public required List<int> Widths { get; init; }
        /// <summary>What to check before anything is changed, then <see cref="Apply"/>.</summary>
        public List<XElement> Leaving { get; } = new();
        public Action? Apply { get; set; }
        public List<XElement> Created { get; } = new();
    }

    /// <summary>The part every change of single cells shares: resolve the cells, refuse what cannot be
    /// done before anything (history included) is touched, apply, settle the vertical merges, and
    /// report. <paramref name="plan"/> returns an error or sets <see cref="CellChange.Apply"/>.</summary>
    private EditResult ChangeCells(IReadOnlyList<string> cellAnchorIds, string operation,
        Func<CellChange, List<XElement>, EditResult?> plan)
    {
        ArgumentNullException.ThrowIfNull(cellAnchorIds);
        if (ResolveCells(cellAnchorIds, out var cells, out var tbl, out var target) is { } err) return err;
        var anchorId = cellAnchorIds[0];
        if (RefuseUnresolvedTableStructure(tbl!, anchorId) is { } pending) return pending;
        if (_trackedChanges == TrackedChangeMode.RenderInline)
            return TrackedStructureUnsupported(operation, anchorId);
        if (RefusePendingGridChange(tbl!, anchorId) is { } pendingGrid) return pendingGrid;

        var change = new CellChange
        {
            Table = tbl!,
            AnchorId = anchorId,
            Rows = WordprocessingMLUtil.TableRows(tbl!).ToList(),
            Widths = KnownGridWidths(tbl!),
        };
        if (plan(change, cells) is { } refused) return refused;
        if (change.Leaving.Count > 0 && ValidateBookmarkRemoval(change.Leaving, anchorId) is { } bookmarkError)
            return bookmarkError;

        var before = CaptureTableMetadata(tbl!);
        var hyperlinkOwner = OwnedPartRelationships.FindOwner(_doc!, tbl!);
        var referencedNotesBefore = ReferencedNoteIds();
        var loose = LooseMergeCells(tbl!, out var merged);
        _history.RecordPreOp(TakeSnapshot());
        try
        {
            EnsureGridColumnsForMutation(tbl!);
            change.Apply!();
            if (!WordprocessingMLUtil.TableRows(tbl!).Any()) tbl!.Remove();
            else SettleVerticalMerges(tbl!, loose, merged);

            var pruned = new List<Anchor>();
            AppendPrunedNoteAnchors(PruneOrphanedNotes(referencedNotesBefore), pruned,
                new HashSet<string>(StringComparer.Ordinal));
            if (hyperlinkOwner is { } owner) SweepOrphanedStoryRelationships(owner.Part);

            InvalidateProjectionCache();
            var mapping = CompleteTableMapping(before, tbl!);
            return new EditResult
            {
                Success = true,
                Created = ResolveAnchorsForElements(change.Created),
                Removed = InvalidatedCellAnchors(mapping).Concat(pruned).ToList(),
                Modified = AnchorForUnid(target!.Unid, target.PartUri) is { } kept
                    ? new[] { kept } : Array.Empty<Anchor>(),
                TableAnchors = mapping,
                Patch = PatchFor(target!),
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, anchorId);
        }
    }

    /// <summary>The cells of the anchors, in document order, each vertical merge with all its rows.
    /// They must be in one table.</summary>
    private EditResult? ResolveCells(IReadOnlyList<string> cellAnchorIds, out List<XElement> cells,
        out XElement? table, out AnchorTarget? target)
    {
        cells = new List<XElement>();
        table = null;
        target = null;
        if (cellAnchorIds.Count == 0)
            return EditResult.Fail(EditErrorCode.AnchorNotFound, "no cell was named", null);
        var named = new HashSet<XElement>();
        foreach (var id in cellAnchorIds)
        {
            if (ResolveCell(id, out _, out var tc, out var tr, out var tbl, out var cellTarget) is { } err) return err;
            table ??= tbl;
            target ??= cellTarget;
            if (tbl != table) return MergeFail("the cells are not all in one table", id);
            var shape = RowGrid(tr!).First(g => g.Tc == tc);
            var rows = WordprocessingMLUtil.TableRows(tbl!).ToList();
            var (first, last) = VerticalRun(rows, rows.IndexOf(tr!), shape);
            for (int r = first; r <= last; r++)
                if (AlignedCell(rows[r], shape) is { } part) named.Add(part);
        }
        cells = WordprocessingMLUtil.TableRows(table!).SelectMany(WordprocessingMLUtil.RowCells)
            .Where(named.Contains).ToList();
        return null;
    }

    /// <summary>The first and last row of the vertical merge the cell <paramref name="shape"/> of row
    /// <paramref name="row"/> belongs to; its own row, twice, for a cell that is not merged.</summary>
    private static (int First, int Last) VerticalRun(List<XElement> rows, int row, GridCell shape)
    {
        int first = row, last = row;
        if (VMergeRestart(shape.Tc) is null) return (first, last);
        while (first > 0 && VMergeRestart(AlignedCell(rows[first], shape)!) == false
               && AlignedCell(rows[first - 1], shape) is { } up && VMergeRestart(up) is not null)
            first--;
        while (last + 1 < rows.Count
               && AlignedCell(rows[last + 1], shape) is { } down && VMergeRestart(down) == false)
            last++;
        return (first, last);
    }

    /// <summary>A pending <c>w:tblGridChange</c> holds the old grid, which would not fit rows whose
    /// cells were moved. One that holds the live grid says nothing (Word writes it beside any tracked
    /// table property) and goes with the change.</summary>
    private static EditResult? RefusePendingGridChange(XElement table, string anchorId)
    {
        if (table.Element(W.tblGrid) is not { } grid || grid.Element(W.tblGridChange) is not { } change) return null;
        return PropertySnapshotEquals(PropertySnapshot(change.Element(W.tblGrid), W.tblGrid, W.tblGridChange),
                grid, W.tblGridChange)
            ? null
            : EditResult.Fail(EditErrorCode.UnresolvedStructuralRevision,
                "the table has a tracked change of its columns; resolve it before changing single cells", anchorId);
    }

    /// <summary>Every grid column's width in twips. One the grid does not state is taken from a cell
    /// that covers it alone, else it is as wide as the others are on average.</summary>
    private static List<int> KnownGridWidths(XElement table)
    {
        var widths = GridColWidths(table);
        while (widths.Count < GridColumnCount(table)) widths.Add(0);
        if (widths.All(width => width > 0)) return widths;
        foreach (var cell in WordprocessingMLUtil.TableRows(table).SelectMany(RowGrid))
            if (cell.Span == 1 && widths[cell.Start] <= 0
                && cell.Tc.Element(W.tcPr)?.Element(W.tcW) is { } tcW && (string?)tcW.Attribute(W.type) == "dxa")
                widths[cell.Start] = WordprocessingMLUtil.AttributeToTwips(tcW.Attribute(W._w)) ?? 0;
        var known = widths.Where(width => width > 0).ToList();
        int usual = known.Count > 0 ? (int)known.Average() : 1440;
        return widths.Select(width => width > 0 ? width : usual).ToList();
    }

    /// <summary>A new cell for a place beside, above or under <paramref name="reference"/>: its
    /// properties and the paragraph formatting of its last paragraph, as Word gives one.</summary>
    private XElement NewCellFor(XElement reference, bool keepSpan = true)
    {
        var tc = NewEmptyCellLike(reference, keepSpan);
        tc.Element(W.tcPr)?.Elements(W.tcPrChange).Remove();
        UnidHelper.AssignToSelfAndDescendants(tc);
        return tc;
    }

    /// <summary>A new row's shell like <paramref name="reference"/>'s: its height, its alignment and
    /// the grid columns it leaves out, but not its role as a header row nor its tracked changes.</summary>
    private static XElement NewRowShellLike(XElement reference)
    {
        var row = new XElement(W.tr);
        if (reference.Element(W.trPr) is { } trPr)
        {
            var clone = new XElement(trPr);
            clone.Elements().Where(e => e.Name == W.tblHeader || e.Name == W.cnfStyle || e.Name == W.ins
                || e.Name == W.del || e.Name == W.trPrChange).Remove();
            if (clone.HasElements) row.Add(clone);
        }
        return row;
    }

    /// <summary>Take a cell out of its row, with a content-control or custom-XML wrapper it leaves
    /// empty.</summary>
    private static void DetachCell(XElement tc)
    {
        var emptied = tc;
        while (emptied.Parent is { } parent && parent.Name != W.tr
               && WordprocessingMLUtil.RowCells(parent).All(other => other == tc))
            emptied = parent;
        tc.Remove();
        if (emptied != tc) emptied.Remove();
    }

    private static List<EdgeRow> ReadEdges(CellChange change, IEnumerable<XElement> rows)
    {
        var result = new List<EdgeRow>();
        foreach (var row in rows)
        {
            var edges = new EdgeRow { Row = row, Left = SumGridWidths(change.Widths, 0, TableGridModel.GridBefore(row)) };
            foreach (var cell in RowGrid(row))
            {
                int width = SumGridWidths(change.Widths, cell.Start, cell.End);
                edges.Cells.Add((cell.Tc, width, width));
            }
            result.Add(edges);
        }
        return result;
    }

    /// <summary>Work <c>w:tblGrid</c> out again from the cells' edges, and give each cell its span and
    /// width and each row the columns it leaves out. A grid line that stays keeps its column.</summary>
    private static void WriteEdges(CellChange change, List<EdgeRow> rows)
    {
        var table = change.Table;
        var oldLines = new List<int> { 0 };
        foreach (var width in change.Widths) oldLines.Add(oldLines[^1] + width);

        var positions = new SortedSet<int> { 0 };
        foreach (var row in rows)
        {
            int at = row.Left;
            positions.Add(at);
            foreach (var cell in row.Cells) positions.Add(at += cell.Width);
        }
        // Edges a hair apart are one grid line, at the old line when there is one.
        var lineOf = new Dictionary<int, int>();
        var lines = new List<int>();
        var near = new List<int>();
        void Close()
        {
            if (near.Count == 0) return;
            int line = near.FirstOrDefault(oldLines.Contains, near[0]);
            foreach (var position in near) lineOf[position] = lines.Count;
            lines.Add(line);
            near.Clear();
        }
        foreach (var position in positions)
        {
            if (near.Count > 0 && position - near[0] > EdgeToleranceTwips) Close();
            near.Add(position);
        }
        Close();

        var grid = table.Element(W.tblGrid)!;
        var oldColumns = grid.Elements(W.gridCol).ToList();
        var byLeft = new Dictionary<int, XElement>();
        for (int c = 0; c < oldColumns.Count && c < oldLines.Count; c++) byLeft.TryAdd(oldLines[c], oldColumns[c]);
        var columns = new List<XElement>();
        for (int c = 0; c + 1 < lines.Count; c++)
        {
            if (!byLeft.Remove(lines[c], out var column))
            {
                column = new XElement(W.gridCol);
                UnidHelper.AssignToSelfAndDescendants(column);
            }
            column.SetAttributeValue(W._w, lines[c + 1] - lines[c]);
            columns.Add(column);
        }
        grid.RemoveNodes();
        grid.Add(columns);

        foreach (var row in rows)
        {
            int at = row.Left;
            int first = lineOf[at];
            foreach (var (tc, was, width) in row.Cells)
            {
                int span = lineOf[at + width] - lineOf[at];
                at += width;
                EachCellProperties(tc, properties =>
                {
                    SetGridSpanProperty(properties, span);
                    ScaleCellWidth(properties, was, width);
                }, create: span > 1);
            }
            SetRowOmission(row.Row, W.gridBefore, W.wBefore, first, lines[first]);
            SetRowOmission(row.Row, W.gridAfter, W.wAfter, lines.Count - 1 - lineOf[at], lines[^1] - lines[lineOf[at]]);
        }

        int growth = lines[^1] - oldLines[^1];
        if (growth != 0 && table.Element(W.tblPr)?.Element(W.tblW) is { } tblW
            && (string?)tblW.Attribute(W.type) == "dxa"
            && WordprocessingMLUtil.AttributeToTwips(tblW.Attribute(W._w)) is > 0 and var wide)
            tblW.SetAttributeValue(W._w, Math.Max(1, wide + growth));
    }

    /// <summary>The cell's properties, and those a pending property change would bring back: the grid
    /// it stands in is the same for both.</summary>
    private static void EachCellProperties(XElement tc, Action<XElement> change, bool create)
    {
        var properties = create ? GetOrCreateTcPr(tc) : tc.Element(W.tcPr);
        if (properties is null) return;
        change(properties);
        if (properties.Element(W.tcPrChange)?.Element(W.tcPr) is { } previous) change(previous);
    }

    /// <summary>A stated width follows the cell's; an automatic one stays automatic.</summary>
    private static void ScaleCellWidth(XElement properties, int was, int width)
    {
        if (was == width || properties.Element(W.tcW) is not { } tcW) return;
        var type = (string?)tcW.Attribute(W.type);
        if (type == "dxa") tcW.SetAttributeValue(W._w, width);
        else if (type == "pct" && was > 0
                 && int.TryParse((string?)tcW.Attribute(W._w), NumberStyles.Integer, CultureInfo.InvariantCulture, out var share))
            tcW.SetAttributeValue(W._w, (int)Math.Round((double)share * width / was));
    }

    private static void SetRowOmission(XElement row, XName count, XName width, int columns, int twips)
    {
        void Write(XElement trPr)
        {
            trPr.Elements(count).Remove();
            trPr.Elements(width).Remove();
            if (columns <= 0) return;
            SetChildInOrder(trPr, new XElement(count, new XAttribute(W.val, columns)), TrPrChildOrder);
            SetChildInOrder(trPr, new XElement(width, new XAttribute(W._w, twips), new XAttribute(W.type, "dxa")),
                TrPrChildOrder);
        }
        var properties = row.Element(W.trPr);
        if (properties is null && columns <= 0) return;
        properties ??= GetOrCreateTrPr(row);
        Write(properties);
        if (properties.Element(W.trPrChange)?.Element(W.trPr) is { } previous) Write(previous);
        if (!properties.HasElements) properties.Remove();
    }

    /// <summary>w:trPr follows a row's w:tblPrEx, and is its first child without one.</summary>
    private static XElement GetOrCreateTrPr(XElement row)
    {
        if (row.Element(W.trPr) is { } trPr) return trPr;
        trPr = new XElement(W.trPr);
        if (row.Element(W.tblPrEx) is { } exceptions) exceptions.AddAfterSelf(trPr);
        else row.AddFirst(trPr);
        return trPr;
    }

    /// <summary>The merge parts that already stand alone (a continuation under no cell of its merge,
    /// a start with nothing under it), which are not this change's to mend, and the starts of merges
    /// that hold.</summary>
    private static HashSet<XElement> LooseMergeCells(XElement table, out HashSet<XElement> merged)
    {
        var spans = TableGridModel.VerticalMergeSpans(table);
        merged = spans.Where(pair => pair.Value > 1).Select(pair => pair.Key).ToHashSet();
        return WordprocessingMLUtil.TableRows(table).SelectMany(WordprocessingMLUtil.RowCells)
            .Where(cell => VMergeRestart(cell) is not null
                && (!spans.TryGetValue(cell, out var span) || span == 1)).ToHashSet();
    }

    /// <summary>After cells moved: a continuation that no longer stands under its merge starts one of
    /// its own when the next row goes on with it, and is a plain cell otherwise; a start with nothing
    /// left under it is a plain cell. <paramref name="loose"/> cells were that way before.</summary>
    private static void SettleVerticalMerges(XElement table, HashSet<XElement> loose, HashSet<XElement> merged)
    {
        List<GridCell> above = new();
        foreach (var row in WordprocessingMLUtil.TableRows(table))
        {
            var cells = RowGrid(row);
            foreach (var cell in cells)
                if (VMergeRestart(cell.Tc) == false && !loose.Contains(cell.Tc)
                    && !above.Any(a => a.Start == cell.Start && a.Span == cell.Span && VMergeRestart(a.Tc) is not null))
                {
                    SetVMerge(cell.Tc, restart: true);
                    merged.Add(cell.Tc);
                }
            above = cells;
        }
        var spans = TableGridModel.VerticalMergeSpans(table);
        foreach (var start in merged)
            if (spans.TryGetValue(start, out var span) && span == 1) SetVMerge(start, null);
    }

    // ── Along the row ─────────────────────────────────────────────────────────────────────

    private EditResult? InsertCellsRight(CellChange change, List<XElement> cells)
    {
        var selected = cells.ToHashSet();
        int most = change.Rows.Max(row => WordprocessingMLUtil.RowCells(row).Count()
            + WordprocessingMLUtil.RowCells(row).Count(selected.Contains));
        if (most > MaxTableColumns) return TooManyColumns(change);
        change.Apply = () =>
        {
            var edges = ReadEdges(change, change.Rows);
            foreach (var row in edges)
            {
                var chosen = row.Cells.Where(cell => selected.Contains(cell.Tc)).ToList();
                if (chosen.Count == 0) continue;
                var first = chosen[0].Tc;
                int at = row.Cells.FindIndex(cell => cell.Tc == first);
                foreach (var like in chosen)
                {
                    var added = NewCellFor(like.Tc);
                    first.AddBeforeSelf(added);
                    row.Cells.Insert(at++, (added, like.Width, like.Width));
                    change.Created.Add(added);
                }
            }
            WriteEdges(change, edges);
        };
        return null;
    }

    private EditResult? DeleteCellsLeft(CellChange change, List<XElement> cells)
    {
        var selected = cells.ToHashSet();
        change.Leaving.AddRange(cells);
        change.Apply = () =>
        {
            var edges = ReadEdges(change, change.Rows);
            foreach (var row in edges.ToList())
            {
                row.Cells.RemoveAll(cell => selected.Contains(cell.Tc));
                if (row.Cells.Count > 0) continue;
                edges.Remove(row);
                row.Row.Remove();
            }
            foreach (var cell in cells) if (cell.Parent is not null) DetachCell(cell);
            if (edges.Count > 0) WriteEdges(change, edges);
        };
        return null;
    }

    // ── Along the column ──────────────────────────────────────────────────────────────────

    /// <summary>The cells of each row, from the first selected one down, that stand in the selection's
    /// columns; an error when a row's cells do not end where the selection's do, or a content control
    /// holds one of them.</summary>
    private EditResult? ColumnBand(CellChange change, List<XElement> cells, out int first, out int count,
        out List<List<XElement>> band)
    {
        var selected = cells.ToHashSet();
        band = new List<List<XElement>>();
        var shapes = change.Rows.Select(RowGrid).ToList();
        var mine = shapes.SelectMany(row => row).Where(cell => selected.Contains(cell.Tc)).ToList();
        int start = mine.Min(cell => cell.Start), end = mine.Max(cell => cell.End);
        first = shapes.FindIndex(row => row.Any(cell => selected.Contains(cell.Tc)));
        count = shapes.FindLastIndex(row => row.Any(cell => selected.Contains(cell.Tc))) - first + 1;
        for (int r = first; r < change.Rows.Count; r++)
        {
            var slice = shapes[r].Where(cell => cell.End > start && cell.Start < end).ToList();
            if (slice.Count == 0 || slice[0].Start != start || slice[^1].End != end)
                return MergeFail($"row {r + 1}'s cells do not line up with the selected cells", change.AnchorId);
            if (slice.Any(cell => cell.Tc.Parent != change.Rows[r]))
                return MergeFail($"a content control holds a cell of row {r + 1}", change.AnchorId);
            band.Add(slice.Select(cell => cell.Tc).ToList());
        }
        return null;
    }

    /// <summary>Put <paramref name="content"/> where <paramref name="band"/>'s cells stand, row for row.</summary>
    private static void RefillBand(List<List<XElement>> band, List<List<XElement>> content)
    {
        var places = band.Select(slice =>
        {
            var place = new XElement(W.tc);
            slice[0].AddBeforeSelf(place);
            return place;
        }).ToList();
        foreach (var tc in band.SelectMany(slice => slice)) tc.Remove();
        for (int r = 0; r < places.Count; r++)
        {
            places[r].AddAfterSelf(content[r]);
            places[r].Remove();
        }
    }

    private static bool IsBlankCell(XElement tc) =>
        VMergeRestart(tc) is null && CellBlocks(tc) is { Count: 1 } blocks && IsEmptyBlock(blocks[0]);

    private EditResult? InsertCellsDown(CellChange change, List<XElement> cells)
    {
        if (ColumnBand(change, cells, out _, out int count, out var band) is { } err) return err;
        // Empty cells at the table's end take the last cells moved down; what is left needs new rows.
        int blank = 0;
        while (blank < count && blank < band.Count - count && band[band.Count - 1 - blank].All(IsBlankCell)) blank++;
        change.Leaving.AddRange(band.Skip(band.Count - blank).SelectMany(slice => slice));
        change.Apply = () =>
        {
            var last = change.Rows[^1];
            var lastBand = band[^1].ToHashSet();
            for (int added = 0; added < count - blank; added++)
            {
                var row = NewRowShellLike(last);
                var slice = new List<XElement>();
                foreach (var like in WordprocessingMLUtil.RowCells(last))
                {
                    var tc = NewCellFor(like);
                    row.Add(tc);
                    if (lastBand.Contains(like)) slice.Add(tc);
                }
                UnidHelper.AssignToSelfAndDescendants(row);
                WordprocessingMLUtil.TableRows(change.Table).Last().AddAfterSelf(row);
                band.Add(slice);
            }
            var content = band.Take(count).Select(slice => slice.Select(like => NewCellFor(like)).ToList())
                .Concat(band.Take(band.Count - count)).ToList();
            change.Created.AddRange(content.Take(count).SelectMany(slice => slice));
            RefillBand(band, content);
        };
        return null;
    }

    private EditResult? DeleteCellsUp(CellChange change, List<XElement> cells)
    {
        if (ColumnBand(change, cells, out _, out int count, out var band) is { } err) return err;
        change.Leaving.AddRange(band.Take(count).SelectMany(slice => slice));
        change.Apply = () =>
        {
            var content = band.Skip(count)
                .Concat(band.Skip(Math.Max(0, band.Count - count)).Select(slice => slice.Select(like => NewCellFor(like)).ToList()))
                .ToList();
            RefillBand(band, content);
        };
        return null;
    }

    // ── Splitting ─────────────────────────────────────────────────────────────────────────

    private static EditResult TooManyColumns(CellChange change) =>
        MergeFail($"a table can have at most {MaxTableColumns} columns", change.AnchorId);

    private EditResult? SplitCellInto(CellChange change, List<XElement> run, int rows, int columns)
    {
        // The cell's own rows: more than one for a cell merged over them.
        int height = run.Count;
        if (height > 1 && height % rows != 0)
            return MergeFail($"a cell merged over {height} rows can be split into rows only by a divisor of {height}",
                change.AnchorId);
        int width = RowGrid(run[0].Ancestors(W.tr).First()).Where(cell => cell.Tc == run[0])
            .Select(cell => SumGridWidths(change.Widths, cell.Start, cell.End)).First();
        if (width / columns <= EdgeToleranceTwips)
            return MergeFail($"the cell is too narrow for {columns} columns", change.AnchorId);

        change.Apply = () =>
        {
            var lead = run[0];
            var edges = ReadEdges(change, change.Rows);
            var pieces = run.Select(_ => new List<XElement>()).ToList(); // each of the run's rows, left to right
            for (int r = 0; r < height; r++)
            {
                var tc = run[r];
                var row = edges.First(e => e.Cells.Any(cell => cell.Tc == tc));
                int at = row.Cells.FindIndex(cell => cell.Tc == tc);
                row.Cells.RemoveAt(at);
                var tail = tc;
                for (int c = 0; c < columns; c++)
                {
                    var piece = tc;
                    if (c > 0)
                    {
                        piece = NewCellFor(tc);
                        SetVMerge(piece, VMergeRestart(tc));
                        tail.AddAfterSelf(piece);
                        change.Created.Add(piece);
                    }
                    int left = (int)((long)width * c / columns), right = (int)((long)width * (c + 1) / columns);
                    row.Cells.Insert(at + c, (piece, width, right - left));
                    pieces[r].Add(piece);
                    tail = piece;
                }
            }
            SpreadBlocks(lead, pieces[0]);
            if (columns > 1) WriteEdges(change, edges);
            if (rows == 1) return;

            if (height > 1)
            {
                // The merge's own rows are the new cells' rows.
                int each = height / rows;
                for (int r = 0; r < height; r++)
                    foreach (var piece in pieces[r])
                        SetVMerge(piece, r % each != 0 ? false : each > 1 ? true : null);
                foreach (var piece in pieces.Where((_, r) => r > 0 && r % each == 0).SelectMany(row => row))
                {
                    if (IsEmptyBlock(piece.Elements().Last())) piece.Elements().Last().ReplaceWith(NewParagraphLike(lead));
                    if (!change.Created.Contains(piece)) change.Created.Add(piece);
                }
                return;
            }

            var home = lead.Ancestors(W.tr).First();
            if (home.Element(W.trPr)?.Element(W.trHeight) is { } trHeight
                && WordprocessingMLUtil.AttributeToTwips(trHeight.Attribute(W.val)) is > 0 and var tall)
                trHeight.SetAttributeValue(W.val, Math.Max(1, tall / rows));
            var split = pieces[0].ToHashSet();
            var below = home;
            for (int added = 1; added < rows; added++)
            {
                var row = NewRowShellLike(home);
                if (home.Element(W.trPr)?.Element(W.tblHeader) is { } header)
                    SetChildInOrder(GetOrCreateTrPr(row), new XElement(header), TrPrChildOrder);
                foreach (var like in WordprocessingMLUtil.RowCells(home))
                {
                    var tc = NewCellFor(like);
                    if (split.Contains(like)) change.Created.Add(tc);
                    else SetVMerge(tc, restart: false);
                    row.Add(tc);
                }
                UnidHelper.AssignToSelfAndDescendants(row);
                below.AddAfterSelf(row);
                below = row;
            }
            foreach (var other in WordprocessingMLUtil.RowCells(home).Where(cell => !split.Contains(cell)))
                if (VMergeRestart(other) is null) SetVMerge(other, restart: true);
        };
        return null;
    }

    /// <summary>Spread the cell's paragraphs and tables over <paramref name="cells"/> (the cell itself
    /// first), in order and evenly, the first cells taking one more when they do not divide.</summary>
    private void SpreadBlocks(XElement lead, List<XElement> cells)
    {
        if (cells.Count < 2) return;
        // A table keeps the paragraph after it: a cell must not end with a table. Anything that is
        // not a block of its own (a bookmark's end) stays with the block before it.
        var units = new List<List<XElement>>();
        XElement? previous = null;
        foreach (var block in CellBlocks(lead))
        {
            bool starts = block.Name == W.p || block.Name == W.tbl || block.Name == W.sdt || block.Name == W.customXml;
            if (units.Count == 0 || (starts && previous?.Name != W.tbl)) units.Add(new List<XElement>());
            units[^1].Add(block);
            if (starts) previous = block;
        }
        int each = units.Count / cells.Count, more = units.Count % cells.Count, next = 0;
        for (int c = 0; c < cells.Count; c++)
        {
            var share = units.Skip(next).Take(each + (c < more ? 1 : 0)).SelectMany(unit => unit).ToList();
            next += each + (c < more ? 1 : 0);
            if (c == 0 || share.Count == 0) continue;
            foreach (var block in share) block.Remove();
            foreach (var block in CellBlocks(cells[c])) block.Remove();
            cells[c].Add(share);
        }
    }

    // ── Borders of some cells ─────────────────────────────────────────────────────────────

    /// <summary>
    /// Set the borders of the cells <paramref name="cellAnchorIds"/> alone (<c>w:tcBorders</c>), as
    /// Word does for selected cells: all their edges, those around them as a group
    /// (<see cref="TableBorderScope.Outside"/>) or those between them. The cell across an edge gets the
    /// same line on its side, or its own would still show. Style "none" removes the lines;
    /// "inherit" takes the cells' own setting away, so that the table's borders show there. All cells
    /// must be in one table. One undo step; with changes tracked, a property change on each cell.
    /// </summary>
    public EditResult SetCellBorders(IReadOnlyList<string> cellAnchorIds, TableBorderSpec? spec = null)
    {
        ArgumentNullException.ThrowIfNull(cellAnchorIds);
        if (ResolveCells(cellAnchorIds, out var cells, out var tbl, out var target) is { } err) return err;
        var s = spec ?? new TableBorderSpec();
        if (s.Size is < 0)
            return EditResult.Fail(EditErrorCode.InvalidTableStyling,
                "border size (eighths of a point) must be >= 0", cellAnchorIds[0]);

        // Each edge once for each of the two cells it lies between.
        var selected = cells.ToHashSet();
        var rows = WordprocessingMLUtil.TableRows(tbl!).Select(RowGrid).ToList();
        var edges = new HashSet<(XElement Tc, XName Side)>();
        void Edge(GridCell cell, XName side, IEnumerable<GridCell> across, XName back)
        {
            var others = across.ToList();
            bool inside = others.Count > 0 && others.All(other => selected.Contains(other.Tc));
            if (s.Scope == TableBorderScope.Inside ? !inside : s.Scope == TableBorderScope.Outside && inside) return;
            edges.Add((cell.Tc, side));
            // (a neighbor reaching past this cell keeps its line: it is one line along the whole of it)
            foreach (var other in others)
                if (side == W.left || side == W.right || (other.Start >= cell.Start && other.End <= cell.End))
                    edges.Add((other.Tc, back));
        }
        IEnumerable<GridCell> Across(int row, GridCell cell) => row < 0 || row >= rows.Count
            ? Enumerable.Empty<GridCell>()
            : rows[row].Where(other => other.Start < cell.End && cell.Start < other.End);
        for (int r = 0; r < rows.Count; r++)
            foreach (var cell in rows[r].Where(cell => selected.Contains(cell.Tc)))
            {
                Edge(cell, W.left, rows[r].Where(other => other.End == cell.Start), W.right);
                Edge(cell, W.right, rows[r].Where(other => other.Start == cell.End), W.left);
                // (between the rows of one merged cell there is no line)
                if (VMergeRestart(cell.Tc) != false) Edge(cell, W.top, Across(r - 1, cell), W.bottom);
                if (!Across(r + 1, cell).Any(other => VMergeRestart(other.Tc) == false && other.Start == cell.Start
                        && other.Span == cell.Span && VMergeRestart(cell.Tc) is not null))
                    Edge(cell, W.bottom, Across(r + 1, cell), W.top);
                // A merged cell's foot is the last row's; what draws the cell reads its first.
                else if (VMergeRestart(cell.Tc) == true)
                {
                    var (_, last) = VerticalRun(WordprocessingMLUtil.TableRows(tbl!).ToList(), r, cell);
                    Edge(cell, W.bottom, Across(last + 1, cell), W.top);
                }
            }

        var changed = edges.Select(edge => edge.Tc).Distinct().ToList();
        if (RefuseNestedTrackedPropertyChange(changed.Select(cell => (cell.Element(W.tcPr), W.tcPrChange)),
                cellAnchorIds[0]) is { } pending)
            return pending;
        var tracked = _trackedChanges == TrackedChangeMode.RenderInline;
        var old = changed.ToDictionary(cell => cell, cell => new XElement(cell.Element(W.tcPr) ?? new XElement(W.tcPr)));
        bool inherit = string.Equals(s.Style, "inherit", StringComparison.OrdinalIgnoreCase);
        bool none = string.Equals(s.Style, "none", StringComparison.OrdinalIgnoreCase);

        _history.RecordPreOp(TakeSnapshot());
        try
        {
            foreach (var (tc, side) in edges)
            {
                var borders = tc.Element(W.tcPr)?.Element(W.tcBorders);
                borders?.Elements().Where(e => e.Name == side || (side == W.left && e.Name == W.start)
                    || (side == W.right && e.Name == W.end)).Remove();
                if (inherit)
                {
                    if (borders is { HasElements: false }) borders.Remove();
                    continue;
                }
                if (borders is null)
                    SetChildInOrder(GetOrCreateTcPr(tc), borders = new XElement(W.tcBorders), TcPrChildOrder);
                SetChildInOrder(borders, none
                    ? new XElement(side, new XAttribute(W.val, "nil"))
                    : new XElement(side,
                        new XAttribute(W.val, string.IsNullOrEmpty(s.Style) ? "single" : s.Style),
                        new XAttribute(W.sz, s.Size ?? 4),
                        new XAttribute(W.space, 0),
                        new XAttribute(W.color, string.IsNullOrEmpty(s.Color) ? "auto" : s.Color)),
                    TblBordersEdgeOrder);
            }
            if (tracked)
            {
                var author = _revisionAuthor ?? "docxodus";
                var date = NextTrackedFormatRevisionDate();
                foreach (var (cell, before) in old)
                    if (cell.Element(W.tcPr) is { } tcPr)
                        TrackPropertyMutation(tcPr, before, W.tcPrChange, author, date, W.cellIns, W.cellDel, W.cellMerge);
            }
            return TableStyleResult(target!);
        }
        catch (Exception ex)
        {
            return FailInternal(ex, cellAnchorIds[0]);
        }
    }

    // ── Text direction ────────────────────────────────────────────────────────────────────

    /// <summary>
    /// Turn the text of the cells <paramref name="cellAnchorIds"/> (Word's *Text Direction*). A row
    /// with a turned cell is at least 1134 twips high and does not break across pages, as Word makes
    /// it, because turned text does not make its row higher; a cell merged over several rows leaves
    /// them as they are. A paragraph without an indent or a list gets 113 twips left and right, which
    /// turning it back to horizontal takes away; the rows then stay as they are. All cells must be in
    /// one table. One undo step; with changes tracked, a property change on each cell, row and paragraph.
    /// </summary>
    public EditResult SetCellTextDirection(IReadOnlyList<string> cellAnchorIds, TableTextDirection direction)
    {
        ArgumentNullException.ThrowIfNull(cellAnchorIds);
        if (ResolveCells(cellAnchorIds, out var cells, out var tbl, out var target) is { } err) return err;
        var rows = direction == TableTextDirection.Horizontal
            ? new List<XElement>()
            : cells.Where(cell => VMergeRestart(cell) is null).Select(cell => cell.Ancestors(W.tr).First()).Distinct().ToList();
        var paragraphs = cells.Where(cell => VMergeRestart(cell) != false).Elements(W.p)
            .Where(p => HasTurnedTextIndent(p) == (direction == TableTextDirection.Horizontal)
                && (direction == TableTextDirection.Horizontal || TakesTurnedTextIndent(p))).ToList();
        if (RefuseNestedTrackedPropertyChange(cells.Select(cell => (cell.Element(W.tcPr), W.tcPrChange))
                .Concat(rows.Select(row => (row.Element(W.trPr), W.trPrChange)))
                .Concat(paragraphs.Select(p => (p.Element(W.pPr), W.pPrChange))), cellAnchorIds[0]) is { } pending)
            return pending;
        var tracked = _trackedChanges == TrackedChangeMode.RenderInline;
        var oldCells = cells.ToDictionary(cell => cell, cell => new XElement(cell.Element(W.tcPr) ?? new XElement(W.tcPr)));
        var oldRows = rows.ToDictionary(row => row, row => new XElement(row.Element(W.trPr) ?? new XElement(W.trPr)));
        var oldParagraphs = paragraphs.ToDictionary(p => p, p => new XElement(p.Element(W.pPr) ?? new XElement(W.pPr)));
        // Horizontal is Word's default, written as no w:textDirection, unless the table style turns it.
        var styleTurns = (string?)TableStyleSetting(tbl!, W.tcPr, W.textDirection)?.Attribute(W.val) is not (null or "lrTb");

        _history.RecordPreOp(TakeSnapshot());
        try
        {
            foreach (var cell in cells.Where(cell => VMergeRestart(cell) != false))
            {
                if (direction == TableTextDirection.Horizontal && !styleTurns)
                    cell.Element(W.tcPr)?.Elements(W.textDirection).Remove();
                else SetChildInOrder(GetOrCreateTcPr(cell), new XElement(W.textDirection, new XAttribute(W.val,
                    direction switch
                    {
                        TableTextDirection.Down => "tbRl",
                        TableTextDirection.Up => "btLr",
                        _ => "lrTb",
                    })), TcPrChildOrder);
            }
            foreach (var paragraph in paragraphs)
            {
                if (direction == TableTextDirection.Horizontal) paragraph.Element(W.pPr)!.Elements(W.ind).Remove();
                else
                {
                    var pPr = paragraph.Element(W.pPr);
                    if (pPr is null) { pPr = new XElement(W.pPr); paragraph.AddFirst(pPr); }
                    SetPPrChildInOrder(pPr, new XElement(W.ind,
                        new XAttribute(W.left, TurnedTextIndentTwips), new XAttribute(W.right, TurnedTextIndentTwips)));
                }
            }
            foreach (var row in rows)
            {
                var trPr = GetOrCreateTrPr(row);
                SetChildInOrder(trPr, new XElement(W.cantSplit), TrPrChildOrder);
                var height = trPr.Element(W.trHeight);
                if (height is null)
                    SetChildInOrder(trPr, new XElement(W.trHeight, new XAttribute(W.val, TurnedTextRowHeightTwips)), TrPrChildOrder);
                else if ((WordprocessingMLUtil.AttributeToTwips(height.Attribute(W.val)) ?? 0) < TurnedTextRowHeightTwips)
                    height.SetAttributeValue(W.val, TurnedTextRowHeightTwips);
            }
            if (tracked)
            {
                var author = _revisionAuthor ?? "docxodus";
                var date = NextTrackedFormatRevisionDate();
                foreach (var (cell, old) in oldCells)
                    if (cell.Element(W.tcPr) is { } tcPr)
                        TrackPropertyMutation(tcPr, old, W.tcPrChange, author, date, W.cellIns, W.cellDel, W.cellMerge);
                foreach (var (row, old) in oldRows)
                    TrackPropertyMutation(GetOrCreateTrPr(row), old, W.trPrChange, author, date, W.ins, W.del);
                foreach (var (paragraph, old) in oldParagraphs)
                    if (paragraph.Element(W.pPr) is { } pPr)
                        TrackPropertyMutation(pPr, old, W.pPrChange, author, date, W.rPr, W.sectPr);
            }
            return TableStyleResult(target!);
        }
        catch (Exception ex)
        {
            return FailInternal(ex, cellAnchorIds[0]);
        }
    }

    private static bool HasTurnedTextIndent(XElement paragraph) =>
        paragraph.Element(W.pPr)?.Element(W.ind) is { } ind
        && ind.Attributes().Count(a => a.Name.Namespace == W.w) == 2
        && (string?)ind.Attribute(W.left) == TurnedTextIndentTwips
        && (string?)ind.Attribute(W.right) == TurnedTextIndentTwips;

    private static bool TakesTurnedTextIndent(XElement paragraph) =>
        paragraph.Element(W.pPr) is not { } pPr || (pPr.Element(W.ind) is null && pPr.Element(W.numPr) is null);

    // ── AutoFit ───────────────────────────────────────────────────────────────────────────

    /// <summary>
    /// Word's *AutoFit* for the table containing <paramref name="cellAnchorId"/>: columns as wide as
    /// their text (<see cref="TableAutoFit.Contents"/>: no stated widths, automatic layout), a table
    /// as wide as the text around it (<see cref="TableAutoFit.Window"/>: 100 percent, columns in
    /// proportion), or widths that text does not change (<see cref="TableAutoFit.Fixed"/>).
    /// <paramref name="columnWidthsTwips"/>, one positive value per column, are the widths the columns
    /// have then, as a caller that lays the table out knows them; null leaves the grid as it is. One
    /// undo step; with changes tracked, a property change on the grid, the table and each cell.
    /// </summary>
    public EditResult AutoFitTable(string cellAnchorId, TableAutoFit fit, IReadOnlyList<int>? columnWidthsTwips = null)
    {
        if (ResolveTableFor(cellAnchorId, out var tbl, out var target) is { } err) return err;
        int columns = GridColumnCount(tbl!);
        if (columnWidthsTwips is not null && (columnWidthsTwips.Count != columns || columnWidthsTwips.Any(w => w <= 0)))
            return EditResult.Fail(EditErrorCode.InvalidTableStyling,
                $"widths must list one positive twip value per column ({columns}); got {columnWidthsTwips.Count}", cellAnchorId);
        return ChangeTableWidths(tbl!, target!, cellAnchorId, () =>
        {
            EnsureGridColumnsForMutation(tbl!);
            var widths = columnWidthsTwips?.ToList() ?? KnownGridWidths(tbl!);
            var grid = tbl!.Element(W.tblGrid)!.Elements(W.gridCol).ToList();
            for (int c = 0; c < grid.Count; c++) grid[c].SetAttributeValue(W._w, widths[c]);
            int total = widths.Sum();

            var tblPr = GetOrCreateTblPr(tbl);
            foreach (var cell in WordprocessingMLUtil.TableRows(tbl).SelectMany(RowGrid))
            {
                int width = SumGridWidths(widths, cell.Start, cell.End);
                var (value, type) = fit switch
                {
                    TableAutoFit.Contents => (0, "auto"),
                    TableAutoFit.Window => ((int)Math.Round(5000.0 * width / total), "pct"),
                    _ => (width, "dxa"),
                };
                SetChildInOrder(GetOrCreateTcPr(cell.Tc),
                    new XElement(W.tcW, new XAttribute(W._w, value), new XAttribute(W.type, type)), TcPrChildOrder);
            }
            var stated = tblPr.Element(W.tblW);
            // A fixed table that was as wide as the text around it now has its own width.
            if (fit != TableAutoFit.Fixed || (string?)stated?.Attribute(W.type) is "pct" or "dxa")
                SetChildInOrder(tblPr, new XElement(W.tblW,
                    new XAttribute(W._w, fit switch { TableAutoFit.Contents => 0, TableAutoFit.Window => 5000, _ => total }),
                    new XAttribute(W.type, fit switch { TableAutoFit.Contents => "auto", TableAutoFit.Window => "pct", _ => "dxa" })),
                    TblPrChildOrder);
            if (fit == TableAutoFit.Fixed)
                SetChildInOrder(tblPr, new XElement(W.tblLayout, new XAttribute(W.type, "fixed")), TblPrChildOrder);
            else if ((string?)TableStyleSetting(tbl, W.tblPr, W.tblLayout)?.Attribute(W.type) == "fixed")
                SetChildInOrder(tblPr, new XElement(W.tblLayout, new XAttribute(W.type, "autofit")), TblPrChildOrder);
            else tblPr.Elements(W.tblLayout).Remove();
        });
    }
}
