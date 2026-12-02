// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Docxodus.Internal;

namespace Docxodus;

/// <summary>Options for <see cref="DocxSession.InsertTextBox"/>. Sizes are points.</summary>
public sealed record TextBoxInsertOptions
{
    /// <summary>The box's width: 2.5 inches unless given.</summary>
    public double WidthPoints { get; init; } = 180;

    /// <summary>The box's height as written. The box is sized to its text (Word's "Resize shape to fit
    /// text"), so this is only where it starts: one line of text unless given.</summary>
    public double HeightPoints { get; init; } = 22;

    /// <summary>The box's first text: each line a paragraph. None: one empty paragraph.</summary>
    public string? Text { get; init; }

    /// <summary>Where the box stands and how the text wraps round it. Default: square wrap, at the
    /// left of the column, level with the top of the paragraph, above the part's other drawings.</summary>
    public FloatingImageLayout? FloatingLayout { get; init; }
}

/// <summary>Where a text box's text sits up and down in it (DrawingML <c>bodyPr/@anchor</c>).</summary>
public enum TextBoxVerticalAnchor { Top, Center, Bottom }

/// <summary>One DrawingML text box of the document, as <see cref="DocxSession.ListTextBoxes"/> reports it.
/// <see cref="AnchorId"/> and <see cref="Span"/> are where it is anchored in its paragraph;
/// <see cref="FirstParagraphAnchorId"/> is its own first paragraph. Sizes and insets are points; colors are
/// <c>RRGGBB</c>, <c>none</c>, or null where the shape's style or theme decides.</summary>
public sealed record TextBoxOccurrence(
    string Id, string OwningPartUri, string Scope, string AnchorId, CharSpan Span,
    string? FirstParagraphAnchorId, ImagePlacement Placement,
    bool CanMutate, string? UnsupportedReason,
    double? WidthPoints, double? HeightPoints, bool AutoFit,
    FloatingImageLayout? FloatingLayout, bool FloatingLayoutSupported,
    string? FillColor, string? LineColor, double? LineWidthPoints,
    double LeftInsetPoints, double TopInsetPoints, double RightInsetPoints, double BottomInsetPoints,
    TextBoxVerticalAnchor VerticalAnchor, bool HasFallback);

/// <summary>Changes for <see cref="DocxSession.SetTextBoxFormat"/>: every member left null stays as it is.
/// Colors are <c>RRGGBB</c> or <c>none</c>; sizes, insets and the line's width are points.</summary>
public sealed record TextBoxFormat
{
    public double? WidthPoints { get; init; }
    public double? HeightPoints { get; init; }
    /// <summary>Word's "Resize shape to fit text".</summary>
    public bool? AutoFit { get; init; }
    /// <summary>Position and wrapping (a floating box only).</summary>
    public FloatingImageLayout? FloatingLayout { get; init; }
    public string? FillColor { get; init; }
    public string? LineColor { get; init; }
    public double? LineWidthPoints { get; init; }
    public double? LeftInsetPoints { get; init; }
    public double? TopInsetPoints { get; init; }
    public double? RightInsetPoints { get; init; }
    public double? BottomInsetPoints { get; init; }
    public TextBoxVerticalAnchor? VerticalAnchor { get; init; }
}

public sealed partial class DocxSession
{
    private const string WordprocessingShapeUri = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

    /// <summary>
    /// Word's Insert &gt; Text Box: a floating box of text, anchored in the paragraph
    /// <paramref name="anchorId"/> at <paramref name="characterOffset"/> characters into its text. The box is
    /// written as Word 2010 and later write one (a DrawingML shape in <c>mc:AlternateContent</c>, which a
    /// reader that does not know it skips), white with a thin black border, sized to its text. The result
    /// names the box's first paragraph in <c>Created</c> (where the caret goes) and the anchoring paragraph
    /// in <c>Modified</c>. Refused inside a text box, a footnote, an endnote or a comment, where Word does not
    /// put one either. Under tracked changes the box is an insertion.
    /// </summary>
    public EditResult InsertTextBox(string anchorId, int characterOffset, TextBoxInsertOptions? options = null)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        options ??= new TextBoxInsertOptions();
        if (!(options.WidthPoints is > 0 and <= 1584) || !(options.HeightPoints is > 0 and <= 1584))
            return EditResult.Fail(EditErrorCode.InvalidImageLayout,
                "a text box's width and height must be more than 0 and at most 1584 points (22 inches)", anchorId);
        if (options.Text is not null && XmlText.ValidatePayload(options.Text, anchorId) is { } textError) return EditResult.Fail(textError);
        if (options.FloatingLayout is { } given && ValidateFloatingLayout(given) is { } layoutError) return layoutError;
        var target = FindAnchor(anchorId);
        if (target is null) return EditResult.Fail(EditErrorCode.AnchorNotFound, $"anchor not found: {anchorId}", anchorId);
        var paragraph = target.Resolve(_doc!);
        if (paragraph is null) return EditResult.Fail(EditErrorCode.AnchorNotFound, "element resolved null", anchorId);
        if (paragraph.Name != W.p)
            return EditResult.Fail(EditErrorCode.AnchorWrongKind,
                "InsertTextBox requires a paragraph/heading/list-item anchor", anchorId);
        if (paragraph.Ancestors().Any(a => a.Name == W.txbxContent || a.Name == W.footnote || a.Name == W.endnote
                || a.Name == W.comment))
            return EditResult.Fail(EditErrorCode.UnsupportedInlineBoundary,
                "a text box cannot go in a text box, a footnote, an endnote or a comment", anchorId);
        var textLength = ParagraphText(paragraph).Length;
        if (characterOffset < 0 || characterOffset > textLength)
            return EditResult.Fail(EditErrorCode.OffsetOutOfRange,
                $"offset {characterOffset} outside paragraph of length {textLength}", anchorId);
        if (ValidateImageInsertionBoundary(paragraph, characterOffset) is { } boundaryError)
            return EditResult.Fail(EditErrorCode.UnsupportedInlineBoundary,
                boundaryError.Replace("images", "a text box").Replace("image", "text box"), anchorId);
        var owner = OwnedPartRelationships.FindOwner(_doc!, paragraph);
        if (owner is null) return EditResult.Fail(EditErrorCode.InternalError, "paragraph has no owning story part", anchorId);

        _history.RecordPreOp(TakeSnapshot());
        try
        {
            var layout = options.FloatingLayout is { } chosen ? NormalizeWrapPolygon(chosen)
                : new FloatingImageLayout
                {
                    RelativeHeight = NextRelativeHeight(owner.Value),
                    // Word's text box: 0.05" above and below, 0.125" at the sides.
                    DistanceTopEmu = 45720, DistanceBottomEmu = 45720,
                    DistanceLeftEmu = 114300, DistanceRightEmu = 114300,
                };
            var paragraphs = (options.Text ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Split('\n')
                .Select(line => line.Length == 0 ? new XElement(W.p)
                    : new XElement(W.p, new XElement(W.r,
                        new XElement(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), line))))
                .ToArray();
            var choice = new XElement(MC.Choice, new XAttribute("Requires", "wps"),
                BuildTextBoxDrawing(NextDocumentPropertyId(), PointsToEmu(options.WidthPoints),
                    PointsToEmu(options.HeightPoints), layout, paragraphs));
            // The Requires token names a prefix: it must be bound where the choice is read.
            var root = owner.Value.Part.GetXDocument().Root!;
            var bound = root.GetNamespaceOfPrefix("wps");
            if (bound is null) root.SetAttributeValue(XNamespace.Xmlns + "wps", WPS.wps.NamespaceName);
            else if (bound != WPS.wps) choice.SetAttributeValue(XNamespace.Xmlns + "wps", WPS.wps.NamespaceName);
            var run = new XElement(W.r,
                new XElement(W.rPr, new XElement(W.noProof)),
                new XElement(MC.AlternateContent, choice));
            var inserted = _trackedChanges == TrackedChangeMode.RenderInline
                ? CreateRevisionEnvelope(W.ins, NewRevisionStamp(), run)
                : run;
            InsertInlineElementAtOffset(paragraph, characterOffset, inserted);
            UnidHelper.AssignToSelfAndDescendants(inserted);
            InvalidateProjectionCache();
            var first = AnchorForUnid((string?)paragraphs[0].Attribute(PtOpenXml.Unid), target.PartUri);
            return new EditResult
            {
                Success = true,
                Created = first is { } created ? new[] { created } : Array.Empty<Anchor>(),
                Modified = new[] { target.Anchor },
                Patch = PatchFor(target),
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex, anchorId);
        }
    }

    /// <summary>A floating DrawingML text box as Word writes one: a rectangle shape (<c>txBox</c>) filled
    /// white with a 0.75-point black line, Word's inner margins, top-aligned, resized to fit its text.</summary>
    private static XElement BuildTextBoxDrawing(uint docPrId, long widthEmu, long heightEmu,
        FloatingImageLayout layout, XElement[] paragraphs)
    {
        static XElement Color(string rgb) => new(A.solidFill, new XElement(A.srgbClr, new XAttribute("val", rgb)));
        var shape = new XElement(WPS.wsp,
            new XElement(WPS.cNvSpPr, new XAttribute("txBox", 1), new XElement(A.spLocks, new XAttribute("noChangeArrowheads", 1))),
            new XElement(WPS.spPr, new XAttribute("bwMode", "auto"),
                new XElement(A.xfrm,
                    new XElement(A.off, new XAttribute("x", 0), new XAttribute("y", 0)),
                    new XElement(A.ext, new XAttribute("cx", widthEmu), new XAttribute("cy", heightEmu))),
                new XElement(A.prstGeom, new XAttribute("prst", "rect"), new XElement(A.avLst)),
                Color("FFFFFF"),
                new XElement(A.ln, new XAttribute("w", 9525), Color("000000"),
                    new XElement(A.miter, new XAttribute("lim", 800000)))),
            new XElement(WPS.txbx, new XElement(W.txbxContent, paragraphs)),
            new XElement(WPS.bodyPr,
                new XAttribute("rot", 0), new XAttribute("vert", "horz"), new XAttribute("wrap", "square"),
                new XAttribute("lIns", 91440), new XAttribute("tIns", 45720),
                new XAttribute("rIns", 91440), new XAttribute("bIns", 45720),
                new XAttribute("anchor", "t"), new XAttribute("anchorCtr", 0),
                new XElement(A.spAutoFit)));
        var name = "Text Box " + docPrId.ToString(CultureInfo.InvariantCulture);
        var anchor = new XElement(WP.anchor,
            new XElement(WP.simplePos, new XAttribute("x", 0), new XAttribute("y", 0)),
            BuildHorizontalPosition(layout), BuildVerticalPosition(layout),
            new XElement(WP.extent, new XAttribute("cx", widthEmu), new XAttribute("cy", heightEmu)),
            new XElement(WP.effectExtent, new XAttribute("l", 0), new XAttribute("t", 0),
                new XAttribute("r", 0), new XAttribute("b", 0)),
            BuildWrap(layout),
            new XElement(WP.docPr, new XAttribute("id", docPrId), new XAttribute("name", name)),
            new XElement(WP.cNvGraphicFramePr, new XElement(A.graphicFrameLocks)),
            new XElement(A.graphic,
                new XElement(A.graphicData, new XAttribute("uri", WordprocessingShapeUri), shape)));
        ApplyFloatingAttributes(anchor, layout);
        return new XElement(W.drawing, anchor);
    }

    // ─── Listing, formatting and removing text boxes ─────────────────

    private sealed record TextBoxCandidate(OwnedPartRelationships.Owner Owner, XElement Outer,
        XElement Drawing, XElement Container, XElement Shape, TextBoxOccurrence Info);

    /// <summary>Every DrawingML text box of the stories <paramref name="scopes"/> names, in document order.
    /// Boxes in a group, linked boxes (text flowing from one to the next) and boxes inside deleted, moved or
    /// field-generated content are listed read-only. Legacy VML-only boxes are not listed.</summary>
    public IReadOnlyList<TextBoxOccurrence> ListTextBoxes(ProjectionScopes scopes = ProjectionScopes.All)
    {
        ThrowIfDisposed();
        return EnumerateTextBoxes(scopes).Select(candidate => candidate.Info).ToList();
    }

    private List<TextBoxCandidate> EnumerateTextBoxes(ProjectionScopes scopes)
    {
        _ = AnchorIndex();
        var result = new List<TextBoxCandidate>();
        foreach (var owner in OwnedPartRelationships.StoryParts(_doc!))
        {
            if (!scopes.IncludesScope(owner.Scope)) continue;
            var root = owner.Part.GetXDocument().Root;
            if (root is null) continue;
            var linkedStories = root.Descendants((WPS.wps + "linkedTxbx"))
                .Select(link => (string?)link.Attribute("id")).OfType<string>().ToHashSet(StringComparer.Ordinal);
            foreach (var drawing in root.Descendants(W.drawing).ToList())
            {
                if (drawing.Ancestors(MC.Fallback).Any() || drawing.Ancestors(W.txbxContent).Any()) continue;
                var container = drawing.Elements().FirstOrDefault(e => e.Name == WP.anchor || e.Name == WP.inline);
                var shape = container?.Element(A.graphic)?.Element(A.graphicData)?.Element(WPS.wsp);
                if (container is null || shape is null) continue;
                var box = shape.Element(WPS.txbx);
                var continuation = shape.Element((WPS.wps + "linkedTxbx"));
                if (box is null && continuation is null) continue;
                var paragraph = drawing.Ancestors(W.p).FirstOrDefault();
                var host = paragraph is null ? null : AnchorForElement(paragraph);
                if (paragraph is null || host is null) continue;
                var alternate = drawing.Parent?.Name == MC.Choice && drawing.Parent.Parent?.Name == MC.AlternateContent
                    ? drawing.Parent.Parent : null;
                var outer = alternate ?? drawing;
                string? reason = ImageContainerReason(outer, paragraph)?.Replace("image", "text box");
                if (alternate is not null && (alternate.Elements(MC.Choice).Count() != 1 || drawing.Parent!.Elements().Count() != 1))
                    reason ??= "text box shares its markup-compatibility choice with other content";
                if (continuation is not null || (box is not null && (string?)box.Attribute("id") is { } storyId
                        && linkedStories.Contains(storyId)))
                    reason ??= "linked text boxes (text flowing from one box to the next) are read-only";
                var extent = container.Element(WP.extent);
                if (extent is null || shape.Element(WPS.spPr)?.Element(A.xfrm)?.Element(A.ext) is null)
                    reason ??= "text box has no size to change";
                var (width, height) = ReadRenderedPoints(extent);
                var placement = container.Name == WP.anchor ? ImagePlacement.Floating : ImagePlacement.Inline;
                FloatingImageLayout? layout = null;
                bool layoutSupported = placement == ImagePlacement.Inline
                    || TryReadFloatingLayout(container, out layout, out _);
                var bodyPr = shape.Element(WPS.bodyPr);
                var spPr = shape.Element(WPS.spPr);
                double Inset(string name, long fallback) =>
                    (long.TryParse((string?)bodyPr?.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture,
                        out var emu) ? emu : fallback) / (double)EmusPerPoint;
                var line = spPr?.Element(A.ln);
                double? lineWidth = long.TryParse((string?)line?.Attribute("w"), NumberStyles.Integer,
                    CultureInfo.InvariantCulture, out var lineEmu) ? lineEmu / (double)EmusPerPoint : null;
                var firstParagraph = box?.Element(W.txbxContent)?.Elements(W.p).FirstOrDefault();
                var info = new TextBoxOccurrence(
                    $"tbx:{owner.Scope}:{UnidHelper.ReadOrDeriveUnid(outer)}",
                    owner.Part.Uri.ToString(), owner.Scope, host.Value.Id,
                    new CharSpan(ImageOffset(paragraph, outer), 0),
                    firstParagraph is null ? null : AnchorForElement(firstParagraph)?.Id,
                    placement, reason is null, reason, width, height,
                    bodyPr?.Element(A.spAutoFit) is not null,
                    layout, layoutSupported,
                    ShapeColor(spPr), ShapeColor(line), lineWidth,
                    Inset("lIns", 91440), Inset("tIns", 45720), Inset("rIns", 91440), Inset("bIns", 45720),
                    (string?)bodyPr?.Attribute("anchor") switch
                    {
                        "ctr" => TextBoxVerticalAnchor.Center,
                        "b" => TextBoxVerticalAnchor.Bottom,
                        _ => TextBoxVerticalAnchor.Top,
                    },
                    alternate?.Element(MC.Fallback) is not null);
                result.Add(new TextBoxCandidate(owner, outer, drawing, container, shape, info));
            }
        }
        return result;
    }

    /// <summary>The color an element's own fill says: <c>none</c>, <c>RRGGBB</c>, or null (a theme color,
    /// a gradient, or nothing said here, so the shape's style decides).</summary>
    private static string? ShapeColor(XElement? owner)
    {
        if (owner is null) return null;
        if (owner.Element(A.noFill) is not null) return "none";
        return (string?)owner.Element(A.solidFill)?.Element(A.srgbClr)?.Attribute("val") is { } rgb
            ? rgb.ToUpperInvariant() : null;
    }

    private static readonly Regex ShapeColorPattern = new("^(none|[0-9A-Fa-f]{6})$", RegexOptions.CultureInvariant);

    /// <summary>
    /// Format the text box <paramref name="textBoxId"/> (an id <see cref="ListTextBoxes"/> gave) as Word's Shape
    /// Format tab does: size, "Resize shape to fit text", position and wrapping, fill, outline, inner margins
    /// and where the text sits up and down. One undo step. A box Word also wrote in VML for older readers loses
    /// that copy, which would no longer match: every Word since 2010 reads the DrawingML box. As in Word, the
    /// change is not a tracked change.
    /// </summary>
    public EditResult SetTextBoxFormat(string textBoxId, TextBoxFormat format)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        if (format is null) return EditResult.Fail(EditErrorCode.InvalidImageLayout, "text box format is required");
        static bool Points(double? value, bool zeroAllowed) =>
            value is not { } v || (double.IsFinite(v) && (zeroAllowed ? v >= 0 : v > 0) && v <= 1584);
        if (!Points(format.WidthPoints, false) || !Points(format.HeightPoints, false)
            || !Points(format.LineWidthPoints, true) || !Points(format.LeftInsetPoints, true)
            || !Points(format.TopInsetPoints, true) || !Points(format.RightInsetPoints, true)
            || !Points(format.BottomInsetPoints, true))
            return EditResult.Fail(EditErrorCode.InvalidImageLayout,
                "a text box's sizes, inner margins and line width must be at most 1584 points (and its size more than 0)");
        if ((format.FillColor is { } fill && !ShapeColorPattern.IsMatch(fill))
            || (format.LineColor is { } lineColor && !ShapeColorPattern.IsMatch(lineColor)))
            return EditResult.Fail(EditErrorCode.InvalidImageLayout, "colors are RRGGBB or none");
        if (format.VerticalAnchor is { } anchorValue && !Enum.IsDefined(anchorValue))
            return EditResult.Fail(EditErrorCode.InvalidImageLayout, "unknown vertical anchor");
        if (format.FloatingLayout is { } given && ValidateFloatingLayout(given) is { } layoutError) return layoutError;
        var candidate = EnumerateTextBoxes(ProjectionScopes.All).FirstOrDefault(c => c.Info.Id == textBoxId);
        if (candidate is null) return EditResult.Fail(EditErrorCode.AnchorNotFound, $"text box not found: {textBoxId}");
        if (!candidate.Info.CanMutate)
            return EditResult.Fail(EditErrorCode.UnsupportedImageMarkup, candidate.Info.UnsupportedReason ?? "text box is read-only");
        if (format.FloatingLayout is not null
            && (candidate.Info.Placement != ImagePlacement.Floating || !candidate.Info.FloatingLayoutSupported))
            return EditResult.Fail(EditErrorCode.InvalidImageLayout,
                candidate.Info.Placement != ImagePlacement.Floating
                    ? "position and wrapping can only be set on a floating text box"
                    : "this text box's position uses markup that cannot be changed");
        var paragraph = candidate.Outer.Ancestors(W.p).First();
        var host = AnchorForElement(paragraph);
        _history.RecordPreOp(TakeSnapshot());
        try
        {
            candidate.Outer.Element(MC.Fallback)?.Remove();
            var shape = candidate.Shape;
            var spPr = shape.Element(WPS.spPr)!;
            var bodyPr = shape.Element(WPS.bodyPr);
            if (bodyPr is null)
            {
                bodyPr = new XElement(WPS.bodyPr);
                shape.Add(bodyPr);
            }
            if (format.WidthPoints is not null || format.HeightPoints is not null)
            {
                var extent = candidate.Container.Element(WP.extent)!;
                var transform = spPr.Element(A.xfrm)!.Element(A.ext)!;
                if (format.WidthPoints is { } w)
                {
                    extent.SetAttributeValue("cx", PointsToEmu(w));
                    transform.SetAttributeValue("cx", PointsToEmu(w));
                    candidate.Container.Element(WP14.sizeRelH)?.Remove();
                }
                if (format.HeightPoints is { } h)
                {
                    extent.SetAttributeValue("cy", PointsToEmu(h));
                    transform.SetAttributeValue("cy", PointsToEmu(h));
                    candidate.Container.Element(WP14.sizeRelV)?.Remove();
                }
            }
            if (format.AutoFit is { } autoFit)
            {
                bodyPr.Elements().Where(e => e.Name == A.spAutoFit || e.Name == A.noAutofit || e.Name == A.normAutofit)
                    .Remove();
                var fit = new XElement(autoFit ? A.spAutoFit : A.noAutofit);
                if (bodyPr.Element(A.prstTxWarp) is { } warp) warp.AddAfterSelf(fit);
                else bodyPr.AddFirst(fit);
            }
            if (format.FloatingLayout is { } layout)
                ApplyFloatingLayout(candidate.Container, NormalizeWrapPolygon(layout));
            if (format.FillColor is { } fillColor)
            {
                spPr.Elements().Where(IsShapeFill).Remove();
                var element = ShapeFill(fillColor);
                var before = spPr.Elements().FirstOrDefault(e => e.Name != A.xfrm && e.Name != A.custGeom && e.Name != A.prstGeom);
                if (before is not null) before.AddBeforeSelf(element);
                else spPr.Add(element);
            }
            if (format.LineColor is not null || format.LineWidthPoints is not null)
            {
                var line = spPr.Element(A.ln);
                if (line is null)
                {
                    line = new XElement(A.ln);
                    var after = spPr.Elements().LastOrDefault(e => e.Name == A.xfrm || e.Name == A.custGeom
                        || e.Name == A.prstGeom || IsShapeFill(e));
                    if (after is not null) after.AddAfterSelf(line);
                    else spPr.AddFirst(line);
                }
                if (format.LineWidthPoints is { } lineWidth) line.SetAttributeValue("w", PointsToEmu(lineWidth));
                if (format.LineColor is { } newLineColor)
                {
                    line.Elements().Where(e => e.Name == A.noFill || e.Name == A.solidFill || e.Name == A.gradFill
                        || e.Name == A.pattFill).Remove();
                    line.AddFirst(ShapeFill(newLineColor));
                }
            }
            if (format.LeftInsetPoints is { } left) bodyPr.SetAttributeValue("lIns", PointsToEmu(left));
            if (format.TopInsetPoints is { } top) bodyPr.SetAttributeValue("tIns", PointsToEmu(top));
            if (format.RightInsetPoints is { } right) bodyPr.SetAttributeValue("rIns", PointsToEmu(right));
            if (format.BottomInsetPoints is { } bottom) bodyPr.SetAttributeValue("bIns", PointsToEmu(bottom));
            if (format.VerticalAnchor is { } vertical)
                bodyPr.SetAttributeValue("anchor", vertical switch
                {
                    TextBoxVerticalAnchor.Center => "ctr",
                    TextBoxVerticalAnchor.Bottom => "b",
                    _ => "t",
                });
            UnidHelper.AssignToSelfAndDescendants(candidate.Outer);
            InvalidateProjectionCache();
            return new EditResult
            {
                Success = true,
                Modified = host is null ? Array.Empty<Anchor>() : new[] { host.Value },
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex);
        }
    }

    private static bool IsShapeFill(XElement e) =>
        e.Name == A.noFill || e.Name == A.solidFill || e.Name == A.gradFill || e.Name == A.blipFill
        || e.Name == A.pattFill || e.Name == A.grpFill;

    private static XElement ShapeFill(string color) => color == "none"
        ? new XElement(A.noFill)
        : new XElement(A.solidFill, new XElement(A.srgbClr, new XAttribute("val", color.ToUpperInvariant())));

    /// <summary>Delete the text box <paramref name="textBoxId"/> and its text. Under tracked changes it is a
    /// tracked deletion (removed outright if it was the author's own pending insertion). A linked box can be
    /// deleted, though not formatted.</summary>
    public EditResult RemoveTextBox(string textBoxId)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        var candidate = EnumerateTextBoxes(ProjectionScopes.All).FirstOrDefault(c => c.Info.Id == textBoxId);
        if (candidate is null) return EditResult.Fail(EditErrorCode.AnchorNotFound, $"text box not found: {textBoxId}");
        if (!candidate.Info.CanMutate && candidate.Info.UnsupportedReason is { } reason
            && !reason.StartsWith("linked", StringComparison.Ordinal))
            return EditResult.Fail(EditErrorCode.UnsupportedImageMarkup, reason);
        var paragraph = candidate.Outer.Ancestors(W.p).First();
        var host = AnchorForElement(paragraph);
        _history.RecordPreOp(TakeSnapshot());
        try
        {
            var outer = candidate.Outer;
            if (_trackedChanges == TrackedChangeMode.RenderInline
                && OwnPendingInsertion(outer, _revisionAuthor ?? "docxodus") is null)
            {
                var run = IsolateImageRun(outer);
                var deleted = CreateRevisionEnvelope(W.del, NewRevisionStamp());
                run.ReplaceWith(deleted);
                deleted.Add(run);
            }
            else RemoveImageElement(outer);
            InvalidateProjectionCache();
            return new EditResult
            {
                Success = true,
                Modified = host is null ? Array.Empty<Anchor>() : new[] { host.Value },
            };
        }
        catch (Exception ex)
        {
            return FailInternal(ex);
        }
    }
}
