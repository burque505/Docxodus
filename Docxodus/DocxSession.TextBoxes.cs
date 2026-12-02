// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Globalization;
using System.Linq;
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
}
