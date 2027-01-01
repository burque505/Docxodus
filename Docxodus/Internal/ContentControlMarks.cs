// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;

namespace Docxodus.Internal;

/// <summary>
/// The marks <see cref="WmlToHtmlConverterSettings.StampContentControls"/> puts on the text of content controls. The
/// converter removes the controls before it renders, so what an editor needs of them travels on each run: the controls the
/// run is in, outermost first, by the Unid their anchors have; and for each one its kind with its flags, joined by dots:
/// <list type="bullet">
/// <item>the kind: <c>text</c>, <c>rich</c>, <c>date</c>, <c>list</c>, <c>combo</c>, <c>check</c>, <c>picture</c>,
/// <c>repeat</c>, <c>item</c>, <c>group</c> or <c>other</c>;</item>
/// <item><c>hint</c>, it shows its placeholder, and no text beside one struck through; <c>multi</c>, plain text of several lines; <c>locked</c>, its content
/// cannot be changed, as a group's never can; <c>kept</c>, it cannot be deleted; <c>block</c>, it is around the paragraph,
/// not in it.</item>
/// </list>
/// A building block's control, as a table of contents or a page number is in, is left out: its text is edited like any
/// other. So is one struck through as a whole (in a <c>w:del</c>): it is gone, and nothing goes in it any more.
/// </summary>
internal static class ContentControlMarks
{
    private static readonly XName Lock = W.w + "lock";

    /// <summary>The controls around <paramref name="block"/>, outermost first.</summary>
    internal static IReadOnlyList<XElement> Around(XElement block) =>
        block.Ancestors().TakeWhile(a => a.Name != W.txbxContent).Where(a => a.Name == W.sdt).Reverse().ToList();

    /// <summary>The marks for <paramref name="run"/>, or null when it is in no control.</summary>
    /// <param name="around">The controls around the block the run's tree was cloned from.</param>
    internal static string? Of(XElement run, IReadOnlyList<XElement> around)
    {
        var inside = run.Ancestors().TakeWhile(a => a.Name != W.txbxContent)
            .Where(a => a.Name == W.sdt && a.Ancestors(W.del).FirstOrDefault() is null).Reverse();
        var inParagraph = run.Ancestors().TakeWhile(a => a.Name != W.p).ToHashSet();
        // (the text of a text box anchored in a control is not the control's)
        var controls = (run.Ancestors(W.txbxContent).Any() ? inside : around.Concat(inside))
            .Select(c => (Unid: (string?)c.Attribute(PtOpenXml.Unid),
                Kind: KindOf(c.Element(W.sdtPr)) is { } kind ? kind + (inParagraph.Contains(c) ? "" : ".block") : null))
            .Where(c => c.Unid is not null && c.Kind is not null).ToList();
        return controls.Count == 0 ? null
            : string.Join(' ', controls.Select(c => c.Unid)) + "|" + string.Join(' ', controls.Select(c => c.Kind));
    }

    internal static object[]? Attributes(string? marks) => marks?.Split('|') is [var ids, var kinds]
        ? new object[] { new XAttribute("data-sdt", ids), new XAttribute("data-sdt-kind", kinds) } : null;

    private static string? KindOf(XElement? props)
    {
        if (props is null) return "other";
        if (props.Element(W.docPartObj) is not null || props.Element(W.docPartList) is not null) return null;
        var kind = DocxSession.ClassifyContentControl(props) switch
        {
            ContentControlType.PlainText => "text",
            ContentControlType.RichText => "rich",
            ContentControlType.Date => "date",
            ContentControlType.DropDownList => "list",
            ContentControlType.ComboBox => "combo",
            ContentControlType.Checkbox => "check",
            ContentControlType.Picture => "picture",
            ContentControlType.RepeatingSection => "repeat",
            ContentControlType.RepeatingSectionItem => "item",
            _ => props.Element(W.group) is not null ? "group" : "other",
        };
        var token = (string?)props.Element(Lock)?.Attribute(W.val);
        return kind
            + (ShowsPlaceholder(props) ? ".hint" : "")
            + (props.Element(W.text) is { } text && text.Attribute(W.multiLine) is { } multi && IsOn(text, multi) ? ".multi" : "")
            + (token is "contentLocked" or "sdtContentLocked" || kind == "group" ? ".locked" : "")
            + (token is "sdtLocked" or "sdtContentLocked" ? ".kept" : "");
    }

    /// <summary>Whether the control <paramref name="props"/> are of shows its placeholder. One deleted with changes tracked
    /// keeps the placeholder, struck; text typed there since is text like any other.</summary>
    internal static bool ShowsPlaceholder(XElement? props) =>
        props is not null && IsOn(props.Element(W.showingPlcHdr), props.Element(W.showingPlcHdr)?.Attribute(W.val))
        && !(props.Parent?.Element(W.sdtContent) is { } content && content.Descendants(W.delText).Any()
            && content.Descendants(W.t).Any(t => t.Value.Length > 0));

    private static bool IsOn(XElement? toggle, XAttribute? value) =>
        toggle is not null && (value is null || WordprocessingMLUtil.OnOffValue(value.Value) != false);
}
