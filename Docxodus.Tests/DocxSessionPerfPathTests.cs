#nullable enable

using System.Linq;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// The mutation fast path: <see cref="DocxSessionSettings.EmitMarkdownPatch"/> (skip the
/// per-op scope re-projection for clients that re-render from HTML) and the index-only
/// anchor lookup (mutations must not rebuild the full markdown projection just to
/// resolve an anchor id).
/// </summary>
public class DocxSessionPerfPathTests
{
    private static DocxSession Open(bool emitPatch) =>
        new DocxSession(DocxSession.CreateBlankDocxBytes(),
            new DocxSessionSettings { EmitMarkdownPatch = emitPatch });

    [Fact]
    public void DS300_EmitMarkdownPatchFalse_SkipsPatch_KeepsEverythingElse()
    {
        using var withPatch = Open(true);
        using var noPatch = Open(false);
        var anchorA = withPatch.Project().AnchorIndex.Keys.First(k => k.StartsWith("p:body:"));
        var anchorB = noPatch.Project().AnchorIndex.Keys.First(k => k.StartsWith("p:body:"));

        var a = withPatch.ReplaceText(anchorA, "Hello world.");
        var b = noPatch.ReplaceText(anchorB, "Hello world.");

        Assert.True(a.Success);
        Assert.True(b.Success);
        Assert.NotNull(a.Patch);
        Assert.Null(b.Patch);
        Assert.Equal(a.Modified.Count, b.Modified.Count);
        Assert.Equal(a.Modified[0].Kind, b.Modified[0].Kind);
    }

    [Fact]
    public void DS301_EmitMarkdownPatch_ParsesFromJson()
    {
        var s = Docxodus.Internal.DocxSessionJson.ParseSettings("{\"emitMarkdownPatch\":false}");
        Assert.False(s.EmitMarkdownPatch);
        Assert.True(Docxodus.Internal.DocxSessionJson.ParseSettings("{}").EmitMarkdownPatch);
    }

    [Fact]
    public void DS302_IndexOnlyLookup_MatchesFullProjectionKeys()
    {
        var bytes = System.IO.File.ReadAllBytes("../../../../TestFiles/HC031-Complicated-Document.docx");
        using var a = new DocxSession(bytes);
        using var b = new DocxSession(bytes,
            new DocxSessionSettings { CaptureInitialProjection = false });

        var fullKeys = a.Project().AnchorIndex.Keys.OrderBy(k => k).ToList();
        // b: never call Project() — force the index-only path.
        var idxKeys = b.AnchorIndex().Keys.OrderBy(k => k).ToList();
        Assert.Equal(fullKeys, idxKeys);

        // Mutations still resolve anchors without a full projection.
        var target = idxKeys.First(k => k.StartsWith("p:body:"));
        var res = b.ReplaceText(target, "Index-only resolved edit.");
        Assert.True(res.Success);
    }

    [Fact]
    public void DS303_ListAnchors_SameShapeAndKeysAsProjection()
    {
        var bytes = System.IO.File.ReadAllBytes("../../../../TestFiles/HC031-Complicated-Document.docx");
        using var session = new DocxSession(bytes);

        var viaProjection = System.Text.Json.JsonDocument.Parse(
            Docxodus.Internal.DocxSessionJson.SerializeProjection(session.Project()));
        var viaIndex = System.Text.Json.JsonDocument.Parse(
            Docxodus.Internal.DocxSessionOps.ListAnchors(
                Docxodus.Internal.SessionRegistry.OpenSession(bytes, null)));

        static System.Collections.Generic.List<string> Keys(System.Text.Json.JsonDocument d) =>
            d.RootElement.GetProperty("anchorIndex").EnumerateObject()
                .Select(p => p.Name).OrderBy(k => k).ToList();

        Assert.Equal(Keys(viaProjection), Keys(viaIndex));
        // Entries carry the fields the editor's anchor map reads.
        var sample = viaIndex.RootElement.GetProperty("anchorIndex").EnumerateObject().First().Value;
        Assert.True(sample.TryGetProperty("unid", out _));
        Assert.True(sample.TryGetProperty("scope", out _));
    }

    // ListAnchorIds gives the editor its unid → anchor map as the keys alone, the body's last. The
    // map the editor builds from them must be the one it built from ListAnchors' entries, where a
    // unid several parts share (Word's empty header stories have one) went to the body's anchor,
    // or else to the last part's.
    [Fact]
    public void DS305_ListAnchorIds_GivesTheEditorTheMapListAnchorsGave()
    {
        const string Shared = "0123456789abcdef0123456789abcdef", HeadersOnly = "fedcba9876543210fedcba9876543210";
        foreach (var bytes in new[]
        {
            SharedUnids(Shared, HeadersOnly),
            System.IO.File.ReadAllBytes("../../../../TestFiles/HC031-Complicated-Document.docx"),
            System.IO.File.ReadAllBytes("../../../../TestFiles/DB002-Sections-With-Headers.docx"),
        })
        {
            var handle = Docxodus.Internal.SessionRegistry.OpenSession(bytes, null);
            try
            {
                var fromEntries = MapFromEntries(Docxodus.Internal.DocxSessionOps.ListAnchors(handle));
                var fromIds = MapFromIds(Docxodus.Internal.DocxSessionOps.ListAnchorIds(handle));
                Assert.Equal(fromEntries.OrderBy(kv => kv.Key).ToList(), fromIds.OrderBy(kv => kv.Key).ToList());
                if (fromIds.TryGetValue(Shared, out var shared))
                {
                    Assert.Equal("p:body:" + Shared, shared);
                    Assert.Equal("p:hdr2:" + HeadersOnly, fromIds[HeadersOnly]);
                }
            }
            finally
            {
                Docxodus.Internal.SessionRegistry.CloseSession(handle);
            }
        }

        // Keys that are not kind:scope:unid (abbreviated ids alias the full ones): the editor is
        // told to read ListAnchors instead.
        var abbreviated = Docxodus.Internal.SessionRegistry.OpenSession(
            System.IO.File.ReadAllBytes("../../../../TestFiles/HC031-Complicated-Document.docx"),
            new DocxSessionSettings
            {
                ProjectionSettings = new WmlToMarkdownConverterSettings { AnchorIdRendering = AnchorIdRendering.Abbreviated },
            });
        try
        {
            Assert.Equal("null", Docxodus.Internal.DocxSessionOps.ListAnchorIds(abbreviated));
        }
        finally
        {
            Docxodus.Internal.SessionRegistry.CloseSession(abbreviated);
        }
    }

    /// <summary>The editor's map from ListAnchors (editor.ts refreshAnchorMap's fallback): in index
    /// order, an entry outside the body takes its unid only while no body entry has.</summary>
    private static System.Collections.Generic.Dictionary<string, string> MapFromEntries(string json)
    {
        var map = new System.Collections.Generic.Dictionary<string, string>(System.StringComparer.Ordinal);
        var bodyOwned = new System.Collections.Generic.HashSet<string>(System.StringComparer.Ordinal);
        foreach (var entry in System.Text.Json.JsonDocument.Parse(json).RootElement.GetProperty("anchorIndex").EnumerateObject())
        {
            var unid = entry.Value.GetProperty("unid").GetString()!;
            bool body = entry.Value.GetProperty("scope").GetString() == "body";
            if (!body && bodyOwned.Contains(unid)) continue;
            map[unid] = entry.Name;
            if (body) bodyOwned.Add(unid);
        }
        return map;
    }

    /// <summary>The editor's map from ListAnchorIds: each id under the text after its second ':'.</summary>
    private static System.Collections.Generic.Dictionary<string, string> MapFromIds(string json)
    {
        var map = new System.Collections.Generic.Dictionary<string, string>(System.StringComparer.Ordinal);
        foreach (var element in System.Text.Json.JsonDocument.Parse(json).RootElement.EnumerateArray())
        {
            var id = element.GetString()!;
            map[id[(id.IndexOf(':', id.IndexOf(':') + 1) + 1)..]] = id;
        }
        return map;
    }

    /// <summary>A body paragraph and a paragraph in each of two headers carrying the same Unid
    /// <paramref name="shared"/>, and a second paragraph in each header carrying
    /// <paramref name="headersOnly"/>.</summary>
    private static byte[] SharedUnids(string shared, string headersOnly)
    {
        const string ns = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" "
            + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
            + "xmlns:pt=\"http://powertools.codeplex.com/2011\"";
        static string Paragraph(string unid, string text) =>
            $"<w:p pt:Unid=\"{unid}\"><w:r><w:t>{text}</w:t></w:r></w:p>";
        using var stream = new System.IO.MemoryStream();
        using (var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Create(
            stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.AddNewPart<DocumentFormat.OpenXml.Packaging.StyleDefinitionsPart>().Styles =
                new DocumentFormat.OpenXml.Wordprocessing.Styles();
            var refs = new System.Text.StringBuilder();
            foreach (var type in new[] { "default", "first" })
            {
                var header = main.AddNewPart<DocumentFormat.OpenXml.Packaging.HeaderPart>();
                using (var writer = new System.IO.StreamWriter(header.GetStream(System.IO.FileMode.Create, System.IO.FileAccess.Write)))
                    writer.Write($"<w:hdr {ns}>{Paragraph(shared, "Same")}{Paragraph(headersOnly, "Header")}</w:hdr>");
                refs.Append($"<w:headerReference w:type=\"{type}\" r:id=\"{main.GetIdOfPart(header)}\"/>");
            }
            using (var writer = new System.IO.StreamWriter(main.GetStream(System.IO.FileMode.Create, System.IO.FileAccess.Write)))
                writer.Write($"<w:document {ns}><w:body><w:p><w:r><w:t>First.</w:t></w:r></w:p>{Paragraph(shared, "Same")}"
                    + $"<w:sectPr>{refs}<w:titlePg/></w:sectPr></w:body></w:document>");
            doc.Save();
        }
        return stream.ToArray();
    }
}
