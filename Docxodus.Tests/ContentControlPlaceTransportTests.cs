// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Xml.Linq;
using Docxodus.Internal;
using Docxodus.McpServer;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// The optional <c>contentControlId</c> of the span ops reaches the session through the stdio host and the MCP server: each
/// test calls the transport for real on <c>Dear [Anna].</c>, the name in a content control, and checks whether text put at
/// the name's end went into the control or after it.
/// </summary>
public sealed class ContentControlPlaceTransportTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), $"control-place-{Guid.NewGuid():N}");
    private readonly SessionStore _store;

    public ContentControlPlaceTransportTests()
    {
        Directory.CreateDirectory(_root);
        _store = new SessionStore(new LocalFileDocumentStore(_root));
    }

    public void Dispose()
    {
        _store.CloseAll();
        Directory.Delete(_root, recursive: true);
    }

    private static byte[] Fixture() => DocxSessionSpanRevisionTests.Build(
        new XElement(W.r, new XElement(W.t, new XAttribute(XNamespace.Xml + "space", "preserve"), "Dear ")),
        new XElement(W.sdt,
            new XElement(W.sdtPr, new XElement(W.id, new XAttribute(W.val, "7"))),
            new XElement(W.sdtContent, new XElement(W.r, new XElement(W.t, "Anna")))),
        new XElement(W.r, new XElement(W.t, ".")));

    private static JsonElement J(object value)
    {
        using var doc = JsonDocument.Parse(value as string ?? JsonSerializer.Serialize(value));
        return doc.RootElement.Clone();
    }

    /// <summary>The arguments that put "Y" at the end of the name: into the control, or with <paramref name="inside"/> false
    /// directly in the paragraph.</summary>
    private static Dictionary<string, object?> YAfterTheName(DocxSession session, bool inside)
    {
        var anchor = session.Project().AnchorIndex.Values.Single(a => a.Anchor.Kind == "p").Anchor.Id;
        return new()
        {
            ["anchorId"] = anchor, ["spanStart"] = 9, ["spanLength"] = 0, ["replace"] = "Y",
            ["contentControlId"] = inside ? session.ListContentControls().Single().AnchorId : "",
        };
    }

    private static string TextInTheControl(DocxSession session)
    {
        var anchor = session.Project().AnchorIndex.Values.Single(a => a.Anchor.Kind == "p").Anchor.Id;
        var paragraph = XElement.Parse(session.Raw.GetXml(anchor));
        Assert.Equal("Dear AnnaY.", string.Concat(paragraph.Descendants(W.t).Select(t => t.Value)));
        return string.Concat(paragraph.Descendants(W.sdtContent).Descendants(W.t).Select(t => t.Value));
    }

    [Theory]
    [InlineData("replace_text_at_span", true, "AnnaY")]
    [InlineData("replace_text_at_span", false, "Anna")]
    [InlineData("replace_text_at_span_with_format", true, "AnnaY")]
    [InlineData("replace_text_at_span_with_format", false, "Anna")]
    public void Stdio_TextAtAControlsEnd_GoesWhereTheCallerSays(string op, bool inside, string held)
    {
        var handle = DocxSessionOps.OpenSession(Fixture(), null);
        try
        {
            var session = SessionRegistry.Get(handle);
            var args = YAfterTheName(session, inside);
            args["handle"] = handle;
            var result = J(Docxodus.PyHost.Dispatcher.Dispatch(op, J(args)));
            Assert.True(result.GetProperty("success").GetBoolean(), result.GetRawText());
            Assert.Equal(held, TextInTheControl(session));
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    [Theory]
    [InlineData(true, "AnnaY")]
    [InlineData(false, "Anna")]
    public void Mcp_TextAtAControlsEnd_GoesWhereTheCallerSays(bool inside, string held)
    {
        var path = Path.Combine(_root, "letter.docx");
        File.WriteAllBytes(path, Fixture());
        var sessionId = J(Dispatcher.Call(_store, "docxodus_open", J(new { path }))).GetProperty("sessionId").GetString()!;
        var session = SessionRegistry.Get(_store.Get(sessionId).Handle);
        var args = YAfterTheName(session, inside);
        args["sessionId"] = sessionId;
        args["action"] = "replace_text_at_span_with_format";

        var result = J(Dispatcher.Call(_store, "docxodus_edit", J(args)));

        Assert.True(result.GetProperty("success").GetBoolean(), result.GetRawText());
        Assert.Equal(held, TextInTheControl(session));
    }
}
