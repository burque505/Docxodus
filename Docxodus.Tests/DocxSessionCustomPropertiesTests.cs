#nullable enable

// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Docxodus;
using Docxodus.Internal;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Custom document properties (<c>docProps/custom.xml</c>) through <see cref="DocxSession"/>:
/// <c>ListCustomProperties</c> and <c>SetCustomProperty</c>. Test IDs follow the <c>CP###</c> prefix.
/// </summary>
public class DocxSessionCustomPropertiesTests
{
    static readonly XNamespace Cp = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
    static readonly XNamespace Vt = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";

    /// <summary>A document with two custom properties of Word's own: a number and a text.</summary>
    static byte[] WithProperties()
    {
        var bytes = DocxSessionTests.BuildDS001_SimpleTwoParagraphs();
        using var ms = new MemoryStream();
        ms.Write(bytes, 0, bytes.Length);
        using (var doc = WordprocessingDocument.Open(ms, true))
        {
            var part = doc.AddCustomFilePropertiesPart();
            var xml = new XDocument(new XElement(Cp + "Properties", new XAttribute(XNamespace.Xmlns + "vt", Vt.NamespaceName),
                new XElement(Cp + "property", new XAttribute("fmtid", "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"),
                    new XAttribute("pid", 2), new XAttribute("name", "Count"), new XElement(Vt + "i4", "3")),
                new XElement(Cp + "property", new XAttribute("fmtid", "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"),
                    new XAttribute("pid", 3), new XAttribute("name", "Client"), new XElement(Vt + "lpwstr", "Acme"))));
            using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
            xml.Save(stream);
        }
        return ms.ToArray();
    }

    static XElement? SavedProperties(DocxSession session)
    {
        using var ms = new MemoryStream(session.Save());
        using var doc = WordprocessingDocument.Open(ms, false);
        var part = doc.CustomFilePropertiesPart;
        if (part is null) return null;
        using var stream = part.GetStream();
        return XDocument.Load(stream).Root;
    }

    static void AssertValid(DocxSession session)
    {
        using var ms = new MemoryStream(session.Save());
        using var doc = WordprocessingDocument.Open(ms, false);
        var errors = new OpenXmlValidator().Validate(doc).ToList();
        Assert.True(errors.Count == 0, string.Join("\n", errors.Select(e => $"{e.Path?.XPath}: {e.Description}")));
    }

    [Fact]
    public void CP001_Set_on_a_document_without_properties_adds_the_part()
    {
        using var session = new DocxSession(DocxSessionTests.BuildDS001_SimpleTwoParagraphs());
        Assert.Empty(session.ListCustomProperties());
        long before = session.Version;

        var result = session.SetCustomProperty("Department", "Sales");

        Assert.True(result.Success);
        Assert.True(session.Version > before);
        Assert.Equal(new[] { ("Department", "Sales") }, session.ListCustomProperties().Select(p => (p.Key, p.Value)));
        var saved = SavedProperties(session)!;
        var property = Assert.Single(saved.Elements(Cp + "property"));
        Assert.Equal("2", (string?)property.Attribute("pid"));
        Assert.Equal("{D5CDD505-2E9C-101B-9397-08002B2CF9AE}", (string?)property.Attribute("fmtid"));
        Assert.Equal("Sales", property.Element(Vt + "lpwstr")?.Value);
        AssertValid(session);
    }

    [Fact]
    public void CP002_Set_keeps_other_properties_and_numbers_a_new_one_after_them()
    {
        using var session = new DocxSession(WithProperties());
        Assert.Equal(new[] { ("Count", "3"), ("Client", "Acme") }, session.ListCustomProperties().Select(p => (p.Key, p.Value)));

        Assert.True(session.SetCustomProperty("Department", "Support").Success);

        var saved = SavedProperties(session)!.Elements(Cp + "property").ToList();
        Assert.Equal(new[] { "Count", "Client", "Department" }, saved.Select(p => (string?)p.Attribute("name")));
        Assert.Equal("4", (string?)saved[2].Attribute("pid"));
        Assert.Equal("3", saved[0].Element(Vt + "i4")?.Value);
        AssertValid(session);
    }

    [Fact]
    public void CP003_Set_replaces_a_property_of_the_same_name_in_any_case_and_type()
    {
        using var session = new DocxSession(WithProperties());

        Assert.True(session.SetCustomProperty("client", "Beta & Sons <ltd>").Success);
        Assert.True(session.SetCustomProperty("COUNT", "many").Success);

        Assert.Equal(new[] { ("COUNT", "many"), ("client", "Beta & Sons <ltd>") },
            session.ListCustomProperties().Select(p => (p.Key, p.Value)));
        var saved = SavedProperties(session)!.Elements(Cp + "property").ToList();
        Assert.Equal(2, saved.Count);
        Assert.Equal("many", saved[0].Element(Vt + "lpwstr")?.Value);
        Assert.Null(saved[0].Element(Vt + "i4"));
        Assert.Equal("2", (string?)saved[0].Attribute("pid"));
        AssertValid(session);
    }

    [Fact]
    public void CP004_Null_removes_the_property_and_nothing_else()
    {
        using var session = new DocxSession(WithProperties());

        Assert.True(session.SetCustomProperty("CLIENT", null).Success);

        Assert.Equal(new[] { ("Count", "3") }, session.ListCustomProperties().Select(p => (p.Key, p.Value)));
        AssertValid(session);
    }

    [Fact]
    public void CP005_Removing_or_setting_what_is_already_there_changes_nothing()
    {
        using var session = new DocxSession(WithProperties());
        long before = session.Version;

        Assert.True(session.SetCustomProperty("Missing", null).Success);
        Assert.True(session.SetCustomProperty("Client", "Acme").Success);

        Assert.Equal(before, session.Version);
        Assert.False(session.Undo());
    }

    [Fact]
    public void CP006_Undo_and_Redo_take_the_property_back_and_forth()
    {
        using var session = new DocxSession(WithProperties());

        Assert.True(session.SetCustomProperty("Department", "Sales").Success);
        Assert.True(session.SetCustomProperty("Client", null).Success);

        Assert.True(session.Undo());
        Assert.Equal(new[] { "Count", "Client", "Department" }, session.ListCustomProperties().Select(p => p.Key));
        Assert.True(session.Undo());
        Assert.Equal(new[] { ("Count", "3"), ("Client", "Acme") }, session.ListCustomProperties().Select(p => (p.Key, p.Value)));
        Assert.Equal(new[] { "Count", "Client" }, SavedProperties(session)!.Elements(Cp + "property").Select(p => (string?)p.Attribute("name")));
        Assert.True(session.Redo());
        Assert.Contains(session.ListCustomProperties(), p => p.Key == "Department" && p.Value == "Sales");
        AssertValid(session);
    }

    [Fact]
    public void CP007_Undo_of_the_first_property_takes_the_part_away_and_the_body_still_edits()
    {
        using var session = new DocxSession(DocxSessionTests.BuildDS001_SimpleTwoParagraphs());
        var anchor = session.Project().AnchorIndex.Values.First(t => t.Anchor.Kind == "p").Anchor.Id;

        Assert.True(session.SetCustomProperty("Department", "Sales").Success);
        Assert.True(session.Undo());

        Assert.Empty(session.ListCustomProperties());
        Assert.Null(SavedProperties(session));
        anchor = session.Project().AnchorIndex.Values.First(t => t.Anchor.Kind == "p").Anchor.Id;
        Assert.True(session.ReplaceTextAtSpan(anchor, 0, 0, "Still edits. ").Success);
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("bad\u0001name")]
    public void CP008_A_name_Word_could_not_hold_is_refused(string name)
    {
        using var session = new DocxSession(DocxSessionTests.BuildDS001_SimpleTwoParagraphs());

        var result = session.SetCustomProperty(name, "x");

        Assert.False(result.Success);
        Assert.Equal(EditErrorCode.ValidationFailed, result.Error?.Code);
        Assert.Empty(session.ListCustomProperties());
        Assert.False(session.Undo());
    }

    [Fact]
    public void CP009_Ops_layer_speaks_json()
    {
        int handle = SessionRegistry.OpenSession(WithProperties(), null);
        try
        {
            Assert.Contains("\"success\":true", DocxSessionOps.SetCustomProperty(handle, "Depart\"ment", "Sa\\les"));
            Assert.Equal("[{\"name\":\"Count\",\"value\":\"3\"},{\"name\":\"Client\",\"value\":\"Acme\"},{\"name\":\"Depart\\\"ment\",\"value\":\"Sa\\\\les\"}]",
                DocxSessionOps.ListCustomProperties(handle));
            Assert.Contains("\"success\":true", DocxSessionOps.SetCustomProperty(handle, "depart\"ment", null));
            Assert.Equal(2, System.Text.Json.JsonDocument.Parse(DocxSessionOps.ListCustomProperties(handle)).RootElement.GetArrayLength());
        }
        finally { SessionRegistry.CloseSession(handle); }
    }
}
