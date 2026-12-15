// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace Docxodus;

public sealed partial class DocxSession
{
    private static readonly XNamespace CustomPropertiesNs =
        "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
    private static readonly XNamespace VariantTypesNs =
        "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";

    /// <summary>The format id Word gives every user-defined custom property.</summary>
    private const string UserDefinedPropertiesFmtid = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";

    /// <summary>
    /// The document's custom properties (<c>docProps/custom.xml</c>, Word's File &gt; Properties &gt;
    /// Custom), name to value, in the file's order. A value of another type than text is given as
    /// its text (<c>vt:i4</c> "3", <c>vt:bool</c> "true", <c>vt:filetime</c> as written).
    /// </summary>
    public IReadOnlyList<KeyValuePair<string, string>> ListCustomProperties()
    {
        ThrowIfDisposed();
        var root = _doc!.CustomFilePropertiesPart?.GetXDocument().Root;
        if (root is null) return Array.Empty<KeyValuePair<string, string>>();
        return root.Elements(CustomPropertiesNs + "property")
            .Where(p => !string.IsNullOrEmpty((string?)p.Attribute("name")))
            .Select(p => new KeyValuePair<string, string>((string)p.Attribute("name")!,
                p.Elements().FirstOrDefault()?.Value ?? ""))
            .ToArray();
    }

    /// <summary>
    /// Set a custom property of the document as text (<c>vt:lpwstr</c>), as Word's File &gt;
    /// Properties &gt; Custom does; <paramref name="value"/> null removes it. Names compare as
    /// Word compares them, ignoring case; a property of that name is replaced in place, whatever
    /// its type. Other properties are kept. One undo step (the whole package is the snapshot: the
    /// part is not under the main document). Not a revision: Word records no tracked change for a
    /// document property either.
    /// </summary>
    public EditResult SetCustomProperty(string name, string? value)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        if (string.IsNullOrWhiteSpace(name) || name.Length > 255 || name.Any(char.IsControl))
            return EditResult.Fail(EditErrorCode.ValidationFailed,
                "a custom property's name must be 1 to 255 characters, with no control characters", null);
        if (value is not null && value.Any(c => char.IsControl(c) && c is not ('\t' or '\n' or '\r')))
            return EditResult.Fail(EditErrorCode.ValidationFailed,
                "a custom property's value can't hold control characters", null);

        var existing = ListCustomProperties();
        var current = existing.FirstOrDefault(p => string.Equals(p.Key, name, StringComparison.OrdinalIgnoreCase));
        bool present = current.Key is not null;
        if (value is null && !present) return new EditResult { Success = true };
        if (value is not null && present && current.Key == name && current.Value == value
            && IsTextProperty(name))
            return new EditResult { Success = true };

        _history.RecordPreOp(TakePackageSnapshot());
        try
        {
            var part = _doc!.CustomFilePropertiesPart;
            if (part is null)
            {
                if (value is null) return new EditResult { Success = true };
                part = _doc.AddCustomFilePropertiesPart();
            }
            var xDoc = part.GetXDocument();
            var root = xDoc.Root;
            if (root is null || root.Name != CustomPropertiesNs + "Properties")
            {
                root = new XElement(CustomPropertiesNs + "Properties",
                    new XAttribute(XNamespace.Xmlns + "vt", VariantTypesNs.NamespaceName));
                xDoc = new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), root);
            }

            var property = root.Elements(CustomPropertiesNs + "property").FirstOrDefault(p =>
                string.Equals((string?)p.Attribute("name"), name, StringComparison.OrdinalIgnoreCase));
            if (value is null)
            {
                property?.Remove();
            }
            else if (property is not null)
            {
                property.SetAttributeValue("name", name);
                property.ReplaceNodes(new XElement(VariantTypesNs + "lpwstr", value));
            }
            else
            {
                // pid 0 and 1 are reserved; Word numbers user properties from 2.
                int pid = root.Elements(CustomPropertiesNs + "property")
                    .Select(p => int.TryParse((string?)p.Attribute("pid"), out var n) ? n : 1)
                    .DefaultIfEmpty(1).Max() + 1;
                root.Add(new XElement(CustomPropertiesNs + "property",
                    new XAttribute("fmtid", UserDefinedPropertiesFmtid),
                    new XAttribute("pid", pid),
                    new XAttribute("name", name),
                    new XElement(VariantTypesNs + "lpwstr", value)));
            }
            part.PutXDocument(xDoc);
            return new EditResult { Success = true };
        }
        catch (Exception ex)
        {
            return FailInternal(ex);
        }
    }

    private bool IsTextProperty(string name) =>
        _doc!.CustomFilePropertiesPart?.GetXDocument().Root?.Elements(CustomPropertiesNs + "property")
            .FirstOrDefault(p => (string?)p.Attribute("name") == name)?.Elements().FirstOrDefault()?.Name
            == VariantTypesNs + "lpwstr";
}
