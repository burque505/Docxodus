// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using System.Xml.Linq;
using Docxodus;
using Docxodus.Internal;
using Xunit;
using Xunit.Abstractions;

namespace Docxodus.Tests;

/// <summary>
/// (dAHKxodus fork) A document opened, drawn and saved, with nothing edited, comes back whole: every part of the file, and
/// in its XML every element, attribute, character and comment. The one thing allowed to go is this library's own anchor ids
/// (<c>PtOpenXml:Unid</c>), which some of the test documents were saved with. Every .docx in TestFiles is tried, a new one
/// too, so an exception is made here, by name and with its reason, or not at all.
/// </summary>
public class ForkOpenAndSaveTests
{
    private static readonly DirectoryInfo TestFiles = new("../../../../TestFiles/");

    private readonly ITestOutputHelper _output;

    public ForkOpenAndSaveTests(ITestOutputHelper output) => _output = output;

    [Fact]
    public void OS001_EveryTestDocument_OpenedDrawnAndSaved_LosesNothing()
    {
        var files = TestFiles.GetFiles("*.docx", SearchOption.AllDirectories)
            .Where(f => !f.Name.StartsWith("~$", StringComparison.Ordinal)).OrderByDescending(f => f.Length).ToArray();
        Assert.True(files.Length > 900, $"only {files.Length} documents found");
        var losses = new ConcurrentBag<string>();
        Parallel.ForEach(files, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(2, Environment.ProcessorCount / 2) }, file =>
        {
            try
            {
                var original = File.ReadAllBytes(file.FullName);
                foreach (var loss in Differences(original, OpenDrawAndSave(original)))
                    losses.Add($"{file.Name}: {loss}");
            }
            catch (Exception ex)
            {
                losses.Add($"{file.Name}: {ex.GetType().Name}: {ex.Message}");
            }
        });
        _output.WriteLine($"{files.Length} documents");
        Assert.True(losses.IsEmpty,
            $"{losses.Count} differences, of them:\n{string.Join("\n", losses.OrderBy(l => l, StringComparer.Ordinal).Take(40))}");
    }

    /// <summary>As the editor does it: open the session, read its paragraphs, draw it in either view, save it.</summary>
    private static byte[] OpenDrawAndSave(byte[] original)
    {
        var handle = DocxSessionOps.OpenSession(original, null);
        try
        {
            DocxSessionOps.Project(handle);
            foreach (var paginated in new[] { false, true })
                Assert.NotEmpty(DocxSessionOps.RenderHtml(handle, "docx-", true, paginated, 1.0, true));
            return DocxSessionOps.Save(handle);
        }
        finally { DocxSessionOps.CloseSession(handle); }
    }

    /// <summary>What <paramref name="saved"/> lacks, adds or changes of <paramref name="original"/>, a line for each part.</summary>
    private static IEnumerable<string> Differences(byte[] original, byte[] saved)
    {
        var before = Parts(original);
        var after = Parts(saved);
        foreach (var name in before.Keys.Except(after.Keys)) yield return $"{name} is gone";
        foreach (var name in after.Keys.Except(before.Keys)) yield return $"{name} was added";
        foreach (var name in before.Keys.Intersect(after.Keys))
        {
            if (before[name].AsSpan().SequenceEqual(after[name])) continue;
            var was = Xml(before[name]);
            var now = Xml(after[name]);
            if (was is null || now is null) yield return $"{name}: its bytes changed";
            else if (!XNode.DeepEquals(was, now)) yield return $"{name}: {FirstDifference(was.Root!, now.Root!)}";
        }
    }

    private static Dictionary<string, byte[]> Parts(byte[] package)
    {
        using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        return zip.Entries.Where(e => !e.FullName.EndsWith('/')).ToDictionary(e => e.FullName.TrimStart('/'), e =>
        {
            using var stream = e.Open();
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            return copy.ToArray();
        }, StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>The XML of a part, its attributes in one order and without the anchor ids; null when it is not XML.</summary>
    private static XDocument? Xml(byte[] bytes)
    {
        XDocument document;
        try { document = XDocument.Load(new MemoryStream(bytes), LoadOptions.PreserveWhitespace); }
        catch (System.Xml.XmlException) { return null; }
        foreach (var element in document.Descendants())
        {
            var attributes = element.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name != PtOpenXml.Unid)
                .OrderBy(a => a.Name.ToString(), StringComparer.Ordinal).Select(a => new XAttribute(a)).ToArray();
            element.ReplaceAttributes(attributes);
        }
        return document;
    }

    private static string FirstDifference(XElement was, XElement now)
    {
        while (true)
        {
            var path = string.Join("/", was.AncestorsAndSelf().Reverse().Select(e => e.Name.LocalName));
            if (was.Name != now.Name) return $"{path} became {now.Name.LocalName}";
            foreach (var name in was.Attributes().Concat(now.Attributes()).Select(a => a.Name).Distinct())
                if ((string?)was.Attribute(name) != (string?)now.Attribute(name))
                    return $"{path}@{name.LocalName} was '{(string?)was.Attribute(name)}', is '{(string?)now.Attribute(name)}'";
            var a = was.Nodes().ToArray();
            var b = now.Nodes().ToArray();
            var at = Enumerable.Range(0, Math.Min(a.Length, b.Length)).FirstOrDefault(i => !XNode.DeepEquals(a[i], b[i]), -1);
            if (at < 0) return $"{path} had {a.Length} children, has {b.Length}";
            if (a.Length != b.Length || a[at] is not XElement x || b[at] is not XElement y)
                return $"{path}, child {at + 1} of {a.Length}: was {Short(a[at])}, is {Short(b[at])} (of {b.Length})";
            (was, now) = (x, y);
        }
    }

    private static string Short(XNode node) => node.ToString(SaveOptions.DisableFormatting) is var s && s.Length > 120 ? s[..120] + "…" : s;

    // The check itself: each kind of loss is told.
    [Fact]
    public void OS002_ALostTab_Attribute_Character_Picture_OrPart_IsTold()
    {
        var original = File.ReadAllBytes(TestFiles.GetFiles("*.docx", SearchOption.AllDirectories)
            .Where(f => f.Length < 200_000).OrderBy(f => f.FullName, StringComparer.Ordinal)
            .First(f => Parts(File.ReadAllBytes(f.FullName)) is var p && p.Keys.Any(k => k.EndsWith(".png", StringComparison.OrdinalIgnoreCase))
                && p.TryGetValue("word/document.xml", out var d) && Xml(d)!.Descendants(W.pStyle).Any()).FullName);
        Assert.Empty(Differences(original, original));

        string Told(string part, Func<byte[], byte[]?> change)
        {
            using var package = new MemoryStream();
            package.Write(original);
            using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
            {
                var entry = zip.Entries.First(e => e.FullName.EndsWith(part, StringComparison.OrdinalIgnoreCase));
                using var read = new MemoryStream();
                using (var stream = entry.Open()) stream.CopyTo(read);
                var name = entry.FullName;
                entry.Delete();
                if (change(read.ToArray()) is { } bytes)
                    using (var stream = zip.CreateEntry(name).Open()) stream.Write(bytes);
            }
            return Assert.Single(Differences(original, package.ToArray()));
        }
        byte[] Edited(byte[] bytes, Action<XDocument> edit)
        {
            var document = XDocument.Load(new MemoryStream(bytes), LoadOptions.PreserveWhitespace);
            edit(document);
            using var stream = new MemoryStream();
            document.Save(stream, SaveOptions.DisableFormatting);
            return stream.ToArray();
        }

        Assert.Contains("child", Told("word/document.xml", b => Edited(b, d => d.Descendants(W.pStyle).First().Remove())));
        Assert.Contains("@val was", Told("word/document.xml", b => Edited(b, d => d.Descendants(W.pStyle).First().SetAttributeValue(W.val, null))));
        Assert.Contains("was ", Told("word/document.xml", b => Edited(b, d => d.Descendants(W.t).First(t => t.Value.Length > 1).Value += " ")));
        Assert.Contains("bytes changed", Told(".png", b => b[..^1]));
        Assert.Contains("is gone", Told(".png", _ => null));
        // (written another way, with the anchor ids: the same document)
        using var same = new MemoryStream();
        same.Write(original);
        using (var zip = new ZipArchive(same, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = zip.GetEntry("word/document.xml")!;
            byte[] bytes;
            using (var stream = entry.Open()) { using var read = new MemoryStream(); stream.CopyTo(read); bytes = read.ToArray(); }
            entry.Delete();
            using (var stream = zip.CreateEntry("word/document.xml").Open())
                stream.Write(Edited(bytes, d => d.Descendants(W.p).First().SetAttributeValue(PtOpenXml.Unid, "abc")));
        }
        Assert.Empty(Differences(original, same.ToArray()));
    }
}
