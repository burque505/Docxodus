// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace Docxodus.Internal;

/// <summary>
/// The path a content control's <c>w:dataBinding</c> names its stored value by, such as
/// <c>/ns0:deal[1]/ns0:borrower[1]/@name</c>. It reads child, attribute, text, parent, self and <c>//</c> steps with
/// names or <c>*</c>, and predicates that are a position, <c>last()</c>, or a child, attribute or text that is there or
/// equals a quoted value. That is what the desktop word processor writes and what templates written by hand use. Any
/// other path is not read at all, so a caller never mistakes it for one that finds nothing.
/// </summary>
internal sealed class StoredValuePath
{
    /// <summary>One step: how it moves, what it looks for (no name: any), and its predicates.</summary>
    private sealed record Step(Axis Axis, bool Deep, XName? Name, string? AnyIn, List<Func<XObject, int, int, bool>> Tests);

    private enum Axis { Child, Attribute, Text, Self, Parent }

    private readonly List<Step> _steps;

    private StoredValuePath(List<Step> steps) => _steps = steps;

    /// <summary>The path <paramref name="path"/> names with the prefixes <paramref name="prefixMappings"/> declares; null
    /// when it uses something this reader does not know, or a prefix nothing declares.</summary>
    internal static StoredValuePath? Read(string? path, string? prefixMappings) =>
        string.IsNullOrWhiteSpace(path) || Parse(path!.Trim(), Prefixes(prefixMappings)) is not { } steps
            ? null : new StoredValuePath(steps);

    /// <summary>The first element, attribute or text, in document order, that the path names in
    /// <paramref name="document"/>; null when it names nothing there.</summary>
    internal XObject? Find(XDocument document) => Find(document, _steps.Count);

    /// <summary>Where the path's element would go when only it is missing, as a document property's is until it is
    /// first set: its parent and its name. Null when more is missing, or the path ends in no plain child element.</summary>
    internal (XElement Parent, XName Name)? Missing(XDocument document) =>
        _steps[^1] is { Axis: Axis.Child, Deep: false, Name: { } name }
            && Find(document) is null && Find(document, _steps.Count - 1) is XElement parent ? (parent, name) : null;

    private XObject? Find(XDocument document, int steps)
    {
        var at = new List<XObject> { document };
        foreach (var step in _steps.Take(steps))
        {
            var next = new List<XObject>();
            var seen = new HashSet<XObject>(ReferenceEqualityComparer.Instance);
            foreach (var from in step.Deep ? at.SelectMany(SelfAndBelow) : at)
            {
                var found = Take(from, step);
                foreach (var test in step.Tests)
                {
                    int count = found.Count;
                    found = found.Where((node, i) => test(node, i + 1, count)).ToList();
                }
                next.AddRange(found.Where(seen.Add));
            }
            at = next;
            if (at.Count == 0) return null;
        }
        return at[0] is XDocument ? null : at[0];
    }

    private static List<XObject> Take(XObject from, Step step) => step.Axis switch
    {
        Axis.Child => from is XContainer parent ? parent.Elements().Where(e => Named(e.Name, step)).ToList<XObject>() : new(),
        Axis.Attribute => from is XElement element
            ? element.Attributes().Where(a => !a.IsNamespaceDeclaration && Named(a.Name, step)).ToList<XObject>() : new(),
        Axis.Text => from is XElement holder ? holder.Nodes().OfType<XText>().ToList<XObject>() : new(),
        Axis.Self => new() { from },
        _ => from.Parent is { } up ? new() { up } : from is XElement && from.Document is { } top ? new() { top } : new(),
    };

    private static bool Named(XName name, Step step) =>
        step.Name is { } wanted ? name == wanted : step.AnyIn is not { } space || name.NamespaceName == space;

    private static IEnumerable<XObject> SelfAndBelow(XObject from) =>
        from is XContainer container ? container.DescendantNodes().OfType<XElement>().Prepend<XObject>(from) : new[] { from };

    private static string ValueOf(XObject node) => node switch
    {
        XElement e => e.Value,
        XAttribute a => a.Value,
        XText t => t.Value,
        _ => string.Empty,
    };

    /// <summary>The prefixes a binding declares, as <c>xmlns:ns0='urn:deal'</c>. A default namespace there gives
    /// unprefixed names nothing: in a path they are in no namespace.</summary>
    private static Dictionary<string, string> Prefixes(string? mappings)
    {
        var prefixes = new Dictionary<string, string>(StringComparer.Ordinal) { ["xml"] = XNamespace.Xml.NamespaceName };
        foreach (Match m in Regex.Matches(mappings ?? string.Empty, @"xmlns:([^\s=]+)\s*=\s*(?:'([^']*)'|""([^""]*)"")"))
            prefixes[m.Groups[1].Value] = m.Groups[2].Success ? m.Groups[2].Value : m.Groups[3].Value;
        return prefixes;
    }

    private static List<Step>? Parse(string path, Dictionary<string, string> prefixes)
    {
        var steps = new List<Step>();
        int at = 0;
        while (at < path.Length)
        {
            // Without a leading slash a path starts at the root, as one with it does: a binding has no other start.
            bool deep = false;
            if (path[at] == '/')
            {
                at++;
                if (at < path.Length && path[at] == '/') { deep = true; at++; }
            }
            else if (steps.Count > 0) return null;
            Skip();
            if (ReadStep(deep) is not { } step) return null;
            steps.Add(step);
            Skip();
        }
        return steps.Count > 0 ? steps : null;

        void Skip()
        {
            while (at < path.Length && char.IsWhiteSpace(path[at])) at++;
        }

        bool Eat(string token)
        {
            if (string.CompareOrdinal(path, at, token, 0, token.Length) != 0) return false;
            at += token.Length;
            Skip();
            return true;
        }

        string Word()
        {
            int from = at;
            while (at < path.Length && (char.IsLetterOrDigit(path[at]) || path[at] is '_' or '-' or '.' or ':' or '*')) at++;
            return path[from..at];
        }

        Step? ReadStep(bool deep)
        {
            var tests = new List<Func<XObject, int, int, bool>>();
            Axis axis = Axis.Child;
            XName? name = null;
            string? anyIn = null;
            if (Eat("..")) axis = Axis.Parent;
            else if (Eat(".")) axis = Axis.Self;
            else if (Eat("text()")) axis = Axis.Text;
            else
            {
                if (Eat("@") || Eat("attribute::")) axis = Axis.Attribute;
                else if (!Eat("child::") && path.IndexOf("::", at, StringComparison.Ordinal) is var axisAt and >= 0
                    && path.IndexOfAny(['/', '['], at) is var stepEnd && (stepEnd < 0 || axisAt < stepEnd)) return null;
                if (!Names(Word(), out name, out anyIn)) return null;
            }
            Skip();
            while (Eat("["))
            {
                if (ReadTest() is not { } test || !Eat("]")) return null;
                tests.Add(test);
            }
            return new Step(axis, deep, name, anyIn, tests);
        }

        bool Names(string word, out XName? name, out string? anyIn)
        {
            (name, anyIn) = (null, null);
            if (word.Length == 0) return false;
            if (word == "*") return true;
            int colon = word.IndexOf(':');
            if (colon < 0)
            {
                if (word.Contains('*')) return false;
                name = word;
                return true;
            }
            if (!prefixes.TryGetValue(word[..colon], out var space)) return false;
            var local = word[(colon + 1)..];
            if (local == "*") { anyIn = space; return true; }
            if (local.Length == 0 || local.Contains(':') || local.Contains('*')) return false;
            name = XName.Get(local, space);
            return true;
        }

        Func<XObject, int, int, bool>? ReadTest()
        {
            if (Eat("last()")) return (_, i, count) => i == count;
            if (Eat("position()")) { if (!Eat("=")) return null; }
            if (at < path.Length && char.IsAsciiDigit(path[at]))
            {
                int from = at;
                while (at < path.Length && char.IsAsciiDigit(path[at])) at++;
                if (!int.TryParse(path[from..at], NumberStyles.None, CultureInfo.InvariantCulture, out int wanted)) return null;
                Skip();
                return (_, i, _) => i == wanted;
            }
            Func<XObject, IEnumerable<XObject>> holds;
            if (Eat("text()")) holds = node => Take(node, new Step(Axis.Text, false, null, null, new()));
            else if (Eat(".")) holds = node => new[] { node };
            else
            {
                var axis = Eat("@") ? Axis.Attribute : Axis.Child;
                if (!Names(Word(), out var name, out var anyIn)) return null;
                var look = new Step(axis, false, name, anyIn, new());
                holds = node => Take(node, look);
            }
            Skip();
            if (!Eat("=")) return (node, _, _) => holds(node).Any();
            if (at >= path.Length || path[at] is not ('\'' or '"')) return null;
            char quote = path[at++];
            int end = path.IndexOf(quote, at);
            if (end < 0) return null;
            var value = path[at..end];
            at = end + 1;
            Skip();
            return (node, _, _) => holds(node).Any(held => ValueOf(held) == value);
        }
    }
}
