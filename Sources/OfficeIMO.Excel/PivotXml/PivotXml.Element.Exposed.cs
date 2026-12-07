using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Excel.PivotXml;

internal partial class Element {
    /// <summary>Reconciles the exposed edited view with the original branches it projected away.</summary>
    internal static string MergeExposedCompatibilityMarkup(string raw, string edited, Func<string, bool> supportsNamespace, long maximumCharacters) {
        XElement? original = Parse(raw);
        XElement? replacement = Parse(edited);
        if (original == null || replacement == null || !original.DescendantsAndSelf().Any(node =>
            node.Name == AlternateContent || node.Attribute(Compatibility + "Ignorable") != null ||
            node.Attribute(Compatibility + "ProcessContent") != null)) return edited;

        NormalizeStrictNamespaces(original);
        NormalizeStrictNamespaces(replacement);
        if (original.Name != replacement.Name) return edited;
        original.AddAnnotation(supportsNamespace);
        replacement.AddAnnotation(supportsNamespace);

        var pending = new Stack<(XElement Original, XElement Edited)>();
        pending.Push((original, replacement));
        bool changed = false;
        while (pending.Count > 0) {
            var pair = pending.Pop();
            changed |= ApplyExposedAttributes(pair.Original, pair.Edited);
            XElement[] originalChildren = ProjectedChildren(pair.Original).ToArray();
            XElement[] editedChildren = ProjectedChildren(pair.Edited).ToArray();
            if (pair.Original.Name == Main + "r" && originalChildren.Length == editedChildren.Length
                && !SameChildTypes(originalChildren, editedChildren)) {
                // Cache values are positional fields. A changed element type here replaces that slot.
                for (int i = 0; i < originalChildren.Length; i++) {
                    if (originalChildren[i].Name == editedChildren[i].Name) {
                        pending.Push((originalChildren[i], editedChildren[i]));
                    } else {
                        originalChildren[i].ReplaceWith(new XElement(editedChildren[i]));
                        changed = true;
                    }
                }
                continue;
            }
            var remaining = originalChildren.Select((child, index) => (Child: child, Index: index))
                .GroupBy(entry => ExposedChildKey(entry.Child)).ToDictionary(group => group.Key, group => new Queue<(XElement Child, int Index)>(group));
            XElement? preceding = null;
            int matchedIndex = -1;
            foreach (XElement child in editedChildren) {
                if (remaining.TryGetValue(ExposedChildKey(child), out var candidates) && candidates.Count > 0) {
                    var matched = candidates.Dequeue();
                    if (matched.Index < matchedIndex)
                        throw new NotSupportedException("An exposed pivot with mc:AlternateContent cannot reorder its projected elements.");
                    matchedIndex = matched.Index;
                    preceding = matched.Child;
                    pending.Push((preceding, child));
                    continue;
                }

                var added = new XElement(child);
                if (preceding == null) pair.Original.AddFirst(added);
                else preceding.AddAfterSelf(added);
                preceding = added;
                changed = true;
            }
            foreach (XElement missed in remaining.Values.SelectMany(queue => queue).Select(entry => entry.Child)) {
                // Ignorable content outside the target's supported namespaces may be absent from the edited view.
                if (missed.Name.Namespace != Main && !supportsNamespace(missed.Name.NamespaceName)) continue;
                missed.Remove();
                changed = true;
            }
            if (pair.Original.Name.Namespace == Main && !pair.Original.HasElements && !pair.Edited.HasElements
                && pair.Original.Value != pair.Edited.Value
                && (!string.IsNullOrWhiteSpace(pair.Original.Value) || !string.IsNullOrWhiteSpace(pair.Edited.Value))) {
                pair.Original.Nodes().OfType<XText>().Remove();
                if (pair.Edited.Value.Length > 0) pair.Original.Add(new XText(pair.Edited.Value));
                changed = true;
            }
        }

        if (!changed) return raw;
        using var output = new StringWriter(System.Globalization.CultureInfo.InvariantCulture);
        using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings {
            OmitXmlDeclaration = true, NewLineHandling = NewLineHandling.Entitize
        })) original.WriteTo(writer);
        return output.ToString();

        XElement? Parse(string markup) {
            if (string.IsNullOrWhiteSpace(markup)) return null;
            using var input = new StringReader(markup);
            using var reader = XmlReader.Create(input, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit, MaxCharactersInDocument = maximumCharacters
            });
            return XDocument.Load(reader, LoadOptions.PreserveWhitespace).Root;
        }
    }

    private static (XName Type, string? Name) ExposedChildKey(XElement child) =>
        (child.Name, child.Name == Excel2010 + "slicer" || child.Name == Excel2013 + "timeline"
            ? (string?)child.Attribute("name") : null);

    private static bool SameChildTypes(XElement[] original, XElement[] edited) {
        var counts = new Dictionary<XName, int>();
        for (int i = 0; i < original.Length; i++) {
            counts.TryGetValue(original[i].Name, out int originalCount);
            counts[original[i].Name] = originalCount + 1;
            counts.TryGetValue(edited[i].Name, out int editedCount);
            counts[edited[i].Name] = editedCount - 1;
        }
        return counts.Values.All(count => count == 0);
    }

    private static bool ApplyExposedAttributes(XElement original, XElement edited) {
        bool changed = false;
        foreach (XAttribute attribute in edited.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration
            && attribute.Name.Namespace != Compatibility)) {
            if ((string?)original.Attribute(attribute.Name) == attribute.Value) continue;
            original.SetAttributeValue(attribute.Name, attribute.Value);
            changed = true;
        }
        foreach (XAttribute attribute in original.Attributes().Where(attribute =>
            (attribute.Name.Namespace == XNamespace.None || attribute.Name.Namespace == Relationships)
            && !attribute.IsNamespaceDeclaration && edited.Attribute(attribute.Name) == null).ToArray()) {
            attribute.Remove();
            changed = true;
        }
        return changed;
    }
}
