using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Excel.PivotXml;

internal partial class Element {
    /// <summary>Reconciles the exposed SDK view with the original branches it projected away.</summary>
    internal static string MergeExposedAlternateContent(string raw, string edited, Func<string, bool> supportsNamespace, long maximumCharacters) {
        XElement? original = Parse(raw);
        XElement? replacement = Parse(edited);
        if (original == null || replacement == null || !original.Descendants(AlternateContent).Any()) return edited;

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
            var remaining = ProjectedChildren(pair.Original).Select((child, index) => (Child: child, Index: index))
                .GroupBy(entry => entry.Child.Name).ToDictionary(group => group.Key, group => new Queue<(XElement Child, int Index)>(group));
            XElement? preceding = null;
            int matchedIndex = -1;
            foreach (XElement child in ProjectedChildren(pair.Edited)) {
                if (remaining.TryGetValue(child.Name, out var candidates) && candidates.Count > 0) {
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
                // The SDK may project away ignorable extensions. The SpreadsheetML nodes in
                // the selected branch, however, are visible to the exposed DOM.
                if (missed.Name.Namespace != Main) continue;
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

        return changed ? original.ToString(SaveOptions.DisableFormatting) : raw;

        XElement? Parse(string markup) {
            if (string.IsNullOrWhiteSpace(markup)) return null;
            using var input = new StringReader(markup);
            using var reader = XmlReader.Create(input, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit, MaxCharactersInDocument = maximumCharacters
            });
            return XDocument.Load(reader, LoadOptions.PreserveWhitespace).Root;
        }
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
