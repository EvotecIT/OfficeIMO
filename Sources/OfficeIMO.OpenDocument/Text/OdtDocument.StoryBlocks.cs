namespace OfficeIMO.OpenDocument;

public sealed partial class OdtDocument {
    /// <summary>
    /// Reads a story like <see cref="EnumerateContentBlocks"/> and also returns the blocks that method leaves out: the
    /// stored entries of indexes, numbered paragraphs, and drawings anchored to the page instead of a paragraph.
    /// </summary>
    /// <remarks>Some of these blocks are copies. <see cref="SourceOf"/> finds the element a copy was made from.</remarks>
    internal IEnumerable<OdtContentBlock> EnumerateStoryBlocks(XElement container) =>
        EnumerateStoryBlocks(container, GetPartPath(container), null, 0, null, new Dictionary<string, (string ListId, string? Style)>(StringComparer.Ordinal));

    /// <summary>The element of this document that a copy from <see cref="EnumerateStoryBlocks(XElement)"/> stands for.</summary>
    internal static XElement SourceOf(XElement element) => element.Annotation<CopiedFrom>()?.Element ?? element;

    /// <summary>The document an element belongs to, or for a copy the document it was made from.</summary>
    internal static XDocument? DocumentOf(XElement element) => element.Document ??
        element.AncestorsAndSelf().Select(ancestor => ancestor.Annotation<CopiedFrom>()).FirstOrDefault(copied => copied != null)?.Element.Document;

    internal static bool IsIndex(XElement element) => element.Name.Namespace == OdfNamespaces.Text &&
        element.Name.LocalName is "table-of-content" or "alphabetical-index" or "bibliography" or "illustration-index" or
            "table-index" or "object-index" or "user-index";

    /// <summary>Whether a drawing stands among the blocks of a story instead of inside a paragraph.</summary>
    internal static bool IsBlockDrawing(XElement element) =>
        element.Name.Namespace == OdfNamespaces.Draw && element.Parent != null &&
        (element.Parent.Name.Namespace == OdfNamespaces.Office || element.Parent.Name.Namespace == OdfNamespaces.Style ||
            element.Parent.Name == OdfNamespaces.Text + "section");

    private sealed class CopiedFrom(XElement element) {
        internal XElement Element { get; } = element;
    }

    /// <summary>Copies an element so that <see cref="SourceOf"/> finds the original of each part.</summary>
    internal static XElement Copy(XElement source) {
        var copy = new XElement(source);
        using IEnumerator<XElement> originals = source.DescendantsAndSelf().GetEnumerator();
        foreach (XElement element in copy.DescendantsAndSelf()) {
            originals.MoveNext();
            element.AddAnnotation(new CopiedFrom(SourceOf(originals.Current)));
        }
        return copy;
    }

    private IEnumerable<OdtContentBlock> EnumerateStoryBlocks(XElement container, string partPath, bool? orderedList, int listLevel,
        string? inheritedListStyleName, Dictionary<string, (string ListId, string? Style)> numberedLists) {
        XElement? handled = null;
        foreach (XElement element in container.Elements()) {
            if (handled != null) {
                if (element == handled) handled = null;
                continue;
            }
            XName name = element.Name;
            if (OdfTextTraversal.IsParagraph(element)) {
                yield return OdtContentBlock.FromParagraph(new OdtParagraph(this, element, partPath), orderedList.HasValue, orderedList, listLevel);
            } else if (name == OdfNamespaces.Table + "table") {
                yield return OdtContentBlock.FromTable(new OdtTable(this, element));
            } else if (name == OdfNamespaces.Text + "list") {
                string? styleName = (string?)element.Attribute(OdfNamespaces.Text + "style-name") ?? inheritedListStyleName;
                int level = orderedList.HasValue ? listLevel + 1 : listLevel;
                bool ordered = OdfListStyleStore.IsOrdered(this, styleName, partPath, level: level + 1);
                foreach (OdtContentBlock block in EnumerateStoryBlocks(element, partPath, ordered, level, styleName, numberedLists)) yield return block;
            } else if (name == OdfNamespaces.Text + "numbered-paragraph") {
                XElement list = ReadNumberedParagraphs(element, numberedLists, out XElement last);
                if (last != element) handled = last;
                var section = new XElement(OdfNamespaces.Text + "section", list);
                section.AddAnnotation(new CopiedFrom(element));
                foreach (OdtContentBlock block in EnumerateStoryBlocks(section, partPath, null, 0, null, numberedLists))
                    yield return block;
            } else if (name == OdfNamespaces.Text + "section" || name == OdfNamespaces.Text + "list-item" || name == OdfNamespaces.Text + "list-header" ||
                       name == OdfNamespaces.Text + "index-body" || name == OdfNamespaces.Text + "index-title" || name == OdfNamespaces.Draw + "text-box" ||
                       name == OdfNamespaces.Draw + "g" || name == OdfNamespaces.Draw + "a" || IsIndex(element) ||
                       name == OdfNamespaces.Draw + "frame" && element.Element(OdfNamespaces.Draw + "text-box") != null) {
                foreach (OdtContentBlock block in EnumerateStoryBlocks(element, partPath, orderedList, listLevel, inheritedListStyleName, numberedLists))
                    yield return block;
            } else if (name.Namespace == OdfNamespaces.Draw && name.LocalName is "frame" or "custom-shape" or "rect" or "line" or "polyline" or
                           "polygon" or "regular-polygon" or "path" or "circle" or "ellipse" or "connector" or "caption" or "measure" or "control") {
                var holder = new XElement(OdfNamespaces.Text + "p", Copy(element));
                holder.AddAnnotation(new CopiedFrom(element));
                yield return OdtContentBlock.FromParagraph(new OdtParagraph(this, holder, partPath));
            }
        }
    }

    /// <summary>Writes adjacent numbered paragraphs of one list as the nested list they stand for.</summary>
    private static XElement ReadNumberedParagraphs(XElement first, Dictionary<string, (string ListId, string? Style)> numberedLists, out XElement last) {
        XNamespace text = OdfNamespaces.Text;
        string? id = (string?)first.Attribute(text + "list-id"), statedStyle = (string?)first.Attribute(text + "style-name"), style = statedStyle;
        string? continued = null;
        if (id != null && numberedLists.TryGetValue(id, out (string ListId, string? Style) previous)) {
            continued = previous.ListId;
            style ??= previous.Style;
        }
        string listId = "numbered-paragraphs-" + Guid.NewGuid().ToString("N");
        XElement root = CreateList();
        root.SetAttributeValue(XNamespace.Xml + "id", listId);
        if (id != null) {
            root.SetAttributeValue(text + "continue-list", continued);
            numberedLists[id] = (listId, style);
        }
        var open = new List<XElement> { root };
        last = first;
        for (XElement? item = first; item != null && item.Name == text + "numbered-paragraph" &&
             (string?)item.Attribute(text + "list-id") == id && (string?)item.Attribute(text + "style-name") == statedStyle;
             item = item.ElementsAfterSelf().FirstOrDefault()) {
            last = item;
            int level = int.TryParse((string?)item.Attribute(text + "level"), NumberStyles.None, CultureInfo.InvariantCulture, out int value)
                ? Math.Max(1, Math.Min(10, value)) : 1;
            if (open.Count > level) open.RemoveRange(level, open.Count - level);
            while (open.Count < level) {
                XElement parent = open[open.Count - 1];
                XElement nested = CreateList();
                if (parent.Elements().LastOrDefault() is not XElement holder) parent.Add(holder = new XElement(text + "list-item"));
                holder.Add(nested);
                open.Add(nested);
            }
            var entry = new XElement(text + "list-item", item.Elements().Where(OdfTextTraversal.IsParagraph).Select(Copy));
            entry.SetAttributeValue(text + "start-value", (string?)item.Attribute(text + "start-value"));
            open[open.Count - 1].Add(entry);
        }
        return root;

        XElement CreateList() => new(text + "list", style == null ? null : new XAttribute(text + "style-name", style));
    }
}
