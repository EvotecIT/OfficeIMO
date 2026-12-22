namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static string? StructureId(PageStructElement element) => element.StructureType switch {
        "Note" => NoteStructureId(element.ObjectId),
        "TH" => "header-" + element.ObjectId.ToString(System.Globalization.CultureInfo.InvariantCulture),
        _ => null
    };

    /// <summary>Records each element's page, parent and child count on the element, for the passes that write the tree.</summary>
    private static void LinkStructureTree(IReadOnlyList<LayoutResult.Page> pages) {
        foreach (var page in pages) {
            foreach (var element in page.StructElements) {
                element.IsOnSeveralPages = element.TreePage != null;
                element.TreePage ??= page;
                var local = LocalStructureParent(page, element);
                element.TreeParent = element.ParentElement ?? local;
                if (local != null) local.TreeChildCount++;
                if (element.ParentElement != null && !ReferenceEquals(element.ParentElement, local)) element.ParentElement.TreeChildCount++;
            }
        }
    }

    private static PageStructElement? LocalStructureParent(LayoutResult.Page page, PageStructElement element) =>
        element.ParentElementIndex is int index && index >= 0 && index < page.StructElements.Count ? page.StructElements[index] : null;

    private static string? InheritedStructureLanguage(PageStructElement element, string? documentLanguage) {
        while (element.TreeParent is { } parent) {
            if (parent.Language != null) return parent.Language;
            element = parent;
        }
        return documentLanguage;
    }

    private static Dictionary<PageStructElement, IReadOnlyList<string>> BuildTableHeaderAssociations(IReadOnlyList<LayoutResult.Page> pages) {
        int count = 0;
        foreach (var page in pages) count += page.StructElements.Count;
        var all = new List<PageStructElement>(count);
        foreach (var page in pages) all.AddRange(page.StructElements);
        // Only header cells produce associations; documents without them need no child index.
        if (!all.Any(element => element.StructureType == "TH")) return new Dictionary<PageStructElement, IReadOnlyList<string>>();
        var children = new Dictionary<PageStructElement, List<PageStructElement>>();
        var repeated = new HashSet<PageStructElement>();
        foreach (var element in all) {
            if (element.TreeParent == null || element.IsOnSeveralPages && !repeated.Add(element)) continue;
            if (!children.TryGetValue(element.TreeParent, out var siblings))
                children[element.TreeParent] = siblings = new(element.TreeParent.TreeChildCount);
            siblings.Add(element);
        }
        IEnumerable<PageStructElement> OrderedChildren(PageStructElement parent) {
            if (!children.TryGetValue(parent, out var list)) return Enumerable.Empty<PageStructElement>();
            var ordered = new List<PageStructElement>(list);
            SortStructureChildren(ordered);
            return ordered;
        }
        IEnumerable<PageStructElement> Rows(PageStructElement parent) {
            foreach (var child in OrderedChildren(parent)) {
                if (child.StructureType == "TR") yield return child;
                else if (child.StructureType is "THead" or "TBody" or "TFoot") {
                    foreach (var row in Rows(child)) yield return row;
                }
            }
        }
        var result = new Dictionary<PageStructElement, IReadOnlyList<string>>();
        foreach (var table in all.Where(element => element.StructureType == "Table")) {
            var cells = new List<(PageStructElement Element, int Row, long Column)>();
            var activeRowSpans = new List<(PageStructElement Element, int Row, long Column)>();
            int rowIndex = 0;
            foreach (var row in Rows(table)) {
                activeRowSpans.RemoveAll(span => (long)span.Row + span.Element.TableRowSpan <= rowIndex);
                long column = 0;
                foreach (var cell in OrderedChildren(row).Where(cell => cell.StructureType is "TH" or "TD")) {
                    // LogicalOrder orders siblings; it is not a physical column index.
                    // Skip columns occupied by row-spanning cells from earlier rows.
                    {
                        bool occupied;
                        do {
                            occupied = false;
                            foreach (var prior in activeRowSpans) {
                                if (prior.Row < rowIndex && (long)prior.Row + prior.Element.TableRowSpan > rowIndex &&
                                    prior.Column < column + cell.TableColumnSpan && prior.Column + prior.Element.TableColumnSpan > column) {
                                    column = prior.Column + prior.Element.TableColumnSpan;
                                    occupied = true;
                                }
                            }
                        } while (occupied);
                    }
                    cells.Add((cell, rowIndex, column));
                    if (cell.TableRowSpan > 1) activeRowSpans.Add((cell, rowIndex, column));
                    column += cell.TableColumnSpan;
                }
                rowIndex++;
            }
            var headers = cells.Where(cell => cell.Element.StructureType == "TH").ToArray();
            if (headers.Length == 0) continue;
            // Each data cell usually has one or two headers; collect them in header order without
            // an iterator chain per cell. Duplicate identifiers keep their first position.
            var applicable = new List<string>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (var cell in cells) {
                applicable.Clear();
                seen.Clear();
                foreach (var header in headers) {
                    if (ReferenceEquals(header.Element, cell.Element) || !(
                        ((header.Element.TableHeaderScope is "" or "Column" or "Both") && header.Row < cell.Row &&
                            header.Column < cell.Column + cell.Element.TableColumnSpan && header.Column + header.Element.TableColumnSpan > cell.Column) ||
                        ((header.Element.TableHeaderScope is "Row" or "Both") && header.Column < cell.Column &&
                            header.Row < (long)cell.Row + cell.Element.TableRowSpan && (long)header.Row + header.Element.TableRowSpan > cell.Row))) continue;
                    string id = StructureId(header.Element)!;
                    if (seen.Add(id)) applicable.Add(id);
                }
                if (applicable.Count > 0) result[cell.Element] = applicable.ToArray();
            }
        }
        return result;
    }
}
