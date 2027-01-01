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

    /// <summary>Records on every table cell the identifiers of the header cells that apply to it.</summary>
    private static void AssociateTableHeaders(IReadOnlyList<LayoutResult.Page> pages) {
        // Only header cells produce associations; documents without them need no child lists.
        if (!pages.Any(page => page.StructElements.Any(element => element.StructureType == "TH"))) return;
        var tables = new List<PageStructElement>();
        var repeated = new HashSet<PageStructElement>();
        foreach (var page in pages) {
            foreach (var element in page.StructElements) {
                if (element.IsOnSeveralPages && !repeated.Add(element)) continue;
                if (element.StructureType == "Table") tables.Add(element);
                if (element.TreeParent is { StructureType: "Table" or "THead" or "TBody" or "TFoot" or "TR" } parent)
                    (parent.TableChildren ??= new List<PageStructElement>(parent.TreeChildCount)).Add(element);
            }
        }
        static List<PageStructElement> OrderedChildren(PageStructElement parent) {
            if (parent.TableChildren == null) return new List<PageStructElement>();
            SortStructureChildren(parent.TableChildren);
            return parent.TableChildren;
        }
        static IEnumerable<PageStructElement> Rows(PageStructElement parent) {
            foreach (var child in OrderedChildren(parent)) {
                if (child.StructureType == "TR") yield return child;
                else if (child.StructureType is "THead" or "TBody" or "TFoot") {
                    foreach (var row in Rows(child)) yield return row;
                }
            }
        }
        foreach (var table in tables) {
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
            // Headers follow row order. A column header applies only below its row and a row header only to
            // the rows it spans, so a long table with row headers compares each cell with a few of them.
            var identifiers = new string[headers.Length];
            var columnHeaders = new List<int>();
            var rowHeaders = new List<int>();
            long longestRowHeader = 1;
            for (int index = 0; index < headers.Length; index++) {
                PageStructElement header = headers[index].Element;
                identifiers[index] = StructureId(header)!;
                if (header.TableHeaderScope is "" or "Column" or "Both") columnHeaders.Add(index);
                if (header.TableHeaderScope is "Row" or "Both") {
                    rowHeaders.Add(index);
                    longestRowHeader = Math.Max(longestRowHeader, header.TableRowSpan);
                }
            }
            int firstRowHeader = 0;
            var matches = new List<int>();
            var applicable = new List<string>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            // The cells of a column name the same single header.
            var onlyHeader = new string[headers.Length][];
            foreach (var cell in cells) {
                matches.Clear();
                foreach (int index in columnHeaders) {
                    var header = headers[index];
                    if (header.Row >= cell.Row) break;
                    if (header.Column < cell.Column + cell.Element.TableColumnSpan && header.Column + header.Element.TableColumnSpan > cell.Column)
                        matches.Add(index);
                }
                // Cells follow row order too, so headers that ended before this row are passed for good.
                while (firstRowHeader < rowHeaders.Count && headers[rowHeaders[firstRowHeader]].Row + longestRowHeader <= cell.Row) firstRowHeader++;
                for (int position = firstRowHeader; position < rowHeaders.Count; position++) {
                    var header = headers[rowHeaders[position]];
                    if (header.Row >= (long)cell.Row + cell.Element.TableRowSpan) break;
                    if (header.Column < cell.Column && (long)header.Row + header.Element.TableRowSpan > cell.Row) matches.Add(rowHeaders[position]);
                }
                if (matches.Count == 0) continue;
                // Identifiers keep header order, and a repeated one keeps its first position.
                matches.Sort();
                applicable.Clear();
                seen.Clear();
                foreach (int index in matches) {
                    if (!ReferenceEquals(headers[index].Element, cell.Element) && seen.Add(identifiers[index])) applicable.Add(identifiers[index]);
                }
                if (applicable.Count == 0) continue;
                cell.Element.TableHeaderIds = matches.Count == 1 ? onlyHeader[matches[0]] ??= applicable.ToArray() : applicable.ToArray();
            }
        }
        // The tree has its own index of the children.
        foreach (var page in pages) {
            foreach (var element in page.StructElements) element.TableChildren = null;
        }
    }
}
