using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using System.Globalization;

namespace OfficeIMO.Word {
    // Represents a table in a Word document and provides methods for
    // manipulating its content and formatting.
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public partial class WordTable {
        /// <summary>
        /// Add comment to a Table
        /// </summary>
        /// <param name="text">Comment text</param>
        /// <param name="author">Author of the comment</param>
        /// <param name="initials">Initials of the author</param>
        public WordComment AddComment(string text, string author, string initials) {
            OfficeXmlNode[] cells = WordTableXml.Rows(TableNode).SelectMany(WordTableXml.Cells).ToArray();
            if (cells.Length == 0) throw new InvalidOperationException("A table comment requires at least one cell.");

            OfficeXmlNode firstParagraph = cells[0].WChild("p");
            if (firstParagraph.IsNone) firstParagraph = WordTableXml.AppendContent(cells[0], "p");
            OfficeXmlNode lastParagraph = cells[cells.Length - 1].LastChild(W, "p");
            if (lastParagraph.IsNone) lastParagraph = WordTableXml.AppendContent(cells[cells.Length - 1], "p");
            WordComment wordComment = WordComment.Create(_document, author, initials, text);
            InsertComment(wordComment, firstParagraph, lastParagraph, lastParagraph);
            return wordComment;
        }

        internal void InsertComment(WordComment comment, OfficeXmlNode rangeStart, OfficeXmlNode rangeEnd, OfficeXmlNode reference) {
            OfficeXmlNode first = rangeStart.Elements().FirstOrDefault(child => !child.Is(W, "pPr"));
            if (first.IsNone) first = WordTableXml.TerminalExtension(rangeStart);
            OfficeXmlNode start = rangeStart.InsertBefore(rangeStart.CreateElement(W, "commentRangeStart"), first);
            start.SetAttribute(W, "id", comment.Id);

            OfficeXmlNode end = WordTableXml.AppendContent(rangeEnd, "commentRangeEnd");
            end.SetAttribute(W, "id", comment.Id);
            OfficeXmlNode run = reference.InsertBefore(reference.CreateElement(W, "r"), end.NextSibling);
            WordTableXml.AppendContent(run, "commentReference").SetAttribute(W, "id", comment.Id);
        }

        /// <summary>
        /// Distribute columns evenly by setting their size to the same value
        /// based on the current table width settings (or 100% Pct if not set).
        /// </summary>
        public WordTable DistributeColumnsEvenly() {
            if (Rows.Count == 0 || Rows[0].Cells.Count == 0) return this;
            int columnCount = Rows[0].Cells.Count;
            if (columnCount == 0) return this;

            CheckTableProperties();

            string? authoredType = WordTableWidthNative.NativeType(this.PropertiesNode().WChild("tblW"));
            if (authoredType == null)
                throw new NotSupportedException("Cannot distribute columns with an unsupported native preferred-width type.");
            bool physical = authoredType == "dxa" && TableWidthNativeValue > 0;
            int targetTotalWidth = physical ? TableWidthNativeValue
                : authoredType == "pct"
                    ? WordTableWidthNative.NumericValue(this.PropertiesNode().WChild("tblW"))
                        ?? (this.PropertiesNode().WChild("tblW").WAttr("w")?.Trim().EndsWith("%", StringComparison.Ordinal) == true
                            ? checked((int)Math.Round(TableWidthFraction * 5000d, MidpointRounding.AwayFromZero)) : 5000)
                    : 5000;
            string targetType = physical ? "dxa" : "pct";
            // Install the complete preference without refreshing an intermediate grid.
            OfficeXmlNode tableWidth = WordXmlEdits.ReplaceChild(this.PropertiesNode(), "tblW", WTblPrView.Order);
            WriteNativeWidth(tableWidth, targetType, targetTotalWidth);

            // Calculate width per column, handling potential rounding for the last column
            int baseColumnWidth = targetTotalWidth / columnCount;
            int remainder = targetTotalWidth % columnCount;

            List<int> newColumnWidths = new List<int>();
            for (int i = 0; i < columnCount; i++) {
                int currentWidth = baseColumnWidth;
                if (i == columnCount - 1) { // Add remainder to the last column
                    currentWidth += remainder;
                }
                newColumnWidths.Add(currentWidth);
            }

            // Apply the new widths to all cells in all rows
            foreach (var row in this.Rows) {
                // Ensure row has the expected number of cells for safety
                if (row.Cells.Count == columnCount) {
                    for (int j = 0; j < columnCount; j++) {
                        var cell = row.Cells[j];
                        OfficeXmlNode width = EnsureCellWidth(cell, ordered: false);
                        WriteNativeWidth(width, targetType, newColumnWidths[j]);
                    }
                }
            }

            RefreshGrid();
            return this;
        }

        /// <summary>
        /// Normalizes this table for online viewers by updating tblGrid only.
        /// Does not change authoring semantics (tblW, width type, positioning).
        /// Skips pure-Auto tables (keeps Word's native behavior):
        ///   - no table preferred width (or Auto),
        ///   - no column width type set,
        ///   - and all cells carry only the library's default tcW (DXA 2400).
        /// </summary>
        public void NormalizeForOnline() {
            try {
                bool explicitTableWidth = (WordTableWidthNative.ResolveType(this.PropertiesNode().WChild("tblW")) == "dxa" && TableWidthNativeValue > 0)
                                       || (WordTableWidthNative.ResolveType(this.PropertiesNode().WChild("tblW")) == "pct" && TableWidthFraction > 0);
                IEnumerable<OfficeXmlNode> rows = WordTableXml.Rows(TableNode);
                OfficeXmlNode first = WordTableXml.Cells(rows.FirstOrDefault()).FirstOrDefault();
                bool columnWidthTypeSet = first.WChild("tcPr").WChild("tcW").WAttr("type") != null;

                // Treat the library's constructor default (DXA 2400) as non-explicit.
                bool anyExplicitCellWidths = false;
                foreach (OfficeXmlNode row in rows) {
                    foreach (OfficeXmlNode cell in WordTableXml.Cells(row)) {
                        if (WordTableWidthNative.Read(cell.WChild("tcPr").WChild("tcW")) is { } width
                            && (width.Kind != WordTableWidthKind.Length || width.LengthValue!.Value.ToTwips() != 2400)) {
                            anyExplicitCellWidths = true;
                            break;
                        }
                    }
                    if (anyExplicitCellWidths) break;
                }

                bool pureAuto = !explicitTableWidth && !columnWidthTypeSet && !anyExplicitCellWidths;
                if (pureAuto) {
                    // Still convert merges so Online viewers display merged headers properly
                    ConvertHorizontalMergesToGridSpan();
                    return;
                }

                ConvertHorizontalMergesToGridSpan();
                // A complete source or explicitly authored grid carries geometry independent of preferences.
                // A spanning cell cannot recover the individual columns it covers.
                if (HasDerivedGrid || !HasCompletePhysicalGrid()) RefreshGrid();

                // Supply missing host cell margins without replacing direct authoring values.
                if (IsNestedTable) EnsureHostCellVerticalMargins(72);

                // Desktop Word may suppress top border when style-only; make sure
                // the first row has a top border if absent (nested tables only).
                if (IsNestedTable) EnsureFirstRowTopBorder();
            } catch { }
        }

        private bool HasCompletePhysicalGrid() {
            OfficeXmlNode grid = TableNode.WChild("tblGrid");
            if (grid.IsNone) return false;
            int columns = 0;
            long total = 0;
            foreach (OfficeXmlNode column in grid.WElements("gridCol")) {
                if (!int.TryParse(column.WAttr("w"), out int width) || width <= 0) return false;
                total += width;
                if (total > int.MaxValue) return false;
                columns++;
            }
            if (columns == 0) return false;
            foreach (OfficeXmlNode row in WordTableXml.Rows(TableNode)) {
                long occupied = 0;
                foreach (OfficeXmlNode offset in row.WChild("trPr").Children()) {
                    if (offset.NamespaceId != W || offset.LocalName is not ("gridBefore" or "gridAfter")) continue;
                    if (!int.TryParse(offset.WVal(), out int count) || count < 0) return false;
                    occupied += count;
                    if (occupied > columns) return false;
                }
                foreach (OfficeXmlNode cell in WordTableXml.Cells(row)) {
                    int span = 1;
                    OfficeXmlNode declared = cell.WChild("tcPr").WChild("gridSpan");
                    if (declared.Exists && (!int.TryParse(declared.WVal(), out span) || span <= 0)) return false;
                    occupied += span;
                    if (occupied > columns) return false;
                }
            }
            return true;
        }

        /// <summary>Supplies fallback first-row top borders when no direct table or cell top border is declared.</summary>
        private void EnsureFirstRowTopBorder() {
            if (this.PropertiesNode().WChild("tblBorders").WChild("top").Exists) return;
            OfficeXmlNode first = WordTableXml.Rows(TableNode).FirstOrDefault();
            foreach (OfficeXmlNode cell in WordTableXml.Cells(first)) {
                if (cell.WChild("tcPr").WChild("tcBorders").WChild("top").Exists) continue;
                OfficeXmlNode top = WordTableCellBorder.EnsureBorder(cell, WordTableCellBorder.Edge.Top);
                top.SetAttribute(W, "val", WordBorderStyle.Single.ToOpenXmlToken());
                top.SetAttribute(W, "sz", "4");
            }
        }

        /// <summary>Supplies missing host cell margins while preserving direct values, including zero.</summary>
        private void EnsureHostCellVerticalMargins(int twips) {
            OfficeXmlNode parentCell = TableNode.Parent;
            if (!parentCell.Is(W, "tc")) return;
            OfficeXmlNode properties = parentCell.GetOrPrependChild(W, "tcPr");
            OfficeXmlNode margins = properties.GetOrAddChild(W, "tcMar", WTcPrView.Order);
            foreach (string name in new[] { "top", "bottom" }) {
                if (margins.WChild(name).Exists) continue;
                OfficeXmlNode margin = margins.GetOrAddChild(W, name, TableCellMarginsOrder);
                WriteNativeWidth(margin, "dxa", twips);
            }
        }

        /// <summary>Converts legacy horizontal merge declarations to grid spans for online viewers.</summary>
        private void ConvertHorizontalMergesToGridSpan() {
            try {
                foreach (OfficeXmlNode row in WordTableXml.Rows(TableNode)) {
                    List<OfficeXmlNode> cells = WordTableXml.Cells(row).ToList();
                    for (int index = 0; index < cells.Count; index++) {
                        OfficeXmlNode properties = cells[index].WChild("tcPr");
                        OfficeXmlNode merge = properties.WChild("hMerge");
                        if (merge.WVal() != "restart") continue;

                        int end = index + 1;
                        while (end < cells.Count && WordTableXml.ContinuesMerge(cells[end], "hMerge")) end++;
                        if (end > index + 1 && end < cells.Count) {
                            OfficeXmlNode source = cells[end - 1].WChild("tcPr").WChild("shd");
                            if (source.WAttr("fill") != null) {
                                OfficeXmlNode target = cells[end].GetOrPrependChild(W, "tcPr");
                                OfficeXmlNode old = target.WChild("shd");
                                if (old.IsNone) target.InsertOrdered(source.Clone(), WTcPrView.Order);
                                else { target.InsertBefore(source.Clone(), old); old.Remove(); }
                            }
                        }

                        for (int remove = end - 1; remove > index; remove--) {
                            cells[remove].Remove();
                            cells.RemoveAt(remove);
                        }
                        properties.GetOrAddChild(W, "gridSpan", WTcPrView.Order)
                            .SetAttribute(W, "val", (end - index).ToString(CultureInfo.InvariantCulture));
                        merge.Remove();
                        WordTableCellPropertiesNormalizer.Normalize(properties);
                    }
                }
            } catch { }
        }

        /// <summary>Applies a table style defined in this table's document.</summary>
        /// <param name="style">A table style from <see cref="WordDocument.Styles"/>.</param>
        /// <returns>The current <see cref="WordTable"/> instance.</returns>
        /// <exception cref="ArgumentException">The style is not a table style of this document.</exception>
        [PowerForge.Fluent.FluentMutator]
        internal WordTable SetStyle(WordStyle style) {
            ArgumentNullException.ThrowIfNull(style);
            if (!ReferenceEquals(style.Document, _document)) throw new ArgumentException("The style belongs to another document.", nameof(style));
            if (style.Type != WordStyleType.Table) throw new ArgumentException($"'{style.StyleId}' is not a table style.", nameof(style));
            return SetStyleId(style.StyleId);
        }

        /// <summary>
        /// Applies a table style defined in the document.
        /// </summary>
        /// <param name="styleId">Identifier of the table style to apply.</param>
        /// <returns>The current <see cref="WordTable"/> instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordTable SetStyleId(string styleId) {
            if (!string.IsNullOrEmpty(styleId)) {
                _document.EnsureStyleDefinition(styleId);
                CheckTableProperties();
                this.PropertiesNode().GetOrAddChild(W, "tblStyle", WTblPrView.Order).SetAttribute(W, "val", styleId);
            }
            return this;
        }

        /// <summary>
        /// A bookmark stays with the original, as it does when Word copies a table: its id and name must be
        /// unique in the document.
        /// </summary>
        private void PrepareCopy(OfficeXmlNode source, OfficeXmlNode copy) {
            WordTable.CopyGridNormalizationState(source, copy);
            _document.AssignNewSdtIds(copy);
            foreach (OfficeXmlNode bookmark in WordFieldInventory.EnumerateFieldContent(copy, reserveInactiveCompatibilityIds: true)
                .Where(element => element.NamespaceId == W && element.LocalName is "bookmarkStart" or "bookmarkEnd").ToList()) {
                bookmark.Remove();
            }
        }

        /// <summary>
        /// Copies a row, with its formatting and content, and appends the copy as the last row of the table.
        /// </summary>
        /// <param name="row">The row to copy.</param>
        /// <returns>The appended row.</returns>
        public WordTableRow AddRowFromTemplate(WordTableRow row) {
            if (row == null) throw new InvalidOperationException("The table doesn't exists or rows doesn't exists");
            OfficeXmlNode last = WordTableXml.Rows(TableNode).LastOrDefault();
            if (last.IsNone) throw new InvalidOperationException("The table does not contain any rows.");

            OfficeXmlNode copy = row.RowNode.Clone();
            PrepareCopy(row.RowNode, copy);
            OfficeXmlNode inserted = WordTableXml.InsertionAnchor(TableNode, last, before: false).InsertAfterSelf(copy);
            if (inserted != copy) WordTable.CopyGridNormalizationState(copy, inserted);
            return Rows[Rows.Count - 1];
        }

        /// <summary>
        /// Merges a rectangular range of cells and returns the cell that holds the merged region.
        /// </summary>
        /// <param name="row">Zero-based starting row index.</param>
        /// <param name="column">Zero-based starting column index.</param>
        /// <param name="rowSpan">Number of rows spanned by the merged region.</param>
        /// <param name="columnSpan">Number of columns spanned by the merged region.</param>
        /// <param name="keepContent">
        /// When <c>true</c>, paragraphs of the merged cells move into the anchor cell; otherwise they are discarded.
        /// </param>
        /// <returns>The anchor (top-left) cell of the merged region. A span below one leaves the table unchanged.</returns>
        public WordTableCell MergeCells(int row, int column, int rowSpan, int columnSpan, bool keepContent = false) {
            if (rowSpan < 1 || columnSpan < 1) {
                return Rows[row].Cells[column];
            }

            // Validate every selected row's logical containers before the first
            // horizontal merge changes the rectangle's content or declarations.
            foreach (OfficeXmlNode rowNode in WordTableXml.Rows(TableNode).Skip(row).Take(rowSpan))
                _ = WordTableXml.Cells(rowNode).ToArray();

            for (int r = row; r < row + rowSpan; r++) {
                Rows[r].Cells[column].MergeHorizontally(columnSpan - 1, keepContent);
            }

            for (int c = column; c < column + columnSpan; c++) {
                Rows[row].MergeVertically(c, rowSpan - 1, keepContent);
            }
            return Rows[row].Cells[column];
        }

        /// <summary>
        /// Sets the table to AutoFit to Contents
        /// </summary>
        public WordTable AutoFitToContents() {
            SetLayoutAlgorithm("autofit");
            SetNativeTableWidth("auto", 0);
            foreach (WordTableCell cell in Cells) {
                OfficeXmlNode properties = cell.CellNode.GetOrPrependChild(W, "tcPr");
                WordXmlEdits.RemoveChild(properties, "tcW");
            }
            return this;
        }

        private void SetNativeTableWidth(string type, int width) {
            OfficeXmlNode element = this.PropertiesNode().GetOrAddChild(W, "tblW", WTblPrView.Order);
            WriteNativeWidth(element, type, width);
        }

        private static void WriteNativeWidth(OfficeXmlNode element, string type, int width) {
            element.SetAttribute(W, "type", type);
            element.SetAttribute(W, "w", width.ToString(CultureInfo.InvariantCulture));
        }

        private static OfficeXmlNode EnsureCellWidth(WordTableCell cell, bool ordered) {
            OfficeXmlNode properties = cell.CellNode.GetOrPrependChild(W, "tcPr");
            OfficeXmlNode width = properties.WChild("tcW");
            if (width.Exists) return width;
            return ordered ? properties.InsertOrdered(properties.CreateElement(W, "tcW"), WTcPrView.Order)
                : WordTableXml.AppendContent(properties, "tcW");
        }

        /// <summary>
        /// Sets the table to AutoFit to Window (100% width)
        /// </summary>
        public WordTable AutoFitToWindow() {
            SetLayoutAlgorithm("fixed");
            SetNativeTableWidth("pct", 5000);
            WordXmlEdits.RemoveChild(this.PropertiesNode(), "tblInd");

            IReadOnlyList<WordTableRow> rows = Rows;
            int columns = rows.FirstOrDefault()?.CellCount ?? 0;
            if (columns > 0) {
                int baseWidth = 5000 / columns;
                int remainder = 5000 % columns;
                foreach (WordTableRow row in rows) {
                    IReadOnlyList<WordTableCell> cells = row.Cells;
                    if (cells.Count != columns) continue;
                    for (int column = 0; column < columns; column++) {
                        int width = column == columns - 1 ? baseWidth + remainder : baseWidth;
                        WriteNativeWidth(EnsureCellWidth(cells[column], ordered: false), "pct", width);
                    }
                }
            }
            RefreshGrid();
            return this;
        }

        /// <summary>
        /// Sets the table to Fixed Width with the specified percentage
        /// </summary>
        /// <param name="percentage">Width percentage (0-100)</param>
        [PowerForge.Fluent.FluentMutator]
        internal WordTable SetFixedWidth(int percentage) {
            if (percentage < 0) percentage = 0;
            if (percentage > 100) percentage = 100;

            SetLayoutAlgorithm("fixed");
            SetNativeTableWidth("pct", percentage * 50);
            RefreshGrid();
            return this;
        }

        private void SetLayoutAlgorithm(string layout) {
            CheckTableProperties();
            this.PropertiesNode().GetOrAddChild(W, "tblLayout", WTblPrView.Order).SetAttribute(W, "type", layout);
        }

        /// <summary>
        /// Sets column widths using percentages. Values are scaled proportionally when they don't sum to 100.
        /// </summary>
        /// <param name="percentages">Column percentages in any positive ratio.</param>
        [PowerForge.Fluent.FluentMutator]
        internal WordTable SetColumnWidthsPercentage(params int[] percentages) {
            ArgumentNullException.ThrowIfNull(percentages);

            if (Rows.Count == 0 || Rows[0].Cells.Count == 0) {
                throw new InvalidOperationException("Cannot set column widths on an empty table.");
            }

            int columnCount = Rows[0].Cells.Count;
            if (percentages.Length != columnCount) {
                throw new ArgumentException($"Expected {columnCount} percentage values but received {percentages.Length}.", nameof(percentages));
            }

            if (percentages.Any(value => value < 0)) {
                throw new ArgumentOutOfRangeException(nameof(percentages), "Percentages must be non-negative.");
            }

            int total = percentages.Sum();
            if (total == 0) {
                throw new ArgumentException("At least one percentage must be greater than zero.", nameof(percentages));
            }

            SetLayoutAlgorithm("fixed");
            SetNativeTableWidth("pct", 5000);

            var widths = new int[columnCount];
            var remainders = new int[columnCount];
            int assigned = 0;

            for (int i = 0; i < columnCount; i++) {
                long scaled = (long)percentages[i] * 5000;
                int width = (int)(scaled / total);
                widths[i] = width;
                remainders[i] = (int)(scaled % total);
                assigned += width;
            }

            int diff = 5000 - assigned;
            if (diff > 0) {
                var indices = Enumerable.Range(0, columnCount)
                    .OrderByDescending(i => remainders[i])
                    .ThenBy(i => i)
                    .ToArray();
                for (int i = 0; i < diff; i++) {
                    widths[indices[i % indices.Length]]++;
                }
            }

            foreach (var row in Rows) {
                if (row.Cells.Count != columnCount) {
                    continue;
                }

                for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
                    WriteNativeWidth(EnsureCellWidth(row.Cells[columnIndex], ordered: true), "pct", widths[columnIndex]);
                }
            }
            RefreshGrid();
            return this;
        }

        /// <summary>
        /// Gets the current table layout mode based on its properties
        /// </summary>
        /// <returns>The current WordTableLayoutMode</returns>
        private WordTableLayoutMode GetCurrentLayoutMode() {
            string? layoutType = this.PropertiesNode().WChild("tblLayout").WAttr("type") ?? GetInheritedTableLayoutType();
            return layoutType switch {
                "fixed" => WordTableLayoutMode.Fixed,
                "autofit" or null => WordTableLayoutMode.AutoFit,
                _ => throw new ArgumentOutOfRangeException(nameof(layoutType), layoutType, "Unsupported Word table layout.")
            };
        }

        /// <summary>
        /// Sets the table width to a percentage of the window width
        /// </summary>
        /// <param name="percentage">Width percentage (0-100)</param>
        [PowerForge.Fluent.FluentMutator]
        internal WordTable SetWidthPercentage(int percentage) {
            if (percentage < 0) percentage = 0;
            if (percentage > 100) percentage = 100;
            this.Width = WordTableWidth.Percent(percentage);
            return this;
        }

        /// <summary>
        /// Creates a deep copy of the current table and inserts it after the table.
        /// </summary>
        /// <returns>The newly cloned <see cref="WordTable"/>.</returns>
        /// <example>
        /// <code>
        /// WordTable clone = table.Clone();
        /// </code>
        /// </example>
        public WordTable Clone() {
            return CloneAfterSelf();
        }

        /// <summary>
        /// Clones the table and inserts the clone after the current table.
        /// </summary>
        /// <returns>The cloned <see cref="WordTable"/>.</returns>
        /// <example>
        /// <code>
        /// WordTable copy = table.CloneAfterSelf();
        /// </code>
        /// </example>
        public WordTable CloneAfterSelf() {
            return CloneRelativeTo(TableNode, after: true);
        }

        /// <summary>
        /// Clones the table and inserts the clone before the current table.
        /// </summary>
        /// <returns>The cloned <see cref="WordTable"/>.</returns>
        /// <example>
        /// <code>
        /// WordTable copy = table.CloneBeforeSelf();
        /// </code>
        /// </example>
        public WordTable CloneBeforeSelf() {
            return CloneRelativeTo(TableNode, after: false);
        }

        /// <summary>
        /// Clones the table and inserts it relative to the specified paragraph.
        /// </summary>
        /// <param name="paragraph">Reference paragraph for insertion.</param>
        /// <param name="after">If true inserts after the paragraph, otherwise before.</param>
        /// <returns>The cloned <see cref="WordTable"/>.</returns>
        /// <example>
        /// <code>
        /// WordTable copy = table.Clone(paragraph, after: false);
        /// </code>
        /// </example>
        public WordTable Clone(WordParagraph paragraph, bool after = true) {
            return CloneRelativeTo(paragraph.ParagraphNode, after);
        }

        /// <summary>
        /// Clones the table and inserts it relative to another table.
        /// </summary>
        /// <param name="table">Reference table for insertion.</param>
        /// <param name="after">If true inserts after the table, otherwise before.</param>
        /// <returns>The cloned <see cref="WordTable"/>.</returns>
        /// <example>
        /// <code>
        /// WordTable copy = table1.Clone(table2, after: true);
        /// </code>
        /// </example>
        public WordTable Clone(WordTable table, bool after = true) {
            return CloneRelativeTo(table.TableNode, after);
        }

        private WordTable CloneRelativeTo(OfficeXmlNode anchor, bool after) {
            OfficeXmlNode copy = TableNode.Clone();
            PrepareCopy(TableNode, copy);
            OfficeXmlNode inserted = after ? anchor.InsertAfterSelf(copy) : anchor.Parent.InsertBefore(copy, anchor);
            if (inserted != copy) WordTable.CopyGridNormalizationState(copy, inserted);
            if (inserted.Tree != null) _document._ownedModel?.MarkChanged();
            return WordConverterNodes.CreateTable(_document, inserted);
        }
    }
}
