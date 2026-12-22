using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents a table within a <see cref="WordDocument"/>.
    /// </summary>
    public sealed partial class WordTable : WordElement {
        /// <summary>
        /// Gets all <see cref="WordParagraph"/> instances contained in the table.
        /// </summary>
        public IReadOnlyList<WordParagraph> Paragraphs {
            get {
                var list = new List<WordParagraph>();
                foreach (OfficeXmlNode row in WordTableXml.Rows(TableNode)) {
                    foreach (OfficeXmlNode cell in WordTableXml.Cells(row)) {
                        foreach (OfficeXmlNode paragraph in cell.Children(W, "p")) {
                            if (paragraph.IsModelElement()) list.AddRange(_document.ConvertParagraphNodeToWordParagraphs(paragraph));
                        }
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// Allow row to break across pages
        /// This sets each row to allow page break
        /// You can set each row separately as well
        /// Getting value returns true if any row allows page break
        /// For complete control use WordTableRow.AllowRowBreakAcrossPages
        /// </summary>
        public bool AllowRowBreakAcrossPages {
            get {
                bool allowRowToBreakAcrossPages = false;
                foreach (var row in this.Rows) {
                    if (row.AllowRowBreakAcrossPages) {
                        allowRowToBreakAcrossPages = true;
                        break;
                    }
                }
                return allowRowToBreakAcrossPages;
            }
            set {
                foreach (var row in this.Rows) {
                    row.AllowRowBreakAcrossPages = value;
                }
            }
        }


        /// <summary>
        /// Gets or sets the built-in table style applied to this table.
        /// Returns <c>null</c> when no built-in style is assigned. Set <c>null</c> to remove the style reference.
        /// </summary>
        public WordTableStyle? Style {
            get {
                string? styleId = this.PropertiesNode().WChild("tblStyle").WVal();
                return styleId != null && WordTableStyles.TryGetStyle(styleId, out WordTableStyle style) ? style : null;
            }
            set {
                if (value == null) {
                    WordXmlEdits.RemoveChild(this.PropertiesNode(), "tblStyle");
                    return;
                }
                SetStyleId(WordTableStyles.GetStyleId(value.Value));
            }
        }

        /// <summary>
        /// Gets or sets the horizontal alignment of the table within the page.
        /// Logical start/end values read from a document resolve using the table's declared direction.
        /// </summary>
        public OfficeHorizontalAlignment? Alignment {
            get {
                OfficeXmlNode properties = this.PropertiesNode();
                OfficeXmlNode justification = properties.WChild("jc");
                return justification.IsNone ? null :
                    WordTableAlignmentResolver.Read(justification, WordTableAlignmentResolver.IsRightToLeft(properties));
            }
            set {
                CheckTableProperties();
                OfficeXmlNode properties = this.PropertiesNode();
                if (!value.HasValue) { WordXmlEdits.RemoveChild(properties, "jc"); return; }
                properties.GetOrAddChild(W, "jc", WTblPrView.Order).SetAttribute(W, "val", value.Value.ToOpenXmlToken());
            }
        }

        /// <summary>Gets or sets the directly authored preferred width. Null removes tblW and preserves the grid.</summary>
        /// <remarks>Reading preserves native lexical and partial declarations. Unsupported declarations throw
        /// when accessed as a value; native load/save retains them.</remarks>
        public WordTableWidth? Width {
            get => WordTableWidthNative.Read(this.PropertiesNode().WChild("tblW"));
            set {
                CheckTableProperties();
                if (!value.HasValue) {
                    WordXmlEdits.RemoveChild(this.PropertiesNode(), "tblW");
                    if (!_suppressGridRefresh) ClearDerivedGrid();
                    return;
                }
                OfficeXmlNode width = WordXmlEdits.ReplaceChild(this.PropertiesNode(), "tblW", WTblPrView.Order);
                WordTableWidthNative.Write(width, value.Value);
                if (!_suppressGridRefresh) RefreshTblGridFromColumnWidths();
            }
        }

        /// <summary>
        /// Specifies that the first row conditional formatting shall be applied to the table.
        /// </summary>
        internal bool? ConditionalFormattingFirstRow {
            get => GetTableLookFlag(TableLookFirstRow);
            set => SetTableLookFlag(TableLookFirstRow, value);
        }
        /// <summary>
        /// Specifies that the last row conditional formatting shall be applied to the table.
        /// </summary>
        internal bool? ConditionalFormattingLastRow {
            get => GetTableLookFlag(TableLookLastRow);
            set => SetTableLookFlag(TableLookLastRow, value);
        }
        /// <summary>
        /// Specifies that the first column conditional formatting shall be applied to the table.
        /// </summary>
        internal bool? ConditionalFormattingFirstColumn {
            get => GetTableLookFlag(TableLookFirstColumn);
            set => SetTableLookFlag(TableLookFirstColumn, value);
        }
        /// <summary>
        /// Specifies that the last column conditional formatting shall be applied to the table.
        /// </summary>
        internal bool? ConditionalFormattingLastColumn {
            get => GetTableLookFlag(TableLookLastColumn);
            set => SetTableLookFlag(TableLookLastColumn, value);
        }
        /// <summary>
        /// Specifies that the horizontal banding conditional formatting shall not be applied to the table.
        /// </summary>
        internal bool? ConditionalFormattingNoHorizontalBand {
            get => GetTableLookFlag(TableLookNoHorizontalBand);
            set => SetTableLookFlag(TableLookNoHorizontalBand, value);
        }
        /// <summary>
        /// Specifies that the vertical banding conditional formatting shall not be applied to the table.
        /// </summary>
        internal bool? ConditionalFormattingNoVerticalBand {
            get => GetTableLookFlag(TableLookNoVerticalBand);
            set => SetTableLookFlag(TableLookNoVerticalBand, value);
        }

        /// <summary>Gets or sets whether the table style formats the first row.</summary>
        public bool FirstRow {
            get => ConditionalFormattingFirstRow == true;
            set => ConditionalFormattingFirstRow = value;
        }
        /// <summary>Gets or sets whether the table style formats the last row.</summary>
        public bool LastRow {
            get => ConditionalFormattingLastRow == true;
            set => ConditionalFormattingLastRow = value;
        }
        /// <summary>Gets or sets whether the table style formats the first column.</summary>
        public bool FirstColumn {
            get => ConditionalFormattingFirstColumn == true;
            set => ConditionalFormattingFirstColumn = value;
        }
        /// <summary>Gets or sets whether the table style formats the last column.</summary>
        public bool LastColumn {
            get => ConditionalFormattingLastColumn == true;
            set => ConditionalFormattingLastColumn = value;
        }
        /// <summary>Gets or sets whether the table style bands alternate rows.</summary>
        public bool BandedRows {
            get => ConditionalFormattingNoHorizontalBand != true;
            set => ConditionalFormattingNoHorizontalBand = !value;
        }
        /// <summary>Gets or sets whether the table style bands alternate columns.</summary>
        public bool BandedColumns {
            get => ConditionalFormattingNoVerticalBand != true;
            set => ConditionalFormattingNoVerticalBand = !value;
        }

        /// <summary>
        /// Specifies that the first row shall be repeated at the top of each page on which the table is displayed.
        /// </summary>
        public bool RepeatHeaderRow {
            get => Rows.FirstOrDefault()?.RepeatHeaderRow ?? false;
            set {
                WordTableRow? firstRow = Rows.FirstOrDefault();
                if (firstRow != null) {
                    firstRow.RepeatHeaderRow = value;
                }
            }
        }

        /// <summary>
        /// Gets the number of rows in the table.
        /// </summary>
        public int RowCount => WordTableXml.Rows(TableNode).Count();

        /// <summary>
        /// Gets the table's rows in document order, including rows inside content controls and custom XML.
        /// </summary>
        public IReadOnlyList<WordTableRow> Rows {
            get {
                // Loops that index Rows would otherwise rebuild the list on every access. The list is kept until rows
                // are added, removed or moved, and it is read-only because callers share it.
                OfficeXmlNode table = TableNode;
                RowsSnapshot? snapshot = _rows;
                if (snapshot != null && snapshot.IsCurrent(table)) return snapshot.Rows;
                // What the list is read from is noted before reading it, so edits made while reading are checked later.
                snapshot = new RowsSnapshot(table);
                snapshot.Rows = new System.Collections.ObjectModel.ReadOnlyCollection<WordTableRow>(EnumerateRows().ToArray());
                _rows = snapshot;
                return snapshot.Rows;
            }
        }

        private RowsSnapshot? _rows;

        /// <summary>
        /// A row list and the state of the tree it was read from. Cell text and formatting, nested tables and edits
        /// elsewhere in the part leave it current: the rows change only when the table, or a content control or custom
        /// XML element that holds rows, gains or loses a child, or when the table moves.
        /// </summary>
        private sealed class RowsSnapshot {
            private readonly OfficeXmlNode _table;
            // Whether a row is a model element depends on the table's ancestors, so a table that moves reads its rows again.
            private readonly int[] _ancestors;
            private int _version;
            private int _childListVersion;

            internal RowsSnapshot(OfficeXmlNode table) {
                _table = table;
                _version = table.Tree?.Version ?? 0;
                _childListVersion = table.Tree?.ChildListVersion ?? 0;
                var ancestors = new List<int>();
                for (OfficeXmlNode current = table.Parent; current.Exists; current = current.Parent) ancestors.Add(current.Node);
                _ancestors = ancestors.ToArray();
            }

            internal IReadOnlyList<WordTableRow> Rows { get; set; } = Array.Empty<WordTableRow>();

            internal bool IsCurrent(OfficeXmlNode table) {
                if (table != _table) return false;
                OfficeXmlTree? tree = table.Tree;
                if (tree == null || tree.Version == _version) return true;
                if (!HasSameAncestors(table)) return false;
                // The tree remembers which elements recent insertions and removals changed; once it has forgotten one,
                // the rows are read again.
                int changes = tree.ChildListVersion - _childListVersion;
                for (int offset = 1; offset <= changes; offset++) {
                    int parent = tree.ChildListChangedAt(_childListVersion + offset);
                    if (parent == OfficeXmlTree.NoNode || HoldsRows(table, new OfficeXmlNode(tree, parent))) return false;
                }
                _version = tree.Version;
                _childListVersion = tree.ChildListVersion;
                return true;
            }

            private bool HasSameAncestors(OfficeXmlNode table) {
                int index = 0;
                for (OfficeXmlNode current = table.Parent; current.Exists; current = current.Parent) {
                    if (index == _ancestors.Length || _ancestors[index++] != current.Node) return false;
                }
                return index == _ancestors.Length;
            }

            // The table's children, and those of a content control or custom XML element between the table and its
            // rows, decide the rows. Elements inside a row or cell, such as paragraphs and nested tables, don't.
            private static bool HoldsRows(OfficeXmlNode table, OfficeXmlNode element) {
                for (OfficeXmlNode current = element; current.Exists; current = current.Parent) {
                    if (current == table) return true;
                    if (!current.Is(W, "sdt") && !current.Is(W, "sdtContent") && !current.Is(W, "customXml")) return false;
                }
                return false;
            }
        }


        private readonly OfficeXmlNode _tableNode;
        internal OfficeXmlNode TableNode => _document.ReadRetainedNode(_tableNode);
        // Conversion views read valid omitted properties without provisioning the
        // editing defaults used by ordinary public table wrappers.
        internal bool IsReadOnlyView { get; }
        private readonly WordNodeWrapperCache<WordTableRow> _rowCache = new(static row => row.RowNode);

        internal void TrackRow(WordTableRow row) => _rowCache.Remember(row);

        private IEnumerable<WordTableRow> EnumerateRows() {
            foreach (OfficeXmlNode row in WordTableXml.Rows(TableNode)) yield return GetOrCreateRow(row);
        }

        private WordTableRow GetOrCreateRow(OfficeXmlNode row) {
            if (_rowCache.Find(row) is { } existing) return existing;
            var wordRow = new WordTableRow(this, row, _document);
            _rowCache.Remember(wordRow);
            return wordRow;
        }

        private WordDocument _document;
        internal WordDocument Document => _document;
        /// <summary>
        /// Provides positioning information for the table within the document.
        /// </summary>
        public WordTablePosition Position { get; }

        /// <summary>
        /// Gets direct table formatting settings, including tables without a named style.
        /// </summary>
        public WordTableStyleDetails? StyleDetails {
            get {
                return new WordTableStyleDetails(this);
            }
        }


        // Word's default text width (Letter, 1 inch margins) when no section is known.
        private const int DefaultTableTextWidthTwips = 9360;
        // Word's default left and right cell margins (0.08 inch each).
        private const int DefaultCellHorizontalMarginsTwips = 216;
        private const int MinimumDefaultColumnWidthTwips = 360;

        /// <summary>
        /// Returns the text width of the section new body content is added to, so a
        /// table created without explicit widths fills the text area instead of a
        /// fixed width per column.
        /// </summary>
        private static int GetSectionTextWidthTwips(WordDocument document) {
            WordSection? section = document.Sections.Count > 0 ? document.Sections[document.Sections.Count - 1] : null;
            long? pageWidth = section?.PageSetup.Size.Width?.ToTwips();
            if (section == null || !pageWidth.HasValue) return DefaultTableTextWidthTwips;
            long width = pageWidth.Value - (section.PageSetup.Margins.Left?.ToTwips() ?? 0) - (section.PageSetup.Margins.Right?.ToTwips() ?? 0) - (section.PageSetup.Margins.Gutter?.ToTwips() ?? 0);
            return width > MinimumDefaultColumnWidthTwips ? (int)Math.Min(width, int.MaxValue) : DefaultTableTextWidthTwips;
        }

        private static int GetCellTextWidthTwips(WordDocument document, OfficeXmlNode cell) {
            OfficeXmlNode width = cell.WChild("tcPr").WChild("tcW");
            if (width.WAttr("type") == "dxa" && width.WInt32("w") is int twips &&
                twips - DefaultCellHorizontalMarginsTwips > MinimumDefaultColumnWidthTwips) {
                return twips - DefaultCellHorizontalMarginsTwips;
            }
            return GetSectionTextWidthTwips(document);
        }

        private static int GetDefaultColumnWidthTwips(int textWidthTwips, int columns) =>
            Math.Max(MinimumDefaultColumnWidthTwips, textWidthTwips / Math.Max(1, columns));

        private static OfficeXmlNode GenerateTable(WordDocument document, OfficeXmlNode parent,
            int rows, int columns, WordTableStyle tableStyle, int textWidthTwips) {
            ArgumentOutOfRangeException.ThrowIfNegative(rows);
            string columnWidth = GetDefaultColumnWidthTwips(textWidthTwips, columns).ToString(CultureInfo.InvariantCulture);
            string styleId = WordTableStyles.GetStyleId(tableStyle);
            document.MarkTableNormalizationRequired();
            WordInlineStyles.Ensure(document, styleId);
            // A detached table of a document on its own package is built in the document's tree.
            OfficeXmlNode table = !parent.IsNone ? parent.CreateElement(W, "tbl")
                : new OfficeXmlNode(document.Model.Document, document.Model.Body).CreateElement(W, "tbl");
            SetDerivedGridState(table, true);

            OfficeXmlNode properties = WordTableXml.AppendContent(table, "tblPr");
            WordTableXml.AppendContent(properties, "tblStyle").SetAttribute(W, "val", styleId);
            OfficeXmlNode width = WordTableXml.AppendContent(properties, "tblW");
            width.SetAttribute(W, "w", "0");
            width.SetAttribute(W, "type", "auto");
            WordTableXml.AppendContent(properties, "tblLook").SetAttribute(W, "val",
                NativeDefaultTableLook.ToString("X4", CultureInfo.InvariantCulture));
            OfficeXmlNode grid = WordTableXml.AppendContent(table, "tblGrid");
            for (int column = 0; column < columns; column++)
                WordTableXml.AppendContent(grid, "gridCol").SetAttribute(W, "w", columnWidth);

            for (int index = 0; index < rows; index++) {
                OfficeXmlNode row = WordTableXml.AppendContent(table, "tr");
                if (index == 0 && tableStyle == WordTableStyle.OfficeIMOModern) {
                    OfficeXmlNode rowProperties = WordTableXml.AppendContent(row, "trPr");
                    WordTableXml.AppendContent(rowProperties, "tblHeader");
                }
                for (int column = 0; column < columns; column++)
                    AddAuthoredCellContent(WordTableXml.AppendContent(row, "tc"), columnWidth, initializeParagraph: true);
            }
            return table;
        }

        internal static WordTable InsertAuthoredTable(WordDocument document, OfficeXmlNode parent, OfficeXmlNode boundary,
            int rows, int columns, WordTableStyle tableStyle) {
            int width = parent.Is(W, "tc") ? GetCellTextWidthTwips(document, parent) : GetSectionTextWidthTwips(document);
            OfficeXmlNode generated = GenerateTable(document, parent, rows, columns, tableStyle, width);
            OfficeXmlNode table = parent.InsertBefore(generated, boundary);
            if (table != generated) SetDerivedGridState(table, true);
            document._ownedModel?.MarkChanged();
            return new WordTable(document, table);
        }

        internal static void AddAuthoredCellContent(OfficeXmlNode cell, string width, bool initializeParagraph) {
            OfficeXmlNode properties = WordTableXml.AppendContent(cell, "tcPr");
            OfficeXmlNode cellWidth = WordTableXml.AppendContent(properties, "tcW");
            cellWidth.SetAttribute(W, "type", "dxa");
            cellWidth.SetAttribute(W, "w", width);
            OfficeXmlNode paragraph = WordTableXml.AppendContent(cell, "p");
            if (initializeParagraph) {
                WordTableXml.AppendContent(paragraph, "pPr");
                WordTableXml.AppendContent(paragraph, "r");
            }
        }

        // Prevents recursive RefreshTblGridFromColumnWidths() calls when setters adjust
        // table width/widthType during normalization.
        internal bool _suppressGridRefresh = false;

        internal WordTable(WordDocument document, OfficeXmlNode table, bool readOnly = false) {
            IsReadOnlyView = readOnly;
            if (!readOnly) document.MarkTableNormalizationRequired();
            _tableNode = document.TrackRetainedNode(table);
            _document = document;
            // Rows and cells are wrapped lazily; reading a table never changes its XML.

            // Establish Position property
            Position = new WordTablePosition(this);
        }

        /// <summary>
        /// Creates a table instance without inserting it into the document.
        /// </summary>
        /// <param name="document">Parent <see cref="WordDocument"/>.</param>
        /// <param name="rows">Number of rows.</param>
        /// <param name="columns">Number of columns.</param>
        /// <param name="tableStyle">Style to apply to the table.</param>
        /// <returns>The newly created <see cref="WordTable"/>.</returns>
        internal static WordTable Create(WordDocument document, int rows, int columns, WordTableStyle tableStyle = WordTableStyle.TableGrid) {
            return new WordTable(document, rows, columns, tableStyle, insert: false);
        }

        internal WordTable(WordDocument document, WordParagraph paragraph, int rows, int columns, WordTableStyle tableStyle, bool after) {
            _document = document;
            if (document._ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);
            OfficeXmlNode anchor = paragraph.ParagraphNode;
            OfficeXmlNode parent = anchor.Parent;
            if (parent.IsNone) throw new InvalidOperationException("The paragraph has no parent.");
            OfficeXmlNode table = GenerateTable(document, parent, rows, columns, tableStyle, GetSectionTextWidthTwips(document));
            _tableNode = document.TrackRetainedNode(parent.InsertBefore(table, after ? anchor.NextSibling : anchor));
            document._ownedModel?.MarkChanged();
            Position = new WordTablePosition(this);
        }

        /// <summary>Creates a detached table or adds a table to the end of the document body.</summary>
        internal WordTable(WordDocument document, int rows, int columns, WordTableStyle tableStyle, bool insert = true) {
            _document = document;
            OfficeXmlNode body = default;
            if (insert) {
                if (document._ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);
                body = WordInlineCollections.Body(document);
                if (body.IsNone) throw new InvalidOperationException("Document body is missing.");
            }
            OfficeXmlNode table = GenerateTable(document, body, rows, columns, tableStyle, GetSectionTextWidthTwips(document));
            _tableNode = insert ? document.TrackRetainedNode(document.InsertAuthoredBodyBlock(body, table)) : table;
            Position = new WordTablePosition(this);
        }

        /// <summary>
        /// Inserts <paramref name="table"/>, which nothing holds yet, right after this table. A table built in another
        /// tree is copied next to this one, and its wrappers follow the copy.
        /// </summary>
        internal WordTable InsertTableAfterSelf(WordTable table) {
            ArgumentNullException.ThrowIfNull(table);
            OfficeXmlNode host = TableNode;
            if (host.Parent.IsNone) throw new InvalidOperationException("The table has no parent.");
            if (table.TableNode.Parent.Exists) throw new InvalidOperationException("The table already has a parent.");
            WordMovedNodes.Insert(table._document, _document, host.Parent, table.TableNode, host.NextSibling);
            _document._ownedModel?.MarkChanged();
            return table;
        }

        /// <summary>
        /// Adds a row that spans the table's columns, at the end or at a zero-based row index, including rows inside
        /// content controls and custom XML. Inside a vertical merge the row joins the merged cell, and that column's
        /// value is added to the merged cell.
        /// </summary>
        /// <param name="index">Zero-based position of the new row, or <c>null</c> to append it.</param>
        /// <param name="values">Optional cell values in column order; there may be fewer values than columns.</param>
        /// <returns>The added row.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordTableRow AddRow(int? index = null, IReadOnlyList<object?>? values = null) {
            if (index is int position) return InsertRow(position, values ?? Array.Empty<object?>());
            if (values is { Count: > 0 }) return InsertRow(WordTableXml.Rows(this.Node()).Count(), values);
            return AddRowWithCells(0);
        }

        /// <summary>Appends a row with the given number of cells; zero matches the previous row or the grid.</summary>
        internal WordTableRow AddRowWithCells(int cellsCount) {
            WordTableRow row = new WordTableRow(_document, this);
            TableNode.InsertBefore(row.RowNode, WordTableXml.TerminalExtension(TableNode));
            // AddCells refreshes the grid once the cells exist.
            AddCells(row, cellsCount);
            return row;
        }

        /// <summary>
        /// Adds a column at the end or at a zero-based grid column and returns its cells in row order. Inside a merged
        /// or spanned cell the column widens that cell, which is the cell returned for the row and receives its value.
        /// </summary>
        /// <param name="index">Zero-based grid column of the new column, or <c>null</c> to append it.</param>
        /// <param name="values">Optional cell values in row order; there may be fewer values than rows.</param>
        /// <returns>The cells of the new column.</returns>
        public IReadOnlyList<WordTableCell> AddColumn(int? index = null, IReadOnlyList<object?>? values = null) {
            int position = index ?? Rows.Select(row => WordTableXml.GridColumnCount(row.Node())).DefaultIfEmpty(0).Max();
            return InsertColumn(position, values ?? Array.Empty<object?>());
        }

        /// <summary>
        /// Add cells to an existing row
        /// </summary>
        /// <param name="row"></param>
        /// <param name="cellsCount"></param>
        private void AddCells(WordTableRow row, int cellsCount = 0) {
            if (cellsCount == 0) {
                // Match the previous row when available; otherwise use the
                // declared grid width retained by an initially empty table.
                OfficeXmlNode previous = row.RowNode.PreviousSibling;
                if (previous.Exists && !previous.Is(W, "tr") && !previous.Is(W, "tblPr") && !previous.Is(W, "tblGrid")) {
                    previous = WordTableXml.Rows(TableNode).TakeWhile(candidate => candidate != row.RowNode).LastOrDefault();
                }
                cellsCount = previous.Is(W, "tr")
                    ? WordTableXml.GridColumnCount(previous)
                    : TableNode.WChild("tblGrid").WElements("gridCol").Count();
            }
            for (int j = 0; j < cellsCount; j++) {
                row.AddCell();
            }
            try { RefreshTblGridFromColumnWidths(); } catch { }
        }

        /// <summary>
        /// Add specified number of rows to an existing table with the specified number of columns
        /// </summary>
        /// <param name="rowCount">Number of rows to append.</param>
        /// <param name="cellCount">Cells per row; zero uses the existing column count.</param>
        public IReadOnlyList<WordTableRow> AddRows(int rowCount, int cellCount) {
            List<WordTableRow> rows = new List<WordTableRow>();
            for (int i = 0; i < rowCount; i++) {
                rows.Add(AddRowWithCells(cellCount));
            }
            return rows;
        }

        /// <summary>
        /// Adds a row to the table using WordTableRow object
        /// </summary>
        /// <param name="row"></param>
        private void AddRow(WordTableRow row) {
            TableNode.InsertBefore(row.RowNode, WordTableXml.TerminalExtension(TableNode));
        }

        /// <summary>
        /// Remove table from document
        /// </summary>
        public void Remove() {
            _document.RemoveContentWithOwnedParts(TableNode);
        }

        /// <summary>
        /// Generate table properties for the table if it doesn't exists
        /// </summary>
        internal void CheckTableProperties() {
            TableNode.GetOrPrependChild(W, "tblPr");
        }
    }
}
