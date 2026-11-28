using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents a table within a <see cref="WordDocument"/>.
    /// </summary>
    public partial class WordTable : WordElement {
        /// <summary>
        /// Gets all <see cref="WordParagraph"/> instances contained in the table.
        /// </summary>
        public List<WordParagraph> Paragraphs {
            get {
                // Walk the cells' XML directly; row and cell wrappers are not needed to read paragraphs.
                List<WordParagraph> list = new List<WordParagraph>();
                foreach (TableRow row in WordTableContent.Rows(_table)) {
                    foreach (TableCell cell in WordTableContent.Cells(row)) {
                        list.AddRange(WordSection.ConvertParagraphsToWordParagraphs(_document, cell.ChildElements.OfType<Paragraph>()));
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
        /// For complete control use WordTableRow.AllowRowToBreakAcrossPages
        /// </summary>
        public bool AllowRowToBreakAcrossPages {
            get {
                bool allowRowToBreakAcrossPages = false;
                foreach (var row in this.Rows) {
                    if (row.AllowRowToBreakAcrossPages) {
                        allowRowToBreakAcrossPages = true;
                        break;
                    }
                }
                return allowRowToBreakAcrossPages;
            }
            set {
                foreach (var row in this.Rows) {
                    row.AllowRowToBreakAcrossPages = value;
                }
            }
        }

        /// <summary>
        /// Allow Header to repeat on each page
        /// This applies to only header of the table (first row)
        /// </summary>
        public bool RepeatAsHeaderRowAtTheTopOfEachPage {
            get => RepeatHeaderRowAtTheTopOfEachPage;
            set => RepeatHeaderRowAtTheTopOfEachPage = value;
        }

        /// <summary>
        /// Gets or sets the built-in table style applied to this table.
        /// Returns <c>null</c> when no built-in style is assigned. Set <c>null</c> to remove the style reference.
        /// </summary>
        public WordTableStyle? Style {
            get {
                if (_tableProperties != null && _tableProperties.TableStyle != null) {
                    var styleValue = _tableProperties.TableStyle.Val?.Value;
                    if (styleValue is { Length: > 0 } s) {
                        return WordTableStyles.TryGetStyle(s, out var style) ? style : null;
                    }
                }
                return null;
            }
            set {
                if (value == null) {
                    _tableProperties?.TableStyle?.Remove();
                    return;
                }
                SetStyleId(WordTableStyles.GetStyleId(value.Value));
            }
        }

        /// <summary>
        /// Gets or sets the horizontal alignment of the table within the page.
        /// Logical start/end values read from a document resolve using the table's declared direction.
        /// </summary>
        public WordTableAlignment? Alignment {
            get {
                if (_tableProperties != null && _tableProperties.TableJustification != null) {
                    return WordTableAlignmentResolver.Read(_tableProperties.TableJustification,
                        WordTableAlignmentResolver.IsRightToLeft(_tableProperties)).ToOfficeEnum();
                }

                return null;
            }
            set {
                CheckTableProperties();
                if (_tableProperties!.TableJustification == null) {
                    _tableProperties.TableJustification = new TableJustification();
                }
                if (value != null) {
                    _tableProperties.TableJustification.Val = value.Value.ToOpenXml();
                } else {
                    _tableProperties.TableJustification.Remove();
                }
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
                    _tableProperties!.TableWidth?.Remove();
                    if (!_suppressGridRefresh) _table.RemoveAnnotations<DerivedGrid>();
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
        public bool? ConditionalFormattingFirstRow {
            get => GetTableLookFlag(TableLookFirstRow);
            set => SetTableLookFlag(TableLookFirstRow, value);
        }
        /// <summary>
        /// Specifies that the last row conditional formatting shall be applied to the table.
        /// </summary>
        public bool? ConditionalFormattingLastRow {
            get => GetTableLookFlag(TableLookLastRow);
            set => SetTableLookFlag(TableLookLastRow, value);
        }
        /// <summary>
        /// Specifies that the first column conditional formatting shall be applied to the table.
        /// </summary>
        public bool? ConditionalFormattingFirstColumn {
            get => GetTableLookFlag(TableLookFirstColumn);
            set => SetTableLookFlag(TableLookFirstColumn, value);
        }
        /// <summary>
        /// Specifies that the last column conditional formatting shall be applied to the table.
        /// </summary>
        public bool? ConditionalFormattingLastColumn {
            get => GetTableLookFlag(TableLookLastColumn);
            set => SetTableLookFlag(TableLookLastColumn, value);
        }
        /// <summary>
        /// Specifies that the horizontal banding conditional formatting shall not be applied to the table.
        /// </summary>
        public bool? ConditionalFormattingNoHorizontalBand {
            get => GetTableLookFlag(TableLookNoHorizontalBand);
            set => SetTableLookFlag(TableLookNoHorizontalBand, value);
        }
        /// <summary>
        /// Specifies that the vertical banding conditional formatting shall not be applied to the table.
        /// </summary>
        public bool? ConditionalFormattingNoVerticalBand {
            get => GetTableLookFlag(TableLookNoVerticalBand);
            set => SetTableLookFlag(TableLookNoVerticalBand, value);
        }

        /// <summary>
        /// Specifies that the first row shall be repeated at the top of each page on which the table is displayed.
        /// </summary>
        public bool RepeatHeaderRowAtTheTopOfEachPage {
            get => Rows.FirstOrDefault()?.RepeatHeaderRowAtTheTopOfEachPage ?? false;
            set {
                WordTableRow? firstRow = Rows.FirstOrDefault();
                if (firstRow != null) {
                    firstRow.RepeatHeaderRowAtTheTopOfEachPage = value;
                }
            }
        }

        /// <summary>
        /// Gets the number of rows in the table.
        /// </summary>
        public int RowCount => WordTableContent.Rows(_table).Count();

        /// <summary>
        /// Gets the table's rows in document order, including rows inside content controls and custom XML.
        /// </summary>
        public List<WordTableRow> Rows {
            get {
                var list = new List<WordTableRow>(_table.ChildElements.Count);

                foreach (TableRow row in WordTableContent.Rows(_table)) {
                    list.Add(GetOrCreateRow(row));
                }

                return list;
            }
        }

        /// <summary>
        /// Gets the first row of the table.
        /// </summary>
        public WordTableRow FirstRow {
            get {
                return GetOrCreateRow(WordTableContent.Rows(_table).First());
            }
        }
        /// <summary>
        /// Gets the last row of the table.
        /// </summary>
        public WordTableRow LastRow {
            get {
                return GetOrCreateRow(WordTableContent.Rows(_table).Last());
            }
        }

        internal Table _table;
        // Conversion views read valid omitted properties without provisioning the
        // editing defaults used by ordinary public table wrappers.
        internal bool IsReadOnlyView { get; }
        private readonly ConditionalWeakTable<TableRow, WordTableRow> _rowCache = new();
        private List<TableRow>? _rowElements;

        internal void TrackRow(WordTableRow row) {
            if (!_rowCache.TryGetValue(row._tableRow, out _)) {
                _rowCache.Add(row._tableRow, row);
            }
        }

        private WordTableRow GetOrCreateRow(TableRow row) {
            if (_rowCache.TryGetValue(row, out WordTableRow? cachedRow)) {
                return cachedRow;
            }

            var wordRow = new WordTableRow(this, row, _document);
            _rowCache.Add(row, wordRow);
            return wordRow;
        }

        internal TableProperties? _tableProperties {
            get {
                return _table.ChildElements.OfType<TableProperties>().FirstOrDefault();
            }
        }

        private WordDocument _document;
        internal WordDocument Document => _document;
        //internal string Text;
        //private WordSection _section;

        private Header? _header {
            get {
                var parent = _table.Parent;
                if (parent is Header) {
                    return (Header)parent;
                }

                return null;
            }
        }

        private Footer? _footer {
            get {
                var parent = _table.Parent;
                if (parent is Footer) {
                    return (Footer)parent;
                }

                return null;
            }
        }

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

        private static int GetCellTextWidthTwips(WordDocument document, TableCell cell) {
            TableCellWidth? width = cell.TableCellProperties?.TableCellWidth;
            if (width?.Type?.Value == TableWidthUnitValues.Dxa &&
                int.TryParse(width.Width?.Value, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int twips) &&
                twips - DefaultCellHorizontalMarginsTwips > MinimumDefaultColumnWidthTwips) {
                return twips - DefaultCellHorizontalMarginsTwips;
            }
            return GetSectionTextWidthTwips(document);
        }

        private static int GetDefaultColumnWidthTwips(int textWidthTwips, int columns) =>
            Math.Max(MinimumDefaultColumnWidthTwips, textWidthTwips / Math.Max(1, columns));

        private Table GenerateTable(WordDocument document, int rows, int columns, WordTableStyle tableStyle) =>
            GenerateTable(document, rows, columns, tableStyle, GetSectionTextWidthTwips(document));

        private Table GenerateTable(WordDocument document, int rows, int columns, WordTableStyle tableStyle, int textWidthTwips) {
            string columnWidth = GetDefaultColumnWidthTwips(textWidthTwips, columns).ToString(System.Globalization.CultureInfo.InvariantCulture);
            document.MarkTableNormalizationRequired();
            document.EnsureStyleDefinition(WordTableStyles.GetStyleId(tableStyle));
            Table table = new Table();
            table.AddAnnotation(new DerivedGrid());

            TableProperties tableProperties1 = new TableProperties();
            TableStyle tableStyle1 = new TableStyle { Val = WordTableStyles.GetStyleId(tableStyle) };
            TableWidth tableWidth1 = new TableWidth() { Width = "0", Type = TableWidthUnitValues.Auto };
            TableLook tableLook1 = new TableLook { Val = NativeDefaultTableLook.ToString("X4", System.Globalization.CultureInfo.InvariantCulture) };

            tableProperties1.Append(tableStyle1);
            tableProperties1.Append(tableWidth1);
            tableProperties1.Append(tableLook1);

            // Append the TableProperties object to the empty table.
            table.AppendChild<TableProperties>(tableProperties1);

            TableGrid tableGrid1 = new TableGrid();
            for (int i = 0; i < columns; i++) {
                GridColumn gridColumn1 = new GridColumn { Width = columnWidth };
                tableGrid1.Append(gridColumn1);
            }
            table.Append(tableGrid1);

            _rowElements = new List<TableRow>(rows);
            for (int i = 0; i < rows; i++) {
                var row = new TableRow();
                if (i == 0 && tableStyle == WordTableStyle.OfficeIMOModern) {
                    row.Append(new TableRowProperties(new TableHeader()));
                }
                _rowElements.Add(row);
                table.Append(row);
                for (int j = 0; j < columns; j++) {
                    row.Append(new TableCell(
                        new TableCellProperties(
                            new TableCellWidth { Type = TableWidthUnitValues.Dxa, Width = columnWidth }),
                        new Paragraph(new ParagraphProperties(), new Run())));
                }
            }
            return table;
        }

        // Prevents recursive RefreshTblGridFromColumnWidths() calls when setters adjust
        // table width/widthType during normalization.
        internal bool _suppressGridRefresh = false;

        /// <summary>
        /// Used during load of the document
        /// </summary>
        /// <param name="document"></param>
        /// <param name="table"></param>
        internal WordTable(WordDocument document, Table table) : this(document, table, initializeChildren: true) {
        }

        internal WordTable(WordDocument document, Table table, bool initializeChildren, bool readOnly = false) {
            IsReadOnlyView = readOnly;
            if (!readOnly) document.MarkTableNormalizationRequired();
            _table = table;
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
        public static WordTable Create(WordDocument document, int rows, int columns, WordTableStyle tableStyle = WordTableStyle.TableGrid) {
            return new WordTable(document, rows, columns, tableStyle, insert: false);
        }

        internal WordTable(WordDocument document, WordParagraph wordParagraph, int rows, int columns, WordTableStyle tableStyle, string location) {
            _document = document;
            _table = GenerateTable(document, rows, columns, tableStyle);

            // Establish Position property
            Position = new WordTablePosition(this);

            if (location == "After") {
                // Append the table to the document after given paragraph
                wordParagraph._paragraph.InsertAfterSelf(_table);
            } else {
                // Append the table to the document before given paragraph
                wordParagraph._paragraph.InsertBeforeSelf(_table);
            }
        }

        /// <summary>
        /// Initializes a new instance of <see cref="WordTable"/> and optionally inserts it into the document.
        /// </summary>
        /// <param name="document">Parent document.</param>
        /// <param name="rows">Number of rows.</param>
        /// <param name="columns">Number of columns.</param>
        /// <param name="tableStyle">Style applied to the table.</param>
        /// <param name="insert">If set to <c>true</c> the table is appended to the document immediately.</param>
        internal WordTable(WordDocument document, int rows, int columns, WordTableStyle tableStyle, bool insert = true) {
            _document = document;
            _table = GenerateTable(document, rows, columns, tableStyle);

            // Establish Position property
            Position = new WordTablePosition(this);

            if (insert) {
                // Append the table to the document.
                document.AppendBlockToBody(_table);
            }
        }

        /// <summary>
        /// Initializes a new instance of <see cref="WordTable"/> inside the specified <see cref="TableCell"/>.
        /// </summary>
        /// <param name="document">Parent document.</param>
        /// <param name="wordTableCell">Table cell that will host the table.</param>
        /// <param name="rows">Number of rows.</param>
        /// <param name="columns">Number of columns.</param>
        /// <param name="tableStyle">Style applied to the table.</param>
        internal WordTable(WordDocument document, TableCell wordTableCell, int rows, int columns, WordTableStyle tableStyle) {
            _document = document;

            _table = GenerateTable(document, rows, columns, tableStyle, GetCellTextWidthTwips(document, wordTableCell));

            // Establish Position property
            Position = new WordTablePosition(this);

            wordTableCell.Append(_table);
        }

        internal WordTable(WordDocument document, Footer footer, int rows, int columns, WordTableStyle tableStyle) {
            _document = document;
            _table = GenerateTable(document, rows, columns, tableStyle);

            // Establish Position property
            Position = new WordTablePosition(this);

            footer.Append(_table);
        }
        internal WordTable(WordDocument document, Header header, int rows, int columns, WordTableStyle tableStyle) {
            _document = document;
            _table = GenerateTable(document, rows, columns, tableStyle);

            // Establish Position property
            Position = new WordTablePosition(this);

            header.Append(_table);
        }

        /// <summary>
        /// Add row to an existing table with the specified number of columns
        /// </summary>
        /// <param name="cellsCount"></param>
        public WordTableRow AddRow(int cellsCount = 0) {
            WordTableRow row = new WordTableRow(_document, this);
            List<TableRow> rowElements = GetRowElements();
            _table.Append(row._tableRow);
            rowElements.Add(row._tableRow);
            // AddCells refreshes the grid once the cells exist.
            AddCells(row, cellsCount);
            return row;
        }

        private List<TableRow> GetRowElements() {
            return _rowElements ??= WordTableContent.Rows(_table).ToList();
        }

        internal void InvalidateRowElements() {
            _rowElements = null;
        }

        internal void TrackRemovedRow(TableRow row) {
            _rowElements?.Remove(row);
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
                // Read the preceding row from the current XML: other wrappers and direct package edits don't
                // update this wrapper's row cache. Only a row wrapped in other markup needs the full row walk.
                TableRow? previous = row._tableRow.PreviousSibling() switch {
                    TableRow sibling => sibling,
                    null or TableProperties or TableGrid => null,
                    _ => WordTableContent.Rows(_table).TakeWhile(candidate => !ReferenceEquals(candidate, row._tableRow)).LastOrDefault()
                };
                cellsCount = previous != null
                    ? WordTableContent.GridColumnCount(previous)
                    : _table.GetFirstChild<TableGrid>()?.Elements<GridColumn>().Count() ?? 0;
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
        public List<WordTableRow> AddRows(int rowCount, int cellCount) {
            List<WordTableRow> rows = new List<WordTableRow>();
            for (int i = 0; i < rowCount; i++) {
                rows.Add(AddRow(cellCount));
            }
            return rows;
        }

        /// <summary>
        /// Adds a row to the table using WordTableRow object
        /// </summary>
        /// <param name="row"></param>
        private void AddRow(WordTableRow row) {
            List<TableRow> rowElements = GetRowElements();
            _table.Append(row._tableRow);
            rowElements.Add(row._tableRow);
        }

        /// <summary>
        /// Remove table from document
        /// </summary>
        public void Remove() {
            WordDocument.RemoveWithOwnedParts(_table);
        }

        private OfficeIMO.OpenXml.Internal.OfficeXmlNode GetIndexedRowNode(int rowIndex) {
            List<TableRow> rows = GetRowElements();
            if ((uint)rowIndex >= (uint)rows.Count) throw new ArgumentOutOfRangeException(nameof(rowIndex));
            return OfficeIMO.OpenXml.Internal.OfficeXmlNode.FromSdk(rows[rowIndex]);
        }

        /// <summary>
        /// Generate table properties for the table if it doesn't exists
        /// </summary>
        internal void CheckTableProperties() {
            if (_tableProperties == null) {
                _table.AddChild(new TableProperties(), true);
            }
        }
    }
}
