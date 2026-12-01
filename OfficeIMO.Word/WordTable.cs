using System.Globalization;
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
        public WordTableAlignment? Alignment {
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
        public int RowCount => WordTableXml.Rows(TableNode).Count();

        /// <summary>
        /// Gets the table's rows in document order, including rows inside content controls and custom XML.
        /// </summary>
        public List<WordTableRow> Rows => EnumerateRows().ToList();

        /// <summary>
        /// Gets the first row of the table.
        /// </summary>
        public WordTableRow FirstRow {
            get {
                return GetOrCreateRow(WordTableXml.Rows(TableNode).First());
            }
        }
        /// <summary>
        /// Gets the last row of the table.
        /// </summary>
        public WordTableRow LastRow {
            get {
                return GetOrCreateRow(WordTableXml.Rows(TableNode).Last());
            }
        }

        internal Table _table {
            get {
                if (TableNode.Tree != null) {
                    if (_document.IsDisposed) _document.OpenSdkPackageAfterDispose();
                    else _ = _document._wordprocessingDocument;
                }
                return (Table)TableNode.SdkElement!;
            }
        }
        private readonly OfficeXmlNode _tableNode;
        internal OfficeXmlNode TableNode => _document.ReadRetainedNode(_tableNode);
        // Conversion views read valid omitted properties without provisioning the
        // editing defaults used by ordinary public table wrappers.
        internal bool IsReadOnlyView { get; }
        private readonly WordNodeWrapperCache<WordTableRow> _rowCache = new(static row => row.RowNode);
        // Multiple wrappers can point to the same table. Share the index so edits through any
        // wrapper invalidate it. Direct package access makes structural edits unobservable.
        private static readonly ConditionalWeakTable<Table, List<OfficeXmlNode>> IndexedRows = new();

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

        private Table GenerateTable(WordDocument document, int rows, int columns, WordTableStyle tableStyle) =>
            GenerateTable(document, rows, columns, tableStyle, GetSectionTextWidthTwips(document));

        private Table GenerateTable(WordDocument document, int rows, int columns, WordTableStyle tableStyle, int textWidthTwips) {
            string columnWidth = GetDefaultColumnWidthTwips(textWidthTwips, columns).ToString(CultureInfo.InvariantCulture);
            string styleId = WordTableStyles.GetStyleId(tableStyle);
            document.MarkTableNormalizationRequired();
            document.EnsureStyleDefinition(styleId);
            var table = new Table();
            SetDerivedGridState(OfficeXmlNode.FromSdk(table), true);

            table.Append(new TableProperties(
                new TableStyle { Val = styleId },
                new TableWidth { Width = "0", Type = TableWidthUnitValues.Auto },
                new TableLook { Val = NativeDefaultTableLook.ToString("X4", CultureInfo.InvariantCulture) }));
            var grid = table.AppendChild(new TableGrid());
            for (int column = 0; column < columns; column++) grid.Append(new GridColumn { Width = columnWidth });

            var generatedRows = new List<OfficeXmlNode>(rows);
            for (int index = 0; index < rows; index++) {
                var row = new TableRow();
                if (index == 0 && tableStyle == WordTableStyle.OfficeIMOModern) {
                    row.Append(new TableRowProperties(new TableHeader()));
                }
                table.Append(row);
                generatedRows.Add(OfficeXmlNode.FromSdk(row));
                for (int column = 0; column < columns; column++) {
                    row.Append(new TableCell(
                        new TableCellProperties(
                            new TableCellWidth { Type = TableWidthUnitValues.Dxa, Width = columnWidth }),
                        new Paragraph(new ParagraphProperties(), new Run())));
                }
            }
            IndexedRows.Add(table, generatedRows);
            return table;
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

        /// <summary>
        /// Used during load of the document
        /// </summary>
        /// <param name="document"></param>
        /// <param name="table"></param>
        internal WordTable(WordDocument document, Table table) : this(document, table, initializeChildren: true) {
        }

        internal WordTable(WordDocument document, Table table, bool initializeChildren, bool readOnly = false)
            : this(document, OfficeXmlNode.FromSdk(table), readOnly) {
        }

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
        public static WordTable Create(WordDocument document, int rows, int columns, WordTableStyle tableStyle = WordTableStyle.TableGrid) {
            return new WordTable(document, rows, columns, tableStyle, insert: false);
        }

        internal WordTable(WordDocument document, WordParagraph wordParagraph, int rows, int columns, WordTableStyle tableStyle, string location) {
            _document = document;
            _tableNode = OfficeXmlNode.FromSdk(GenerateTable(document, rows, columns, tableStyle));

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
            _tableNode = OfficeXmlNode.FromSdk(GenerateTable(document, rows, columns, tableStyle));

            // Establish Position property
            Position = new WordTablePosition(this);

            if (insert) {
                // Append the table to the document.
                document.AppendBlockToBody(_table);
            }
        }

        /// <summary>
        /// Initializes a new instance of <see cref="WordTable"/> inside the specified cell.
        /// </summary>
        /// <param name="document">Parent document.</param>
        /// <param name="cell">XML node of the table cell that will host the table.</param>
        /// <param name="rows">Number of rows.</param>
        /// <param name="columns">Number of columns.</param>
        /// <param name="tableStyle">Style applied to the table.</param>
        internal WordTable(WordDocument document, OfficeXmlNode cell, int rows, int columns, WordTableStyle tableStyle) {
            _document = document;

            cell = document.TrackRetainedNode(cell);
            OfficeXmlNode generated = OfficeXmlNode.FromSdk(GenerateTable(document, rows, columns, tableStyle,
                GetCellTextWidthTwips(document, cell)));
            cell = document.ReadRetainedNode(cell);
            _tableNode = document.TrackRetainedNode(cell.InsertBefore(generated, WordTableXml.TerminalExtension(cell)));
            if (_tableNode != generated) SetDerivedGridState(_tableNode, true);

            Position = new WordTablePosition(this);
        }

        internal WordTable(WordDocument document, Footer footer, int rows, int columns, WordTableStyle tableStyle) {
            _document = document;
            _tableNode = OfficeXmlNode.FromSdk(GenerateTable(document, rows, columns, tableStyle));

            // Establish Position property
            Position = new WordTablePosition(this);

            OfficeXmlNode story = OfficeXmlNode.FromSdk(footer);
            story.InsertBefore(TableNode, WordTableXml.TerminalExtension(story));
        }
        internal WordTable(WordDocument document, Header header, int rows, int columns, WordTableStyle tableStyle) {
            _document = document;
            _tableNode = OfficeXmlNode.FromSdk(GenerateTable(document, rows, columns, tableStyle));

            // Establish Position property
            Position = new WordTablePosition(this);

            OfficeXmlNode story = OfficeXmlNode.FromSdk(header);
            story.InsertBefore(TableNode, WordTableXml.TerminalExtension(story));
        }

        /// <summary>
        /// Add row to an existing table with the specified number of columns
        /// </summary>
        /// <param name="cellsCount"></param>
        public WordTableRow AddRow(int cellsCount = 0) {
            WordTableRow row = new WordTableRow(_document, this);
            TableNode.InsertBefore(row.RowNode, WordTableXml.TerminalExtension(TableNode));
            InvalidateRowElements();
            // AddCells refreshes the grid once the cells exist.
            AddCells(row, cellsCount);
            return row;
        }

        internal void InvalidateRowElements() {
            if (TableNode.SdkElement is Table table) IndexedRows.Remove(table);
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
            TableNode.InsertBefore(row.RowNode, WordTableXml.TerminalExtension(TableNode));
            InvalidateRowElements();
        }

        /// <summary>
        /// Remove table from document
        /// </summary>
        public void Remove() {
            _document.RemoveContentWithOwnedParts(TableNode);
        }

        private OfficeIMO.OpenXml.Internal.OfficeXmlNode GetIndexedRowNode(int rowIndex) {
            ArgumentOutOfRangeException.ThrowIfNegative(rowIndex);
            OfficeXmlNode row;
            if (TableNode.SdkElement is not Table sdkTable) {
                row = WordTableXml.Rows(TableNode).ElementAtOrDefault(rowIndex);
            } else {
                List<OfficeXmlNode> rows = IndexedRows.GetValue(sdkTable, static table =>
                    WordTableXml.Rows(OfficeXmlNode.FromSdk(table)).ToList());
                row = rowIndex < rows.Count ? rows[rowIndex] : default;
            }
            if (row.IsNone) throw new ArgumentOutOfRangeException(nameof(rowIndex));
            return row;
        }

        /// <summary>
        /// Generate table properties for the table if it doesn't exists
        /// </summary>
        internal void CheckTableProperties() {
            TableNode.GetOrPrependChild(W, "tblPr");
        }
    }
}
