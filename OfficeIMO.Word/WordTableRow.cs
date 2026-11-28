using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents a row within a <see cref="WordTable"/> and exposes row level operations.
    /// </summary>
    public class WordTableRow : System.IEquatable<WordTableRow> {
        internal readonly TableRow _tableRow;
        internal OfficeXmlNode RowNode => OfficeXmlNode.FromSdk(_tableRow);

        /// <summary>
        /// Gets the row's cells in document order, including cells inside content controls and custom XML.
        /// </summary>
        public List<WordTableCell> Cells {
            get { return GetCells(); }
        }

        /// <summary>
        /// Returns cells for this row. Reading never changes the document: cell properties (tcPr)
        /// are created only when a cell is written.
        /// </summary>
        /// <param name="readOnly">Kept for compatibility; reads are non-mutating either way.</param>
        public List<WordTableCell> GetCells(bool readOnly = false) {
            var list = new List<WordTableCell>(_tableRow.ChildElements.Count);
            foreach (OfficeXmlNode cell in WordTableXml.Cells(RowNode)) {
                list.Add(GetOrCreateCell((TableCell)cell.SdkElement!));
            }
            return list;
        }
        /// <summary>
        /// Return first cell for given row
        /// </summary>
        public WordTableCell FirstCell => GetOrCreateCell((TableCell)WordTableXml.Cells(RowNode).First().SdkElement!);

        /// <summary>
        /// Return last cell for given row
        /// </summary>
        public WordTableCell LastCell => GetOrCreateCell((TableCell)WordTableXml.Cells(RowNode).Last().SdkElement!);

        /// <summary>
        /// Gets cells count
        /// </summary>
        public int CellsCount => WordTableXml.Cells(RowNode).Count();

        /// <summary>
        /// Gets the declared row height as a physical length, or sets an exact height. Null removes the height constraint.
        /// </summary>
        public global::OfficeIMO.OfficeLength? Height {
            get => ReadHeight(this.Node().WChild("trPr").WChild("trHeight"));
            set => SetRowHeight(value, "exact");
        }

        /// <summary>
        /// Gets or sets the minimum row height as a physical length, allowing the row to grow to fit content.
        /// Setting a value replaces an exact height. Null removes a minimum constraint and preserves an exact height.
        /// </summary>
        public global::OfficeIMO.OfficeLength? MinimumHeight {
            get {
                OfficeXmlNode height = this.Node().WChild("trPr").WChild("trHeight");
                return height.WAttr("hRule") == "atLeast" ? ReadHeight(height) : null;
            }
            set {
                if (value == null && MinimumHeight == null) return;
                SetRowHeight(value, "atLeast");
            }
        }

        private static OfficeLength? ReadHeight(OfficeXmlNode height) {
            string? value = height.WAttr("val");
            return value == null ? null : OfficeLength.Points(unchecked((int)uint.Parse(value, CultureInfo.InvariantCulture)) / 20D);
        }

        private void SetRowHeight(OfficeLength? value, string rule) {
            if (value.HasValue && value.Value < OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(value), "Row height cannot be negative.");
            int? twips = checked((int?)value?.ToTwips());
            OfficeXmlNode row = this.Node();
            OfficeXmlNode properties = row.WChild("trPr");
            if (twips == null) {
                WordXmlEdits.RemoveChild(properties, "trHeight");
                return;
            }
            properties = AddTableRowProperties();
            OfficeXmlNode height = properties.GetOrPrependChild(W, "trHeight");
            height.SetAttribute(W, "val", twips.Value.ToString(CultureInfo.InvariantCulture));
            height.SetAttribute(W, "hRule", rule);
        }

        /// <summary>
        /// Gets or sets a value indicating whether the row is allowed to break across pages.
        /// When set to <c>false</c>, the row is kept intact on a single page.
        /// </summary>
        public bool AllowRowToBreakAcrossPages {
            get => !ReadOnOff(this.Node().WChild("trPr").WChild("cantSplit"));
            set {
                OfficeXmlNode row = this.Node();
                OfficeXmlNode properties = row.WChild("trPr");
                if (value) {
                    WordXmlEdits.RemoveChild(properties, "cantSplit");
                    return;
                }
                properties = AddTableRowProperties();
                OfficeXmlNode cantSplit = properties.WChild("cantSplit");
                if (cantSplit.IsNone) properties.InsertBefore(properties.CreateElement(W, "cantSplit"), properties.FirstChild);
                else cantSplit.SetAttribute(W, "val", "on");
            }
        }

        /// <summary>
        /// Gets or sets whether this table row should repeat at the top of each page.
        /// Word repeats contiguous header rows from the start of the table.
        /// Setting <c>false</c> explicitly overrides a repeating header inherited from a table style.
        /// </summary>
        public bool RepeatHeaderRowAtTheTopOfEachPage {
            get => ReadOnOff(this.Node().WChild("trPr").WChild("tblHeader"));
            set {
                OfficeXmlNode properties = AddTableRowProperties();
                properties.GetOrPrependChild(W, "tblHeader").SetAttribute(W, "val", value ? "on" : "off");
            }
        }

        private readonly WordTable _wordTable;
        private readonly WordDocument _document;
        private readonly ConditionalWeakTable<TableCell, WordTableCell> _cellCache = new();

        internal void TrackCell(WordTableCell cell) {
            if (!_cellCache.TryGetValue(cell._tableCell, out _)) {
                _cellCache.Add(cell._tableCell, cell);
            }
        }

        private WordTableCell GetOrCreateCell(TableCell cell) {
            if (_cellCache.TryGetValue(cell, out WordTableCell? cachedCell)) {
                return cachedCell;
            }

            var wordCell = new WordTableCell(_document, _wordTable, this, cell, ensureCellProperties: false);
            _cellCache.Add(cell, wordCell);
            return wordCell;
        }

        /// <summary>
        /// Gets the table that owns this row.
        /// </summary>
        public WordTable Parent => _wordTable;

        /// <summary>
        /// Initializes a new instance of the <see cref="WordTableRow"/> class and creates an empty row.
        /// </summary>
        /// <param name="document">The parent <see cref="WordDocument"/>.</param>
        /// <param name="wordTable">The table to which this row belongs.</param>
        public WordTableRow(WordDocument document, WordTable wordTable) {
            // Create a row.
            TableRow tableRow = new TableRow();
            _tableRow = tableRow;
            _document = document;
            _wordTable = wordTable;
            wordTable.TrackRow(this);

        }
        /// <summary>
        /// Initializes a new instance of the <see cref="WordTableRow"/> class from an existing <see cref="TableRow"/>.
        /// </summary>
        /// <param name="wordTable">The parent <see cref="WordTable"/>.</param>
        /// <param name="row">The underlying Open XML table row.</param>
        /// <param name="document">The parent <see cref="WordDocument"/>.</param>
        internal WordTableRow(WordTable wordTable, TableRow row, WordDocument document) {
            _document = document;
            _tableRow = row;
            _wordTable = wordTable;
        }

        /// <summary>Creates and appends a cell, returning the attached cell for further editing.</summary>
        public WordTableCell AddCell() => new WordTableCell(_document, _wordTable, this);

        /// <summary>
        /// Remove a row
        /// </summary>
        public void Remove() {
            _wordTable.ReleaseVerticalMerges(this.Node());
            _wordTable.InvalidateRowElements();
            WordDocument.RemoveWithOwnedParts(_tableRow);
        }

        internal OfficeXmlNode AddTableRowProperties() => this.Node().GetOrPrependChild(W, "trPr");

        /// <summary>Reads an on/off row flag. An omitted value enables an existing flag.</summary>
        internal static bool ReadOnOff(OfficeXmlNode flag) {
            if (flag.IsNone) return false;
            string? value = flag.WAttr("val");
            return !string.Equals(value, "0", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(value, "false", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(value, "off", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Merges cells starting from the specified column across subsequent rows.
        /// </summary>
        /// <param name="cellIndex">Column index of the first cell to merge.</param>
        /// <param name="rowsCount">Number of rows below this one to merge.</param>
        /// <param name="copyParagraphs">True to move paragraphs from merged cells to the first cell; false to discard them.</param>
        public void MergeVertically(int cellIndex, int rowsCount, bool copyParagraphs = false) {
            var rows = _wordTable.Rows;
            int startIndex = rows.FindIndex(r => r._tableRow == _tableRow);
            if (startIndex < 0 || cellIndex < 0 || cellIndex >= CellsCount || rowsCount < 0) {
                return;
            }

            int rowsToMerge = Math.Min(rowsCount, rows.Count - startIndex - 1);
            for (int offset = 1; offset <= rowsToMerge; offset++) {
                if (cellIndex >= rows[startIndex + offset].Cells.Count) {
                    return;
                }
            }

            WordTableCell firstCell = rows[startIndex].Cells[cellIndex];
            firstCell.MergeVertically(rowsToMerge, copyParagraphs);
        }

        /// <summary>
        /// Determines whether this instance and another row reference the same underlying OpenXML row.
        /// </summary>
        public bool Equals(WordTableRow? other) {
            if (other is null) return false;
            if (ReferenceEquals(this, other)) return true;
            return ReferenceEquals(_tableRow, other._tableRow);
        }

        /// <inheritdoc/>
        public override bool Equals(object? obj) => obj is WordTableRow other && Equals(other);

        /// <inheritdoc/>
        public override int GetHashCode() => _tableRow?.GetHashCode() ?? 0;

        /// <summary>
        /// Compares two rows for equality based on the underlying OpenXML row reference.
        /// </summary>
        public static bool operator ==(WordTableRow? left, WordTableRow? right) {
            if (left is null) return right is null;
            return left.Equals(right);
        }

        /// <summary>
        /// Determines whether two rows are not equal.
        /// </summary>
        public static bool operator !=(WordTableRow? left, WordTableRow? right) => !(left == right);
    }
}
