using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    // Represents a table in a Word document and exposes various
    // properties controlling its appearance and behavior.
    public partial class WordTable {
        /// <summary>
        /// Exposed for internal callers in this assembly that change table structure
        /// (e.g., InsertColumn) and need to update the tblGrid.
        /// </summary>
        internal void RefreshGrid() => RefreshTblGridFromColumnWidths();

        /// <summary>
        /// Estimates the effective table width in DXA (twips) based on
        /// Table.Width and the section page width/margins.
        /// </summary>
        internal int EstimateTableWidthInDxa() {
            // For nested tables, use the containing cell's width as the reference
            if (GetWidthHostCell().Exists) {
                int container = EstimateContainingCellContentWidthInDxa();
                if (WordTableWidthNative.ResolveType(this.PropertiesNode().WChild("tblW")) == "dxa" && TableWidthNativeValue > 0) {
                    return Math.Min(TableWidthNativeValue, container);
                }
                if (WordTableWidthNative.ResolveType(this.PropertiesNode().WChild("tblW")) == "pct" && TableWidthFraction > 0) {
                    int desired = (int)Math.Round((double)container * TableWidthFraction);
                    return Math.Min(desired, container);
                }
                // Auto or unspecified => fit to container
                return container;
            }

            // A loaded shared header/footer may have several different layout widths.
            // Its existing grid is already the resolved table width, including tblW percent.
            if (WordTableWidthNative.ResolveType(this.PropertiesNode().WChild("tblW")) != "dxa" && GetUnscopedStoryGridWidth() is int storyWidth)
                return storyWidth;

            // Non-nested: default to page content area as reference
            int contentWidth = EstimateContentAreaWidthInDxa();

            if (WordTableWidthNative.ResolveType(this.PropertiesNode().WChild("tblW")) == "dxa" && TableWidthNativeValue > 0) {
                return TableWidthNativeValue;
            }
            if (WordTableWidthNative.ResolveType(this.PropertiesNode().WChild("tblW")) == "pct" && TableWidthFraction > 0) {
                // Width is in 1/50 %, 5000 == 100%
                return (int)Math.Round((double)contentWidth * TableWidthFraction);
            }
            // Auto or unspecified
            return contentWidth;
        }

        /// <summary>
        /// Estimates the width available to this table in its page or containing
        /// table cell, before the table's own authored width is applied.
        /// </summary>
        internal int EstimateAvailableContainerWidthInDxa() =>
            GetWidthHostCell().Exists
                ? EstimateContainingCellContentWidthInDxa()
                : EstimateContentAreaWidthInDxa();

        /// <summary>
        /// Returns the estimated text area width (page width minus left/right margins) in DXA.
        /// Uses the section that contains the table when it can be resolved.
        /// </summary>
        private int EstimateContentAreaWidthInDxa() {
            try {
                var section = ResolveOwningSection();
                if (section != null) {
                    var page = section.PageSetup.Size;
                    var width = (int)(checked((uint?)(page.Width?.ToTwips())) ?? checked((uint)(WordPageSize.A4.Width.ToTwips())));
                    var left = (int)checked((uint)(section.PageSetup.Margins.Left.GetValueOrDefault().ToTwips()));
                    var right = (int)checked((uint)(section.PageSetup.Margins.Right.GetValueOrDefault().ToTwips()));
                    int content = Math.Max(0, width - left - right);
                    return content > 0 ? content : 9000; // fallback ~6.25"
                }
            } catch { /* ignore */ }
            // Sensible default if anything fails
            return 9000; // ~6.25 inches
        }

        /// <summary>
        /// Estimates the usable content width of a specific table cell in DXA (twips).
        /// </summary>
        internal static int? EstimateCellContentWidthInDxa(WordDocument document, OfficeXmlNode cell) {
            try {
                OfficeXmlNode row = cell.Parent;
                OfficeXmlNode table = row.Parent;
                if (row.Is(W, "tr") && table.Is(W, "tbl") &&
                    WordTableCellSpanResolver.TryGetLogicalColumn(cell, out int gridIndex)) {
                    int span = WordTableCellSpanResolver.GetColumnSpan(cell);
                    return CreateCellContentWidthEstimatorInDxa(document, table)(cell, gridIndex, span);
                }
            } catch { }
            return null;
        }

        /// <summary>
        /// Creates a table-scoped cell-width estimator that materializes grid widths and the
        /// fallback table width once, then resolves cells by their known grid position.
        /// </summary>
        internal static Func<OfficeXmlNode, int, int, int?> CreateCellContentWidthEstimatorInDxa(WordDocument document, OfficeXmlNode table) {
            int[] gridWidths = table.WChild("tblGrid").WElements("gridCol")
                .Select(column => int.TryParse(column.WAttr("w"), out int width) ? width : 0).ToArray();
            int? fallbackWidth = null;
            try {
                var parent = new WordTable(document, table, readOnly: true);
                fallbackWidth = Math.Max(1, parent.EstimateTableWidthInDxa());
            } catch { /* Preserve an indeterminate width for imported data with unresolved geometry. */ }

            OfficeXmlNode defaultMargins = table.WChild("tblPr").WChild("tblCellMar");
            return (cell, gridIndex, gridSpan) => {
                try {
                    int sum = 0;
                    int span = Math.Max(Math.Max(1, gridSpan), WordTableCellSpanResolver.GetColumnSpan(cell));
                    for (int index = 0; index < span && gridIndex + index < gridWidths.Length; index++) {
                        sum += gridWidths[gridIndex + index];
                    }
                    if (sum <= 0) return fallbackWidth;

                    OfficeXmlNode properties = cell.WChild("tcPr");
                    OfficeXmlNode margins = properties.WChild("tcMar");
                    int leftMargin = MarginWidth(margins.WChild("left"), defaultMargins.WChild("left"));
                    int rightMargin = MarginWidth(margins.WChild("right"), defaultMargins.WChild("right"));
                    OfficeXmlNode borders = properties.WChild("tcBorders");
                    int leftBorder = BorderWidth(borders.WChild("left"));
                    int rightBorder = BorderWidth(borders.WChild("right"));
                    return Math.Max(1, sum - leftMargin - rightMargin - leftBorder - rightBorder);
                } catch {
                    return fallbackWidth;
                }
            };
        }

        private static int MarginWidth(OfficeXmlNode cell, OfficeXmlNode fallback) {
            if (int.TryParse(cell.WAttr("w"), out int twips) && twips != 0) return twips;
            string? nativeDefault = fallback.WAttr("w");
            short defaultTwips = nativeDefault == null ? (short)0 : short.Parse(nativeDefault, System.Globalization.CultureInfo.InvariantCulture);
            return defaultTwips != 0 ? defaultTwips : 108;
        }

        private static int BorderWidth(OfficeXmlNode border) {
            if (!uint.TryParse(border.WAttr("sz"), out uint size) || size == 0) return 10;
            return (int)Math.Ceiling(size * 2.5);
        }
        /// <summary>
        /// Gets or sets a Title/Caption to a Table
        /// </summary>
        public string? Title {
            get => this.PropertiesNode().WChild("tblCaption").WVal();
            set => SetTablePropertyValue("tblCaption", value);
        }

        /// <summary>
        /// Gets or sets Description for a Table
        /// </summary>
        public string? Description {
            get => this.PropertiesNode().WChild("tblDescription").WVal();
            set => SetTablePropertyValue("tblDescription", value);
        }

        private void SetTablePropertyValue(string name, string? value) {
            CheckTableProperties();
            OfficeXmlNode properties = this.PropertiesNode();
            if (value == null) WordXmlEdits.RemoveChild(properties, name);
            else properties.GetOrAddChild(W, name, WTblPrView.Order).SetAttribute(W, "val", value);
        }

        /// <summary>
        /// Allow table to overlap or not
        /// </summary>
        public bool AllowOverlap {
            get {
                if (Position.TableOverlap == WordTableOverlap.Overlap) return true;
                return false;
            }
            set => Position.TableOverlap = value ? WordTableOverlap.Overlap : WordTableOverlap.Never;
        }

        /// <summary>
        /// Gets or sets the layout algorithm used by Word for the table.
        /// Changing the algorithm preserves the table and cell preferred widths.
        /// Use <see cref="AutoFitToWindow"/> or <see cref="SetFixedWidth(int)"/> when the width should also change.
        /// </summary>
        public WordTableLayoutMode LayoutMode {
            get => GetCurrentLayoutMode();
            set {
                switch (value) {
                    case WordTableLayoutMode.AutoFit:
                        SetLayoutAlgorithm("autofit");
                        break;
                    case WordTableLayoutMode.Fixed:
                        SetLayoutAlgorithm("fixed");
                        break;
                }
            }
        }

        /// <summary>
        /// Allow text to wrap around table.
        /// </summary>
        public bool AllowTextWrap {
            get {
                if (Position.VerticalAnchor == WordTableVerticalAnchor.Text) return true;

                return false;
            }
            set {
                if (value)
                    Position.VerticalAnchor = WordTableVerticalAnchor.Text;
                else
                    Position.VerticalAnchor = null;
            }
        }

        /// <summary>
        /// Gets or sets whether text wraps within all cells of the table.
        /// </summary>
        public bool WrapText {
            get {
                return Rows.SelectMany(row => row.Cells).All(cell => cell.WrapText);
            }
            set {
                foreach (var row in Rows) {
                    foreach (var cell in row.Cells) {
                        cell.WrapText = value;
                    }
                }
            }
        }

        /// <summary>
        /// Gets or sets whether text is compressed to fit within all cells of the table.
        /// </summary>
        public bool FitText {
            get {
                return Rows.SelectMany(row => row.Cells).All(cell => cell.FitText);
            }
            set {
                foreach (var row in Rows) {
                    foreach (var cell in row.Cells) {
                        cell.FitText = value;
                    }
                }
            }
        }

        /// <summary>Gets or sets physical grid geometry independently of preferred widths.</summary>
        public IReadOnlyList<global::OfficeIMO.OfficeLength> GridColumnWidths {
            get {
                List<string?> widths = TableNode.WChild("tblGrid").WElements("gridCol").Select(column => column.WAttr("w")).ToList();
                if (widths.TrueForAll(width => width == null)) return Array.Empty<OfficeLength>();
                // A missing, unreadable or negative width counts as zero, so the columns after it keep their position.
                return widths.Select(width => OfficeLength.Emus(Math.Max(0, ParseInt32(width) ?? 0) * 635L)).ToList();
            }
            set {
                ArgumentNullException.ThrowIfNull(value);
                string[] widths = value.Select(width => WordTableWidth.Length(width).ToNativeValue().ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray();
                OfficeXmlNode table = TableNode;
                OfficeXmlNode grid = table.WChild("tblGrid");
                if (grid.IsNone) {
                    CheckTableProperties();
                    grid = table.InsertBefore(table.CreateElement(W, "tblGrid"), this.PropertiesNode().NextSibling);
                }
                grid.RemoveChildren(W, "gridCol");
                foreach (string width in widths) WordTableXml.AppendContent(grid, "gridCol").SetAttribute(W, "w", width);
                if (!_suppressGridRefresh) ClearDerivedGrid();
            }
        }

        /// <summary>Gets first-row positional cell preferences, including absent slots, or applies preferences to each row.</summary>
        /// <remarks>Each item retains its own interpretation. Rows with fewer cells keep their existing shape;
        /// this collection addresses physical cells, not merged logical grid slots.</remarks>
        public IReadOnlyList<WordTableWidth?> ColumnWidths {
            get => Rows.Count == 0 ? new List<WordTableWidth?>() : Rows[0].Cells.Select(cell => cell.Width).ToList();
            set {
                ArgumentNullException.ThrowIfNull(value);
                if (Rows.Any(row => row.Cells.Count < value.Count))
                    throw new ArgumentException("Column preferences exceed a row's physical cell count.", nameof(value));
                bool suppressed = _suppressGridRefresh;
                _suppressGridRefresh = true;
                try {
                    foreach (var row in Rows)
                        for (int i = 0; i < value.Count; i++) row.Cells[i].Width = value[i];
                } finally { _suppressGridRefresh = suppressed; }
                if (!suppressed) RefreshTblGridFromColumnWidths();
            }
        }

        /// <summary>Gets declared row heights, including absent constraints, or applies exact heights in row order.</summary>
        /// <remarks>Null removes a row's height constraint. All values are checked before any row is changed.</remarks>
        public IReadOnlyList<OfficeLength?> RowHeights {
            get => Rows.Select(row => row.Height).ToList();
            set {
                ArgumentNullException.ThrowIfNull(value);
                if (value.Count > Rows.Count)
                    throw new ArgumentException("Row heights exceed the table's row count.", nameof(value));
                foreach (OfficeLength? height in value) {
                    if (height < OfficeLength.Zero)
                        throw new ArgumentOutOfRangeException(nameof(value), "Row height cannot be negative.");
                    if (height.HasValue) _ = checked((int)height.Value.ToTwips());
                }
                for (int index = 0; index < value.Count; index++) Rows[index].Height = value[index];
            }
        }

        /// <summary>
        /// Get all WordTableCells in a table. A short way to loop thru all cells
        /// </summary>
        public IReadOnlyList<WordTableCell> Cells {
            get {
                var listReturn = new List<WordTableCell>();
                foreach (var row in this.Rows) {
                    foreach (var cell in row.Cells) {
                        listReturn.Add(cell);
                    }
                }
                return listReturn;
            }
        }


        /// <summary>
        /// Gets information whether the Table has other nested tables in at least one of the TableCells
        /// </summary>
        public bool HasNestedTables {
            get {
                foreach (var cell in this.Cells) {
                    if (cell.HasNestedTables) {
                        return true;
                    }
                }
                return false;
            }
        }

        /// <summary>
        /// Get all nested tables in the table
        /// </summary>
        public IReadOnlyList<WordTable> NestedTables {
            get {
                var listReturn = new List<WordTable>();
                foreach (var cell in this.Cells) {
                    listReturn.AddRange(cell.NestedTables);
                }
                return listReturn;
            }
        }

        /// <summary>
        /// Gets information whether the table is nested table (within TableCell)
        /// </summary>
        public bool IsNestedTable => TableNode.Parent.Is(W, "tc");

        /// <summary>
        /// Gets nested table parent table if table is nested table
        /// </summary>
        public WordTable? ParentTable {
            get {
                OfficeXmlNode table = TableNode.Parent.Parent.Parent;
                return IsNestedTable && table.Is(W, "tbl") ? WordConverterNodes.CreateTable(_document, table) : null;
            }
        }

        /// <summary>
        /// Gets all structured document tags contained in the table, including nested tables.
        /// </summary>
        public IReadOnlyList<WordStructuredDocumentTag> StructuredDocumentTags {
            get {
                List<WordStructuredDocumentTag> list = new();
                foreach (var cell in EnumerateContentControlCells()) {
                    foreach (var paragraph in cell.Paragraphs) {
                        if (paragraph.StructuredDocumentTag is WordStructuredDocumentTag control) list.Add(control);
                    }
                    list.AddRange(cell.Elements.OfType<WordStructuredDocumentTag>());
                }
                return list;
            }
        }

        /// <summary>Gets all checkbox content controls contained in the table, including nested tables.</summary>
        public IReadOnlyList<WordCheckBox> CheckBoxes => ContentControlParagraphs
            .Select(paragraph => paragraph.CheckBox).OfType<WordCheckBox>().ToList();

        /// <summary>Gets all date picker content controls contained in the table, including nested tables.</summary>
        public IReadOnlyList<WordDatePicker> DatePickers => ContentControlParagraphs
            .Select(paragraph => paragraph.DatePicker).OfType<WordDatePicker>().ToList();

        /// <summary>Gets all dropdown list content controls contained in the table, including nested tables.</summary>
        public IReadOnlyList<WordDropDownList> DropDownLists => ContentControlParagraphs
            .Select(paragraph => paragraph.DropDownList).OfType<WordDropDownList>().ToList();

        /// <summary>Gets all repeating section content controls contained in the table, including nested tables.</summary>
        public IReadOnlyList<WordRepeatingSection> RepeatingSections => ContentControlParagraphs
            .Select(paragraph => paragraph.RepeatingSection).OfType<WordRepeatingSection>().ToList();

        /// <summary>Shares the generic control collection's cell traversal with native family projections.</summary>
        internal IEnumerable<WordParagraph> ContentControlParagraphs =>
            WordInlineCollections.OncePerControl(EnumerateContentControlCells().SelectMany(cell => cell.Paragraphs
                .Concat(WordInlineCollections.BlockRepeatingSections(_document, cell.CellNode.WElements("sdt"), withControls: true))));

        private IEnumerable<WordTableCell> EnumerateContentControlCells() {
            var pending = new Stack<WordTableCell>(Cells.AsEnumerable().Reverse());
            while (pending.Count > 0) {
                WordTableCell cell = pending.Pop();
                yield return cell;
                foreach (WordTableCell child in cell.DirectNestedTables.SelectMany(table => table.Cells).Reverse()) pending.Push(child);
            }
        }
    }
}
