using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using DocumentFormat.OpenXml.Wordprocessing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents a single cell within a <see cref="WordTable"/>.
    /// </summary>
    public partial class WordTableCell : System.IEquatable<WordTableCell> {
        private WordTableCellBorder? _borders;

        /// <summary>
        /// Provides access to the border configuration of the cell.
        /// </summary>
        public WordTableCellBorder Borders => _borders ??= new WordTableCellBorder(_document, this);

        internal TableCell _tableCell;
        // Read live so wrappers never hold a stale tcPr and reads never create one.
        internal TableCellProperties? _tableCellProperties => _tableCell.TableCellProperties;

        /// <summary>
        /// Gets all <see cref="WordParagraph"/> instances contained in the cell.
        /// </summary>
        public List<WordParagraph> Paragraphs => WordSection.ConvertParagraphsToWordParagraphs(_document, _tableCell.ChildElements.OfType<Paragraph>());
        /// <summary>
        /// Gets the direct child elements contained in the cell in document order.
        /// </summary>
        public List<WordElement> Elements => GetWordElements();
        private readonly WordTable _wordTable;
        private readonly WordTableRow _wordTableRow;
        private readonly WordDocument _document;

        internal WordDocument Document => _document;

        /// <summary>
        /// Gets the row that owns this cell.
        /// </summary>
        public WordTableRow Parent => _wordTableRow;

        /// <summary>
        /// Gets the table that owns this cell.
        /// </summary>
        public WordTable ParentTable => _wordTable;

        /// <summary>
        /// Gets or Sets Horizontal Merge for a Table Cell
        /// </summary>
        public WordCellMerge? HorizontalMerge {
            get => ReadMerge("hMerge");
            set => SetPropertyToken("hMerge", value?.ToOpenXmlToken());
        }

        /// <summary>Gets or sets vertical merge for this cell.</summary>
        public WordCellMerge? VerticalMerge {
            get => ReadMerge("vMerge");
            set => SetPropertyToken("vMerge", value?.ToOpenXmlToken());
        }

        /// <summary>Gets whether the cell is part of a horizontal merge.</summary>
        public bool HasHorizontalMerge => this.PropertiesNode().WChild("hMerge").Exists;

        /// <summary>Gets whether the cell is part of a vertical merge.</summary>
        public bool HasVerticalMerge => this.PropertiesNode().WChild("vMerge").Exists;

        private WordCellMerge? ReadMerge(string name) {
            OfficeXmlNode merge = this.PropertiesNode().WChild(name);
            if (merge.IsNone) return null;
            string? token = merge.WVal();
            return token == null ? WordCellMerge.Continue :
                WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordCellMerge value), value, token);
        }

        private void SetPropertyToken(string name, string? token) {
            OfficeXmlNode properties = this.Node().GetOrPrependChild(W, "tcPr");
            if (token == null) {
                WordXmlEdits.RemoveChild(properties, name);
                return;
            }

            properties.GetOrAddChild(W, name, WTcPrView.Order).SetAttribute(W, "val", token);
            WordTableCellPropertiesNormalizer.Normalize(properties);
        }

        /// <summary>
        /// Gets the number of logical columns occupied by this cell.
        /// </summary>
        public int ColumnSpan {
            get => WordTableCellSpanResolver.GetColumnSpan(this);
        }

        /// <summary>
        /// Gets the number of logical rows occupied by this cell.
        /// </summary>
        public int RowSpan {
            get => WordTableCellSpanResolver.GetRowSpan(this);
        }

        /// <summary>Native cell shading fill (hexadecimal or <c>auto</c>); empty removes the shading.</summary>
        internal string ShadingFillValue {
            get {
                OfficeXmlNode shading = this.PropertiesNode().WChild("shd");
                if (shading.WVal() == "nil") return "";
                string? theme = shading.WAttr("themeFill");
                string? fill = theme == null ? null : WordRunFormatting.ResolveThemeColorHex(theme,
                    shading.WAttr("themeFillTint"), shading.WAttr("themeFillShade"), _document);
                if (!OfficeColor.TryParseHex(fill, out _)) fill = shading.WAttr("fill");
                return fill?.ToUpperInvariant() ?? "";
            }
            set {
                OfficeXmlNode properties = this.Node().GetOrPrependChild(W, "tcPr");
                if (value == "") {
                    WordXmlEdits.RemoveChild(properties, "shd");
                    return;
                }

                string color = value.Replace("#", "").ToUpperInvariant();
                OfficeXmlNode shading = properties.GetOrAddChild(W, "shd", WTcPrView.Order);
                shading.SetAttribute(W, "fill", color == "AUTO" ? "auto" : color);
                shading.SetAttribute(W, "themeFill", null);
                shading.SetAttribute(W, "themeFillTint", null);
                shading.SetAttribute(W, "themeFillShade", null);
                if (shading.WVal() == null) shading.SetAttribute(W, "val", "clear");
                WordTableCellPropertiesNormalizer.Normalize(properties);
            }
        }

        /// <summary>
        /// Add paragraph to the table cell
        /// </summary>
        /// <param name="paragraph">The paragraph to add to this cell, if
        /// omitted, a new empty paragraph is appended.</param>
        /// <param name="removeExistingParagraphs">If value is not passed or false then add
        /// the given paragraph into the cell. If set to true then clear
        /// every existing paragraph before adding the new paragraph.
        /// </param>
        /// <returns>A reference to the added paragraph.</returns>
        public WordParagraph AddParagraph(WordParagraph? paragraph = null, bool removeExistingParagraphs = false) {
            if (removeExistingParagraphs) {
                var paragraphs = _tableCell.ChildElements.OfType<Paragraph>().ToList();
                foreach (var wordParagraph in paragraphs) {
                    wordParagraph.Remove();
                }
            }
            if (paragraph == null) {
                paragraph = new WordParagraph(this._document, newParagraph: true, newRun: false);
            }
            WordParagraph.EnsureParagraphCanBeInserted(this._document, _tableCell, paragraph,
                "append a paragraph to the table cell");
            _tableCell.Append(paragraph._paragraph);
            paragraph.Parent = this;
            return paragraph;
        }

        /// <summary>
        /// Add paragraph to the table cell with text
        /// </summary>
        /// <param name="text"></param>
        /// <param name="removeExistingParagraphs"></param>
        /// <returns></returns>
        public WordParagraph AddParagraph(string text, bool removeExistingParagraphs = false) {
            return AddParagraph(paragraph: null, removeExistingParagraphs).SetText(text);
        }

        private List<WordElement> GetWordElements() {
            var elements = new List<WordElement>();
            foreach (var element in _tableCell.ChildElements) {
                if (element is Paragraph paragraph) {
                    elements.AddRange(WordSection.ConvertParagraphToWordParagraphs(_document, paragraph));
                } else if (element is AltChunk altChunk) {
                    elements.Add(new WordEmbeddedDocument(_document, altChunk));
                } else if (element is SdtBlock sdtBlock) {
                    elements.Add(WordSection.ConvertStdBlockToWordElements(_document, sdtBlock));
                } else if (element is Table table) {
                    elements.Add(new WordTable(_document, table, initializeChildren: !_wordTable.IsReadOnlyView,
                        readOnly: _wordTable.IsReadOnlyView));
                }
            }

            return elements;
        }

        /// <summary>
        /// Get or set the background pattern of a cell
        /// </summary>
        public WordShadingPattern? ShadingPattern {
            get {
                string? token = this.PropertiesNode().WChild("shd").WVal();
                return token == null ? null : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordShadingPattern value), value, token);
            }
            set => SetPropertyToken("shd", value?.ToOpenXmlToken());
        }

        /// <summary>
        /// Gets the resolved background color. Setting a role retains native theme slots and resolves status colors against the document.
        /// An automatic or unspecified fill returns null; setting null removes the shading.
        /// </summary>
        public Color? ShadingFillColor {
            get {
                string fill = ShadingFillValue;
                return OfficeColor.TryParseHex(fill, out var color) ? color : null;
            }
            set {
                if (!value.HasValue) {
                    ShadingFillValue = "";
                    return;
                }
                ShadingFillValue = WordRunColor.Resolve(value.Value, _document).ToRgbHex();
                this.PropertiesNode().WChild("shd").SetAttribute(W, "themeFill", WordRunColor.ThemeColorToken(value.Value));
            }
        }

        /// <summary>Gets or sets the directly authored preferred cell width. Null removes tcW.</summary>
        /// <remarks>Native lexical and partial declarations are preserved on read. Unsupported values throw
        /// on public value access while native load/save retains them.</remarks>
        public WordTableWidth? Width {
            get => WordTableWidthNative.Read(this.PropertiesNode().WChild("tcW"));
            set {
                if (!value.HasValue) {
                    WordXmlEdits.RemoveChild(this.PropertiesNode(), "tcW");
                    return;
                }
                AddTableCellProperties();
                OfficeXmlNode width = WordXmlEdits.ReplaceChild(this.PropertiesNode(), "tcW", WTcPrView.Order);
                WordTableWidthNative.Write(width, value.Value);
                NormalizeTableCellPropertiesOrder();
            }
        }

        /// <summary>
        /// Gets or sets text direction in a Table Cell
        /// </summary>
        public WordTextDirection? TextDirection {
            get {
                string? token = this.PropertiesNode().WChild("textDirection").WVal();
                return token == null ? null : WordXmlEdits.Token(WordTextDirectionTokens.TryParse(token, out WordTextDirection value), value, token);
            }
            set => SetPropertyToken("textDirection", value.HasValue ? WordTextDirectionTokens.ToToken(value.Value) : null);
        }

        /// <summary>
        /// Gets or sets cell vertical alignment in a Table Cell
        /// </summary>
        public WordTableVerticalAlignment? VerticalAlignment {
            get => this.PropertiesNode().WChild("vAlign").WVal() switch {
                null => null,
                "top" => WordTableVerticalAlignment.Top,
                "center" => WordTableVerticalAlignment.Center,
                "bottom" => WordTableVerticalAlignment.Bottom,
                string token => throw new ArgumentOutOfRangeException(nameof(token), token, "Unsupported Word cell alignment.")
            };
            set => SetPropertyToken("vAlign", value switch {
                null => null,
                WordTableVerticalAlignment.Top => "top",
                WordTableVerticalAlignment.Center => "center",
                WordTableVerticalAlignment.Bottom => "bottom",
                _ => throw new ArgumentOutOfRangeException(nameof(value))
            });
        }

        private static readonly OfficeIMO.Core.Internal.OpenXml.OfficeXmlChildOrder CellMarginOrder = new(
            new[] { W, W, W, W, W, W }, new[] { "top", "left", "start", "bottom", "right", "end" });

        private OfficeLength? ReadMargin(string name) {
            string? width = this.PropertiesNode().WChild("tcMar").WChild(name).WAttr("w");
            return short.TryParse(width, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out short twips)
                ? OfficeLength.Points(twips / 20D)
                : null;
        }

        private void SetMargin(string name, OfficeLength? value) {
            short? twips = checked((short?)value?.ToTwips());
            OfficeXmlNode properties = this.Node().GetOrPrependChild(W, "tcPr");
            if (!twips.HasValue) {
                OfficeXmlNode margins = properties.WChild("tcMar");
                WordXmlEdits.RemoveChild(margins, name);
                if (margins.Exists && margins.FirstChild.IsNone) margins.Remove();
                return;
            }

            OfficeXmlNode margin = properties.GetOrAddChild(W, "tcMar", WTcPrView.Order).GetOrAddChild(W, name, CellMarginOrder);
            margin.SetAttribute(W, "w", twips.Value.ToString(System.Globalization.CultureInfo.InvariantCulture));
            margin.SetAttribute(W, "type", "dxa");
            WordTableCellPropertiesNormalizer.Normalize(properties);
        }

        /// <summary>
        /// Gets or sets the top margin as a physical length for the current cell.
        /// </summary>
        public global::OfficeIMO.OfficeLength? MarginTop {
            get => ReadMargin("top");
            set => SetMargin("top", value);
        }

        /// <summary>
        /// Gets or sets the bottom margin as a physical length for the current cell.
        /// </summary>
        public global::OfficeIMO.OfficeLength? MarginBottom {
            get => ReadMargin("bottom");
            set => SetMargin("bottom", value);
        }

        /// <summary>
        /// Gets or sets the left margin as a physical length for the current cell.
        /// </summary>
        public global::OfficeIMO.OfficeLength? MarginLeft {
            get => ReadMargin("left");
            set => SetMargin("left", value);
        }

        /// <summary>
        /// Gets or sets the right margin as a physical length for the current cell.
        /// </summary>
        public global::OfficeIMO.OfficeLength? MarginRight {
            get => ReadMargin("right");
            set => SetMargin("right", value);
        }

        /// <summary>
        /// Create a WordTableCell and add it to given Table Row
        /// </summary>
        /// <param name="document"></param>
        /// <param name="wordTable"></param>
        /// <param name="wordTableRow"></param>
        internal WordTableCell(WordDocument document, WordTable wordTable, WordTableRow wordTableRow) {
            TableCell tableCell = new TableCell();
            // A new cell takes the width of the grid column it lands in.
            int columnIndex = wordTableRow._tableRow.Elements<TableCell>().Count();
            string? gridWidth = wordTable._table.GetFirstChild<TableGrid>()?.Elements<GridColumn>()
                .ElementAtOrDefault(columnIndex)?.Width?.Value;
            TableCellProperties tableCellProperties = new TableCellProperties(new TableCellWidth() { Type = TableWidthUnitValues.Dxa, Width = string.IsNullOrEmpty(gridWidth) ? "2400" : gridWidth });

            // Specify the width property of the table cell.
            tableCell.Append(tableCellProperties);

            WordParagraph paragraph = new WordParagraph();

            tableCell.Append(paragraph._paragraph);

            wordTableRow._tableRow.Append(tableCell);

            _tableCell = tableCell;
            _wordTable = wordTable;
            _wordTableRow = wordTableRow;
            _document = document;
            wordTableRow.TrackCell(this);
        }

        /// <summary>
        /// Create a WordTableCell and add it to given Table Row from TableCell
        /// Mostly used for loading TableCells during Document Load
        /// </summary>
        /// <param name="document"></param>
        /// <param name="wordTable"></param>
        /// <param name="wordTableRow"></param>
        /// <param name="tableCell"></param>
        /// <param name="ensureCellProperties">When true, provisions missing table cell properties to support editing.</param>
        internal WordTableCell(WordDocument document, WordTable wordTable, WordTableRow wordTableRow, TableCell tableCell, bool ensureCellProperties = true) {
            _tableCell = tableCell;
            if (ensureCellProperties && tableCell.TableCellProperties == null) {
                tableCell.TableCellProperties = new TableCellProperties();
            }

            _wordTable = wordTable;
            _wordTableRow = wordTableRow;
            _document = document;

        }

        /// <summary>
        /// Ensure that TableCellProperties exist for current cell
        /// </summary>
        internal void AddTableCellProperties() {
            GetOrCreateTableCellProperties(_tableCell);
        }

        private static TableCellProperties GetOrCreateTableCellProperties(TableCell cell) {
            if (cell.TableCellProperties == null) {
                cell.InsertAt(new TableCellProperties(), 0);
            }
            return cell.TableCellProperties!;
        }

        internal void NormalizeTableCellPropertiesOrder() {
            if (_tableCellProperties == null) {
                return;
            }

            WordTableCellPropertiesNormalizer.Normalize(OfficeIMO.OpenXml.Internal.OfficeXmlNode.FromSdk(_tableCellProperties));
        }

        internal static void NormalizeTableCellPropertiesOrder(TableCellProperties tableCellProperties) {
            WordTableCellPropertiesNormalizer.Normalize(OfficeIMO.OpenXml.Internal.OfficeXmlNode.FromSdk(tableCellProperties));
        }

        /// <summary>
        /// Remove TableCellProperties from current cell (used mostly for testing)
        /// </summary>
        internal void RemoveTableCellProperties() {
            if (_tableCell.TableCellProperties != null) {
                _tableCell.TableCellProperties.Remove();
            }
        }

        /// <summary>
        /// Remove a cell from a table
        /// </summary>
        public void Remove() {
            WordDocument.RemoveWithOwnedParts(_tableCell);
        }

        /// <summary>
        /// Add table to a table cell (nested table)
        /// </summary>
        /// <param name="rows"></param>
        /// <param name="columns"></param>
        /// <param name="tableStyle"></param>
        /// <param name="removePrecedingParagraph"></param>
        /// <returns></returns>
        public WordTable AddTable(int rows, int columns, WordTableStyle tableStyle = WordTableStyle.TableGrid, bool removePrecedingParagraph = false) {
            // Remove preceding empty paragraph by default (safe), or when explicitly requested.
            var paragraph = _tableCell.ChildElements.OfType<Paragraph>().LastOrDefault();
            if (paragraph != null) {
                if (removePrecedingParagraph || !HasMeaningfulParagraphContent(paragraph)) {
                    paragraph.Remove();
                }
            }
            //this.Paragraphs[this.Paragraphs.Count - 1].Remove();
            WordTable wordTable = new WordTable(this._document, _tableCell, rows, columns, tableStyle);
            // Append a trailing empty paragraph (required by Word), but force zero spacing
            var trailing = new Paragraph();
            trailing.ParagraphProperties = trailing.ParagraphProperties ?? new ParagraphProperties();
            trailing.ParagraphProperties.SpacingBetweenLines = new SpacingBetweenLines() {
                Before = "0",
                After = "0",
                Line = "0"
            };
            _tableCell.Append(trailing);
            return wordTable;
        }

        internal static bool HasMeaningfulParagraphContent(Paragraph paragraph) {
            ParagraphProperties? paragraphProperties = paragraph.ParagraphProperties;
            if (paragraphProperties != null &&
                (paragraphProperties.HasChildren || paragraphProperties.HasAttributes)) {
                return true;
            }

            foreach (var element in paragraph.Descendants()) {
                if (element is Text text) {
                    if (!string.IsNullOrWhiteSpace(text.Text)) return true;
                    continue;
                }

                if (element is ParagraphProperties || element is Run || element is RunProperties) {
                    continue;
                }

                // Drawings, fields, bookmarks, hyperlinks, and other non-text content are data,
                // even when the paragraph has no w:t descendants.
                return true;
            }

            return false;
        }

        /// <summary>
        /// Creates a list within this table cell using the specified style.
        /// </summary>
        /// <param name="style">List style to apply.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
        public WordList AddList(WordListStyle style) {
            var paragraphs = this.Paragraphs;
            WordParagraph? insertionAnchor = paragraphs.Count > 0 ? paragraphs[paragraphs.Count - 1] : null;
            bool replaceInsertionAnchor = paragraphs.Count == 1 &&
                                          insertionAnchor != null &&
                                          !HasMeaningfulParagraphContent(insertionAnchor._paragraph);
            WordList wordList = new WordList(
                this._document,
                this._tableCell,
                insertionAnchor,
                replaceInsertionAnchor);
            wordList.AddList(style);
            return wordList;
        }

        /// <summary>
        /// Gets information whether the cell contains other nested tables
        /// </summary>
        public bool HasNestedTables {
            get {
                return _tableCell.Descendants<Table>().Count() > 0;
            }
        }

        /// <summary>
        /// Get all nested tables in the cell
        /// </summary>
        public List<WordTable> NestedTables {
            get {
                var listReturn = new List<WordTable>();
                var list = _tableCell.Descendants<Table>().ToList();
                foreach (var table in list) {
                    listReturn.Add(new WordTable(this._document, table, initializeChildren: !_wordTable.IsReadOnlyView,
                        readOnly: _wordTable.IsReadOnlyView));
                }
                return listReturn;
            }
        }

        internal List<WordTable> DirectNestedTables {
            get {
                var tables = new List<WordTable>();
                foreach (Table table in _tableCell.Descendants<Table>()) {
                    if (!ReferenceEquals(table.Ancestors<TableCell>().FirstOrDefault(), _tableCell)) {
                        continue;
                    }

                    tables.Add(new WordTable(_document, table, initializeChildren: !_wordTable.IsReadOnlyView,
                        readOnly: _wordTable.IsReadOnlyView));
                }

                return tables;
            }
        }

        /// <summary>
        /// Determines whether this instance and another cell reference the same underlying OpenXML cell.
        /// </summary>
        public bool Equals(WordTableCell? other) {
            if (other is null) return false;
            if (ReferenceEquals(this, other)) return true;
            return ReferenceEquals(_tableCell, other._tableCell);
        }

        /// <inheritdoc/>
        public override bool Equals(object? obj) => obj is WordTableCell other && Equals(other);

        /// <inheritdoc/>
        public override int GetHashCode() => _tableCell?.GetHashCode() ?? 0;

        /// <summary>
        /// Compares two cells for equality based on the underlying OpenXML cell reference.
        /// </summary>
        public static bool operator ==(WordTableCell? left, WordTableCell? right) {
            if (left is null) return right is null;
            return left.Equals(right);
        }

        /// <summary>
        /// Determines whether two cells are not equal.
        /// </summary>
        public static bool operator !=(WordTableCell? left, WordTableCell? right) => !(left == right);
    }
}
