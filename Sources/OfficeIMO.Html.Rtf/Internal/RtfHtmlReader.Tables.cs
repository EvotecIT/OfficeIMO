using System.Globalization;

namespace OfficeIMO.Html;

internal static partial class RtfHtmlReader {
    private sealed partial class ReadContext {
        private void StartTable(IElement? token = null, HtmlStyleDeclaration? style = null) {
            RtfTableCell? parentCell = _cell;
            _tableStates.Push(new TableReadState(
                _table,
                _row,
                _cell,
                _paragraph,
                _cellTextAlignment,
                _tableColumnIndex,
                _tableColumnSurplus,
                _rowSpans));

            _table = parentCell == null ? _document.AddTable(0, 1) : parentCell.AddTable(0, 1);
            if (parentCell == null) {
                AddSectionBlock(_table);
            }

            if (token != null && !IsLegacyRoundTripRow(token) &&
                !(style?.TableWidth > 0) &&
                !(HtmlStyleDeclarationParser.TryParseTableWidth(GetAttribute(token, "width") ?? "", out int authoredWidth, out _) && authoredWidth > 0)) {
                _automaticWidthTables.Add(_table);
            }

            _row = null;
            _cell = null;
            _rowSpans.Clear();
            _paragraph = null;
        }

        private void EndTable() {
            if (_table != null && (_tableStates.Count == 0 || _tableStates.Peek().Table == null))
                FitDefaultTableColumns(_table, GetPageTextWidthTwips());
            _paragraph = null;
            _cell = null;
            _row = null;
            _table = null;
            _rowSpans.Clear();

            if (_tableStates.Count == 0) {
                return;
            }

            TableReadState state = _tableStates.Pop();
            _table = state.Table;
            _row = state.Row;
            _cell = state.Cell;
            _paragraph = state.Paragraph;
            _cellTextAlignment = state.CellTextAlignment;
            _tableColumnIndex = state.TableColumnIndex;
            _tableColumnSurplus = state.TableColumnSurplus;
            _rowSpans.AddRange(state.RowSpans);
        }

        private bool IsLegacyRoundTripRow(IElement? token) {
            var uncached = new List<IElement>();
            bool hasMetadata = false;
            for (IElement? element = token; element != null; element = element.ParentElement) {
                if (_legacyMetadataOnAncestor.TryGetValue(element, out hasMetadata)) break;
                uncached.Add(element);
                if (HasLegacyRoundTripMetadata(element)) {
                    hasMetadata = true;
                    break;
                }
            }
            foreach (IElement element in uncached) _legacyMetadataOnAncestor.Add(element, hasMetadata);
            if (hasMetadata) return true;
            // Older fragment exports may carry only cell or paragraph metadata.
            // A nested table's metadata must not change its containing row.
            if (token == null) return false;
            var descendants = new Stack<IElement>();
            foreach (IElement child in token.Children) descendants.Push(child);
            while (descendants.Count > 0) {
                IElement element = descendants.Pop();
                if (element.LocalName.Equals("table", StringComparison.OrdinalIgnoreCase)) continue;
                if (HasLegacyRoundTripData(element)) return true;
                foreach (IElement child in element.Children) descendants.Push(child);
            }
            return false;
        }

        private static bool HasLegacyRoundTripMetadata(IElement element) =>
            element.ClassList.Contains("officeimo-rtf-html") ||
            HasLegacyRoundTripData(element);

        private static bool HasLegacyRoundTripData(IElement element) =>
            element.Attributes.Any(attribute => attribute.Name.StartsWith("data-officeimo-rtf-", StringComparison.OrdinalIgnoreCase));

        private void StartRow() {
            StartRow(null, HtmlStyleDeclaration.Empty);
        }

        private void StartRow(IElement? token, HtmlStyleDeclaration style) {
            if (_table == null) {
                StartTable();
            }

            _row = _table!.AddRow();
            _row.RepeatHeader = _tableHead > 0;
            // Ordinary HTML table rows are kept intact during pagination. RTF
            // permits a row to split unless this is stated on the row itself.
            _row.KeepTogether = !IsLegacyRoundTripRow(token);
            _tableColumnIndex = 0;
            _tableColumnSurplus = 0;
            _cell = null;
            _cellTextAlignment = null;
            _paragraph = null;
            ApplyRowStyle(style);
            if (token != null) {
                ApplyRowAttributes(token);
                ApplyTableRowMetadataAttributes(token);
            }
        }

        private void StartCell(IElement token, HtmlStyleDeclaration style, bool isHeader) {
            if (_row == null) {
                StartRow();
            }

            AddPendingRowSpanContinuations();

            int columnStart = _tableColumnIndex;
            int columnSpan = ReadSpan(token, "colspan");
            // A cell that is wider than its neighbours in other rows is still one RTF cell.
            int cellCount = ReadInt(RtfHtmlMetadataCodec.Decode(GetAttribute(token, "data-officeimo-rtf-cell")), "cell.sourceSpan") is int sourceSpan and > 0
                ? Math.Min(sourceSpan, columnSpan) : columnSpan;
            int cellIndex = _row!.Cells.Count;
            int rowSpan = ReadSpan(token, "rowspan");
            _cell = AddCellAtColumn(columnStart);
            if (cellCount > 1) {
                _cell.HorizontalMerge = RtfTableCellMerge.First;
            }

            if (rowSpan > 1) {
                _cell.VerticalMerge = RtfTableCellMerge.First;
            }

            for (int offset = 1; offset < cellCount; offset++) {
                RtfTableCell continuation = AddCellAtColumn(columnStart + offset);
                continuation.HorizontalMerge = RtfTableCellMerge.Continue;
                if (rowSpan > 1) {
                    continuation.VerticalMerge = RtfTableCellMerge.First;
                }
            }

            if (rowSpan > 1) {
                TrackRowSpan(columnStart, columnSpan, rowSpan, _row.Cells.Skip(cellIndex).ToList());
            }

            _tableColumnIndex += columnSpan;
            _tableColumnSurplus += columnSpan - cellCount;
            _cellTextAlignment = isHeader ? OfficeAlignment.Center : null;
            ApplyCellStyle(style);
            ApplyCellAttributes(token);
            ApplyTableCellMetadataAttributes(token, cellIndex, cellCount);
            if (isHeader) {
                _bold++;
            }

            _paragraph = null;
        }

        private void EndRow() {
            AddPendingRowSpanContinuations(includeTrailingColumns: true);
            _tableColumnIndex = 0;
            _cellTextAlignment = null;
            _paragraph = null;
        }

        private RtfTableCell AddCellAtColumn(int zeroBasedColumn) {
            return _row!.AddCell(RtfNativeUnits.FromTwips((zeroBasedColumn - _tableColumnSurplus + 1) * 2400));
        }

        private void AddPendingRowSpanContinuations(bool includeTrailingColumns = false) {
            while (_tableColumnIndex < _rowSpans.Count) {
                RowSpanState state = _rowSpans[_tableColumnIndex];
                if (state.RemainingRows <= 0) {
                    if (!includeTrailingColumns) {
                        break;
                    }

                    _tableColumnIndex++;
                    continue;
                }

                state.RemainingRows--;
                if (state.Offset < state.Cells.Count) {
                    RtfTableCell continuation = AddCellAtColumn(_tableColumnIndex);
                    // A merged cell keeps its edges in every row it covers.
                    continuation.RightBoundaryTwips = state.Cells[state.Offset].RightBoundaryTwips ?? continuation.RightBoundaryTwips;
                    continuation.VerticalMerge = RtfTableCellMerge.Continue;
                    if (state.Cells.Count > 1) {
                        continuation.HorizontalMerge = state.Offset == 0
                            ? RtfTableCellMerge.First
                            : RtfTableCellMerge.Continue;
                    }
                } else {
                    _tableColumnSurplus++;
                }

                _tableColumnIndex++;
            }
        }

        private void ApplyRowStyle(HtmlStyleDeclaration style) {
            if (_row == null) {
                return;
            }

            if (style.BackgroundColor != null) {
                _row.BackgroundColorIndex = GetOrAddColorIndex(style.BackgroundColor);
            }

            if (style.ShadingForegroundColor != null) {
                _row.ShadingForegroundColorIndex = GetOrAddColorIndex(style.ShadingForegroundColor);
            }

            if (style.ShadingPatternValue.HasValue) {
                _row.ShadingPatternValue = style.ShadingPatternValue.Value;
            }

            if (style.ShadingPatternPercent.HasValue) {
                _row.ShadingPatternPercent = style.ShadingPatternPercent.Value;
            }

            if (style.ShadingPattern.HasValue) {
                _row.ShadingPattern = style.ShadingPattern.Value;
            }

            if (style.TextAlignment.HasValue && TryMapTableAlignment(style.TextAlignment.Value, out OfficeHorizontalAlignment alignment)) {
                _row.Alignment = alignment;
            }

            if (style.Direction.HasValue) {
                _row.Direction = MapTableRowDirection(style.Direction.Value);
            }

            if (style.TableWidth.HasValue) {
                _row.PreferredWidthValue = style.TableWidth.Value;
                _row.PreferredWidthUnit = style.TableWidthUnit;
            }

            if (style.TableHeightTwips.HasValue) {
                _row.HeightTwips = style.TableHeightTwips.Value;
            }

            if (style.PaddingTopTwips.HasValue ||
                style.PaddingLeftTwips.HasValue ||
                style.PaddingBottomTwips.HasValue ||
                style.PaddingRightTwips.HasValue) {
                _row.Padding(RtfNativeUnits.FromTwips(style.PaddingTopTwips), RtfNativeUnits.FromTwips(style.PaddingLeftTwips), RtfNativeUnits.FromTwips(style.PaddingBottomTwips), RtfNativeUnits.FromTwips(style.PaddingRightTwips));
            }
        }

        private void ApplyRowAttributes(IElement token) {
            if (_row == null) {
                return;
            }

            string? align = GetAttribute(token, "align");
            if (!string.IsNullOrWhiteSpace(align) && TryParseTableAlign(align!, out OfficeHorizontalAlignment alignment)) {
                _row.Alignment = alignment;
            }

            string? background = GetAttribute(token, "bgcolor");
            if (!string.IsNullOrWhiteSpace(background) && HtmlStyleDeclarationParser.TryParseColor(background!, out RtfColor? color)) {
                _row.BackgroundColorIndex = GetOrAddColorIndex(color!);
            }

            string? width = GetAttribute(token, "width");
            if (!string.IsNullOrWhiteSpace(width) && HtmlStyleDeclarationParser.TryParseTableWidth(width!, out int tableWidth, out RtfTableWidthUnit widthUnit)) {
                _row.PreferredWidthValue = tableWidth;
                _row.PreferredWidthUnit = widthUnit;
            }

            string? height = GetAttribute(token, "height");
            if (!string.IsNullOrWhiteSpace(height) && HtmlStyleDeclarationParser.TryParseTwips(height!, out int heightTwips)) {
                _row.HeightTwips = heightTwips;
            }
        }

        private void TrackRowSpan(int columnStart, int columnSpan, int rowSpan, IReadOnlyList<RtfTableCell> cells) {
            while (_rowSpans.Count < columnStart + columnSpan) {
                _rowSpans.Add(new RowSpanState());
            }

            for (int offset = 0; offset < columnSpan; offset++) {
                RowSpanState state = _rowSpans[columnStart + offset];
                state.RemainingRows = Math.Max(state.RemainingRows, rowSpan - 1);
                state.Cells = cells;
                state.Offset = offset;
            }
        }

        private void ApplyCellStyle(HtmlStyleDeclaration style) {
            if (_cell == null) {
                return;
            }

            if (style.TextAlignment.HasValue) {
                _cellTextAlignment = ResolveTextAlignment(style);
            }

            if (style.BackgroundColor != null) {
                _cell.BackgroundColorIndex = GetOrAddColorIndex(style.BackgroundColor);
            }

            if (style.ShadingForegroundColor != null) {
                _cell.ShadingForegroundColorIndex = GetOrAddColorIndex(style.ShadingForegroundColor);
            }

            if (style.ShadingPatternPercent.HasValue) {
                _cell.ShadingPatternPercent = style.ShadingPatternPercent.Value;
            }

            if (style.ShadingPattern.HasValue) {
                _cell.ShadingPattern = style.ShadingPattern.Value;
            }

            if (style.TableCellVerticalAlignment.HasValue) {
                _cell.VerticalAlignment = style.TableCellVerticalAlignment.Value;
            }

            if (style.TableCellTextFlow.HasValue) {
                _cell.TextFlow = style.TableCellTextFlow.Value;
            }

            if (style.TableWidth.HasValue) {
                _cell.PreferredWidthValue = style.TableWidth.Value;
                _cell.PreferredWidthUnit = style.TableWidthUnit;
            }

            if (style.NoWrap.HasValue) {
                _cell.NoWrap = style.NoWrap.Value;
            }

            if (style.HideCellMark.HasValue) {
                _cell.HideCellMark = style.HideCellMark.Value;
            }

            if (style.FitText.HasValue) {
                _cell.FitText = style.FitText.Value;
            }

            if (style.PaddingTopTwips.HasValue ||
                style.PaddingLeftTwips.HasValue ||
                style.PaddingBottomTwips.HasValue ||
                style.PaddingRightTwips.HasValue) {
                _cell.Padding(RtfNativeUnits.FromTwips(style.PaddingTopTwips), RtfNativeUnits.FromTwips(style.PaddingLeftTwips), RtfNativeUnits.FromTwips(style.PaddingBottomTwips), RtfNativeUnits.FromTwips(style.PaddingRightTwips));
            }

            ApplyCellBorder(_cell.TopBorder, style.TopBorder);
            ApplyCellBorder(_cell.LeftBorder, style.LeftBorder);
            ApplyCellBorder(_cell.BottomBorder, style.BottomBorder);
            ApplyCellBorder(_cell.RightBorder, style.RightBorder);
        }

        private void ApplyCellAttributes(IElement token) {
            if (_cell == null) {
                return;
            }

            string? align = GetAttribute(token, "align");
            if (!string.IsNullOrWhiteSpace(align) && TryParseTextAlign(align!, out OfficeAlignment textAlignment)) {
                _cellTextAlignment = textAlignment;
            }

            string? verticalAlign = GetAttribute(token, "valign");
            if (!string.IsNullOrWhiteSpace(verticalAlign) && TryParseCellVerticalAlign(verticalAlign!, out OfficeTextVerticalAlignment cellAlignment)) {
                _cell.VerticalAlignment = cellAlignment;
            }

            string? background = GetAttribute(token, "bgcolor");
            if (!string.IsNullOrWhiteSpace(background) && HtmlStyleDeclarationParser.TryParseColor(background!, out RtfColor? color)) {
                _cell.BackgroundColorIndex = GetOrAddColorIndex(color!);
            }

            string? width = GetAttribute(token, "width");
            if (!string.IsNullOrWhiteSpace(width) && HtmlStyleDeclarationParser.TryParseTableWidth(width!, out int tableWidth, out RtfTableWidthUnit widthUnit)) {
                _cell.PreferredWidthValue = tableWidth;
                _cell.PreferredWidthUnit = widthUnit;
            }

            if (token.HasAttribute("nowrap")) {
                _cell.NoWrap = true;
            }
        }

        private void ApplyCellBorder(RtfTableCellBorder target, HtmlBorderDeclaration? source) {
            if (source == null) {
                return;
            }

            target.Style = source.Style;
            target.WidthTwips = source.Width;
            target.ColorIndex = source.Color == null ? null : GetOrAddColorIndex(source.Color);
        }

        private static int ReadSpan(IElement token, string name) {
            string? value = GetAttribute(token, name);
            return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int span) && span > 1
                ? Math.Min(span, 256)
                : 1;
        }

        private static bool TryParseTextAlign(string value, out OfficeAlignment alignment) {
            switch (value.Trim().ToLowerInvariant()) {
                case "center":
                case "middle":
                    alignment = OfficeAlignment.Center;
                    return true;
                case "right":
                    alignment = OfficeAlignment.Right;
                    return true;
                case "justify":
                    alignment = OfficeAlignment.Justify;
                    return true;
                case "left":
                    alignment = OfficeAlignment.Left;
                    return true;
                default:
                    alignment = OfficeAlignment.Left;
                    return false;
            }
        }

        private static bool TryParseTableAlign(string value, out OfficeHorizontalAlignment alignment) {
            switch (value.Trim().ToLowerInvariant()) {
                case "center":
                case "middle":
                    alignment = OfficeHorizontalAlignment.Center;
                    return true;
                case "right":
                    alignment = OfficeHorizontalAlignment.Right;
                    return true;
                case "left":
                    alignment = OfficeHorizontalAlignment.Left;
                    return true;
                default:
                    alignment = OfficeHorizontalAlignment.Left;
                    return false;
            }
        }

        private static bool TryMapTableAlignment(OfficeAlignment textAlignment, out OfficeHorizontalAlignment alignment) {
            switch (textAlignment) {
                case OfficeAlignment.Center:
                    alignment = OfficeHorizontalAlignment.Center;
                    return true;
                case OfficeAlignment.Right:
                    alignment = OfficeHorizontalAlignment.Right;
                    return true;
                case OfficeAlignment.Left:
                    alignment = OfficeHorizontalAlignment.Left;
                    return true;
                default:
                    alignment = OfficeHorizontalAlignment.Left;
                    return false;
            }
        }

        private static RtfTableRowDirection MapTableRowDirection(RtfTextDirection direction) =>
            direction == RtfTextDirection.RightToLeft
                ? RtfTableRowDirection.RightToLeft
                : RtfTableRowDirection.LeftToRight;

        private static bool TryParseCellVerticalAlign(string value, out OfficeTextVerticalAlignment alignment) {
            switch (value.Trim().ToLowerInvariant()) {
                case "middle":
                case "center":
                    alignment = OfficeTextVerticalAlignment.Center;
                    return true;
                case "bottom":
                case "baseline":
                    alignment = OfficeTextVerticalAlignment.Bottom;
                    return true;
                case "top":
                    alignment = OfficeTextVerticalAlignment.Top;
                    return true;
                default:
                    alignment = OfficeTextVerticalAlignment.Top;
                    return false;
            }
        }

        private sealed class RowSpanState {
            internal int RemainingRows { get; set; }

            /// <summary>The RTF cells that start the merge; there can be fewer than the columns it spans.</summary>
            internal IReadOnlyList<RtfTableCell> Cells { get; set; } = Array.Empty<RtfTableCell>();

            internal int Offset { get; set; }
        }

        private sealed class TableReadState {
            internal TableReadState(
                RtfTable? table,
                RtfTableRow? row,
                RtfTableCell? cell,
                RtfParagraph? paragraph,
                OfficeAlignment? cellTextAlignment,
                int tableColumnIndex,
                int tableColumnSurplus,
                IEnumerable<RowSpanState> rowSpans) {
                Table = table;
                Row = row;
                Cell = cell;
                Paragraph = paragraph;
                CellTextAlignment = cellTextAlignment;
                TableColumnIndex = tableColumnIndex;
                TableColumnSurplus = tableColumnSurplus;
                RowSpans = rowSpans.Select(state => new RowSpanState {
                    RemainingRows = state.RemainingRows,
                    Cells = state.Cells,
                    Offset = state.Offset
                }).ToList();
            }

            internal RtfTable? Table { get; }
            internal RtfTableRow? Row { get; }
            internal RtfTableCell? Cell { get; }
            internal RtfParagraph? Paragraph { get; }
            internal OfficeAlignment? CellTextAlignment { get; }
            internal int TableColumnIndex { get; }
            internal int TableColumnSurplus { get; }
            internal IReadOnlyList<RowSpanState> RowSpans { get; }
        }
    }
}
