using System.Collections.Concurrent;
using System.Globalization;
using System.Xml;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private double GetDefaultRowHeightPoints() {
            OfficeXmlNode format = WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetFormatPr");
            double height = ReadLayoutDouble(format, "defaultRowHeight") ?? 0D;
            return height > 0D ? height : 15D;
        }

        private double CalculateRowHeight(int rowIndex) {
            ExcelWorksheetGrid sheetData = GetOrCreateSheetData();
            if (sheetData == null) return 0;

            ExcelGridRow? row = sheetData.Rows.FirstOrDefault(r => r.RowIndex != null && r.RowIndex.Value == (uint)rowIndex);
            if (row == null) return 0;
            return CalculateRowHeight(row);
        }

        private double CalculateRowHeight(ExcelGridRow row, AutoFitTextContext? textContext = null) {
            textContext ??= CreateAutoFitTextContext();
            double defaultHeight = GetDefaultRowHeightPoints();
            double maxHeight = defaultHeight; // Start with default as minimum
            bool hasContent = false;

            // Pre-calc default font metrics and MDW for pixel conversions.
            var textMeasurer = ExcelTextMeasurer.Create(GetWorkbookDefaultFontInfo());
            var defaultStyle = textMeasurer.CreateDefaultStyle(96);
            float mdw = defaultStyle.MaximumDigitWidth;
            if (mdw <= 0.0001f) return defaultHeight;

            // Helper to get available content width in pixels for a given cell's column span
            double GetAvailableWidthPx(ExcelGridCell c) {
                const double pixelPadding = 2.0; // both sides added by Excel grid
                                                 // Determine merged span width
                string reference = c.Reference ?? throw new InvalidOperationException("CellReference is null");
                (int fromCol, int toCol) = GetCellMergeSpan(reference) ?? (GetColumnIndex(reference), GetColumnIndex(reference));
                double totalPx = 0;
                for (int col = fromCol; col <= toCol; col++) {
                    totalPx += GetColumnWidthPixels(col, mdw);
                }
                // subtract small inner padding for content
                double contentPx = Math.Max(0, totalPx - 2 * pixelPadding);
                return contentPx;
            }

            foreach (var cell in row.Cells()) {
                string text = GetCellAutoFitText(cell, textContext);
                if (string.IsNullOrWhiteSpace(text)) continue;
                hasContent = true;

                uint styleIndex = GetCellDisplayStyleIndex(cell);
                OfficeFontInfo fallbackFont = textMeasurer.FallbackFontInfo;
                OfficeFontInfo fontInfo = textContext.Styles.GetFontId(styleIndex) is uint fontId
                    ? textContext.Styles.GetFont(fontId, (float)fallbackFont.Size) ?? fallbackFont
                    : fallbackFont;
                var style = textMeasurer.CreateStyle(fontInfo, 96);
                OfficeXmlNode alignment = textContext.Styles.GetAlignment(styleIndex);
                uint rotation = ReadLayoutUInt32(alignment, "textRotation") ?? 0U;

                // Measure a consistent line height using representative glyphs, but never below default row height
                // Excel draws a line box slightly taller than the raw font metrics, so add a small pixel margin.
                float measuredPx = textMeasurer.MeasureHeightOrDefault("Xg", style, 0); // representative ascender/descender
                double lineHeightPx = Math.Ceiling(measuredPx + 2); // add 2px to match Excel's row height
                double baseLineHeightPt = Math.Max(defaultHeight, lineHeightPx * 72.0 / 96.0);

                // Determine line count considering explicit newlines and wrapping
                // Compute line count: hard breaks always add lines; wrapping adds more within each segment
                var hardLines = text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None);
                int totalLines = Math.Max(1, hardLines.Length);
                bool hasExplicitBreaks = hardLines.Length > 1;
                bool hasWrapText = ReadLayoutBoolean(alignment, "wrapText");
                bool wrap = hasWrapText || hasExplicitBreaks; // Excel treats explicit breaks as wrapped content

                // Ensure WrapText for visual parity when explicit breaks exist
                if (hasExplicitBreaks && !hasWrapText) {
                    ApplyAutoFitWrapText(cell, styleIndex);
                    hasWrapText = true;
                }

                if (wrap && rotation == 0U) {
                    // Available width in pixels for this cell (span-aware)
                    double availPx = Math.Max(0, GetAvailableWidthPx(cell) - GetAutoFitIndentPixels(ReadLayoutUInt32(alignment, "indent") ?? 0U, textMeasurer, style)) / AutoFitTextWidthSafetyFactor;
                    if (availPx > 0) {
                        int linesCount = 0;
                        foreach (var hard in hardLines) {
                            // At minimum, each hard segment is one line, even if empty
                            linesCount += CountWrappedLines(hard, availPx, textMeasurer, style);
                        }
                        // Ensure we never undercount hard breaks
                        totalLines = Math.Max(totalLines, linesCount);
                    }
                }

                // Excel behavior roughly aligns to: height = baseLineHeight * lines + small padding
                // Increase padding slightly for multi-line to avoid clipping
                double paddingPt = totalLines > 1 ? 2.5 : 0.0;
                double cellHeight = baseLineHeightPt * totalLines + paddingPt;
                if (totalLines > 1) {
                    cellHeight *= 1.20;
                }
                if (rotation != 0U) {
                    double widthPx = hardLines.Max(line => (double)textMeasurer.MeasureWidthOrDefault(line, style, 0)) * AutoFitTextWidthSafetyFactor;
                    double heightPx = rotation == 255U ? baseLineHeightPt * 96D / 72D : cellHeight * 96D / 72D;
                    cellHeight = ProjectAutoFitTextBox(text, widthPx, heightPx, rotation, textMeasurer, style).Height * 72D / 96D;
                }

                // Ensure Excel wraps when our calculation indicates multiple lines
                if (totalLines > 1 && !hasWrapText) {
                    ApplyAutoFitWrapText(cell, styleIndex);
                }

                if (cellHeight > maxHeight) {
                    maxHeight = cellHeight;
                }
            }

            // Round to reasonable precision and return desired height
            return hasContent ? OfficeRounding.Round(maxHeight, 2) : 0;
        }

        private void ApplyAutoFitWrapText(ExcelGridCell cell, uint styleIndex) {
            // Wrapping creates an explicit XF; start it from the inherited display style.
            if (cell.StyleIndex == null && styleIndex != 0U) cell.StyleIndex = styleIndex;
            ApplyWrapText(cell);
        }

        private int CountWrappedLines(string text, double maxWidthPx, ExcelTextMeasurer textMeasurer, ExcelTextMeasurer.Style style) {
            // Empty line still occupies one visual line
            if (string.IsNullOrEmpty(text)) return 1;

            // Quick accept if whole text fits
            float fullWidth = textMeasurer.MeasureWidthOrDefault(text, style, 0);
            if (fullWidth <= maxWidthPx) return 1;

            // Word-based greedy wrap
            var words = SplitIntoWords(text);
            int lines = 1;
            double current = 0;
            for (int i = 0; i < words.Count; i++) {
                string token = words[i];
                bool isSpace = token == " ";
                if (isSpace) {
                    // Defer space addition until next word to avoid trailing space width issues
                    continue;
                }

                string segment = token;
                float w = textMeasurer.MeasureWidthOrDefault(segment, style, 0);
                // If we had a previous nonempty segment on the line, consider a space before this word
                if (current > 0) {
                    float spaceW = textMeasurer.MeasureWidthOrDefault(" ", style, 0);
                    w += spaceW;
                }

                if (w > maxWidthPx) {
                    // The owner measures additive grapheme widths. Measure each once;
                    // growing zero-width prefixes must not be copied or rescanned.
                    if (current > 0) current += textMeasurer.MeasureWidthOrDefault(" ", style, 0);
                    foreach (string element in OfficeTextElements.Enumerate(token)) {
                        float elementWidth = textMeasurer.MeasureWidthOrDefault(element, style, 0);
                        if (elementWidth > 0 && current > 0 && current + elementWidth > maxWidthPx) {
                            lines++;
                            current = 0;
                        }
                        current += elementWidth;
                    }
                    continue;
                }

                if (current + w > maxWidthPx + 0.1) {
                    // Move word to next line
                    lines++;
                    current = textMeasurer.MeasureWidthOrDefault(token, style, 0); // start with word only on new line
                } else {
                    current += w;
                }
            }

            return Math.Max(1, lines);
        }

        private List<string> SplitIntoWords(string text) {
            var list = new List<string>();
            int i = 0;
            while (i < text.Length) {
                if (char.IsWhiteSpace(text[i])) {
                    // normalize all whitespace to single space for width measuring consistency
                    list.Add(" ");
                    while (i < text.Length && char.IsWhiteSpace(text[i])) i++;
                } else {
                    int start = i;
                    while (i < text.Length && !char.IsWhiteSpace(text[i])) i++;
                    list.Add(text.Substring(start, i - start));
                }
            }
            return list;
        }

        private (int fromCol, int toCol)? GetCellMergeSpan(string reference) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode merges = WorksheetMetadataRoot.Child(spreadsheet, "mergeCells");
            if (merges.IsNone || string.IsNullOrEmpty(reference)) return null;
            int selfCol = GetColumnIndex(reference);
            int selfRow = GetRowIndex(reference);
            foreach (OfficeXmlNode merge in merges.Children(spreadsheet, "mergeCell")) {
                string? range = merge.Attribute("ref");
                if (string.IsNullOrEmpty(range)) continue;
                string[] parts = range!.Split(':');
                if (parts.Length != 2) continue;
                int fromRow = GetRowIndex(parts[0]);
                int toRow = GetRowIndex(parts[1]);
                if (selfRow < fromRow || selfRow > toRow) continue;
                int fromCol = GetColumnIndex(parts[0]);
                int toCol = GetColumnIndex(parts[1]);
                if (selfCol >= fromCol && selfCol <= toCol) return (fromCol, toCol);
            }
            return null;
        }

        private double GetColumnWidthPixels(int columnIndex, float mdw) {
            // Find explicit column width if present; else use default width
            double width = GetColumnWidthUnits(columnIndex);
            // Convert Excel width to pixels using MDW
            double pixels = Math.Truncate((256.0 * width + Math.Truncate(128.0 / mdw)) / 256.0 * mdw);
            return pixels;
        }

        private double GetColumnWidthUnits(int columnIndex) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            foreach (OfficeXmlNode column in worksheet.Child(spreadsheet, "cols").Children(spreadsheet, "col")) {
                if (ReadLayoutUInt32(column, "min") is not uint min || ReadLayoutUInt32(column, "max") is not uint max
                    || min > (uint)columnIndex || max < (uint)columnIndex) continue;
                if (ReadLayoutDouble(column, "width") is double width && ReadLayoutBoolean(column, "customWidth")) return width;
                break;
            }

            double fallback = ReadLayoutDouble(worksheet.Child(spreadsheet, "sheetFormatPr"), "defaultColWidth") ?? 0D;
            return fallback > 0D ? fallback : 8.43D;
        }

        private const double MaximumRowHeightPoints = 409D;

        private static double NormalizeRowHeight(double height) {
            if (double.IsNaN(height) || double.IsInfinity(height)) {
                return 0;
            }

            if (height <= 0) {
                return 0;
            }

            return Math.Min(height, MaximumRowHeightPoints);
        }

        private void SetRowHeightCore(int rowIndex, double height, bool roundToHundredths = true) {
            ExcelWorksheetGrid sheetData = GetOrCreateSheetData();
            if (sheetData == null) return;
            ExcelGridRow? row = sheetData.Rows.FirstOrDefault(r => r.RowIndex != null && r.RowIndex.Value == (uint)rowIndex);
            if (row == null) return;
            SetRowHeightCore(row, height, roundToHundredths);
        }

        private static void SetRowHeightCore(ExcelGridRow row, double height, bool roundToHundredths = true) {
            height = NormalizeRowHeight(height);
            if (height > 0) {
                row.Height = roundToHundredths ? OfficeRounding.Round(height, 2) : height;
                row.CustomHeight = true;
            } else {
                row.Height = null;
                row.CustomHeight = null;
            }
        }

        /// <summary>Gives the sheet a default row height once any row has a custom height.</summary>
        /// <param name="customHeightSet">True when the caller has just given a row a custom height, avoiding a row scan.</param>
        private void UpdateSheetFormat(bool customHeightSet = false) {
            EnsureDefaultSheetView(WorksheetMetadataRoot);
            if (!customHeightSet) {
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode sheetData = WorksheetGridRoot;
                foreach (OfficeXmlNode row in sheetData.Children(spreadsheet, "row")) {
                    if (!ReadLayoutBoolean(row, "customHeight")) continue;
                    customHeightSet = true;
                    break;
                }
            }
            if (!customHeightSet) return;

            OfficeXmlNode format = GetOrCreateSheetFormatProperties();
            if ((ReadLayoutDouble(format, "defaultRowHeight") ?? -1D) < 0D) format.SetDoubleAttribute("defaultRowHeight", 15D);
        }

        /// <summary>
        /// Automatically fits all rows based on their content.
        /// </summary>
        /// <param name="mode">Overrides how the auto-fit work is scheduled across rows.</param>
        /// <param name="cancellationToken">Cancels the row auto-fit pass while heights are being calculated or applied.</param>
        public void AutoFitRows(ExcelExecutionMode? mode = null, CancellationToken cancellationToken = default) {
            // CalculateRowHeight reads shared Open XML nodes. Keep the read-and-apply pass
            // serialized even when callers request parallel execution; parallelizing the DOM
            // traversal is not safe and the public mode remains a scheduling hint.
            WriteLock(() => {
                _excelDocument.MaterializeDeferredDataSetImport();
                    ExcelWorksheetGrid sheetData = GetOrCreateSheetData();
                if (sheetData == null) return;
                var rows = sheetData.Rows.ToList();
                if (rows.Count == 0) return;
                var textContext = CreateAutoFitTextContext();

                foreach (ExcelGridRow row in rows) {
                    cancellationToken.ThrowIfCancellationRequested();
                    double height = CalculateRowHeight(row, textContext);
                    SetRowHeightCore(row, height);
                }

                UpdateSheetFormat();
                if (EffectiveExecution.SaveWorksheetAfterAutoFit) {
                    SaveWorksheetMetadata();
                }
            });
        }




        /// <summary>
        /// Sets whether the specified row is hidden.
        /// </summary>
        /// <param name="rowIndex">1-based row index.</param>
        /// <param name="hidden">True to hide the row; false to show it.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetRowHidden(int rowIndex, bool hidden) {
            if (rowIndex <= 0) {
                return;
            }

            if (_excelDocument.HasUnmaterializedDirectDataSetRows) {
                _excelDocument.MaterializeDeferredDataSetImport();
            }

            WriteLock(() => {
                ExcelWorksheetGrid sheetData = GetOrCreateSheetData();
                ExcelGridRow row = GetOrCreateRowElement(sheetData, rowIndex);
                bool wasHidden = row.Hidden == true;
                row.Hidden = hidden ? true : DefaultRowsHidden ? false : (bool?)null;
                if (wasHidden != hidden) _excelDocument.MarkFormulaInputMutation();
            });
        }

        /// <summary>
        /// Turns the format of a blank cell into the format of its whole row and removes the cell. The columns before it that
        /// have no cell keep the look they had, as empty cells. All of them name their format, since a cell without one can take
        /// the format of the row.
        /// </summary>
        internal void MoveCellFormatToRow(int rowIndex, int column) => WriteLock(() => {
            for (int before = 1; before < column; before++) {
                ExcelGridCell earlier = GetCell(rowIndex, before);
                earlier.StyleIndex ??= 0U;
            }
            ExcelGridCell cell = GetCell(rowIndex, column);
            uint? style = cell.StyleIndex;
            cell.Remove();
            _lastAccessedCell = null;
            ExcelGridRow row = GetOrCreateRowElement(GetOrCreateSheetData(), rowIndex);
            row.StyleIndex = style;
            row.CustomFormat = true;
        });

        /// <summary>
        /// Auto-fits the height of the specified row based on its contents.
        /// </summary>
        /// <param name="rowIndex">1-based row index.</param>
        public void AutoFitRow(int rowIndex) {
            WriteLockConditional(() => {
                var height = CalculateRowHeight(rowIndex);
                SetRowHeightCore(rowIndex, height);
                UpdateSheetFormat();
                if (EffectiveExecution.SaveWorksheetAfterAutoFit) {
                    SaveWorksheetMetadata();
                }
            });
        }

        /// <summary>
        /// Sets the explicit height of the specified row. Use a non-positive height to clear the custom row height.
        /// </summary>
        /// <param name="rowIndex">1-based row index.</param>
        /// <param name="height">Row height.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetRowHeight(int rowIndex, OfficeLength height) =>
            SetRowHeightValue(rowIndex, ExcelColumnWidth.Length(height).ToRowPoints(this), roundToHundredths: true);

        /// <summary>
        /// Sets the explicit height of the specified row to an exact physical length. Unlike
        /// <see cref="SetRowHeight(int, OfficeLength)"/>, the height is not rounded to hundredths of a point, so
        /// consecutive rows keep their combined height and line up with drawings placed at absolute positions.
        /// Use a non-positive height to clear the custom row height.
        /// </summary>
        /// <param name="rowIndex">1-based row index.</param>
        /// <param name="height">Row height, at most 409 points (the largest row height Excel stores).</param>
        /// <exception cref="ArgumentOutOfRangeException"><paramref name="height"/> is larger than 409 points.</exception>
        public void SetExactRowHeight(int rowIndex, OfficeLength height) {
            double points = height.ToPoints();
            // Clamping would break the exact-height guarantee and shift drawings placed below the row.
            if (points > MaximumRowHeightPoints) {
                throw new ArgumentOutOfRangeException(nameof(height), height,
                    "An exact row height cannot be larger than 409 points.");
            }

            SetRowHeightValue(rowIndex, points, roundToHundredths: false);
        }

        private void SetRowHeightValue(int rowIndex, double height, bool roundToHundredths) {
            if (rowIndex <= 0) {
                return;
            }

            height = NormalizeRowHeight(height);
            if (_excelDocument.HasUnmaterializedDirectDataSetRows) {
                _excelDocument.MaterializeDeferredDataSetImport();
            }

            WriteLock(() => {
                ExcelWorksheetGrid sheetData = GetOrCreateSheetData();
                ExcelGridRow row = GetOrCreateRowElement(sheetData, rowIndex);
                SetRowHeightCore(row, height, roundToHundredths: roundToHundredths);
                UpdateSheetFormat(customHeightSet: height > 0);
            });
        }
    }
}
