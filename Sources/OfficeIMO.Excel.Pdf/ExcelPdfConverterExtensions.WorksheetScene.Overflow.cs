using OfficeIMO.Excel.Utilities;
using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>
        /// Cell text that Excel paints outside its own cell: the text box spans the empty
        /// neighbours the text reaches. Coordinates are unscaled points from the table's left edge.
        /// </summary>
        private sealed class WorksheetTextOverflow {
            public WorksheetTextOverflow(int row, int column, double x, double width, global::OfficeIMO.OfficeAlignment alignment) {
                Row = row;
                Column = column;
                X = x;
                Width = width;
                Alignment = alignment;
            }

            public int Row { get; }
            public int Column { get; }
            public double X { get; }
            public double Width { get; }
            public global::OfficeIMO.OfficeAlignment Alignment { get; }
        }

        private sealed class WorksheetSceneTextPlan {
            public Dictionary<(int Row, int Column), string> TextOverrides { get; } = new();
            public List<WorksheetTextOverflow> Overflows { get; } = new();
            public List<(int Row, int Column)> RotatedTexts { get; } = new();
            public double OverflowRight { get; set; }
            /// <summary>Cell texts already formatted while planning, so that the table does not format them again.</summary>
            public string?[,]? FormattedTexts { get; set; }
        }

        /// <summary>
        /// Applies Excel's display rules that depend on the column width: text spills into
        /// empty neighbours, General numbers round to fit, and other numbers and dates that
        /// do not fit show "####".
        /// </summary>
        private static WorksheetSceneTextPlan CreateWorksheetSceneTextPlan(
            WorksheetPdfExportPlan plan,
            TableChunk chunk,
            SheetExportData data,
            IReadOnlyList<double> columnWidths,
            double virtualRightRoom,
            ExcelDateSystem dateSystem,
            ExcelPdfExportOptions options) {
            var result = new WorksheetSceneTextPlan();
            ExcelCellTextMeasurer? measurer = plan.TextMeasurer;
            if (measurer == null) return result;
            object?[,] values = data.Values;
            int rows = values.GetLength(0);
            int columns = Math.Min(values.GetLength(1), columnWidths.Count);
            var formattedTexts = new string?[rows, values.GetLength(1)];
            result.FormattedTexts = formattedTexts;
            var columnLeft = new double[columns + 1];
            for (int column = 0; column < columns; column++) columnLeft[column + 1] = columnLeft[column] + columnWidths[column];
            bool shortenedInsetNumber = false;
            bool replacedInsetNumber = false;

            for (int row = 0; row < rows; row++) {
                for (int column = 0; column < columns; column++) {
                    object? value = values[row, column];
                    if (value == null || columnWidths[column] <= 0D) continue;
                    MergeRegion? region = data.MergedCells?.GetRegion(row, column);
                    ExcelCellStyleInfo? style = GetCellStyle(data.Styles, row, column);
                    if (GetTextRotation(style) != null) {
                        if (region != null && (region.Row != row || region.Column != column)) continue;
                        result.TextOverrides[(row, column)] = string.Empty;
                        result.RotatedTexts.Add((row, column));
                        // Slanted text on the last printed column runs on to the page edge as other text does.
                        if (virtualRightRoom > 0D) {
                            string slanted = FormatCellValue(value, style, options.EmptyCellText, dateSystem, options.Culture);
                            double right = columnLeft[Math.Min(columns, column + (data.MergedCells?.GetSpan(row, column)?.ColumnSpan ?? 1))];
                            double reach = GetSlantedTextRight(GetAllCellTextParts(data, row, column, slanted, style), value, style!, measurer,
                                columnLeft[column] + (GetWorksheetCellInsets(options, plan.SheetName, data.CellReferences, row, column)?.Left ?? 0D), right);
                            result.OverflowRight = Math.Max(result.OverflowRight, Math.Min(reach, columnLeft[columns] + virtualRightRoom));
                        }
                        continue;
                    }
                    if (region != null) continue;
                    var insets = GetWorksheetCellInsets(options, plan.SheetName, data.CellReferences, row, column);
                    if (style?.WrapsLines == true || style?.ShrinkToFit == true || style?.TextRotation is int rotation && rotation != 0) continue;
                    if (data.ConditionalFills?.Icons.ContainsKey((row, column)) == true) continue;
                    double available = columnWidths[column] - 2D * WorksheetCellPaddingX;
                    if (value is string text) {
                        // Custom insets describe a fixed cell box, so its text does not spill.
                        if (insets.HasValue) continue;
                        if (text.Length == 0 || text.IndexOf('\n') >= 0) continue;
                        string displayed = formattedTexts[row, column] = FormatCellValue(value, style, options.EmptyCellText, dateSystem, options.Culture);
                        if (IsCentredAcross(data, row, column)) {
                            // The text is centred over its own cell and the empty ones after it that ask for the same.
                            int step = plan.RightToLeft ? -1 : 1, last = column;
                            while (last + step >= 0 && last + step < columns && IsCentredAcross(data, row, last + step) && IsEmptyForOverflow(data, row, last + step)) last += step;
                            if (last == column) continue;
                            double start = columnLeft[Math.Min(column, last)];
                            result.TextOverrides[(row, column)] = string.Empty;
                            result.Overflows.Add(new WorksheetTextOverflow(row, column, start, columnLeft[Math.Max(column, last) + 1] - start, OfficeAlignment.Center));
                            continue;
                        }
                        double textWidth = measurer.Measure(GetAllCellTextParts(data, row, column, displayed, style)) + GetIndentWidth(plan, style);
                        if (textWidth <= available) continue;
                        TryAddTextOverflow(result, data, row, column, columns, columnLeft, textWidth - available,
                            virtualRightRoom, style);
                        continue;
                    }

                    if (value is bool || !(value is DateTime || TryGetDouble(value, out _))) continue;
                    // Excel's native hash decision uses its workbook font's metrics. An
                    // explicit inset instead defines the drawable area in the rendered table.
                    if (!insets.HasValue && !plan.Geometry.MaximumDigitWidthPoints.HasValue) continue;
                    double numberRoom = columnWidths[column] - (insets is { } padding
                        ? padding.Left + padding.Right : 5D * 0.75D) - GetIndentWidth(plan, style);
                    if (insets.HasValue && numberRoom <= 0D) continue;
                    string formatted = formattedTexts[row, column] = FormatCellValue(value, style, options.EmptyCellText, dateSystem, options.Culture);
                    if (measurer.Measure(formatted, style) <= numberRoom + 0.01D) continue;
                    string? fitted = FitNumericText(value, style, formatted, numberRoom, measurer, mustFit: insets.HasValue, options.Culture);
                    if (fitted == null) continue;
                    result.TextOverrides[(row, column)] = fitted;
                    if (insets.HasValue) {
                        if (fitted[0] == '#') replacedInsetNumber = true;
                        else shortenedInsetNumber = true;
                    }
                }
            }

            const string approximation = "worksheet-inset-number-display-approximated";
            if (shortenedInsetNumber && !options.Warnings.Any(warning => warning.SheetName == plan.SheetName && warning.Feature == approximation)) {
                AddWarning(options, plan.SheetName, approximation,
                    "A shorter numeric display was used to fit the source cell insets.");
            }
            const string omission = "worksheet-inset-number-display-omitted";
            if (replacedInsetNumber && !options.Warnings.Any(warning => warning.SheetName == plan.SheetName && warning.Feature == omission)) {
                AddWarning(options, plan.SheetName, omission,
                    "A numeric display was replaced with hash marks because it did not fit the source cell insets.",
                    OfficeConversionLossKind.Omission);
            }

            return result;
        }

        private static bool IsCentredAcross(SheetExportData data, int row, int column) =>
            string.Equals(data.Styles?[row, column]?.HorizontalAlignmentToken, "centerContinuous", StringComparison.OrdinalIgnoreCase);

        private static void TryAddTextOverflow(
            WorksheetSceneTextPlan result,
            SheetExportData data,
            int row,
            int column,
            int columns,
            double[] columnLeft,
            double needed,
            double virtualRightRoom,
            ExcelCellStyleInfo? style) {
            global::OfficeIMO.OfficeAlignment? alignment = GetOverflowAlignment(style?.HorizontalAlignmentToken);
            if (!alignment.HasValue) return;
            double cellLeft = columnLeft[column];
            double cellRight = columnLeft[column + 1];
            double left = cellLeft;
            double right = cellRight;
            switch (alignment.Value) {
                case global::OfficeIMO.OfficeAlignment.Left:
                    right = cellRight + MeasureOverflowRoom(data, row, column, columns, columnLeft, +1, needed, virtualRightRoom);
                    break;
                case global::OfficeIMO.OfficeAlignment.Right:
                    left = cellLeft - MeasureOverflowRoom(data, row, column, columns, columnLeft, -1, needed, 0D);
                    break;
                default:
                    // Excel keeps centred text centred on its own cell and spills both ways.
                    double half = needed / 2D;
                    double extension = Math.Min(
                        MeasureOverflowRoom(data, row, column, columns, columnLeft, -1, half, 0D),
                        MeasureOverflowRoom(data, row, column, columns, columnLeft, +1, half, virtualRightRoom));
                    left = cellLeft - extension;
                    right = cellRight + extension;
                    break;
            }

            if (right - left <= cellRight - cellLeft + 0.01D) return;
            result.TextOverrides[(row, column)] = string.Empty;
            result.Overflows.Add(new WorksheetTextOverflow(row, column, left, right - left, alignment.Value));
            result.OverflowRight = Math.Max(result.OverflowRight, right);
        }

        /// <summary>Room in the empty cells next to a cell, up to what the text needs.</summary>
        private static double MeasureOverflowRoom(
            SheetExportData data,
            int row,
            int column,
            int columns,
            double[] columnLeft,
            int direction,
            double needed,
            double virtualRoom) {
            double room = 0D;
            for (int neighbour = column + direction; neighbour >= 0 && neighbour < columns && room < needed; neighbour += direction) {
                if (!IsEmptyForOverflow(data, row, neighbour)) return room;
                room += columnLeft[neighbour + 1] - columnLeft[neighbour];
            }

            bool reachedRightEdge = direction > 0;
            for (int neighbour = column + 1; reachedRightEdge && neighbour < columns; neighbour++) {
                if (!IsEmptyForOverflow(data, row, neighbour)) reachedRightEdge = false;
            }

            if (room < needed && reachedRightEdge) room += Math.Min(virtualRoom, needed - room);
            return Math.Min(room, needed);
        }

        private static bool IsEmptyForOverflow(SheetExportData data, int row, int column) {
            object? value = data.Values[row, column];
            if (value is string text ? text.Length > 0 : value != null) return false;
            if (data.MergedCells?.GetRegion(row, column) != null) return false;
            if (data.ConditionalFills?.DataBars.ContainsKey((row, column)) == true ||
                data.ConditionalFills?.Icons.ContainsKey((row, column)) == true) {
                return false;
            }

            return true;
        }

        private static global::OfficeIMO.OfficeAlignment? GetOverflowAlignment(string? alignment) {
            switch (alignment?.Trim().ToLowerInvariant()) {
                case null:
                case "":
                case "general":
                case "left":
                    return global::OfficeIMO.OfficeAlignment.Left;
                case "right":
                    return global::OfficeIMO.OfficeAlignment.Right;
                case "center":
                    return global::OfficeIMO.OfficeAlignment.Center;
                default:
                    // Fill, justified and distributed text never spills. Text centred across cells has its own rule.
                    return null;
            }
        }

        /// <summary>
        /// Numbers never spill. Excel rounds a General number to the column width and
        /// fills any other number or date that does not fit with "#".
        /// </summary>
        private static string? FitNumericText(object value, ExcelCellStyleInfo? style, string formatted, double available,
            ExcelCellTextMeasurer measurer, bool mustFit, CultureInfo? culture) {
            string? formatCode = style?.NumberFormatCode;
            bool general = string.IsNullOrWhiteSpace(formatCode) || string.Equals(formatCode, "General", StringComparison.OrdinalIgnoreCase);
            if (general && value is not DateTime && TryGetDouble(value, out double number)) {
                for (int characters = Math.Min(11, formatted.Length - 1); characters >= 1; characters--) {
                    string? candidate = FormatGeneralNumber(number, characters, culture);
                    if (candidate != null && measurer.Measure(candidate, style) <= available) return candidate;
                }
            }

            double hashWidth = Math.Max(0.1D, measurer.Measure("#", style));
            int count = (int)Math.Floor(available / hashWidth);
            if (!mustFit) return new string('#', Math.Max(1, count));
            for (; count > 0; count--) {
                string hashes = new string('#', count);
                if (measurer.Measure(hashes, style) <= available) return hashes;
            }
            // Keep the original display so layout can report clipping if even one hash cannot fit.
            return null;
        }

        /// <summary>
        /// Excel's General display of a number within a character budget, or null. The culture only replaces the
        /// separator and signs, so every culture shows the same digits.
        /// </summary>
        private static string? FormatGeneralNumber(double value, int maximumCharacters, CultureInfo? culture) {
            string? text = FormatGeneralNumber(value, maximumCharacters);
            return text == null || culture == null ? text
                : OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.LocalizeGeneralText(text, culture);
        }

        private static string? FormatGeneralNumber(double value, int maximumCharacters) {
            if (double.IsNaN(value) || double.IsInfinity(value)) return null;
            if (value == 0D) return "0";
            double magnitude = Math.Abs(value);
            int sign = value < 0D ? 1 : 0;
            if (magnitude < 1E11 && magnitude >= 1E-9) {
                int integerDigits = magnitude >= 1D ? (int)Math.Floor(Math.Log10(magnitude)) + 1 : 1;
                int decimals = maximumCharacters - sign - integerDigits - 1;
                double rounded = OfficeRounding.Round(value, Math.Max(0, decimals), MidpointRounding.AwayFromZero);
                // Excel writes a small number with an exponent when it would lose digits otherwise.
                bool losesSmallDigits = magnitude < 1E-4 && Math.Abs(rounded - value) >= 5E-13;
                if (!losesSmallDigits && (decimals >= 0 || maximumCharacters - sign >= integerDigits)) {
                    string text = rounded
                        .ToString("0." + new string('#', Math.Max(0, decimals)), CultureInfo.InvariantCulture);
                    if (text.Length <= maximumCharacters && text != "0" && text != "-0") return text;
                }
            }

            for (int digits = Math.Min(5, maximumCharacters); digits >= 0; digits--) {
                string format = digits == 0 ? "0E+00" : "0." + new string('#', digits) + "E+00";
                string scientific = value.ToString(format, CultureInfo.InvariantCulture);
                if (scientific.Length <= maximumCharacters) return scientific;
            }

            return null;
        }

        /// <summary>Paints spilled cell text over the cell grid, clipped to the empty neighbours it reaches.</summary>
        private static void AddWorksheetSceneTextOverflows(
            PdfCore.PdfPageCanvas canvas,
            WorksheetPdfExportPlan plan,
            SheetExportData data,
            WorksheetSceneTextPlan textPlan,
            PdfCore.PdfTableStyle sceneStyle,
            IReadOnlyList<double> rowHeights,
            ExcelPdfExportOptions options,
            IReadOnlyDictionary<string, string> sheetDestinations,
            IReadOnlyDictionary<string, string> cellDestinations,
            PdfCore.PdfStandardFont defaultFontFamily,
            double tableX,
            double tableY,
            double scale,
            ExcelDateSystem dateSystem) {
            if (textPlan.Overflows.Count == 0) return;
            var rowTop = new double[rowHeights.Count + 1];
            for (int row = 0; row < rowHeights.Count; row++) rowTop[row + 1] = rowTop[row] + rowHeights[row];
            foreach (WorksheetTextOverflow overflow in textPlan.Overflows) {
                if (overflow.Row >= rowHeights.Count || rowHeights[overflow.Row] <= 0D) continue;
                object? value = data.Values[overflow.Row, overflow.Column];
                ExcelCellStyleInfo? cellStyle = GetCellStyle(data.Styles, overflow.Row, overflow.Column);
                ExcelTableCellVisual? tableVisual = GetStructuredTableCellVisual(data.StructuredTables, data.CellReferences, overflow.Row, overflow.Column);
                ExcelHyperlinkInfo? hyperlink = GetHyperlink(data.Hyperlinks, overflow.Row, overflow.Column);
                string text = FormatCellValue(value, cellStyle, options.EmptyCellText, dateSystem, options.Culture);
                PdfCore.PdfTableCell cell = CreatePdfCell(text, cellStyle, tableVisual, hyperlink, span: null, sheetDestinations, cellDestinations,
                    plan.SheetName, cellDestinationName: null, cellImages: null, defaultFontFamily, scale, preserveWorksheetNoWrap: true, formatColor: null,
                    parts: data.RichText == null ? null : GetCellTextParts(data.RichText, data.CellReferences?[overflow.Row, overflow.Column], text, cellStyle));
                global::OfficeIMO.OfficeTextVerticalAlignment verticalAlignment =
                    sceneStyle.CellVerticalAlignments != null && sceneStyle.CellVerticalAlignments.TryGetValue((overflow.Row, overflow.Column), out global::OfficeIMO.OfficeTextVerticalAlignment authored)
                        ? authored
                        : global::OfficeIMO.OfficeTextVerticalAlignment.Bottom;
                double width = overflow.Width * scale;
                double height = rowHeights[overflow.Row] * scale;
                PdfCore.PdfTableStyle style = CreateCellTextStyle(plan, data, sceneStyle, overflow.Row, overflow.Column, width, height, overflow.Alignment, verticalAlignment, scale);
                if (sceneStyle.CellPaddings != null && sceneStyle.CellPaddings.TryGetValue((overflow.Row, overflow.Column), out PdfCore.PdfCellPadding? padding)) {
                    style.CellPaddings = new Dictionary<(int Row, int Column), PdfCore.PdfCellPadding> { [(0, 0)] = padding };
                }

                if (sceneStyle.CellLinePlacements != null && sceneStyle.CellLinePlacements.TryGetValue((overflow.Row, overflow.Column), out PdfCore.PdfCellLinePlacement placement))
                    style.CellLinePlacements = new Dictionary<(int Row, int Column), PdfCore.PdfCellLinePlacement> { [(0, 0)] = placement };

                canvas.Table(new[] { new[] { cell } }, OfficeLength.Points(tableX + overflow.X * scale), OfficeLength.Points(tableY + rowTop[overflow.Row] * scale), OfficeLength.Points(width), OfficeLength.Points(height), style);
            }
        }

        /// <summary>The style of the one-cell table that paints the text of a cell over the grid.</summary>
        private static PdfCore.PdfTableStyle CreateCellTextStyle(WorksheetPdfExportPlan plan, SheetExportData data, PdfCore.PdfTableStyle sceneStyle,
            int row, int column, double width, double height, OfficeAlignment alignment, OfficeTextVerticalAlignment verticalAlignment, double scale) {
            var style = new PdfCore.PdfTableStyle {
                BorderColor = null,
                HeaderFill = null,
                FooterFill = null,
                BandedRowFill = null,
                HeaderRowCount = 0,
                HeaderBold = false,
                RightAlignNumeric = false,
                TextColor = sceneStyle.TextColor,
                FontSize = sceneStyle.FontSize,
                HeaderFontSize = sceneStyle.FontSize,
                FooterFontSize = sceneStyle.FontSize,
                MinimumShrinkFontSize = sceneStyle.MinimumShrinkFontSize,
                LineHeight = 1D,
                CentersCompleteLineBoxes = true,
                CellPaddingLeft = OfficeLength.Points(WorksheetCellPaddingX * scale),
                CellPaddingRight = OfficeLength.Points(WorksheetCellPaddingX * scale),
                CellPaddingTop = OfficeLength.Points(0D),
                CellPaddingBottom = OfficeLength.Points(0D),
                ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(width) },
                FixedRowHeights = new List<OfficeLength?> { OfficeLength.Points(height) },
                Alignments = new List<OfficeAlignment> { alignment },
                VerticalAlignments = new List<OfficeTextVerticalAlignment> { verticalAlignment },
                MinRowHeight = OfficeLength.Points(0D),
                PreserveWidth = true,
                SpacingBefore = OfficeLength.Points(0D),
                SpacingAfter = OfficeLength.Points(0D),
                AltText = "Worksheet " + plan.SheetName + " cell text"
            };
            // The text box is a one-cell table; its findings belong to the source cell.
            Func<int, int, PdfCore.PdfTableCellDiagnosticAddress?>? sourceCell = CreateWorksheetCellAddress(plan.SheetName, data.CellReferences, data.MergedCells);
            if (sourceCell != null) style.DiagnosticCellAddress = (_, _) => sourceCell(row, column);
            return style;
        }
    }
}
