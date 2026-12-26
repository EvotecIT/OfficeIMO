using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private const int StackedTextRotation = 255;

        /// <summary>The stored rotation of a cell's text, or null for text that reads across.</summary>
        private static int? GetTextRotation(ExcelCellStyleInfo? style) =>
            style?.TextRotation is int rotation && (rotation is > 0 and <= 180 || rotation == StackedTextRotation) ? rotation : null;

        /// <summary>Degrees counterclockwise. Excel stores 1 to 90 for text that rises and 91 to 180 for text that falls.</summary>
        private static double GetRotationDegrees(int rotation) => rotation <= 90 ? rotation : 90D - rotation;

        /// <summary>The row height that shows rotated or stacked text whole.</summary>
        private static double GetRotatedTextHeight(IReadOnlyList<CellTextPart> parts, ExcelCellStyleInfo style, WorksheetTextMeasurer measurer,
            (double Left, double Top, double Right, double Bottom)? insets) {
            double vertical = insets is { } padding ? padding.Top + padding.Bottom : 0D;
            if (GetTextRotation(style) is not int rotation) return measurer.GetLineHeight(parts) + vertical;
            if (rotation == StackedTextRotation) return measurer.GetWrappedHeight(StackCellText(parts), double.MaxValue) + vertical;
            double angle = Math.Abs(GetRotationDegrees(rotation)) * Math.PI / 180D;
            (double width, double height) = measurer.MeasureLines(parts);
            // Upright text that has its own insets keeps those instead of the usual space at each end of the line.
            double ends = insets != null && rotation is 90 or 180 ? 0D : 2D * WorksheetCellPaddingX;
            return (width + ends) * Math.Sin(angle) + height * Math.Cos(angle) + vertical;
        }

        // General alignment puts text at the left and numbers at the right, and stacked text in the middle.
        private static OfficeAlignment GetRotatedAlignment(ExcelCellStyleInfo style, object? value, bool stacked) =>
            style.HorizontalAlignmentToken?.Trim().ToLowerInvariant() switch {
                "left" => OfficeAlignment.Left,
                "right" => OfficeAlignment.Right,
                null or "" or "general" => stacked ? OfficeAlignment.Center : value is string ? OfficeAlignment.Left : OfficeAlignment.Right,
                _ => OfficeAlignment.Center
            };

        private static (double Width, double Height) MeasureSlantedText(IReadOnlyList<CellTextPart> parts, WorksheetTextMeasurer measurer) {
            (double width, double height) = measurer.MeasureLines(parts);
            return (width + 2D * WorksheetCellPaddingX + 1D, height);
        }

        /// <summary>Where slanted text ends at the right, or the right edge of its cell when it ends inside it.</summary>
        private static double GetSlantedTextRight(IReadOnlyList<CellTextPart> parts, object? value, ExcelCellStyleInfo style,
            WorksheetTextMeasurer measurer, double left, double right) {
            int rotation = GetTextRotation(style)!.Value;
            if (rotation is 90 or 180 or StackedTextRotation) return right;
            double angle = Math.Abs(GetRotationDegrees(rotation)) * Math.PI / 180D;
            (double width, double height) = MeasureSlantedText(parts, measurer);
            double bounds = width * Math.Cos(angle) + height * Math.Sin(angle);
            return GetRotatedAlignment(style, value, stacked: false) switch {
                OfficeAlignment.Left => Math.Max(right, left + bounds),
                OfficeAlignment.Right => right,
                _ => Math.Max(right, (left + right + bounds) / 2D)
            };
        }

        /// <summary>
        /// Paints rotated and stacked cell text over the cell grid. Slanted text runs on over the neighbours as in Excel,
        /// and stays within its row.
        /// </summary>
        private static void AddWorksheetSceneRotatedTexts(
            PdfCore.PdfPageCanvas canvas,
            WorksheetPdfExportPlan plan,
            SheetExportData data,
            WorksheetSceneTextPlan textPlan,
            PdfCore.PdfTableStyle sceneStyle,
            IReadOnlyList<double> columnWidths,
            IReadOnlyList<double> rowHeights,
            ExcelPdfExportOptions options,
            IReadOnlyDictionary<string, string> sheetDestinations,
            IReadOnlyDictionary<string, string> cellDestinations,
            PdfCore.PdfStandardFont defaultFontFamily,
            double tableX,
            double tableY,
            double scale,
            ExcelDateSystem dateSystem) {
            if (textPlan.RotatedTexts.Count == 0 || plan.TextMeasurer is not { } measurer) return;
            foreach ((int row, int column) in textPlan.RotatedTexts) {
                ExcelCellStyleInfo cellStyle = GetCellStyle(data.Styles, row, column)!;
                int rotation = GetTextRotation(cellStyle)!.Value;
                MergeSpan? span = data.MergedCells?.GetSpan(row, column);
                double cellX = columnWidths.Take(column).Sum();
                double cellY = rowHeights.Take(row).Sum();
                double cellWidth = columnWidths.Skip(column).Take(span?.ColumnSpan ?? 1).Sum();
                double cellHeight = rowHeights.Skip(row).Take(span?.RowSpan ?? 1).Sum();
                object? value = data.Values[row, column];
                string text = FormatCellValue(value, cellStyle, options.EmptyCellText, dateSystem, options.Culture);
                double clipLeft = cellX, clipTop = cellY, clipRight = cellX + cellWidth, clipBottom = cellY + cellHeight;
                bool showsLeft = true, showsRight = true;
                if (span?.Viewport is { } viewport) {
                    // A merge that continues on another page is laid out whole, and each page shows its own part.
                    cellX -= viewport.OffsetX.ToPoints();
                    cellY -= viewport.OffsetY.ToPoints();
                    cellWidth = viewport.ContentWidth.ToPoints();
                    cellHeight = viewport.ContentHeight.ToPoints();
                    showsLeft = viewport.OffsetX <= OfficeLength.Zero;
                    showsRight = viewport.OffsetX + viewport.Width >= viewport.ContentWidth;
                }
                if (cellWidth <= 0D || cellHeight <= 0D || text.Length == 0) continue;

                IReadOnlyList<CellTextPart> parts = GetAllCellTextParts(data, row, column, text, cellStyle);
                bool stacked = rotation == StackedTextRotation;
                if (stacked) parts = StackCellText(parts);
                double degrees = stacked ? 0D : GetRotationDegrees(rotation);
                OfficeAlignment horizontal = GetRotatedAlignment(cellStyle, value, stacked);
                OfficeTextVerticalAlignment vertical = cellStyle.VerticalAlignmentToken?.Trim().ToLowerInvariant() switch {
                    "top" => OfficeTextVerticalAlignment.Top,
                    "center" or "justify" or "distributed" => OfficeTextVerticalAlignment.Center,
                    _ => OfficeTextVerticalAlignment.Bottom
                };

                PdfCore.PdfCellPadding? padding = null;
                sceneStyle.CellPaddings?.TryGetValue((row, column), out padding);
                double boxWidth = cellWidth, boxHeight = cellHeight;
                double centerX = cellX + cellWidth / 2D, centerY = cellY + cellHeight / 2D;
                if (Math.Abs(degrees) == 90D) {
                    // The text box is the cell on its side, so each alignment sets the other direction.
                    (boxWidth, boxHeight) = (cellHeight, cellWidth);
                    bool rises = degrees > 0D;
                    OfficeAlignment along = vertical switch {
                        OfficeTextVerticalAlignment.Bottom => rises ? OfficeAlignment.Left : OfficeAlignment.Right,
                        OfficeTextVerticalAlignment.Top => rises ? OfficeAlignment.Right : OfficeAlignment.Left,
                        _ => OfficeAlignment.Center
                    };
                    vertical = horizontal switch {
                        OfficeAlignment.Left => rises ? OfficeTextVerticalAlignment.Top : OfficeTextVerticalAlignment.Bottom,
                        OfficeAlignment.Right => rises ? OfficeTextVerticalAlignment.Bottom : OfficeTextVerticalAlignment.Top,
                        _ => OfficeTextVerticalAlignment.Center
                    };
                    horizontal = along;
                    if (padding != null) {
                        padding = rises
                            ? new PdfCore.PdfCellPadding { Left = padding.Bottom, Top = padding.Left, Right = padding.Top, Bottom = padding.Right }
                            : new PdfCore.PdfCellPadding { Left = padding.Top, Top = padding.Right, Right = padding.Bottom, Bottom = padding.Left };
                    }
                } else if (!stacked) {
                    double angle = degrees * Math.PI / 180D;
                    double cos = Math.Cos(angle), sin = Math.Abs(Math.Sin(angle));
                    (boxWidth, boxHeight) = MeasureSlantedText(parts, measurer);
                    double boundsWidth = boxWidth * cos + boxHeight * sin, boundsHeight = boxWidth * sin + boxHeight * cos;
                    centerX = horizontal switch {
                        OfficeAlignment.Left => cellX + (padding?.Left?.ToPoints() ?? 0D) / scale + boundsWidth / 2D,
                        OfficeAlignment.Right => cellX + cellWidth - (padding?.Right?.ToPoints() ?? 0D) / scale - boundsWidth / 2D,
                        _ => centerX + ((padding?.Left?.ToPoints() ?? 0D) - (padding?.Right?.ToPoints() ?? 0D)) / (2D * scale)
                    };
                    centerY = vertical switch {
                        OfficeTextVerticalAlignment.Top => cellY + (padding?.Top?.ToPoints() ?? 0D) / scale + boundsHeight / 2D,
                        OfficeTextVerticalAlignment.Bottom => cellY + cellHeight - (padding?.Bottom?.ToPoints() ?? 0D) / scale - boundsHeight / 2D,
                        _ => centerY + ((padding?.Top?.ToPoints() ?? 0D) - (padding?.Bottom?.ToPoints() ?? 0D)) / (2D * scale)
                    };
                    if (showsLeft) clipLeft = Math.Min(clipLeft, centerX - boundsWidth / 2D);
                    if (showsRight) clipRight = Math.Max(clipRight, centerX + boundsWidth / 2D);
                    vertical = OfficeTextVerticalAlignment.Center;
                    padding = null;
                }

                PdfCore.PdfTableCell cell = CreatePdfCell(text, cellStyle,
                    GetStructuredTableCellVisual(data.StructuredTables, data.CellReferences, row, column), GetHyperlink(data.Hyperlinks, row, column),
                    span: null, sheetDestinations, cellDestinations, plan.SheetName, cellDestinationName: null, cellImages: null, defaultFontFamily,
                    scale, preserveWorksheetNoWrap: true, GetNumericFormatColor(value, cellStyle), parts);
                PdfCore.PdfTableStyle style = CreateCellTextStyle(plan, data, sceneStyle, row, column, boxWidth * scale, boxHeight * scale, horizontal, vertical, scale);
                if (padding != null) style.CellPaddings = new Dictionary<(int Row, int Column), PdfCore.PdfCellPadding> { [(0, 0)] = padding };
                double x = tableX + (centerX - boxWidth / 2D) * scale, y = tableY + (centerY - boxHeight / 2D) * scale;
                canvas.Clip(OfficeLength.Points(tableX + clipLeft * scale), OfficeLength.Points(tableY + clipTop * scale),
                    OfficeLength.Points((clipRight - clipLeft) * scale), OfficeLength.Points((clipBottom - clipTop) * scale),
                    clipped => clipped.Table(new[] { new[] { cell } }, OfficeLength.Points(x), OfficeLength.Points(y),
                        OfficeLength.Points(boxWidth * scale), OfficeLength.Points(boxHeight * scale), style, degrees));
            }
        }
    }
}
