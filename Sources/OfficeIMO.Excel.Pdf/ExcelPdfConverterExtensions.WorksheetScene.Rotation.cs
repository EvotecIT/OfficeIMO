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
        private static double GetRotatedTextHeight(IReadOnlyList<CellTextPart> parts, ExcelCellStyleInfo style, WorksheetTextMeasurer measurer) {
            if (GetTextRotation(style) is not int rotation) return measurer.GetLineHeight(parts);
            if (rotation == StackedTextRotation) return measurer.GetWrappedHeight(StackCellText(parts), double.MaxValue);
            double angle = Math.Abs(GetRotationDegrees(rotation)) * Math.PI / 180D;
            return (measurer.Measure(parts) + 2D * WorksheetCellPaddingX) * Math.Sin(angle) + measurer.GetLineHeight(parts) * Math.Cos(angle);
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
                if (cellWidth <= 0D || cellHeight <= 0D || text.Length == 0) continue;

                IReadOnlyList<CellTextPart> parts = GetAllCellTextParts(data, row, column, text, cellStyle);
                bool stacked = rotation == StackedTextRotation;
                if (stacked) parts = StackCellText(parts);
                double degrees = stacked ? 0D : GetRotationDegrees(rotation);
                // General alignment puts text at the left and numbers at the right, and stacked text in the middle.
                OfficeAlignment horizontal = cellStyle.HorizontalAlignmentToken?.Trim().ToLowerInvariant() switch {
                    "left" => OfficeAlignment.Left,
                    "right" => OfficeAlignment.Right,
                    null or "" or "general" => stacked ? OfficeAlignment.Center : value is string ? OfficeAlignment.Left : OfficeAlignment.Right,
                    _ => OfficeAlignment.Center
                };
                OfficeTextVerticalAlignment vertical = cellStyle.VerticalAlignmentToken?.Trim().ToLowerInvariant() switch {
                    "top" => OfficeTextVerticalAlignment.Top,
                    "center" or "justify" or "distributed" => OfficeTextVerticalAlignment.Center,
                    _ => OfficeTextVerticalAlignment.Bottom
                };

                double boxWidth = cellWidth, boxHeight = cellHeight;
                double centerX = cellX + cellWidth / 2D, centerY = cellY + cellHeight / 2D;
                double clipLeft = cellX, clipRight = cellX + cellWidth;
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
                } else if (!stacked) {
                    double angle = degrees * Math.PI / 180D;
                    double cos = Math.Cos(angle), sin = Math.Abs(Math.Sin(angle));
                    boxWidth = measurer.Measure(parts) + 2D * WorksheetCellPaddingX + 1D;
                    boxHeight = measurer.GetLineHeight(parts);
                    double boundsWidth = boxWidth * cos + boxHeight * sin, boundsHeight = boxWidth * sin + boxHeight * cos;
                    centerX = horizontal switch {
                        OfficeAlignment.Left => cellX + boundsWidth / 2D,
                        OfficeAlignment.Right => cellX + cellWidth - boundsWidth / 2D,
                        _ => centerX
                    };
                    centerY = vertical switch {
                        OfficeTextVerticalAlignment.Top => cellY + boundsHeight / 2D,
                        OfficeTextVerticalAlignment.Bottom => cellY + cellHeight - boundsHeight / 2D,
                        _ => centerY
                    };
                    clipLeft = Math.Min(clipLeft, centerX - boundsWidth / 2D);
                    clipRight = Math.Max(clipRight, centerX + boundsWidth / 2D);
                    horizontal = OfficeAlignment.Center;
                    vertical = OfficeTextVerticalAlignment.Center;
                }

                PdfCore.PdfTableCell cell = CreatePdfCell(text, cellStyle,
                    GetStructuredTableCellVisual(data.StructuredTables, data.CellReferences, row, column), GetHyperlink(data.Hyperlinks, row, column),
                    span: null, sheetDestinations, cellDestinations, plan.SheetName, cellDestinationName: null, cellImages: null, defaultFontFamily,
                    scale, preserveWorksheetNoWrap: true, GetNumericFormatColor(value, cellStyle), parts);
                PdfCore.PdfTableStyle style = CreateCellTextStyle(plan, data, sceneStyle, row, column, boxWidth * scale, boxHeight * scale, horizontal, vertical, scale);
                double x = tableX + (centerX - boxWidth / 2D) * scale, y = tableY + (centerY - boxHeight / 2D) * scale;
                canvas.Clip(OfficeLength.Points(tableX + clipLeft * scale), OfficeLength.Points(tableY + cellY * scale),
                    OfficeLength.Points((clipRight - clipLeft) * scale), OfficeLength.Points(cellHeight * scale),
                    clipped => clipped.Table(new[] { new[] { cell } }, OfficeLength.Points(x), OfficeLength.Points(y),
                        OfficeLength.Points(boxWidth * scale), OfficeLength.Points(boxHeight * scale), style, degrees));
            }
        }
    }
}
