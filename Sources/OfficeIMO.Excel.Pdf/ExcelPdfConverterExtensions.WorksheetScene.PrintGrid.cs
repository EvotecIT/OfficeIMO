using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>A printed row or column: where it starts on the unscaled scene, its number on the sheet, and its place among the cells of the page or -1.</summary>
        private readonly struct PrintGridBand {
            internal PrintGridBand(double start, double size, int number, int cell) { Start = start; Size = size; Number = number; Cell = cell; }
            internal double Start { get; }
            internal double Size { get; }
            internal double End => Start + Size;
            internal int Number { get; }
            internal int Cell { get; }
        }

        /// <summary>The part of a page, in points from its top left corner, that shows cells.</summary>
        private readonly struct PrintGridWindow {
            internal PrintGridWindow(double left, double top, double right, double bottom) { Left = left; Top = top; Right = right; Bottom = bottom; }
            internal double Left { get; }
            internal double Top { get; }
            internal double Right { get; }
            internal double Bottom { get; }
        }

        /// <summary>
        /// The gridlines and the row and column headings of a printed sheet. The sizes are those of pages printed by Excel: lines
        /// keep their width at every scale, and headings shrink and grow with the sheet.
        /// </summary>
        private sealed class WorksheetPrintGrid {
            /// <summary>The width of the frame and of the lines between headings.</summary>
            private const double FrameWidth = 0.96D;
            private const double LineWidth = 0.14D;
            /// <summary>One dot of the printer, to which Excel rounds the digits of row headings.</summary>
            private const double Dot = 0.12D;
            private const int LastSheetRow = 1048576, LastSheetColumn = 16384;

            private readonly bool _gridLines, _headings;
            private readonly int _digits;
            private readonly double _digitWidth, _headingHeight;
            private readonly ExcelCellStyleInfo _headingStyle = new();
            private TableChunk? _chunk;
            private double _overflow;
            private List<PrintGridBand> _columns = new(), _rows = new();

            private WorksheetPrintGrid(ExcelDocument document, IReadOnlyList<WorksheetPdfExportPlan> plans, bool gridLines, bool headings) {
                _gridLines = gridLines;
                _headings = headings;
                OfficeFontInfo? font = document.GetWorkbookDefaultFontInfo();
                WorksheetGeometryData geometry = plans[0].Geometry;
                // Row headings are as wide on every page of a sheet, and have room for three digits at least.
                _digits = Math.Max(3, plans.Max(LastRow).ToString(CultureInfo.InvariantCulture).Length);
                double screenDigit = (ExcelDefaultCellSizes.GetDigitWidthPixels(font) ?? 7D) * 0.75D;
                _digitWidth = geometry.PrintScale is { } print ? screenDigit * print.Columns : geometry.MaximumDigitWidthPoints ?? geometry.KnownDigitWidthPoints ?? screenDigit;
                _headingHeight = ExcelDefaultCellSizes.GetRowHeightPoints(font) * (geometry.PrintScale?.Rows ?? 1D);
                if (font is { } known) {
                    _headingStyle.FontFamily = known.FamilyName;
                    _headingStyle.FontSize = OfficeLength.Points(known.Size);
                }
            }

            /// <summary>The last printed row, which a drawing can cover below the cells.</summary>
            private static int LastRow(WorksheetPdfExportPlan plan) {
                if (plan.Images.Count == 0 && plan.Charts.Count == 0 && plan.DrawingObjects.Count == 0) return plan.Geometry.LastRow;
                var sheet = new TableChunk(Enumerable.Range(0, plan.ExportedRows).ToArray(), plan.ExportData.HeaderRowCount, 0, plan.ExportData.Values.GetLength(1));
                List<double> heights = CreateWorksheetSceneRowHeights(plan, sheet);
                WorksheetSceneBounds objects = MeasureWorksheetObjects(plan, sheet, CreateWorksheetSceneColumnWidths(plan, sheet), heights);
                List<PrintGridBand> rows = CreateRows(plan, sheet, heights, objects);
                return Math.Max(plan.Geometry.LastRow, rows.Count > 0 ? rows[rows.Count - 1].Number : 0);
            }

            private static List<PrintGridBand> CreateRows(WorksheetPdfExportPlan plan, TableChunk chunk, IReadOnlyList<double> heights, WorksheetSceneBounds objects) =>
                CreateBands(heights, cell => plan.ExportData.CellReferences?.SourceRow(chunk.RowIndexes[cell]) ?? plan.Geometry.FirstRow + chunk.RowIndexes[cell],
                    objects.Top, objects.Bottom, plan.Geometry.FirstRow, LastSheetRow, number => GetWorksheetRowHeightPoints(plan.Geometry, number));

            /// <summary>The grid of a sheet, or null when the sheet prints neither gridlines nor headings.</summary>
            internal static WorksheetPrintGrid? Create(ExcelDocument document, IReadOnlyList<WorksheetPdfExportPlan> plans) {
                bool gridLines = plans[0].PrintOptions?.PrintGridLines == true, headings = plans[0].PrintOptions?.PrintHeadings == true;
                return gridLines || headings ? new WorksheetPrintGrid(document, plans, gridLines, headings) : null;
            }

            /// <summary>The room that the frame and the headings take at the start of each page.</summary>
            internal (double Width, double Height) Room(double scale) => _headings
                ? (FrameWidth / 2D + HeadingWidth(scale), FrameWidth / 2D + _headingHeight * scale)
                : (FrameWidth / 2D, FrameWidth / 2D);

            private double HeadingWidth(double scale) {
                double digit = Math.Max(1D, Math.Round(_digitWidth * scale / Dot));
                return (_digits * digit + 2D * Math.Ceiling(digit / 4D)) * Dot + FrameWidth;
            }

            /// <summary>The rows and columns of a page, with those that only a drawing or running text covers.</summary>
            private void Measure(WorksheetPdfExportPlan plan, TableChunk chunk, IReadOnlyList<double> columnWidths, IReadOnlyList<double> rowHeights,
                WorksheetSceneBounds objects, double overflowRight) {
                if (ReferenceEquals(_chunk, chunk) && _overflow == overflowRight) return;
                (_chunk, _overflow) = (chunk, overflowRight);
                double width = columnWidths.Sum(), sceneWidth = Math.Max(1D, width);
                bool mirrored = plan.RightToLeft;
                int cells = columnWidths.Count;
                _columns = CreateBands(columnWidths, cell => SourceColumn(plan, chunk.ColumnIndexes[cell]),
                    mirrored ? sceneWidth - Math.Max(sceneWidth, objects.Right) : objects.Left, Math.Max(mirrored ? sceneWidth - objects.Left : objects.Right, overflowRight),
                    plan.Geometry.FirstColumn, LastSheetColumn, number => GetWorksheetColumnWidthPoints(plan.Geometry, number));
                if (mirrored) {
                    _columns = _columns.Select(band => new PrintGridBand(sceneWidth - band.End, band.Size, band.Number, band.Cell < 0 ? -1 : cells - 1 - band.Cell)).Reverse().ToList();
                }
                _rows = CreateRows(plan, chunk, rowHeights, objects);
            }

            private static int SourceColumn(WorksheetPdfExportPlan plan, int column) =>
                plan.ExportData.CellReferences is { } references && plan.ExportedRows > 0 && references.RowCount > 0
                    ? references.SourceColumn(column) : plan.Geometry.FirstColumn + column;

            private static List<PrintGridBand> CreateBands(IReadOnlyList<double> sizes, Func<int, int> sourceNumber, double start, double end,
                int firstNumber, int lastNumber, Func<int, double> size) {
                var bands = new List<PrintGridBand>(sizes.Count);
                int before = sizes.Count > 0 ? sourceNumber(0) - 1 : firstNumber - 1;
                for (double position = 0D; position > start + 0.5D && before > 0; before--) {
                    double length = size(before);
                    position -= length;
                    if (length > 0D) bands.Add(new PrintGridBand(position, length, before, -1));
                }
                bands.Reverse();
                double next = 0D;
                for (int cell = 0; cell < sizes.Count; cell++) {
                    if (sizes[cell] > 0D) bands.Add(new PrintGridBand(next, sizes[cell], sourceNumber(cell), cell));
                    next += sizes[cell];
                }
                for (int after = sizes.Count > 0 ? sourceNumber(sizes.Count - 1) + 1 : firstNumber; next < end - 0.5D && after <= lastNumber; after++) {
                    double length = size(after);
                    if (length > 0D) bands.Add(new PrintGridBand(next, length, after, -1));
                    next += length;
                }
                return bands;
            }

            /// <summary>The rows or columns that show between two places of the scene.</summary>
            private static List<PrintGridBand> Shown(List<PrintGridBand> bands, double start, double end) {
                int low = 0, high = bands.Count;
                while (low < high) {
                    int middle = (low + high) / 2;
                    if (bands[middle].End <= start + 0.01D) low = middle + 1; else high = middle;
                }
                var shown = new List<PrintGridBand>();
                for (; low < bands.Count && bands[low].Start < end - 0.01D; low++) shown.Add(bands[low]);
                return shown;
            }

            /// <summary>Draws the gridlines, which the cells are painted over, and returns what draws the frame and the headings on top.</summary>
            internal Action<PdfCore.PdfPageCanvas>? Draw(PdfCore.PdfPageCanvas canvas, WorksheetPdfExportPlan plan, TableChunk chunk, IReadOnlyList<double> columnWidths,
                IReadOnlyList<double> rowHeights, WorksheetSceneBounds objects, SheetExportData? data, WorksheetSceneTextPlan? text, PrintGridWindow window,
                double tableX, double tableY, double scale, double worksheetScale, PdfCore.PdfStandardFont defaultFontFamily) {
                Measure(plan, chunk, columnWidths, rowHeights, objects, plan.RightToLeft ? 0D : text?.OverflowRight ?? 0D);
                List<PrintGridBand> columns = Shown(_columns, (window.Left - tableX) / scale, (window.Right - tableX) / scale);
                List<PrintGridBand> rows = Shown(_rows, (window.Top - tableY) / scale, (window.Bottom - tableY) / scale);
                if (columns.Count == 0 || rows.Count == 0) return null;
                double X(double position) => Math.Min(window.Right, Math.Max(window.Left, tableX + position * scale));
                double Y(double position) => Math.Min(window.Bottom, Math.Max(window.Top, tableY + position * scale));
                double left = X(columns[0].Start), right = X(columns[columns.Count - 1].End), top = Y(rows[0].Start), bottom = Y(rows[rows.Count - 1].End);
                if (_gridLines && columns.Count + rows.Count > 2) {
                    var covered = new PrintGridCover(data, text);
                    var lines = new List<(double X1, double Y1, double X2, double Y2)>();
                    for (int column = 1; column < columns.Count; column++) {
                        PrintGridBand before = columns[column - 1], after = columns[column];
                        double x = X(after.Start);
                        AddLines(rows, row => !covered.Between(row.Cell, before.Cell, row.Cell, after.Cell) && !covered.IsCrossed(row.Cell, after.Start),
                            (start, end) => lines.Add((x, Y(start), x, Y(end))));
                    }
                    for (int row = 1; row < rows.Count; row++) {
                        PrintGridBand before = rows[row - 1], after = rows[row];
                        double y = Y(after.Start);
                        AddLines(columns, column => !covered.Between(before.Cell, column.Cell, after.Cell, column.Cell),
                            (start, end) => lines.Add((X(start), y, X(end), y)));
                    }
                    if (lines.Count > 0) canvas.Artifact(target => { foreach (var line in lines) AddLine(target, line.X1, line.Y1, line.X2, line.Y2, LineWidth); });
                }
                return target => target.Artifact(frame => DrawFrame(frame, columns, rows, X, Y, left, top, right, bottom, plan.RightToLeft, scale, worksheetScale, defaultFontFamily));
            }

            /// <summary>Joins the pieces of a line that follow each other.</summary>
            private static void AddLines(List<PrintGridBand> bands, Func<PrintGridBand, bool> isVisible, Action<double, double> add) {
                double? start = null;
                double end = 0D;
                foreach (PrintGridBand band in bands) {
                    if (isVisible(band)) {
                        start ??= band.Start;
                        end = band.End;
                    } else if (start is double from) {
                        add(from, end);
                        start = null;
                    }
                }
                if (start is double last) add(last, end);
            }

            private void DrawFrame(PdfCore.PdfPageCanvas canvas, List<PrintGridBand> columns, List<PrintGridBand> rows, Func<double, double> x, Func<double, double> y,
                double left, double top, double right, double bottom, bool mirrored, double scale, double worksheetScale, PdfCore.PdfStandardFont defaultFontFamily) {
                double frameLeft = left, frameTop = top, frameRight = right;
                if (_headings) {
                    double width = HeadingWidth(worksheetScale), height = _headingHeight * worksheetScale;
                    frameTop = top - height;
                    if (mirrored) frameRight = right + width; else frameLeft = left - width;
                    double headingLeft = mirrored ? right : frameLeft;
                    double side = mirrored ? right : left;
                    AddLine(canvas, frameLeft, top, frameRight, top, FrameWidth);
                    AddLine(canvas, side, frameTop, side, bottom, FrameWidth);
                    foreach (PrintGridBand column in columns.Skip(1)) AddLine(canvas, x(column.Start), frameTop, x(column.Start), top, FrameWidth);
                    foreach (PrintGridBand row in rows.Skip(1)) AddLine(canvas, headingLeft, y(row.Start), headingLeft + width, y(row.Start), FrameWidth);
                    AddTexts(canvas, new[] { columns.Select(column => ExcelA1.ColumnIndexToLetters(column.Number)).ToArray() },
                        columns.Select(column => x(column.End) - x(column.Start)).ToArray(), new[] { height }, left, frameTop, scale, defaultFontFamily);
                    AddTexts(canvas, rows.Select(row => new[] { row.Number.ToString(CultureInfo.InvariantCulture) }).ToArray(),
                        new[] { width }, rows.Select(row => y(row.End) - y(row.Start)).ToArray(), headingLeft, top, scale, defaultFontFamily);
                }
                OfficeShape outline = OfficeShape.Rectangle(Math.Max(0.1D, frameRight - frameLeft), Math.Max(0.1D, bottom - frameTop));
                outline.FillColor = null;
                outline.StrokeColor = OfficeColor.Black;
                outline.StrokeWidth = FrameWidth;
                canvas.Shape(outline, OfficeLength.Points(frameLeft), OfficeLength.Points(frameTop));
            }

            private void AddTexts(PdfCore.PdfPageCanvas canvas, IReadOnlyList<string[]> texts, IReadOnlyList<double> widths, IReadOnlyList<double> heights,
                double x, double y, double scale, PdfCore.PdfStandardFont defaultFontFamily) {
                var style = new PdfCore.PdfTableStyle {
                    BorderColor = null, HeaderFill = null, FooterFill = null, BandedRowFill = null, HeaderRowCount = 0, HeaderBold = false, RightAlignNumeric = false,
                    LineHeight = 1D, ClipTextToCellBounds = true, MinRowHeight = OfficeLength.Zero, PreserveWidth = true,
                    CellPaddingLeft = OfficeLength.Zero, CellPaddingRight = OfficeLength.Zero, CellPaddingTop = OfficeLength.Zero, CellPaddingBottom = OfficeLength.Zero,
                    SpacingBefore = OfficeLength.Zero, SpacingAfter = OfficeLength.Zero,
                    ColumnWidths = widths.Select(width => (OfficeLength?)OfficeLength.Points(width)).ToList(),
                    FixedRowHeights = heights.Select(height => (OfficeLength?)OfficeLength.Points(height)).ToList(),
                    Alignments = Enumerable.Repeat(OfficeAlignment.Center, widths.Count).ToList(),
                    VerticalAlignments = Enumerable.Repeat(OfficeTextVerticalAlignment.Bottom, widths.Count).ToList()
                };
                canvas.Table(texts.Select(row => row.Select(text => new PdfCore.PdfTableCell(
                        new[] { CreatePdfRun(text, _headingStyle, null, defaultFontFamily, scale, null) }, paragraphs: null, noWrap: true)).ToArray()).ToArray(),
                    OfficeLength.Points(x), OfficeLength.Points(y), OfficeLength.Points(widths.Sum()), OfficeLength.Points(heights.Sum()), style);
            }

            private static void AddLine(PdfCore.PdfPageCanvas canvas, double x1, double y1, double x2, double y2, double width) {
                OfficeShape line = OfficeShape.Line(0D, 0D, x2 - x1, y2 - y1);
                line.StrokeColor = OfficeColor.Black;
                line.StrokeWidth = width;
                canvas.Shape(line, OfficeLength.Points(x1), OfficeLength.Points(y1));
            }
        }

        /// <summary>Where the cells of a page cover the gridlines: a fill hides all four sides, a merge and running text those inside.</summary>
        private sealed class PrintGridCover {
            private readonly SheetExportData? _data;
            private readonly Dictionary<int, List<(double Left, double Right)>> _texts = new();

            internal PrintGridCover(SheetExportData? data, WorksheetSceneTextPlan? text) {
                _data = data;
                foreach (WorksheetTextOverflow overflow in text?.Overflows ?? new List<WorksheetTextOverflow>()) {
                    if (!_texts.TryGetValue(overflow.Row, out List<(double, double)>? row)) _texts[overflow.Row] = row = new();
                    row.Add((overflow.X, overflow.X + overflow.Width));
                }
                // Joined where they overlap, so that the text at a place is found without looking at all of them.
                foreach (List<(double Left, double Right)> row in _texts.Values) {
                    row.Sort();
                    int kept = 0;
                    for (int index = 1; index < row.Count; index++) {
                        if (row[index].Left < row[kept].Right - 0.01D) row[kept] = (row[kept].Left, Math.Max(row[kept].Right, row[index].Right));
                        else row[++kept] = row[index];
                    }
                    row.RemoveRange(kept + 1, row.Count - kept - 1);
                }
            }

            /// <summary>Whether no line shows between two cells beside or below each other.</summary>
            internal bool Between(int row, int column, int nextRow, int nextColumn) {
                if (IsFilled(row, column) || IsFilled(nextRow, nextColumn)) return true;
                if (_data == null || row < 0 || column < 0 || nextRow < 0 || nextColumn < 0) return false;
                return _data.MergedCells?.GetRegion(row, column) is { } region && ReferenceEquals(region, _data.MergedCells.GetRegion(nextRow, nextColumn));
            }

            internal bool IsCrossed(int row, double x) {
                if (!_texts.TryGetValue(row, out List<(double Left, double Right)>? texts)) return false;
                int low = 0, high = texts.Count;
                while (low < high) {
                    int middle = (low + high) / 2;
                    if (texts[middle].Right - 0.01D <= x) low = middle + 1; else high = middle;
                }
                return low < texts.Count && x > texts[low].Left + 0.01D;
            }

            private bool IsFilled(int row, int column) {
                if (_data == null || row < 0 || column < 0) return false;
                if (_data.MergedCells?.GetRegion(row, column) is { } region) (row, column) = (region.Row, region.Column);
                return _data.ConditionalFills?.FillColors.ContainsKey((row, column)) == true
                    || _data.Styles?[row, column] is { } style && ExcelTableHeaderVisualStyleResolver.HasDirectFill(style)
                    || GetStructuredTableCellVisual(_data.StructuredTables, _data.CellReferences, row, column)?.Fill != null;
            }
        }
    }
}
