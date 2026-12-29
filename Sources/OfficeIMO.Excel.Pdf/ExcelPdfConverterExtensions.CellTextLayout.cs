using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>
        /// Horizontal cell padding of the worksheet canvas, in unscaled points: three
        /// pixels, so text and numbers keep clear of the gridlines as they do in Excel.
        /// </summary>
        private const double WorksheetCellPaddingX = 2.25D;

        /// <summary>
        /// Measures cell text with the font programs that the PDF writer paints with, so
        /// row heights, overflow and "####" decisions agree with the rendered glyphs.
        /// </summary>
        private sealed class WorksheetTextMeasurer {
            private readonly Func<string?, double, string?, OfficeFontStyle, double> _measure;
            private readonly string? _defaultFamily;
            // Columns repeat the same short labels, and planning a sheet measures every one of them.
            private const int MaxCachedWidths = 16384;
            private const int MaxCachedTextLength = 64;
            private readonly Dictionary<(string Text, double Size, string? Family, OfficeFontStyle Style), double> _widths = new();

            public WorksheetTextMeasurer(Func<string?, double, string?, OfficeFontStyle, double> measure, string? defaultFamily, double defaultFontSize, double defaultRowHeight, double workbookFontSize) {
                _measure = measure;
                _defaultFamily = string.IsNullOrWhiteSpace(defaultFamily) ? null : defaultFamily;
                DefaultFontSize = defaultFontSize > 0D ? defaultFontSize : 11D;
                DefaultRowHeight = defaultRowHeight > 0D ? defaultRowHeight : 15D;
                WorkbookFontSize = workbookFontSize > 0D ? workbookFontSize : 11D;
            }

            /// <summary>Font size used for cells without an authored size.</summary>
            public double DefaultFontSize { get; }

            /// <summary>Worksheet default row height in points.</summary>
            public double DefaultRowHeight { get; }

            /// <summary>Size of the workbook's Normal style font, which the default row height belongs to.</summary>
            public double WorkbookFontSize { get; }

            /// <summary>Measures text as the PDF paints it.</summary>
            public Func<string?, double, string?, OfficeFontStyle, double> MeasureText => _measure;

            public double GetFontSize(ExcelCellStyleInfo? style) =>
                style?.FontSize is OfficeLength size && size > OfficeLength.Zero ? size.ToPoints() : DefaultFontSize;

            /// <summary>Excel's single-line row height for a font size, scaled from the default row.</summary>
            public double GetLineHeight(double fontSize) => DefaultRowHeight * fontSize / WorkbookFontSize;

            public double Measure(string text, ExcelCellStyleInfo? style) {
                if (string.IsNullOrEmpty(text)) return 0D;
                double size = PdfCore.PdfWriter.EffectiveRichFontSize(GetFontSize(style), MapExcelPdfBaseline(style?.Baseline));
                string? family = string.IsNullOrWhiteSpace(style?.FontFamily) ? _defaultFamily : style!.FontFamily;
                OfficeFontStyle fontStyle = (style?.Bold == true ? OfficeFontStyle.Bold : OfficeFontStyle.Regular)
                    | (style?.Italic == true ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
                var key = (text, size, family, fontStyle);
                if (_widths.TryGetValue(key, out double known)) return known;
                double width = _measure(text, size, family, fontStyle);
                if (double.IsNaN(width) || double.IsInfinity(width) || width < 0D) width = text.Length * size * 0.6D;
                if (text.Length <= MaxCachedTextLength && _widths.Count < MaxCachedWidths) _widths[key] = width;
                return width;
            }

            public double Measure(IReadOnlyList<CellTextPart> parts) {
                double width = 0D;
                foreach (CellTextPart part in parts) width += Measure(part.Text, part.Style);
                return width;
            }

            /// <summary>The position in the whole text at which each part starts.</summary>
            private static int[] GetPartStarts(IReadOnlyList<CellTextPart> parts) {
                var starts = new int[parts.Count];
                for (int index = 1; index < starts.Length; index++) starts[index] = starts[index - 1] + parts[index - 1].Text.Length;
                return starts;
            }

            /// <summary>The part that holds a position, so that a cell of many small parts isn't read from its start each time.</summary>
            private static int FindPart(int[] starts, int position) {
                int index = Array.BinarySearch(starts, position);
                return index >= 0 ? index : Math.Max(0, ~index - 1);
            }

            private double Measure(IReadOnlyList<CellTextPart> parts, int[] starts, int start, int end) {
                double width = 0D;
                for (int index = FindPart(starts, start); index < starts.Length && starts[index] < end; index++) {
                    CellTextPart part = parts[index];
                    int from = Math.Max(start, starts[index]), to = Math.Min(end, starts[index] + part.Text.Length);
                    if (to > from) {
                        // Word wrapping measures the space between every two words.
                        string text = to - from == 1 && part.Text[from - starts[index]] == ' ' ? " " : part.Text.Substring(from - starts[index], to - from);
                        width += Measure(text, part.Style);
                    }
                }
                return width;
            }

            /// <summary>The line height for text in one format.</summary>
            public double GetLineHeight(ExcelCellStyleInfo? style) => Math.Max(GetLineHeight(GetFontSize(style)), DefaultFontSize);

            /// <summary>The line height for the largest font in the text.</summary>
            public double GetLineHeight(IReadOnlyList<CellTextPart> parts) => GetLineHeight(parts, GetPartStarts(parts), 0, int.MaxValue);

            private double GetLineHeight(IReadOnlyList<CellTextPart> parts, int[] starts, int start, int end) {
                double size = 0D;
                // An empty line has the font of the text it is in.
                long last = Math.Max(end, start + 1L);
                for (int index = FindPart(starts, start); index < starts.Length && starts[index] < last; index++)
                    if (starts[index] + parts[index].Text.Length > start) size = Math.Max(size, GetFontSize(parts[index].Style));
                if (size == 0D) size = parts.Count == 0 ? DefaultFontSize : GetFontSize(parts[parts.Count - 1].Style);
                // The table the text is painted with keeps every line at least as high as its own font.
                return Math.Max(GetLineHeight(size), DefaultFontSize);
            }

            /// <summary>The width of the widest line and the height of all lines, which break only where the text does.</summary>
            public (double Width, double Height) MeasureLines(IReadOnlyList<CellTextPart> source) {
                CellTextPart[] parts = NormalizeLineBreaks(source);
                int[] starts = GetPartStarts(parts);
                double width = 0D;
                int start = 0;
                foreach (string line in string.Concat(parts.Select(part => part.Text)).Split('\n')) {
                    width = Math.Max(width, Measure(parts, starts, start, start + line.Length));
                    start += line.Length + 1;
                }
                return (width, GetWrappedHeight(parts, double.MaxValue));
            }

            private static CellTextPart[] NormalizeLineBreaks(IReadOnlyList<CellTextPart> source) =>
                source.Select(part => new CellTextPart(part.Text.Replace("\r\n", "\n").Replace('\r', '\n'), part.Style)).ToArray();

            /// <summary>Where a line of a long word ends: after as many characters as fit, and at least one.</summary>
            private int GetBrokenLineEnd(IReadOnlyList<CellTextPart> parts, int[] starts, string text, int start, int wordEnd, double width, out double used) {
                used = 0D;
                int end = start;
                while (end < wordEnd) {
                    int next = end + (char.IsHighSurrogate(text[end]) && end + 1 < wordEnd ? 2 : 1);
                    double character = Measure(parts, starts, end, next);
                    if (used + character > width && end > start) break;
                    used += character;
                    end = next;
                }
                return end;
            }

            /// <summary>The height of the lines Excel's word wrap produces for a width in points.</summary>
            public double GetWrappedHeight(IReadOnlyList<CellTextPart> source, double width) {
                CellTextPart[] parts = NormalizeLineBreaks(source);
                int[] starts = GetPartStarts(parts);
                string text = parts.Length == 1 ? parts[0].Text : string.Concat(parts.Select(part => part.Text));
                double height = 0D;
                int paragraph = 0;
                while (true) {
                    int paragraphEnd = text.IndexOf('\n', paragraph);
                    if (paragraphEnd < 0) paragraphEnd = text.Length;
                    int lineStart = paragraph;
                    int word = paragraph;
                    double lineWidth = 0D;
                    while (true) {
                        int wordEnd = text.IndexOf(' ', word, paragraphEnd - word);
                        if (wordEnd < 0) wordEnd = paragraphEnd;
                        double wordWidth = Measure(parts, starts, word, wordEnd);
                        if (word == lineStart) {
                            lineWidth = wordWidth;
                        } else {
                            double space = Measure(parts, starts, word - 1, word);
                            if (lineWidth + space + wordWidth <= width) {
                                lineWidth += space + wordWidth;
                            } else {
                                height += GetLineHeight(parts, starts, lineStart, word - 1);
                                lineStart = word;
                                lineWidth = wordWidth;
                            }
                        }

                        // A word longer than the cell starts its own line and breaks between characters.
                        if (lineWidth > width && width > 0D && lineStart >= word) {
                            int lineEnd;
                            while ((lineEnd = GetBrokenLineEnd(parts, starts, text, lineStart, wordEnd, width, out lineWidth)) < wordEnd) {
                                height += GetLineHeight(parts, starts, lineStart, lineEnd);
                                lineStart = lineEnd;
                            }
                        }

                        if (wordEnd == paragraphEnd) break;
                        word = wordEnd + 1;
                    }

                    height += GetLineHeight(parts, starts, lineStart, paragraphEnd);
                    if (paragraphEnd == text.Length) return height;
                    paragraph = paragraphEnd + 1;
                }
            }
        }

        /// <summary>
        /// Prepares worksheet text layout after fonts are registered: a shared measurer
        /// and Excel's automatic heights for rows that store no explicit height.
        /// </summary>
        private static void ApplyWorksheetTextLayout(
            ExcelDocument document,
            PdfCore.PdfCreateOptions pdfOptions,
            ExcelPdfExportOptions options,
            IReadOnlyList<WorksheetPdfExportPlan> plans) {
            if (options.WorksheetLayout != ExcelPdfWorksheetLayoutMode.WorksheetCanvas) return;
            OfficeFontInfo? defaultFont = document.GetWorkbookDefaultFontInfo();
            // Sheets share the parsed fonts, which are large and stay in memory until the last sheet is drawn.
            var createMeasure = PdfCore.PdfWriter.CreateDrawingTextMeasureFactory(pdfOptions);
            foreach (WorksheetPdfExportPlan plan in plans) {
                var measurer = new WorksheetTextMeasurer(
                    createMeasure(),
                    defaultFont?.FamilyName,
                    GetDefaultTableFontSize(options),
                    plan.Geometry.DefaultRowHeight,
                    defaultFont?.Size ?? 11D);
                plan.TextMeasurer = measurer;
                if (options.Uses(ExcelPdfWorksheetFeatures.RowHeights) && options.Uses(ExcelPdfWorksheetFeatures.CellStyles)) {
                    plan.Geometry.AutoRowHeights = CalculateAutomaticRowHeights(plan, measurer, options, document.DateSystem);
                }
            }
        }

        private static Dictionary<int, double>? CalculateAutomaticRowHeights(WorksheetPdfExportPlan plan, WorksheetTextMeasurer measurer, ExcelPdfExportOptions options,
            ExcelDateSystem dateSystem) {
            SheetExportData data = plan.ExportData;
            string?[,]? references = data.CellReferences;
            ExcelCellStyleInfo?[,]? styles = data.Styles;
            if (references == null || styles == null) return null;
            int rows = Math.Min(plan.ExportedRows, data.Values.GetLength(0));
            int columns = data.Values.GetLength(1);
            Dictionary<int, double>? heights = null;
            var columnWidths = new double[columns];
            for (int column = 0; column < columns; column++) columnWidths[column] = GetExportedColumnWidthPoints(plan, column);
            for (int row = 0; row < rows; row++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                int sourceRow = GetOriginalRowNumber(references, row);
                if (sourceRow <= 0 || HasStoredRowHeight(plan.Geometry, sourceRow)) continue;
                double height = 0D;
                for (int column = 0; column < columns; column++) {
                    ExcelCellStyleInfo? style = styles[row, column];
                    if (style == null) continue;
                    // Like Excel, a merge across rows never sizes a row, and merged text is
                    // not wrapped for sizing; its font still sets the line height.
                    MergeRegion? region = data.MergedCells?.GetRegion(row, column);
                    if (region != null && region.Span.RowSpan > 1) continue;
                    if (region != null && (region.Row != row || region.Column != column)) continue;

                    // The height of text that neither wraps nor turns depends only on its font.
                    if (style.WrapText != true && style.TextRotation is null or 0 && !HasRichText(data, row, column)) {
                        double plainHeight = measurer.GetLineHeight(style);
                        if (GetWorksheetCellInsets(options, plan.SheetName, references[row, column]) is { } plainInsets) plainHeight += plainInsets.Top + plainInsets.Bottom;
                        height = Math.Max(height, plainHeight);
                        continue;
                    }

                    string text = data.Values[row, column] is { } value
                        ? FormatCellValue(value, style, string.Empty, dateSystem, options.Culture) : string.Empty;
                    IReadOnlyList<CellTextPart> parts = GetAllCellTextParts(data, row, column, text, style);
                    var insets = GetWorksheetCellInsets(options, plan.SheetName, references[row, column]);
                    if (style.TextRotation is int rotation && rotation != 0) {
                        if (text.Length > 0) height = Math.Max(height, Math.Min(409D, GetRotatedTextHeight(parts, style, measurer, insets)));
                        continue;
                    }

                    double cellHeight = measurer.GetLineHeight(parts);
                    if (style.WrapText && region == null && text.Length > 0) {
                        double horizontalInsets = insets is { } padding ? padding.Left + padding.Right : 2D * WorksheetCellPaddingX;
                        double width = Math.Max(1D, columnWidths[column] - horizontalInsets);
                        cellHeight = measurer.GetWrappedHeight(parts, width);
                    }
                    if (insets is { } verticalInsets) cellHeight += verticalInsets.Top + verticalInsets.Bottom;

                    height = Math.Max(height, cellHeight);
                }

                if (height > plan.Geometry.DefaultRowHeight + 0.01D) {
                    // Excel stores row heights on the 0.75 pt (one pixel) grid.
                    heights ??= new Dictionary<int, double>();
                    heights[sourceRow] = Math.Ceiling(height / 0.75D) * 0.75D;
                }
            }

            return heights;
        }

        private static bool HasStoredRowHeight(WorksheetGeometryData geometry, int sourceRow) =>
            geometry.RowsByIndex.TryGetValue(sourceRow, out ExcelRowInfo? definition) && definition.StoredHeight is double height && height > 0D;
    }
}
