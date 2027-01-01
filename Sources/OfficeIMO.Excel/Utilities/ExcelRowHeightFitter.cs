using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    /// <summary>
    /// Finds the height Excel gives a row that stores none: its largest font, and the lines of wrapped, rotated or mixed
    /// text. Images and PDF output size rows, and place drawings over them, with this. Heights are found when asked for,
    /// once per row, and only text that can make its row taller is measured.
    /// </summary>
    internal sealed class ExcelRowHeightFitter {
        /// <summary>The space at the left and right of cell text, in points: three pixels.</summary>
        internal const double CellPadding = 2.25D;
        /// <summary>The tallest row Excel has, in points.</summary>
        internal const double MaximumRowHeight = 409D;
        // Merges of few rows are found by the block of rows they are in, and the few longer ones one by one.
        private const int MergeBlockRows = 64;

        private readonly ExcelSheet _sheet;
        private readonly ExcelCellTextMeasurer _measurer;
        private readonly double _defaultHeight;
        private readonly double _filledHeight;
        private readonly Func<int, double> _columnWidth;
        private readonly CultureInfo? _culture;
        private readonly Dictionary<int, double> _heights = new();
        private readonly Dictionary<uint, StyleSize> _styles = new();
        private readonly Dictionary<(int Index, int Font), IReadOnlyList<ExcelRichTextRun>> _runs = new();
        private readonly List<(int Column, StyleSize Style, bool MayHaveRuns)> _candidates = new();
        private readonly ExcelPartRef _workbook;
        private readonly OfficeXmlNode _stylesheet;
        private readonly bool _sharedStringsMayHaveRuns;
        private Dictionary<int, List<ExcelMergedRangeInfo>>? _shortMerges;
        private List<ExcelMergedRangeInfo>? _longMerges;

        /// <param name="sheet">The worksheet.</param>
        /// <param name="measurer">Measures text with the fonts of the output.</param>
        /// <param name="defaultHeight">The height in points of empty rows on the sheet.</param>
        /// <param name="columnWidth">The width of a column in points.</param>
        /// <param name="culture">The culture numbers and dates are shown in.</param>
        internal ExcelRowHeightFitter(ExcelSheet sheet, ExcelCellTextMeasurer measurer, double defaultHeight, Func<int, double> columnWidth, CultureInfo? culture) {
            _sheet = sheet;
            _measurer = measurer;
            _defaultHeight = defaultHeight;
            // Unless the default height of the sheet was chosen by hand, Excel sizes rows with cells by the workbook font and
            // leaves empty rows alone.
            _filledHeight = sheet.HasCustomDefaultRowHeight ? defaultHeight : measurer.WorkbookLineHeight;
            _columnWidth = columnWidth;
            _culture = culture;
            _workbook = ExcelPartRef.Workbook(sheet.Document);
            _stylesheet = ExcelDocument.ReadWorkbookStyles(_workbook);
            _sharedStringsMayHaveRuns = sheet.Document.SharedStringsMayHaveRuns();
        }

        /// <summary>The space inside cells that have their own, by row and column.</summary>
        internal Func<int, int, (double Left, double Top, double Right, double Bottom)?>? Insets { get; set; }
        /// <summary>The text of formulas that store no result, for output that calculates them, or null for other cells.</summary>
        internal Func<int, int, ExcelCellStyleInfo, string?>? CalculatedText { get; set; }
        /// <summary>The width that the indent of a cell takes from its text, in points.</summary>
        internal Func<ExcelCellStyleInfo, double>? IndentWidth { get; set; }
        /// <summary>The tallest height given to a row.</summary>
        internal double MaximumHeight { get; set; } = MaximumRowHeight;

        /// <summary>The height in points of a row that stores none, or zero when it has the default height.</summary>
        internal double GetHeight(int row) {
            if (!_heights.TryGetValue(row, out double height)) _heights.Add(row, height = Fit(row));
            return height;
        }

        private double Fit(int row) {
            if (Measure(row) is not double text) return 0D;
            double height = RoundUp(text, _filledHeight, MaximumHeight);
            return height > 0D ? height : _filledHeight != _defaultHeight ? Math.Min(_filledHeight, MaximumHeight) : 0D;
        }

        /// <summary>Excel keeps row heights on the grid of 0.75 points, one pixel. Zero stands for the default height.</summary>
        internal static double RoundUp(double height, double defaultHeight, double maximumHeight) =>
            height > defaultHeight + 0.01D ? Math.Min(maximumHeight, Math.Ceiling(height / 0.75D - 0.0001D) * 0.75D) : 0D;

        // The height of what is in the row, or null for a row without cells or a format of its own.
        private double? Measure(int row) {
            _candidates.Clear();
            double plain = 0D;
            using (_sheet.EnterCellReadLock()) {
                ExcelGridRow? cells = _sheet.GetOrCreateSheetData().FindRow(row);
                if (cells == null) return null;
                bool filled = cells.CustomFormat == true;
                if (cells.CustomFormat == true && cells.StyleIndex is uint rowStyle) plain = GetStyle(rowStyle).LineHeight;
                for (int index = 0; index < cells.CompactCount; index++) {
                    filled = true;
                    ref ExcelStoredCell cell = ref cells.CompactCellAt(index);
                    AddCandidate(cell.Column, cell.HasStyle ? cell.Style : 0U, cell.Type == ExcelStoredCellType.SharedString && _sharedStringsMayHaveRuns, plain);
                }
                foreach (ExcelGridCell cell in cells.MarkupCellsBesideStoredFormulas) {
                    if (!ExcelA1.TryParseCellReferenceFast(cell.Reference, out _, out int column)) continue;
                    filled = true;
                    AddCandidate(column, cell.StyleIndex ?? 0U,
                        cell.InlineString.Exists || cell.ValueType == ExcelCellValueType.SharedString && _sharedStringsMayHaveRuns, plain);
                }
                if (!filled) return null;
            }

            double height = plain;
            foreach ((int column, StyleSize style, bool mayHaveRuns) in _candidates) {
                if (!style.NeedsText && !mayHaveRuns && style.LineHeight <= height && Insets == null) continue;
                ExcelMergedRangeInfo? merge = FindMerge(row, column);
                if (merge != null && (merge.EndRow > merge.StartRow || merge.StartColumn != column)) continue;
                var insets = Insets?.Invoke(row, column);
                if (!style.NeedsText && !mayHaveRuns) {
                    height = Math.Max(height, _measurer.GetCellHeight(style.Style, null, 0D, insets));
                    continue;
                }
                IReadOnlyList<ExcelRichTextRun> runs = mayHaveRuns
                    ? _sheet.GetDisplayRichText(row, column, style.Style, _sharedStringsMayHaveRuns, _runs) : Array.Empty<ExcelRichTextRun>();
                IReadOnlyList<ExcelCellTextPart>? parts = null;
                if (style.NeedsText || runs.Count > 0) {
                    string text = CalculatedText?.Invoke(row, column, style.Style) ?? _sheet.GetCellFormattedText(row, column, _culture);
                    parts = runs.Count > 0 ? ExcelCellTextPart.FromRuns(runs, text, style.Style) : null;
                    parts ??= new[] { new ExcelCellTextPart(text, style.Style) };
                }
                // The text of merged cells does not wrap for the height of their row, as in Excel.
                double width = merge != null ? 0D : _columnWidth(column);
                // Neither does text in a hidden column.
                width = width > 0D ? width - (IndentWidth?.Invoke(style.Style) ?? 0D) : double.MaxValue;
                height = Math.Max(height, _measurer.GetCellHeight(style.Style, parts, width, insets));
            }
            return height;
        }

        private void AddCandidate(int column, uint styleIndex, bool mayHaveRuns, double plain) {
            StyleSize style = GetStyle(styleIndex);
            if (style.NeedsText || mayHaveRuns || Insets != null || style.LineHeight > Math.Max(plain, _filledHeight)) _candidates.Add((column, style, mayHaveRuns));
        }

        private StyleSize GetStyle(uint index) {
            if (!_styles.TryGetValue(index, out StyleSize? size)) {
                ExcelCellStyleInfo style = ExcelSheet.ReadCellStyleSnapshot(index, _workbook, _stylesheet);
                _styles.Add(index, size = new StyleSize(style, _measurer.GetLineHeight(style), style.WrapsLines || style.TextRotation is int rotation && rotation != 0));
            }
            return size;
        }

        private ExcelMergedRangeInfo? FindMerge(int row, int column) {
            if (_shortMerges == null || _longMerges == null) {
                _shortMerges = new Dictionary<int, List<ExcelMergedRangeInfo>>();
                _longMerges = new List<ExcelMergedRangeInfo>();
                foreach (ExcelMergedRangeInfo merge in _sheet.GetMergedRanges()) {
                    if (merge.EndRow - merge.StartRow >= MergeBlockRows) {
                        _longMerges.Add(merge);
                        continue;
                    }
                    for (int block = merge.StartRow / MergeBlockRows; block <= merge.EndRow / MergeBlockRows; block++) {
                        if (!_shortMerges.TryGetValue(block, out List<ExcelMergedRangeInfo>? merges)) _shortMerges.Add(block, merges = new List<ExcelMergedRangeInfo>());
                        merges.Add(merge);
                    }
                }
            }
            return (_shortMerges.TryGetValue(row / MergeBlockRows, out List<ExcelMergedRangeInfo>? near) ? Find(near, row, column) : null) ?? Find(_longMerges, row, column);
        }

        private static ExcelMergedRangeInfo? Find(List<ExcelMergedRangeInfo> merges, int row, int column) {
            foreach (ExcelMergedRangeInfo merge in merges) {
                if (row >= merge.StartRow && row <= merge.EndRow && column >= merge.StartColumn && column <= merge.EndColumn) return merge;
            }
            return null;
        }

        private sealed class StyleSize {
            internal StyleSize(ExcelCellStyleInfo style, double lineHeight, bool needsText) => (Style, LineHeight, NeedsText) = (style, lineHeight, needsText);

            internal ExcelCellStyleInfo Style { get; }
            internal double LineHeight { get; }
            /// <summary>Whether the height depends on the text and not on the font alone.</summary>
            internal bool NeedsText { get; }
        }
    }
}
