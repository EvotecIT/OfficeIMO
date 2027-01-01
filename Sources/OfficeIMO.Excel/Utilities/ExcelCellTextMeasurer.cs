using OfficeIMO.Drawing;

namespace OfficeIMO.Excel.Utilities {
    /// <summary>
    /// Measures cell text with the fonts that an image or PDF is painted with, so
    /// row heights, overflow and "####" decisions agree with the rendered glyphs.
    /// </summary>
    internal sealed class ExcelCellTextMeasurer {
        private readonly Func<string?, double, string?, OfficeFontStyle, double> _measure;
        private readonly Func<double, OfficeTextBaseline, double> _raisedSize;
        private readonly string? _defaultFamily;
        private readonly string? _workbookFamily;
        private readonly double _lineScale;
        // Columns repeat the same short labels, and planning a sheet measures every one of them.
        private const int MaxCachedWidths = 16384;
        private const int MaxCachedTextLength = 64;
        private readonly Dictionary<(string Text, double Size, string? Family, OfficeFontStyle Style), double> _widths = new();

        public ExcelCellTextMeasurer(Func<string?, double, string?, OfficeFontStyle, double> measure, string? defaultFamily, double defaultFontSize, double workbookLineHeight, OfficeFontInfo? workbookFont,
            Func<double, OfficeTextBaseline, double> raisedSize) {
            _raisedSize = raisedSize;
            _measure = measure;
            _defaultFamily = string.IsNullOrWhiteSpace(defaultFamily) ? null : defaultFamily;
            DefaultFontSize = defaultFontSize > 0D ? defaultFontSize : 11D;
            WorkbookLineHeight = workbookLineHeight > 0D ? workbookLineHeight : 15D;
            _workbookFamily = workbookFont?.FamilyName;
            // A sheet can state heights that Excel fitted at another display scaling. Every line follows them.
            _lineScale = WorkbookLineHeight / ExcelDefaultCellSizes.GetRowHeightPoints(workbookFont);
        }

        /// <summary>Font size used for cells without an authored size.</summary>
        public double DefaultFontSize { get; }

        /// <summary>The height in points of a row with one line in the workbook font.</summary>
        public double WorkbookLineHeight { get; }

        /// <summary>Measures text as the export paints it.</summary>
        public Func<string?, double, string?, OfficeFontStyle, double> MeasureText => _measure;

        public double GetFontSize(ExcelCellStyleInfo? style) =>
            style?.FontSize is OfficeLength size && size > OfficeLength.Zero ? size.ToPoints() : DefaultFontSize;

        /// <summary>The height in points of a row with one line in one format. Text is at least as high as its own font.</summary>
        public double GetLineHeight(ExcelCellStyleInfo? style) {
            double size = GetFontSize(style);
            string? family = string.IsNullOrWhiteSpace(style?.FontFamily) ? _workbookFamily : style!.FontFamily;
            return Math.Max(ExcelDefaultCellSizes.GetRowHeightPoints(family, size, style?.Bold == true) * _lineScale, DefaultFontSize);
        }

        public double Measure(string text, ExcelCellStyleInfo? style) {
            if (string.IsNullOrEmpty(text)) return 0D;
            double size = GetFontSize(style);
            if (style?.Baseline is OfficeTextBaseline baseline && baseline != OfficeTextBaseline.Normal) size = _raisedSize(size, baseline);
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

        public double Measure(IReadOnlyList<ExcelCellTextPart> parts) {
            double width = 0D;
            foreach (ExcelCellTextPart part in parts) width += Measure(part.Text, part.Style);
            return width;
        }

        /// <summary>The position in the whole text at which each part starts.</summary>
        private static int[] GetPartStarts(IReadOnlyList<ExcelCellTextPart> parts) {
            var starts = new int[parts.Count];
            for (int index = 1; index < starts.Length; index++) starts[index] = starts[index - 1] + parts[index - 1].Text.Length;
            return starts;
        }

        /// <summary>The part that holds a position, so that a cell of many small parts isn't read from its start each time.</summary>
        private static int FindPart(int[] starts, int position) {
            int index = Array.BinarySearch(starts, position);
            return index >= 0 ? index : Math.Max(0, ~index - 1);
        }

        private double Measure(IReadOnlyList<ExcelCellTextPart> parts, int[] starts, int start, int end) {
            double width = 0D;
            for (int index = FindPart(starts, start); index < starts.Length && starts[index] < end; index++) {
                ExcelCellTextPart part = parts[index];
                int from = Math.Max(start, starts[index]), to = Math.Min(end, starts[index] + part.Text.Length);
                if (to > from) {
                    // Word wrapping measures the space between every two words.
                    string text = to - from == 1 && part.Text[from - starts[index]] == ' ' ? " " : part.Text.Substring(from - starts[index], to - from);
                    width += Measure(text, part.Style);
                }
            }
            return width;
        }

        /// <summary>The line height for the largest font in the text.</summary>
        public double GetLineHeight(IReadOnlyList<ExcelCellTextPart> parts) => GetLineHeight(parts, GetPartStarts(parts), 0, int.MaxValue);

        private double GetLineHeight(IReadOnlyList<ExcelCellTextPart> parts, int[] starts, int start, int end) {
            double height = 0D;
            // An empty line has the font of the text it is in.
            long last = Math.Max(end, start + 1L);
            for (int index = FindPart(starts, start); index < starts.Length && starts[index] < last; index++)
                if (starts[index] + parts[index].Text.Length > start) height = Math.Max(height, GetLineHeight(parts[index].Style));
            return height > 0D ? height : GetLineHeight(parts.Count == 0 ? null : parts[parts.Count - 1].Style);
        }

        /// <summary>The width of the widest line and the height of all lines, which break only where the text does.</summary>
        public (double Width, double Height) MeasureLines(IReadOnlyList<ExcelCellTextPart> source) {
            ExcelCellTextPart[] parts = NormalizeLineBreaks(source);
            int[] starts = GetPartStarts(parts);
            double width = 0D;
            int start = 0;
            foreach (string line in string.Concat(parts.Select(part => part.Text)).Split('\n')) {
                width = Math.Max(width, Measure(parts, starts, start, start + line.Length));
                start += line.Length + 1;
            }
            return (width, GetWrappedHeight(parts, double.MaxValue));
        }

        private static ExcelCellTextPart[] NormalizeLineBreaks(IReadOnlyList<ExcelCellTextPart> source) =>
            source.Select(part => new ExcelCellTextPart(part.Text.Replace("\r\n", "\n").Replace('\r', '\n'), part.Style)).ToArray();

        /// <summary>Where a line of a long word ends: after as many characters as fit, and at least one.</summary>
        private int GetBrokenLineEnd(IReadOnlyList<ExcelCellTextPart> parts, int[] starts, string text, int start, int wordEnd, double width, double hanging, out double used) {
            used = 0D;
            int end = start;
            while (end < wordEnd) {
                int next = end + (char.IsHighSurrogate(text[end]) && end + 1 < wordEnd ? 2 : 1);
                double character = Measure(parts, starts, end, next);
                if (used + character - (next == wordEnd ? hanging : 0D) > width && end > start) break;
                used += character;
                end = next;
            }
            return end;
        }

        /// <summary>The height of the lines Excel's word wrap produces for a width in points.</summary>
        public double GetWrappedHeight(IReadOnlyList<ExcelCellTextPart> source, double width) {
            ExcelCellTextPart[] parts = NormalizeLineBreaks(source);
            int[] starts = GetPartStarts(parts);
            string text = parts.Length == 1 ? parts[0].Text : string.Concat(parts.Select(part => part.Text));
            bool breaksAfterHyphens = text.IndexOf('-') >= 0 && ExcelCellLineBreaks.HasOwnBreaks(text);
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
                    if (breaksAfterHyphens) {
                        int hyphen = text.IndexOf('-', word, wordEnd - word);
                        if (hyphen >= 0 && hyphen + 1 < wordEnd) wordEnd = hyphen + 1;
                    }
                    // The rest of a word follows its hyphen without a space.
                    int spaces = word > paragraph && text[word - 1] == ' ' ? 1 : 0;
                    double wordWidth = Measure(parts, starts, word, wordEnd);
                    // The hyphen can stand past the end of its line.
                    double hanging = breaksAfterHyphens && wordEnd < paragraphEnd && text[wordEnd] != ' ' ? Measure(parts, starts, wordEnd - 1, wordEnd) : 0D;
                    if (word == lineStart) {
                        lineWidth = wordWidth;
                    } else {
                        double space = spaces > 0 ? Measure(parts, starts, word - 1, word) : 0D;
                        if (lineWidth + space + wordWidth - hanging <= width) {
                            lineWidth += space + wordWidth;
                        } else {
                            height += GetLineHeight(parts, starts, lineStart, word - spaces);
                            lineStart = word;
                            lineWidth = wordWidth;
                        }
                    }

                    // A word longer than the cell starts its own line and breaks between characters.
                    if (lineWidth - hanging > width && width > 0D && lineStart >= word) {
                        int lineEnd;
                        while ((lineEnd = GetBrokenLineEnd(parts, starts, text, lineStart, wordEnd, width, hanging, out lineWidth)) < wordEnd) {
                            height += GetLineHeight(parts, starts, lineStart, lineEnd);
                            lineStart = lineEnd;
                        }
                    }

                    if (wordEnd == paragraphEnd) break;
                    word = text[wordEnd] == ' ' ? wordEnd + 1 : wordEnd;
                }

                height += GetLineHeight(parts, starts, lineStart, paragraphEnd);
                if (paragraphEnd == text.Length) return height;
                paragraph = paragraphEnd + 1;
            }
        }

        /// <summary>
        /// The height a cell needs, in points. <paramref name="parts"/> is null for text that neither wraps nor turns and has one
        /// format, which depends on its font alone. <paramref name="width"/> is the width of the cell, or the largest number for
        /// text that does not wrap.
        /// </summary>
        public double GetCellHeight(ExcelCellStyleInfo style, IReadOnlyList<ExcelCellTextPart>? parts, double width,
            (double Left, double Top, double Right, double Bottom)? insets) {
            double vertical = insets is { } padding ? padding.Top + padding.Bottom : 0D;
            if (parts == null) return GetLineHeight(style) + vertical;
            bool empty = parts.All(part => part.Text.Length == 0);
            if (style.TextRotation is int rotation && rotation != 0) return empty ? 0D : Math.Min(ExcelRowHeightFitter.MaximumRowHeight, GetRotatedHeight(parts, rotation, insets));
            if (!style.WrapsLines || empty || width == double.MaxValue) return GetLineHeight(parts) + vertical;
            double sides = insets is { } own ? own.Left + own.Right : 2D * ExcelRowHeightFitter.CellPadding;
            return GetWrappedHeight(parts, Math.Max(1D, width - sides)) + vertical;
        }

        /// <summary>The row height that shows rotated or stacked text whole.</summary>
        private double GetRotatedHeight(IReadOnlyList<ExcelCellTextPart> parts, int rotation, (double Left, double Top, double Right, double Bottom)? insets) {
            double vertical = insets is { } padding ? padding.Top + padding.Bottom : 0D;
            if (rotation == StackedRotation) return GetWrappedHeight(ExcelCellTextPart.Stack(parts), double.MaxValue) + vertical;
            if (rotation is < 0 or > 180) return GetLineHeight(parts) + vertical;
            double angle = Math.Abs(GetRotationDegrees(rotation)) * Math.PI / 180D;
            (double width, double height) = MeasureLines(parts);
            // Upright text that has its own insets keeps those instead of the usual space at each end of the line.
            double ends = insets != null && rotation is 90 or 180 ? 0D : 2D * ExcelRowHeightFitter.CellPadding;
            return (width + ends) * Math.Sin(angle) + height * Math.Cos(angle) + vertical;
        }

        /// <summary>The stored rotation of text with its characters on top of each other.</summary>
        internal const int StackedRotation = 255;

        /// <summary>Degrees counterclockwise. Excel stores 1 to 90 for text that rises and 91 to 180 for text that falls.</summary>
        internal static double GetRotationDegrees(int rotation) => rotation <= 90 ? rotation : 90D - rotation;
    }
}
