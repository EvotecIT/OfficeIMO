using System.Globalization;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Builder for applying styles/number formats to a column resolved by header.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelColumnStyleByHeaderBuilder {
        private readonly ExcelSheet _sheet;
        private readonly int _colIndex;
        private readonly int _startRow;
        private readonly int _endRow;

        internal ExcelColumnStyleByHeaderBuilder(ExcelSheet sheet, int colIndex, int startRow, int endRow) {
            _sheet = sheet;
            _colIndex = colIndex;
            _startRow = startRow;
            _endRow = endRow;
        }

        private ExcelColumnStyleByHeaderBuilder ApplyFormat(string numberFormat) {
            if (_colIndex <= 0 || _startRow > _endRow) {
                return this;
            }

            if (_startRow > 1
                && _sheet.Document.TrySetDirectTabularSaveCandidateColumnNumberFormat(_sheet, _colIndex, numberFormat)) {
                return this;
            }

            string column = ExcelA1.ColumnIndexToLetters(_colIndex);
            _sheet.FormatRange(
                column + _startRow.ToString(CultureInfo.InvariantCulture) + ":" +
                column + _endRow.ToString(CultureInfo.InvariantCulture),
                numberFormat);
            return this;
        }

        /// <summary>
        /// Applies a numeric format with optional decimal places.
        /// </summary>
        /// <param name="decimals">Number of decimal places.</param>
        public ExcelColumnStyleByHeaderBuilder Number(int decimals = 0)
            => ApplyFormat(ExcelNumberFormats.Get(ExcelNumberPreset.Decimal, decimals));

        /// <summary>
        /// Applies an integer number format.
        /// </summary>
        public ExcelColumnStyleByHeaderBuilder Integer() => ApplyFormat(ExcelNumberFormats.Get(ExcelNumberPreset.Integer));

        /// <summary>
        /// Applies a percentage format.
        /// </summary>
        /// <param name="decimals">Number of decimal places.</param>
        public ExcelColumnStyleByHeaderBuilder Percent(int decimals = 0)
            => ApplyFormat(ExcelNumberFormats.Get(ExcelNumberPreset.Percent, decimals));

        /// <summary>
        /// Applies a currency format using the specified culture.
        /// </summary>
        /// <param name="decimals">Number of decimal places.</param>
        /// <param name="culture">Culture for currency symbol.</param>
        public ExcelColumnStyleByHeaderBuilder Currency(int decimals = 2, CultureInfo? culture = null)
            => ApplyFormat(ExcelNumberFormats.Get(ExcelNumberPreset.Currency, decimals, culture));

        /// <summary>
        /// Applies a date format using the provided pattern.
        /// </summary>
        /// <param name="pattern">Date format pattern.</param>
        public ExcelColumnStyleByHeaderBuilder Date(string pattern = "yyyy-mm-dd") => ApplyFormat(pattern);

        /// <summary>
        /// Applies a date and time format using the provided pattern.
        /// </summary>
        /// <param name="pattern">DateTime format pattern.</param>
        public ExcelColumnStyleByHeaderBuilder DateTime(string pattern = "yyyy-mm-dd hh:mm:ss") => ApplyFormat(pattern);

        /// <summary>
        /// Applies a time format.
        /// </summary>
        public ExcelColumnStyleByHeaderBuilder Time() => ApplyFormat(ExcelNumberFormats.Get(ExcelNumberPreset.Time));

        /// <summary>
        /// Applies a duration format in hours.
        /// </summary>
        public ExcelColumnStyleByHeaderBuilder DurationHours() => ApplyFormat(ExcelNumberFormats.Get(ExcelNumberPreset.DurationHours));

        /// <summary>
        /// Applies a text format.
        /// </summary>
        public ExcelColumnStyleByHeaderBuilder Text() => ApplyFormat(ExcelNumberFormats.Get(ExcelNumberPreset.Text));

        /// <summary>Applies a custom number format without materializing a pending direct tabular export.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetNumberFormat(string format) => ApplyFormat(format);

        /// <summary>Sets or clears bold text.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetBold(bool bold = true) =>
            Style(ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Bold, bold));

        /// <summary>Sets or clears italic text.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetItalic(bool italic = true) =>
            Style(ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Italic, italic));

        /// <summary>Applies single underline.</summary>
        internal ExcelColumnStyleByHeaderBuilder SetUnderline() => SetUnderline(true);

        /// <summary>Sets or clears single underline.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetUnderline(bool underline) =>
            Style(ExcelStyleOperation.Underline(underline));

        /// <summary>Sets the native Excel underline style.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetUnderline(ExcelUnderlineStyle underlineStyle) =>
            Style(ExcelStyleOperation.Underline(underlineStyle));

        /// <summary>Sets or clears strikethrough.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetStrikethrough(bool strikethrough = true) =>
            Style(ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Strike, strikethrough));

        /// <summary>Sets the typeface family name.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetFontFamily(string fontFamily) {
            if (string.IsNullOrWhiteSpace(fontFamily)) return this;
            ExcelTextValidation.ThrowIfUnpairedSurrogate(fontFamily, nameof(fontFamily), "Font name");
            return Style(ExcelStyleOperation.FontName(fontFamily));
        }

        /// <summary>Sets a positive physical font size.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetFontSize(OfficeLength fontSize) {
            if (fontSize <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(fontSize), "Font size must be positive.");
            return Style(ExcelStyleOperation.FontSize(fontSize));
        }

        /// <summary>Sets the literal or theme-based text color.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetColor(OfficeColor color) =>
            Style(_sheet.FontColorStyle(color));

        /// <summary>Sets the literal or theme-based solid fill color.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetFillColor(OfficeColor color) =>
            Style(_sheet.FillStyle(color));

        /// <summary>Sets horizontal alignment.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetHorizontalAlignment(ExcelHorizontalAlignment alignment) =>
            Style(ExcelStyleOperation.HorizontalAlignment(alignment));

        /// <summary>Sets vertical alignment.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetVerticalAlignment(ExcelVerticalAlignment alignment) =>
            Style(ExcelStyleOperation.VerticalAlignment(alignment));

        /// <summary>Sets baseline, superscript or subscript text alignment.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetVerticalTextAlignment(ExcelVerticalTextAlignment alignment) =>
            Style(ExcelStyleOperation.VerticalTextAlignment(alignment));

        /// <summary>Sets or clears text wrapping.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetWrapText(bool wrapText = true) =>
            Style(ExcelStyleOperation.Flagged(ExcelStyleOperationKind.WrapText, wrapText));

        /// <summary>Sets text colors by matching cell text to a color map.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetColorByTextMap(IDictionary<string, OfficeColor> map, bool caseInsensitive = true) =>
            ApplyColorMap(map, caseInsensitive, (row, column, color) => _sheet.CellFontColor(row, column, color));

        /// <summary>Sets a fill where cell text equals the given value. Comparison is case-insensitive by default.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetFillColorWhenTextEquals(string text, OfficeColor color, bool caseInsensitive = true) {
            if (string.IsNullOrEmpty(text)) return this;
            var comparison = caseInsensitive ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
            return Apply((row, column) => {
                if (_sheet.TryGetCellText(row, column, out var value) && string.Equals(value, text, comparison))
                    _sheet.CellBackground(row, column, color);
            });
        }

        /// <summary>Sets fill colors by matching cell text to a color map.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetFillColorByTextMap(IDictionary<string, OfficeColor> map, bool caseInsensitive = true) =>
            ApplyColorMap(map, caseInsensitive, (row, column, color) => _sheet.CellBackground(row, column, color));

        /// <summary>Sets or clears bold where cell text equals the given value.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetBoldWhenTextEquals(string text, bool bold = true, bool caseInsensitive = true) {
            if (string.IsNullOrEmpty(text)) return this;
            var comparison = caseInsensitive ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
            return Apply((row, column) => {
                if (_sheet.TryGetCellText(row, column, out var value) && string.Equals(value, text, comparison))
                    _sheet.CellBold(row, column, bold);
            });
        }

        /// <summary>Sets or clears bold where cell text is in the given set.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelColumnStyleByHeaderBuilder SetBoldByTextSet(ISet<string> values, bool bold = true, bool caseInsensitive = true) {
            if (values == null || values.Count == 0) return this;
            var set = new HashSet<string>(values, caseInsensitive ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal);
            return Apply((row, column) => {
                if (_sheet.TryGetCellText(row, column, out var value) && !string.IsNullOrEmpty(value) && set.Contains(value))
                    _sheet.CellBold(row, column, bold);
            });
        }

        private ExcelColumnStyleByHeaderBuilder ApplyColorMap(IDictionary<string, OfficeColor> map, bool caseInsensitive,
            Action<int, int, OfficeColor> apply) {
            if (map == null || map.Count == 0) return this;
            var colors = new Dictionary<string, OfficeColor>(map, caseInsensitive ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal);
            return Apply((row, column) => {
                if (_sheet.TryGetCellText(row, column, out var value) && !string.IsNullOrEmpty(value) && colors.TryGetValue(value, out var color))
                    apply(row, column, color);
            });
        }

        // The column's cells take one style change, resolved once for each distinct style they already have.
        private ExcelColumnStyleByHeaderBuilder Style(ExcelStyleOperation operation) {
            if (_colIndex <= 0 || _startRow > _endRow) return this;
            _sheet.StyleCells(_startRow, _colIndex, _endRow, _colIndex, operation);
            return this;
        }

        // Each cell is checked on its own, for changes that depend on the cell's text.
        private ExcelColumnStyleByHeaderBuilder Apply(Action<int, int> apply) {
            if (_colIndex <= 0 || _startRow > _endRow) return this;
            _sheet.RangeEdit(() => {
                for (int row = _startRow; row <= _endRow; row++) apply(row, _colIndex);
            });
            return this;
        }
    }
}
