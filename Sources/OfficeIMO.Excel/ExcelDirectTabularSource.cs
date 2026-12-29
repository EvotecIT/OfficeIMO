namespace OfficeIMO.Excel {
    internal enum ExcelDirectTabularValueKind {
        Empty,
        Text,
        Number,
        Boolean,
        Unsupported,
        DateTime
    }

    internal readonly struct ExcelDirectTabularValue {
        private ExcelDirectTabularValue(
            ExcelDirectTabularValueKind kind,
            string? text,
            double number,
            bool boolean) {
            Kind = kind;
            Text = text;
            Number = number;
            Boolean = boolean;
        }

        internal ExcelDirectTabularValueKind Kind { get; }

        internal string? Text { get; }

        internal double Number { get; }

        internal bool Boolean { get; }

        internal static ExcelDirectTabularValue Normalize(object? value, bool preserveMissingValues = true) {
            if (value == null || value == DBNull.Value) {
                return preserveMissingValues
                    ? new ExcelDirectTabularValue(ExcelDirectTabularValueKind.Empty, null, 0D, false)
                    : new ExcelDirectTabularValue(ExcelDirectTabularValueKind.Text, string.Empty, 0D, false);
            }

            switch (value) {
                case string text:
                    return new ExcelDirectTabularValue(ExcelDirectTabularValueKind.Text, text, 0D, false);
                case bool boolean:
                    return new ExcelDirectTabularValue(ExcelDirectTabularValueKind.Boolean, null, 0D, boolean);
                case int number:
                    return NumberValue(number);
                case double number when !double.IsNaN(number) && !double.IsInfinity(number):
                    return NumberValue(number);
                case float number when !float.IsNaN(number) && !float.IsInfinity(number):
                    return NumberValue(number);
                case byte number:
                    return NumberValue(number);
                case sbyte number:
                    return NumberValue(number);
                case short number:
                    return NumberValue(number);
                case ushort number:
                    return NumberValue(number);
                case uint number:
                    return NumberValue(number);
                case long number:
                    return ExcelExactNumber.FitsNumberCell(number) ? NumberValue(number) : FromText(InvariantNumberText.Get(number));
                case ulong number:
                    return ExcelExactNumber.FitsNumberCell(number) ? NumberValue(number) : FromText(InvariantNumberText.Get(number));
                case decimal number:
                    return ExcelExactNumber.FitsNumberCell(number)
                        ? NumberValue((double)number)
                        : FromText(number.ToString(System.Globalization.CultureInfo.InvariantCulture));
                default:
                    return new ExcelDirectTabularValue(ExcelDirectTabularValueKind.Unsupported, null, 0D, false);
            }
        }

        internal static ExcelDirectTabularValue Normalize(object? value, ExcelDateSystem dateSystem, bool preserveMissingValues) =>
            value is DateTime date
                ? new ExcelDirectTabularValue(ExcelDirectTabularValueKind.DateTime, null,
                    ExcelDateSystemConverter.ToSerial(date, dateSystem), false)
                : Normalize(value, preserveMissingValues);

        private static ExcelDirectTabularValue NumberValue(double value) =>
            new ExcelDirectTabularValue(ExcelDirectTabularValueKind.Number, null, value, false);

        internal static ExcelDirectTabularValue Unsupported { get; } =
            new ExcelDirectTabularValue(ExcelDirectTabularValueKind.Unsupported, null, 0D, false);

        internal static ExcelDirectTabularValue FromText(string text) =>
            new ExcelDirectTabularValue(ExcelDirectTabularValueKind.Text, text, 0D, false);

        internal static ExcelDirectTabularValue FromNumber(double value) => NumberValue(value);

        internal static ExcelDirectTabularValue FromBoolean(bool value) =>
            new ExcelDirectTabularValue(ExcelDirectTabularValueKind.Boolean, null, 0D, value);

        internal static ExcelDirectTabularValue FromDate(double serial) =>
            new ExcelDirectTabularValue(ExcelDirectTabularValueKind.DateTime, null, serial, false);
    }

    /// <summary>
    /// Describes a validated, worksheet-wide tabular source that native format
    /// writers can consume without expanding it into the Open XML DOM.
    /// </summary>
    internal sealed class ExcelDirectTabularSource {
        internal ExcelDirectTabularSource(
            string sheetName,
            IExcelSheetTabularRowSource rows,
            bool includeHeaderRow,
            bool preserveMissingValues,
            bool useCellValueNumberFormats = false,
            double[]? dateColumnWidths = null) {
            DateColumnWidths = dateColumnWidths;
            SheetName = sheetName ?? throw new ArgumentNullException(nameof(sheetName));
            Rows = rows ?? throw new ArgumentNullException(nameof(rows));
            IncludeHeaderRow = includeHeaderRow;
            PreserveMissingValues = preserveMissingValues;
            UseCellValueNumberFormats = useCellValueNumberFormats;
        }

        internal string SheetName { get; }

        /// <summary>The widths of the date columns that don't fit the default width, zero for the others, or null.</summary>
        internal double[]? DateColumnWidths { get; }

        internal IExcelSheetTabularRowSource Rows { get; }

        internal bool IncludeHeaderRow { get; }

        internal bool UseCellValueNumberFormats { get; }

        /// <summary>
        /// Keeps imported nulls blank while preserving the explicit CellValue
        /// null-to-empty-text compatibility contract.
        /// </summary>
        internal bool PreserveMissingValues { get; }
    }
}
