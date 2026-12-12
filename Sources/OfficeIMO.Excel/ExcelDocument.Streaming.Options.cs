namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static ExcelWriterOptions CreateRowWriteOptions(ExcelWriterOptions? options) {
            if (options == null) return new ExcelWriterOptions();
            options.Validate();
            return options.Clone();
        }

        private static void ValidateTabularHeaders(IReadOnlyList<string> headers) {
            var usedHeaders = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int columnIndex = 0; columnIndex < headers.Count; columnIndex++) {
                string header = headers[columnIndex] ?? string.Empty;
                if (string.IsNullOrWhiteSpace(header)) {
                    throw new ArgumentException("Column headers must not be empty.", nameof(headers));
                }
                if (!usedHeaders.Add(header)) {
                    throw new ArgumentException("Column headers must be unique.", nameof(headers));
                }
            }
        }

    }
}
