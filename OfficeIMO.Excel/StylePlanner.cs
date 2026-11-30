namespace OfficeIMO.Excel {
    /// <summary>Plans shared number formats before applying cell data.</summary>
    internal sealed class StylePlanner {
        private readonly HashSet<string> _formats = new(StringComparer.Ordinal);
        private readonly object _formatsLock = new();
        private Dictionary<string, uint>? _cellFormatIndexByFormat;

        public void NoteNumberFormat(string? format) {
            if (string.IsNullOrWhiteSpace(format)) return;
            lock (_formatsLock) _formats.Add(format!);
        }

        public void ApplyTo(ExcelDocument doc) {
            if (_formats.Count == 0) {
                _cellFormatIndexByFormat = new Dictionary<string, uint>(0, StringComparer.Ordinal);
                return;
            }
            foreach (string format in _formats) ExcelTextValidation.ThrowIfUnpairedSurrogate(format, "numberFormat", "Number format");

            _cellFormatIndexByFormat = doc.EditWorkbookStyles(styles => styles.PlanNumberFormats(_formats));
        }

        public bool TryGetCellFormatIndex(string? format, out uint index) {
            index = 0;
            return !string.IsNullOrWhiteSpace(format) && _cellFormatIndexByFormat != null
                && _cellFormatIndexByFormat.TryGetValue(format!, out index);
        }
    }
}
