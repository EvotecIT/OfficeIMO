using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    // Convenience bridge methods exposing read helpers on an open ExcelDocument to avoid re-opening files.
    public partial class ExcelDocument {
        /// <summary>
        /// Creates a reader over the current contents of this workbook.
        /// Caller should dispose the reader after use; it will not close this document.
        /// </summary>
        internal ExcelDocumentReader CreateReader(ExcelReaderOptions? options = null) {
            ExcelReaderOptions resolved = options ?? new ExcelReaderOptions();
            // An unchanged read-only workbook keeps reading its stored bytes after the package opened. Reading loaded cells
            // instead would write the worksheet out again for every scan.
            bool readOnly = FileOpenAccess == FileAccess.Read;
            if ((IsPackageDeferred || readOnly) && AcquireReadSnapshot() is { } snapshot) {
                return ExcelDocumentReader.Wrap(snapshot, resolved, readOnlySnapshot: readOnly);
            }
            MaterializeDeferredDataSetImport();
            return ExcelDocumentReader.Wrap(ExcelPartRef.Workbook(this), resolved);
        }

        /// <summary>
        /// Gets the worksheet names in workbook order.
        /// </summary>
        public IReadOnlyList<string> SheetNames
            => Sheets.Select(s => s.Name).ToList();

        /// <summary>
        /// Gets a worksheet by name.
        /// </summary>
        public ExcelSheet GetSheet(string name) {
            if (string.IsNullOrEmpty(name)) throw new ArgumentNullException(nameof(name));
            var sheet = Sheets.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
            if (sheet is null) throw new KeyNotFoundException($"Sheet '{name}' not found.");
            return sheet;
        }

        /// <summary>
        /// Tries to get a worksheet by name.
        /// </summary>
        public bool TryGetSheet(string name, out ExcelSheet? sheet) {
            sheet = Sheets.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
            return sheet != null;
        }
    }
}

