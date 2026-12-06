using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Applies native imported row dimensions in one ordered DOM pass and worksheet save.</summary>
        internal void SetImportedRowLayout(IReadOnlyDictionary<int, double> heights,
            IEnumerable<int> hiddenRows, CancellationToken cancellationToken) {
            var hidden = new HashSet<int>(hiddenRows);
            var indexes = new SortedSet<int>(heights.Keys.Concat(hidden));
            if (indexes.Count == 0) return;
            cancellationToken.ThrowIfCancellationRequested();
            _excelDocument.MaterializeDeferredDataSetImport();
            WriteLock(() => {
                ExcelWorksheetGrid sheetData = GetOrCreateSheetData();
                foreach (int index in indexes) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (index <= 0) continue;
                    ExcelGridRow row = sheetData.GetOrCreateRow(index, out _);
                    OfficeXmlNode layout = row.Markup;
                    if (heights.TryGetValue(index, out double height)) {
                        SetRowHeightCore(row, height, roundToHundredths: false);
                    }
                    if (hidden.Contains(index)) layout.SetBooleanAttribute("hidden", true);
                }
                UpdateSheetFormat();
                ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
            });
        }
    }
}
