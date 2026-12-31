using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Gets explicit worksheet row definitions such as custom heights and hidden rows.
        /// </summary>
        public IReadOnlyList<ExcelRowInfo> GetRowDefinitions() {
            // On a sheet that hides rows by default, a stored row without settings is a visible one.
            bool includesPlainRows = DefaultRowsHidden;
            // So there a buffered write to a new row adds a definition.
            if (includesPlainRows) MaterializeDeferredDataSetImportIfNeeded();
            if (_excelDocument.IsPackageDeferred) {
                return _excelDocument.ReadWorksheetGridMarkup(this, worksheet => ReadRowDefinitions(worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetData"), includesPlainRows));
            }

            using Locking.ReadScope read = EnterCellReadLock();
            ExcelWorksheetGrid grid = GetOrCreateSheetData();
            var rows = new List<ExcelRowInfo>();
            foreach (ExcelGridRow row in grid.Rows) {
                if (!row.IsVirtual) {
                    if (ReadRowDefinition(row.Markup, includesPlainRows) is ExcelRowInfo stored) rows.Add(stored);
                } else if (includesPlainRows && row.RowIndex is uint index) {
                    // A row without markup has no settings, and reading it must not make markup for it.
                    rows.Add(new ExcelRowInfo { Index = checked((int)index) });
                }
            }
            return rows.AsReadOnly();
        }

        private static IReadOnlyList<ExcelRowInfo> ReadRowDefinitions(OfficeXmlNode sheetData, bool includesPlainRows) {
            if (sheetData.IsNone) {
                return Array.Empty<ExcelRowInfo>();
            }

            var result = new List<ExcelRowInfo>();
            foreach (OfficeXmlNode row in sheetData.Children(OfficeXmlNamespaces.SpreadsheetML, "row")) {
                if (ReadRowDefinition(row, includesPlainRows) is ExcelRowInfo info) result.Add(info);
            }

            return result.AsReadOnly();
        }

        private static ExcelRowInfo? ReadRowDefinition(OfficeXmlNode row, bool includesPlainRows) {
            int index = checked((int)(ReadLayoutUInt32(row, "r") ?? 0U));
            if (index <= 0) {
                return null;
            }

            bool hidden = ReadLayoutBoolean(row, "hidden");
            bool customHeight = ReadLayoutBoolean(row, "customHeight");
            bool customFormat = ReadLayoutBoolean(row, "customFormat");
            uint? styleIndex = ReadLayoutUInt32(row, "s");
            byte? outlineLevel = ReadLayoutByte(row, "outlineLevel");
            bool collapsed = ReadLayoutBoolean(row, "collapsed");
            if (!includesPlainRows && !hidden && !customHeight && !customFormat && styleIndex == null && row.Attribute("ht") == null && outlineLevel == null && !collapsed) {
                return null;
            }

            return new ExcelRowInfo {
                Index = index,
                StoredHeight = ReadLayoutDouble(row, "ht"),
                Hidden = hidden,
                CustomHeight = customHeight,
                CustomFormat = customFormat,
                StyleIndex = styleIndex,
                OutlineLevel = outlineLevel,
                Collapsed = collapsed
            };
        }
    }
}
