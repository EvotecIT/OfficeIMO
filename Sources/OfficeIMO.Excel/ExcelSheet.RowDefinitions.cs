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
            if (_excelDocument.IsPackageDeferred) {
                return _excelDocument.ReadWorksheetGridMarkup(this, worksheet => ReadRowDefinitions(worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetData"), includesPlainRows));
            }

            using Locking.ReadScope read = EnterCellReadLock();
            ExcelWorksheetGrid grid = GetOrCreateSheetData();
            if (grid.VirtualRowCount == 0) return ReadRowDefinitions(grid.Root, includesPlainRows);

            // Rows without markup have no settings, and reading them must not make markup for them.
            IReadOnlyList<ExcelRowInfo> stored = ReadRowDefinitions(grid.RootBesideVirtualRows, includesPlainRows);
            if (!includesPlainRows) return stored;
            Dictionary<int, ExcelRowInfo> settings = stored.ToDictionary(static row => row.Index);
            var rows = new List<ExcelRowInfo>(grid.Rows.Count);
            foreach (ExcelGridRow row in grid.Rows) {
                if (row.RowIndex is not > 0U) continue;
                int index = checked((int)row.RowIndex.Value);
                rows.Add(settings.TryGetValue(index, out ExcelRowInfo? info) ? info : new ExcelRowInfo { Index = index });
            }
            return rows.AsReadOnly();
        }

        private static IReadOnlyList<ExcelRowInfo> ReadRowDefinitions(OfficeXmlNode sheetData, bool includesPlainRows) {
            if (sheetData.IsNone) {
                return Array.Empty<ExcelRowInfo>();
            }

            var result = new List<ExcelRowInfo>();
            foreach (OfficeXmlNode row in sheetData.Children(OfficeXmlNamespaces.SpreadsheetML, "row")) {
                int index = checked((int)(ReadLayoutUInt32(row, "r") ?? 0U));
                if (index <= 0) {
                    continue;
                }

                bool hidden = ReadLayoutBoolean(row, "hidden");
                bool customHeight = ReadLayoutBoolean(row, "customHeight");
                bool customFormat = ReadLayoutBoolean(row, "customFormat");
                uint? styleIndex = ReadLayoutUInt32(row, "s");
                byte? outlineLevel = ReadLayoutByte(row, "outlineLevel");
                bool collapsed = ReadLayoutBoolean(row, "collapsed");
                if (!includesPlainRows && !hidden && !customHeight && !customFormat && styleIndex == null && row.Attribute("ht") == null && outlineLevel == null && !collapsed) {
                    continue;
                }

                result.Add(new ExcelRowInfo {
                    Index = index,
                    StoredHeight = ReadLayoutDouble(row, "ht"),
                    Hidden = hidden,
                    CustomHeight = customHeight,
                    CustomFormat = customFormat,
                    StyleIndex = styleIndex,
                    OutlineLevel = outlineLevel,
                    Collapsed = collapsed
                });
            }

            return result.AsReadOnly();
        }
    }
}
