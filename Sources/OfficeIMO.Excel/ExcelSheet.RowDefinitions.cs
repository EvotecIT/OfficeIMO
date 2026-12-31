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
            return ReadRowDefinitions(WorksheetGridRoot, includesPlainRows);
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
