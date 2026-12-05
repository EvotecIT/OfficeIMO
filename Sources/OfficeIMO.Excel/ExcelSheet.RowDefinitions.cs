using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Gets explicit worksheet row definitions such as custom heights and hidden rows.
        /// </summary>
        public IReadOnlyList<ExcelRowInfo> GetRowDefinitions() {
            if (_excelDocument.IsPackageDeferred) {
                return _excelDocument.ReadWorksheetGridMarkup(this, worksheet => ReadRowDefinitions(worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetData")));
            }

            using Locking.ReadScope read = EnterCellReadLock();
            return ReadRowDefinitions(WorksheetGridRoot);
        }

        private static IReadOnlyList<ExcelRowInfo> ReadRowDefinitions(OfficeXmlNode sheetData) {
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
                if (!hidden && !customHeight && !customFormat && styleIndex == null && row.Attribute("ht") == null && outlineLevel == null && !collapsed) {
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
