using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Validates a loaded worksheet AutoFilter edit and builds its replacement BIFF12 records.
    /// </summary>
    internal sealed class XlsbWorksheetAutoFilterPlan {
        private XlsbWorksheetAutoFilterPlan(
            bool rewrite,
            IReadOnlyList<XlsbGeneratedRecord> records) {
            Rewrite = rewrite;
            Records = records;
        }

        internal bool Rewrite { get; }

        internal IReadOnlyList<XlsbGeneratedRecord> Records { get; }

        internal static XlsbWorksheetAutoFilterPlan Create(
            ExcelSheet sheet,
            XlsbSheet sourceSheet) {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(sourceSheet);
            if (XlsbWorksheetAutoFilterProjector.Matches(sheet, sourceSheet.AutoFilter)) {
                return new XlsbWorksheetAutoFilterPlan(
                    rewrite: false,
                    Array.Empty<XlsbGeneratedRecord>());
            }

            XlsbAutoFilter? source = sourceSheet.AutoFilter;
            if (source == null) {
                throw new NotSupportedException(
                    $"Native XLSB rewriting cannot add a worksheet AutoFilter on worksheet '{sheet.Name}' yet because its workbook-level _FilterDatabase name must also be created.");
            }
            if (source.HasUnsupportedContent || source.Columns.Any(column => column.HasUnsupportedContent)) {
                throw new NotSupportedException(
                    $"Native XLSB rewriting preserves but cannot modify the worksheet AutoFilter on worksheet '{sheet.Name}' because it contains criteria outside the supported equality-list, custom, top 10, dynamic and icon subset.");
            }

            OfficeXmlNode worksheet = XlsbWorksheetMarkup.Root(sheet);
            var filters = worksheet.Children(OfficeXmlNamespaces.SpreadsheetML, "autoFilter").GetEnumerator();
            OfficeXmlNode filter = filters.MoveNext() ? filters.Current : default;
            if (filter.IsNone || filters.MoveNext()) {
                throw new NotSupportedException(
                    $"Native XLSB rewriting cannot remove the worksheet AutoFilter on worksheet '{sheet.Name}' yet because its workbook-level _FilterDatabase name must also be removed.");
            }
            if (!XlsbWorksheetAutoFilterWriter.TryGetRange(filter.Attribute("ref"), out XlsbCellRange? range)
                || range == null
                || !RangesMatch(range, source.Range)) {
                throw new NotSupportedException(
                    $"Native XLSB rewriting cannot resize the worksheet AutoFilter on worksheet '{sheet.Name}' yet because its workbook-level _FilterDatabase name must also be updated.");
            }

            return new XlsbWorksheetAutoFilterPlan(
                rewrite: true,
                XlsbWorksheetAutoFilterWriter.CreateRecords(filter, sheet.Name));
        }

        private static bool RangesMatch(XlsbCellRange left, XlsbCellRange right) =>
            left.FirstRow == right.FirstRow
            && left.LastRow == right.LastRow
            && left.FirstColumn == right.FirstColumn
            && left.LastColumn == right.LastColumn;
    }
}
