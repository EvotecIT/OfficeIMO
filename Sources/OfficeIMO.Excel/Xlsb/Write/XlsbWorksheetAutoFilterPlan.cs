using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Validates a loaded worksheet AutoFilter edit and builds its replacement BIFF12 records.
    /// </summary>
    internal static class XlsbWorksheetAutoFilterPlan {
        private const int BrtBeginAFilter = 161;
        private const int BrtEndAFilter = 162;

        internal static bool IsChanged(ExcelSheet sheet, XlsbSheet source) => !XlsbWorksheetAutoFilterProjector.Matches(sheet, source.AutoFilter);

        /// <summary>The records of the changed filter, or an edit that removes the loaded one.</summary>
        internal static XlsbRecordBlockEdit CreateEdit(ExcelSheet sheet, XlsbSheet source) =>
            new XlsbRecordBlockEdit(BrtBeginAFilter, BrtEndAFilter, CreateRecords(sheet, source));

        /// <summary>
        /// The range of the AutoFilter that the save writes for a worksheet, or null when it has none or keeps the loaded one
        /// because the edit can't be written. A new worksheet has no <paramref name="source"/>.
        /// </summary>
        /// <param name="sheet">The worksheet being saved.</param>
        /// <param name="source">The worksheet as it was loaded.</param>
        /// <param name="moved">Whether the filter is new or covers another range than the loaded one.</param>
        internal static XlsbCellRange? FindRange(ExcelSheet sheet, XlsbSheet? source, out bool moved) {
            moved = false;
            if (!XlsbWorksheetAutoFilterWriter.TryGetRange(Find(sheet).Attribute("ref"), out XlsbCellRange? range) || range == null) return null;
            moved = source?.AutoFilter?.Range.ToA1Reference() != range.ToA1Reference();
            if (!moved) return range;
            try {
                CreateRecords(sheet, source);
                return range;
            } catch (NotSupportedException) {
                return null;
            }
        }

        internal static bool HasFilter(ExcelSheet sheet) => !Find(sheet).IsNone;

        private static IReadOnlyList<XlsbGeneratedRecord> CreateRecords(ExcelSheet sheet, XlsbSheet? source) {
            OfficeXmlNode filter = Find(sheet);
            if (filter.IsNone) return Array.Empty<XlsbGeneratedRecord>();
            if (source?.AutoFilter is { } loaded && (loaded.HasUnsupportedContent || loaded.Columns.Any(static column => column.HasUnsupportedContent))) {
                throw new NotSupportedException(
                    $"Native XLSB rewriting preserves but cannot modify the worksheet AutoFilter on worksheet '{sheet.Name}' because it contains criteria the editable model cannot represent.");
            }
            if (filter.NextSiblingNamed(OfficeXmlNamespaces.SpreadsheetML, "autoFilter").Exists) {
                throw new NotSupportedException($"Native XLSB rewriting requires at most one AutoFilter on worksheet '{sheet.Name}'.");
            }
            return XlsbWorksheetAutoFilterWriter.CreateRecords(filter, sheet);
        }

        private static OfficeXmlNode Find(ExcelSheet sheet) => XlsbWorksheetMarkup.Root(sheet).Child(OfficeXmlNamespaces.SpreadsheetML, "autoFilter");
    }
}
